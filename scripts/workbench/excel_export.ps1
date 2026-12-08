param([Parameter(Mandatory=$true)][string]$PlanPath)
$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[System.Text.Encoding]::UTF8
$plan=Get-Content -LiteralPath $PlanPath -Raw -Encoding UTF8 | ConvertFrom-Json
$output=[IO.Path]::GetFullPath($plan.output)
$exportRoot=[IO.Path]::GetFileName([IO.Path]::GetDirectoryName($output))
if ($exportRoot -ne 'outputs') { throw 'Output must be inside outputs' }
if (Test-Path -LiteralPath $output) { throw 'Refuse to overwrite existing output' }
function Trace([string]$message){Add-Content -LiteralPath ($PlanPath+'.log') -Value ((Get-Date -Format 'HH:mm:ss')+' '+$message) -Encoding UTF8}
function Header($sheet,[string]$text) {
    $found=@()
    $last=$sheet.Cells.Item(2,$sheet.Columns.Count).End(-4159).Column
    $values=$sheet.Range($sheet.Cells.Item(2,1),$sheet.Cells.Item(2,$last)).Value2
    for($c=1;$c -le $last;$c++) { if ([string]$values[1,$c] -eq $text) {$found+=,$c} }
    if($found.Count -gt 1) {throw "Duplicate header: $text"}
    if($found.Count -eq 1){return [int]$found[0]};return 0
}
function LastRow($sheet){$spec=@($plan.template_check.sheets | Where-Object {$_.sheet -eq $sheet.Name});if($spec.Count -eq 1){return [int]$spec[0].rows};return $sheet.UsedRange.Rows.Count}
function ReportEnd($sheet){$spec=@($plan.template_check.sheets | Where-Object {$_.sheet -eq $sheet.Name});return [int]$spec[0].report_end}
function ColumnName([int]$n) {$s='';while($n -gt 0){$n--;$s=[char](65+($n%26))+$s;$n=[math]::Floor($n/26)};return $s}
function UniformDataBar($sheet,[int]$column,[int]$end) {
    $target=$sheet.Range($sheet.Cells.Item(2,$column),$sheet.Cells.Item($end,$column))
    $rules=@();$sourceBar=$null;$coverage=0
    for($i=1;$i -le $target.FormatConditions.Count;$i++){
        $rule=$target.FormatConditions.Item($i)
        if($rule.Type -eq 4){
            $rules+=,$rule;$covered=0
            foreach($area in $rule.AppliesTo.Areas){
                if($area.Column -le $column -and ($area.Column+$area.Columns.Count-1) -ge $column){
                    $covered += [Math]::Max(0,[Math]::Min($end,$area.Row+$area.Rows.Count-1)-[Math]::Max(3,$area.Row)+1)
                }
            }
            if($covered -gt $coverage){$coverage=$covered;$sourceBar=$rule}
        }
    }
    if($null -eq $sourceBar){
        for($prior=$column-1;$prior -ge 3 -and $null -eq $sourceBar;$prior--){
            $nearby=$sheet.Range($sheet.Cells.Item(3,$prior),$sheet.Cells.Item($end,$prior)).FormatConditions
            for($i=1;$i -le $nearby.Count;$i++){if($nearby.Item($i).Type -eq 4){$sourceBar=$nearby.Item($i);break}}
        }
    }
    if($null -eq $sourceBar){throw ('Missing achievement style: '+$sheet.Name+' '+(ColumnName $column))}
    $style=@{
        minType=$sourceBar.MinPoint.Type;maxType=$sourceBar.MaxPoint.Type
        color=$sourceBar.BarColor.Color;fill=$sourceBar.BarFillType;direction=$sourceBar.Direction
        axis=$sourceBar.AxisPosition;axisColor=$sourceBar.AxisColor.Color
        border=$sourceBar.BarBorder.Type;borderColor=$sourceBar.BarBorder.Color.Color
        negativeColorType=$sourceBar.NegativeBarFormat.ColorType;negativeColor=$sourceBar.NegativeBarFormat.Color.Color
        negativeBorderType=$sourceBar.NegativeBarFormat.BorderColorType;negativeBorderColor=$sourceBar.NegativeBarFormat.BorderColor.Color
        show=$sourceBar.ShowValue
    }
    if($style.minType -in @(0,3,4,5)){$style.minValue=$sourceBar.MinPoint.Value}
    if($style.maxType -in @(0,3,4,5)){$style.maxValue=$sourceBar.MaxPoint.Value}
    foreach($rule in $rules){
        $keep=$null
        foreach($area in $rule.AppliesTo.Areas){
            $top=$area.Row;$bottom=$top+$area.Rows.Count-1
            $left=$area.Column;$right=$left+$area.Columns.Count-1
            $pieces=@()
            if($right -lt $column -or $left -gt $column -or $bottom -lt 2 -or $top -gt $end){
                $pieces+=,@($top,$left,$bottom,$right)
            }else{
                if($left -lt $column){$pieces+=,@($top,$left,$bottom,($column-1))}
                if($right -gt $column){$pieces+=,@($top,($column+1),$bottom,$right)}
                if($top -lt 2){$pieces+=,@($top,$column,1,$column)}
                if($bottom -gt $end){$pieces+=,@(($end+1),$column,$bottom,$column)}
            }
            foreach($piece in $pieces){
                $part=$sheet.Range($sheet.Cells.Item($piece[0],$piece[1]),$sheet.Cells.Item($piece[2],$piece[3]))
                if($null -eq $keep){$keep=$part}else{$keep=$sheet.Application.Union($keep,$part)}
            }
        }
        if($null -eq $keep){$rule.Delete()}else{$rule.ModifyAppliesToRange($keep)}
    }
    $range=$sheet.Range($sheet.Cells.Item(3,$column),$sheet.Cells.Item($end,$column))
    $bar=$range.FormatConditions.AddDatabar()
    if($style.ContainsKey('minValue')){$bar.MinPoint.Modify($style.minType,$style.minValue)}else{$bar.MinPoint.Modify($style.minType)}
    if($style.ContainsKey('maxValue')){$bar.MaxPoint.Modify($style.maxType,$style.maxValue)}else{$bar.MaxPoint.Modify($style.maxType)}
    $bar.BarColor.Color=$style.color;$bar.BarFillType=$style.fill;$bar.Direction=$style.direction
    $bar.AxisPosition=$style.axis;$bar.AxisColor.Color=$style.axisColor
    $bar.BarBorder.Type=$style.border
    if($style.border -ne 0){$bar.BarBorder.Color.Color=$style.borderColor}
    $bar.NegativeBarFormat.ColorType=$style.negativeColorType
    if($style.negativeColorType -eq 0){$bar.NegativeBarFormat.Color.Color=$style.negativeColor}
    $bar.NegativeBarFormat.BorderColorType=$style.negativeBorderType
    if($style.negativeBorderType -eq 0 -and $style.border -ne 0){$bar.NegativeBarFormat.BorderColor.Color=$style.negativeBorderColor}
    $bar.ShowValue=$style.show
}
$filterStates=@{}
function SuspendFilters($sheet) {
    $saved=@()
    if($sheet.AutoFilterMode){
        $af=$sheet.AutoFilter
        for($i=1;$i -le $af.Filters.Count;$i++){
            $f=$af.Filters.Item($i)
            if($f.On){
                $c1=[Type]::Missing;$c2=[Type]::Missing
                try{$c1=$f.Criteria1}catch{}
                try{$c2=$f.Criteria2}catch{}
                $saved+=@{column=$af.Range.Column+$i-1;c1=$c1;c2=$c2;op=$f.Operator}
            }
        }
        if($sheet.FilterMode){$sheet.ShowAllData()}
    }
    $filterStates[$sheet.Name]=$saved
}
function ShiftFilters($sheet,$at,$width){foreach($f in $filterStates[$sheet.Name]){if($f.column -ge $at){$f.column+=$width}}}
function RestoreFilters($sheet){
    foreach($f in $filterStates[$sheet.Name]){
        $range=$sheet.AutoFilter.Range;$field=$f.column-$range.Column+1
        if($f.op -eq 0){$range.AutoFilter($field,$f.c1)|Out-Null}else{$range.AutoFilter($field,$f.c1,$f.op,$f.c2)|Out-Null}
    }
}
function CompanyRow($sheet,$company) {
    $names=@($company.name)+@($company.aliases);$found=@()
    $last=ReportEnd $sheet;$values=$sheet.Range($sheet.Cells.Item(3,2),$sheet.Cells.Item($last,2)).Value2
    for($r=3;$r -le $last;$r++){
        $name=([string]$values[($r-2),1]).Trim()
        if($names -contains $name){$found+=,$r}
    }
    if($found.Count -gt 1){throw "Duplicate company rows: $($company.name)"}
    if($found.Count -eq 1){return [int]$found[0]};return 0
}
$excel=$null;$book=$null;$excelProcess=$null
try {
    $engine=$env:FDD_EXCEL_ENGINE
    if($engine -eq 'wps'){
        $excel=New-Object -ComObject KET.Application
    } elseif($engine -eq 'excel'){
        $excel=New-Object -ComObject Excel.Application
    } else {
        $native=@((Join-Path $env:ProgramFiles 'Microsoft Office\root\Office16\EXCEL.EXE'),(Join-Path ${env:ProgramFiles(x86)} 'Microsoft Office\root\Office16\EXCEL.EXE')) | Where-Object {Test-Path -LiteralPath $_} | Select-Object -First 1
        if($native){
            $excelProcess=Start-Process -FilePath $native -ArgumentList @('/x','/automation',('"'+$plan.bootstrap+'"')) -WindowStyle Hidden -PassThru
            Start-Sleep -Seconds 4
            $bootstrapBook=[Runtime.InteropServices.Marshal]::BindToMoniker($plan.bootstrap)
            $excel=$bootstrapBook.Application
            $bootstrapBook.Close($false)
        } else {
            try {$excel=New-Object -ComObject Excel.Application} catch {$excel=New-Object -ComObject KET.Application}
        }
    }
    $excel.Visible=$false;$excel.DisplayAlerts=$false;$excel.EnableEvents=$false;$excel.ScreenUpdating=$false;$excel.AutomationSecurity=3;$excel.AskToUpdateLinks=$false
    if($plan.kind -eq 'control'){
        Trace 'Opening output copy'
        $source=[IO.Path]::GetFullPath($plan.template)
        if($source -eq $output){throw 'Source and output cannot be the same'}
        Copy-Item -LiteralPath $source -Destination $output
        $book=$excel.Workbooks.Open($output,0,$false)
        $excel.Calculation=-4135
        foreach($name in @('Cash Report','Revenue Report','Profit Report')){SuspendFilters $book.Worksheets.Item($name)}
        foreach($spec in $plan.template_check.sheets){
            $sheet=$book.Worksheets.Item($spec.sheet)
            foreach($format in $spec.number_formats.PSObject.Properties){$sheet.Range($format.Name).NumberFormat=[string]$format.Value}
        }
        Trace 'Filters captured'
        $cash=$book.Worksheets.Item('Cash Report')
        if((Header $cash ($plan.period+'财报收集进度')) -eq 0){
            $progress=0
            $last=$cash.Cells.Item(2,$cash.Columns.Count).End(-4159).Column
            $values=$cash.Range($cash.Cells.Item(2,1),$cash.Cells.Item(2,$last)).Value2
            for($c=1;$c -le $last;$c++){if([string]$values[1,$c] -match '财报收集进度$'){$progress=$c}}
            if($progress -eq 0){throw 'No collection-progress template column'}
            $at=$progress+1
            $area=$cash.Cells.Item(1,$at).MergeArea;$mergedWidth=$area.Columns.Count
            if($mergedWidth -gt 1){$area.UnMerge()}
            $cash.Columns.Item($at).Insert(-4161)|Out-Null
            ShiftFilters $cash $at 1
            if($mergedWidth -gt 1){$cash.Range($cash.Cells.Item(1,$at+1),$cash.Cells.Item(1,$at+$mergedWidth)).Merge()}
            $cash.Range($cash.Cells.Item(1,$progress),$cash.Cells.Item((ReportEnd $cash),$progress)).Copy($cash.Range($cash.Cells.Item(1,$at),$cash.Cells.Item((ReportEnd $cash),$at)))
            $cash.Columns.Item($at).ColumnWidth=$cash.Columns.Item($progress).ColumnWidth
            $cash.Range($cash.Cells.Item(3,$at),$cash.Cells.Item((ReportEnd $cash),$at)).ClearContents()|Out-Null
            $cash.Cells.Item(2,$at).Value2=$plan.period+'财报收集进度'
            Trace 'Progress column prepared'
        }
    }else{
        if($plan.template){
            Copy-Item -LiteralPath $plan.template -Destination $output
            $book=$excel.Workbooks.Open($output,0,$false)
            $excel.Calculation=-4135
            if(-not $plan.template_cells){foreach($s in $book.Worksheets){if($s.Name -eq '年度汇总简表'){$s.Name='历史参考_年度汇总简表'}}}
        }else{
            $book=$excel.Workbooks.Add();$book.Worksheets.Item(1).Name='导出说明'
            $excel.Calculation=-4135
            while($book.Worksheets.Count -gt 1){$book.Worksheets.Item($book.Worksheets.Count).Delete()}
            $book.Worksheets.Item(1).Cells.Item(1,1).Value2='年度汇总简表使用已确认数据；空白表示尚未取得足够的已确认取数。'
        }
    }
    if($plan.addon){
        $addon=$excel.Workbooks.Open($plan.addon,0,$true)
        try {$addon.Worksheets.Copy([Type]::Missing,$book.Worksheets.Item($book.Worksheets.Count))}finally{$addon.Close($false)}
        if(-not $plan.template){$book.Worksheets.Item('导出说明').Delete()}
    }
    if($plan.kind -eq 'control'){
        foreach($spec in $plan.template_check.sheets){
            Trace ('Updating '+$spec.sheet)
            $s=$book.Worksheets.Item($spec.sheet);$width=[int]$spec.width
            $suffix=if($spec.sheet -eq 'Cash Report'){'资金 ￥M'}elseif($spec.sheet -eq 'Revenue Report'){'收入累计'}else{'利润累计'}
            $base=if($spec.sheet -eq 'Cash Report'){$plan.period}else{"FY$(([int]$plan.year)%100).1-$($plan.month)"}
            $start=Header $s ($base+$suffix)
            Trace ('Header located '+$spec.sheet+' at '+$start)
            if($start -eq 0){
                $old=0
                $last=$s.Cells.Item(2,$s.Columns.Count).End(-4159).Column
                $values=$s.Range($s.Cells.Item(2,1),$s.Cells.Item(2,$last)).Value2
                for($c=1;$c -le $last;$c++){if(([string]$values[1,$c]).EndsWith($suffix)){$old=$c;break}}
                if($old -eq 0){throw 'No previous period block'}
                $start=$old;$s.Cells.Item(1,$old).MergeArea.UnMerge()
                $insert=$s.Range($s.Cells.Item(1,$start),$s.Cells.Item(1,$start+$width-1)).EntireColumn
                $insert.Insert(-4161)|Out-Null
                Trace ('Columns inserted '+$spec.sheet)
                ShiftFilters $s $start $width
                $s.Range($s.Cells.Item(1,$start+$width),$s.Cells.Item(1,$start+2*$width-1)).Merge()
                $src=$s.Range($s.Cells.Item(1,$start+$width),$s.Cells.Item((ReportEnd $s),$start+2*$width-1))
                $dest=$s.Range($s.Cells.Item(1,$start),$s.Cells.Item((ReportEnd $s),$start+$width-1));$src.Copy($dest)
                Trace ('Block copied '+$spec.sheet)
                for($k=0;$k -lt $width;$k++){$s.Columns.Item($start+$k).ColumnWidth=$s.Columns.Item($start+$width+$k).ColumnWidth}
                $s.Range($s.Cells.Item(3,$start),$s.Cells.Item((ReportEnd $s),$start+$width-1)).ClearContents()|Out-Null
                $s.Cells.Item(1,$start).Value2=if($spec.sheet -eq 'Cash Report'){$plan.period}else{$base+$(if($spec.sheet -eq 'Revenue Report'){'收入情况'}else{'利润情况'})}
                if($spec.sheet -eq 'Cash Report'){$headers=@(($plan.period+'资金 ￥M'),"FY$(([int]$plan.year)%100).1-$($plan.month)月均经营现金净流出","FY$(([int]$plan.year)%100).1-$($plan.month)月均费用消耗",'Cash burn month',($plan.period+'长短期借款 ￥M'),($plan.period+'净资产 ￥M'),($plan.period+'备注'))}
                else{$metric=if($spec.sheet -eq 'Revenue Report'){'收入'}else{'利润'};$headers=@(($base+$metric+'累计'),($base+$metric+'达成率'),"$base vs FY$((([int]$plan.year)-1)%100).1-$($plan.month)$metric",($base+'备注'))}
                for($k=0;$k -lt $width;$k++){$s.Cells.Item(2,$start+$k).Value2=$headers[$k]}
            }
            foreach($company in $plan.companies){
                Trace ('Writing '+$company.name+' '+$spec.sheet)
                $r=CompanyRow $s $company;if($r -eq 0){throw "Company not found in $($s.Name): $($company.name). Register a verified alias or add the company on a template copy."}
                if($spec.sheet -eq 'Cash Report'){
                    $keys=@('funds','operating_monthly','expense_monthly','burn','borrowings','net_assets')
                    for($k=0;$k -lt 6;$k++){
                        if($null -ne $company.result.metrics.($keys[$k]).value){
                            if($keys[$k] -eq 'burn'){
                                $funds=(ColumnName $start)+$r;$ocf=(ColumnName ($start+1))+$r;$expense=(ColumnName ($start+2))+$r
                                $s.Cells.Item($r,$start+$k).Formula='=IFERROR(IF(MIN('+$ocf+':'+$expense+')<0,-'+$funds+'/MIN('+$ocf+':'+$expense+'),"n.a."),"n.a.")'
                            }else{$s.Cells.Item($r,$start+$k).Formula=[string]$company.formulas.($keys[$k])}
                            Trace ('Field written '+$keys[$k])
                        }else{
                            $s.Cells.Item($r,$start+$k).Value2=if($keys[$k] -eq 'burn'){'n.a.'}else{'无数据'}
                        }
                    }
                    $progress=Header $s ($plan.period+'财报收集进度');if($progress -gt 0 -and [string]$s.Cells.Item($r,$progress).Value2 -eq ''){$s.Cells.Item($r,$progress).Value2=if($company.formulas.PSObject.Properties.Count -gt 0){'Y'}else{'无数据'}}
                    Trace 'Progress value written'
                    if($company.report_notes.PSObject.Properties.Name -contains $spec.sheet){
                        $noteCell=$s.Cells.Item($r,$start+6)
                        $noteCell.Value2=[string]$company.report_notes.($spec.sheet)
                        Trace 'Note written'
                    }
                }else{
                    $metric=if($spec.sheet -eq 'Revenue Report'){'收入'}else{'利润'};$key=if($metric -eq '收入'){'revenue'}else{'profit'};$letter=if($metric -eq '收入'){'H'}else{'I'}
                    if($company.report_notes.PSObject.Properties.Name -contains $spec.sheet){$s.Cells.Item($r,$start+3).Value2=[string]$company.report_notes.($spec.sheet)}
                    if($spec.sheet -eq 'Profit Report' -and $company.profit_note){
                        $noteCell=$s.Cells.Item($r,$start+3)
                        $noteCell.Formula=[string]$company.profit_note.formula
                    }
                    if($null -eq $company.result.metrics.$key.value){$s.Cells.Item($r,$start).Value2='无数据';$s.Cells.Item($r,$start+1).Value2='n.a.';$s.Cells.Item($r,$start+2).Value2='n.a.';continue}
                    $s.Cells.Item($r,$start).Formula=[string]$company.formulas.$key
                    $valueRef=(ColumnName $start)+$r
                    $goal=Header $s ("FY$(([int]$plan.year)%100)E"+$metric+'目标'+$(if($metric -eq '收入'){'￥M'}else{''}))
                    $updated=Header $s ("FY$(([int]$plan.year)%100)E"+$metric+'更新目标'+$(if($metric -eq '收入'){'￥M'}else{''}))
                    if($goal -gt 0 -and $updated -gt 0){
                        $g=(ColumnName $goal)+$r;$u=(ColumnName $updated)+$r
                        if($metric -eq '收入'){$formula='=IF('+ $u +'="",IFERROR('+ $valueRef +'/'+$g+',"n.a."),IFERROR('+$valueRef+'/'+$u+',"n.a."))'}
                        else{$formula='=IF('+$u+'="",IFERROR(IF('+$valueRef+'<0,-ABS('+$valueRef+'/'+$g+'),'+$valueRef+'/'+$g+'),"n.a."),IFERROR(IF('+$valueRef+'<0,-ABS('+$valueRef+'/'+$u+'),'+$valueRef+'/'+$u+'),"n.a."))'}
                        # Retain deliberate interval-budget denominator (e.g. AVERAGE(500,600)) for same fiscal year.
                        $previousFormula=[string]$s.Cells.Item($r,$start+$width+1).Formula
                        $priorHeader=[string]$s.Cells.Item(2,$start+$width).Value2
                        if($metric -eq '收入' -and ([string]$s.Cells.Item($r,$updated).Value2 -eq '') -and $priorHeader.StartsWith("FY$(([int]$plan.year)%100).") -and $previousFormula -match '/(AVERAGE\([0-9., ]+\))'){$formula='=IFERROR('+$valueRef+'/'+$Matches[1]+',"n.a.")'}
                        $s.Cells.Item($r,$start+1).Formula=$formula
                    }
                    $last=Header $s ("FY$((([int]$plan.year)-1)%100).1-$($plan.month)"+$metric+'累计')
                    if($last -gt 0){$prior=(ColumnName $last)+$r;$den=if($metric -eq '利润'){'ABS('+$prior+')'}else{$prior};$s.Cells.Item($r,$start+2).Formula='=IFERROR(('+ $valueRef +'-'+$prior+')/'+$den+',"n.a.")'}
                }
            }
            if($spec.sheet -ne 'Cash Report'){
                $last=$s.Cells.Item(2,$s.Columns.Count).End(-4159).Column
                $headers=$s.Range($s.Cells.Item(2,1),$s.Cells.Item(2,$last)).Value2
                for($col=1;$col -le $last;$col++){
                    if([string]$headers[1,$col] -match '达成率$'){UniformDataBar $s $col ([int]$spec.report_end)}
                }
                Trace ('Unified achievement data bars '+$spec.sheet)
            }
            $last=$s.Cells.Item(2,$s.Columns.Count).End(-4159).Column
            $lastData=[int]$s.UsedRange.Row + [int]$s.UsedRange.Rows.Count - 1
            $headers=$s.Range($s.Cells.Item(2,1),$s.Cells.Item(2,$last)).Value2
            for($col=1;$col -le $last;$col++){
                if([string]$headers[1,$col] -match 'FY.*(资金|现金|费用|借款|净资产|收入累计|利润累计|达成率|vs |目标)|^Cash burn'){
                    $s.Range($s.Cells.Item(3,$col),$s.Cells.Item([int]$spec.report_end,$col)).HorizontalAlignment=-4152
                }
                $head=[string]$headers[1,$col]
                if($head -match '备注'){
                    $rng=$s.Range($s.Cells.Item(3,$col),$s.Cells.Item($lastData,$col))
                    $rng.Font.Bold=$false;$rng.Font.Color=0;$rng.HorizontalAlignment=-4131;$rng.WrapText=$false
                }elseif($head -match '收入|利润'){
                    $rng=$s.Range($s.Cells.Item(3,$col),$s.Cells.Item($lastData,$col))
                    $rng.Font.Bold=$false;$rng.Font.Color=0
                }
            }
        }
    }elseif($plan.template_cells){
        $s=$book.Worksheets.Item('年度汇总简表')
        if($plan.bbb_insert){
            $s.Range('B:C').EntireColumn.Insert(-4161)|Out-Null
            $last=LastRow $s
            $s.Range("D1:E$last").Copy($s.Range("B1:C$last"))
            $s.Columns.Item(2).ColumnWidth=$s.Columns.Item(4).ColumnWidth
            $s.Columns.Item(3).ColumnWidth=$s.Columns.Item(5).ColumnWidth
            $s.Range("B1:C$last").ClearContents()|Out-Null
        }
        if($plan.template_headers){foreach($header in $plan.template_headers.PSObject.Properties){$s.Range($header.Name).Value2=$header.Value}}
        foreach($cell in $plan.template_cells.PSObject.Properties){$s.Range($cell.Name).Formula=[string]$cell.Value}
    }else{

        $s=$book.Worksheets.Item('年度汇总简表');$s.Columns.Item(1).ColumnWidth=40
        $s.Range($s.Cells.Item(3,2),$s.Cells.Item((LastRow $s),$s.UsedRange.Columns.Count)).NumberFormat='#,##0.00;(#,##0.00);-'
        for($r=3;$r -le (LastRow $s);$r++){if(([string]$s.Cells.Item($r,1).Value2).EndsWith('%')){$s.Range($s.Cells.Item($r,2),$s.Cells.Item($r,$s.UsedRange.Columns.Count)).NumberFormat='0.0%'}}
        $book.Worksheets.Item('当前数据口径').Columns.Item(1).ColumnWidth=32;$book.Worksheets.Item('当前数据口径').Columns.Item(2).ColumnWidth=100
    }
    if($plan.kind -eq 'control'){
        # Excel may autoformat a previously empty progress cell when text is entered.
        $styleBook=$excel.Workbooks.Open($plan.template,0,$true)
        try{
            $referenceCash=$styleBook.Worksheets.Item('Cash Report')
            $sourceProgress=Header $referenceCash ($plan.period+'财报收集进度')
            if($sourceProgress -eq 0){
                $last=$referenceCash.Cells.Item(2,$referenceCash.Columns.Count).End(-4159).Column
                for($col=1;$col -le $last;$col++){if([string]$referenceCash.Cells.Item(2,$col).Value2 -match '财报收集进度$'){$sourceProgress=$col}}
            }
            $cash=$book.Worksheets.Item('Cash Report');$targetProgress=Header $cash ($plan.period+'财报收集进度')
            $referenceCash.Range($referenceCash.Cells.Item(1,$sourceProgress),$referenceCash.Cells.Item((ReportEnd $cash),$sourceProgress)).Copy()
            $cash.Range($cash.Cells.Item(1,$targetProgress),$cash.Cells.Item((ReportEnd $cash),$targetProgress)).PasteSpecial(-4122)|Out-Null
            $excel.CutCopyMode=$false
        }finally{$styleBook.Close($false)}
    }
    if($plan.kind -eq 'bbb'){
        $summary=$book.Worksheets.Item('年度汇总简表')
        $lastRow=LastRow $summary;$lastCol=$summary.UsedRange.Columns.Count
        $all=$summary.Range($summary.Cells.Item(1,1),$summary.Cells.Item($lastRow,$lastCol))
        $all.Font.Name='微软雅黑';$all.Font.Size=10
        $all.VerticalAlignment=-4108
        $header=$summary.Range($summary.Cells.Item(1,1),$summary.Cells.Item(2,$lastCol))
        $header.Font.Bold=$true;$header.Font.Color=16777215
        $header.Interior.Color=9592886
        $header.HorizontalAlignment=-4108
        $summary.Rows.Item(1).RowHeight=14.65;$summary.Rows.Item(2).RowHeight=14.65
        $summary.Columns.Item(1).ColumnWidth=28
        for($col=2;$col -le $lastCol;$col++){$summary.Columns.Item($col).ColumnWidth=13.5}
        $boldLabels=@('营业收入','毛利','净利润/(亏损)','扣除非经常性项目后净利润(亏损)','收入增长率（同比）%','毛利率%','净利润率%','总费用率%','资产负债率%','销售现金流入%','Cash burn','总资产','总负债','现金循环周期')
        for($r=3;$r -le $lastRow;$r++){
            $label=[string]$summary.Cells.Item($r,1).Value2
            $summary.Cells.Item($r,1).HorizontalAlignment=-4131
            $summary.Cells.Item($r,1).Font.Bold=($boldLabels -contains $label)
            $summary.Range($summary.Cells.Item($r,2),$summary.Cells.Item($r,$lastCol)).HorizontalAlignment=-4152
            if($label.EndsWith('%')){$summary.Range($summary.Cells.Item($r,2),$summary.Cells.Item($r,$lastCol)).NumberFormat='0.0%'}
            else{$summary.Range($summary.Cells.Item($r,2),$summary.Cells.Item($r,$lastCol)).NumberFormat='0_);(0)'}
            $summary.Rows.Item($r).RowHeight=14.4
        }
        for($col=2;$col -le $lastCol;$col+=2){
            $summary.Range($summary.Cells.Item(3,$col),$summary.Cells.Item($lastRow,$col)).Interior.Color=15921906
        }
        $basis=$book.Worksheets.Item('当前数据口径')
        $basis.UsedRange.Font.Name='微软雅黑';$basis.UsedRange.Font.Size=10
        $basis.Columns.Item(1).ColumnWidth=32;$basis.Columns.Item(2).ColumnWidth=100
        foreach($cell in $summary.UsedRange.Cells){
            if($cell.Column -gt 1 -and $cell.Row -ge 3){
                $value=$cell.Value2
                if($cell.HasFormula -or $value -is [double] -or [string]$value -in @('无数据','n.a.')){$cell.HorizontalAlignment=-4152}
            }
        }
    }
    $excel.CutCopyMode=$false;$excel.Calculation=2;$excel.Iteration=$true;$excel.MaxIterations=100;$excel.MaxChange=0.001
    Trace 'Recalculating'
    $excel.CalculateFull()
    foreach($sheet in $book.Worksheets){
        if($sheet.FilterMode){$sheet.ShowAllData()}
        $sheet.AutoFilterMode=$false
        $sheet.Cells.ClearOutline()|Out-Null
        $sheet.Rows.Hidden=$false;$sheet.Columns.Hidden=$false
        if($sheet.Visible -eq -1){$sheet.Activate();$excel.ActiveWindow.FreezePanes=$false;$excel.ActiveWindow.SplitRow=0;$excel.ActiveWindow.SplitColumn=0}
    }
    Trace 'Saving output'
    if($plan.kind -eq 'control'){$book.Worksheets.Item('Cash Report').Activate();$book.Save()}else{$book.Worksheets.Item('年度汇总简表').Activate();if($plan.template){$book.Save()}else{$book.SaveAs($output,51)}}
    Write-Output $output
}catch{
    Trace ('ERROR '+$_.Exception.Message+' '+$_.ScriptStackTrace)
    Write-Error ($_.Exception.Message+' '+$_.ScriptStackTrace)
    throw
}finally{
    Trace 'Closing owned output workbook'
    if($null -ne $book){$book.Close($false)}
    if($null -ne $excel){$excel.Quit();[Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)|Out-Null}
    Trace 'Owned Excel closed'
    if($null -ne $excelProcess -and -not $excelProcess.HasExited){$excelProcess.Kill()}
    [GC]::Collect();[GC]::WaitForPendingFinalizers()
}
