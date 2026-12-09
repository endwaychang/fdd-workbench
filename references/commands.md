# 命令参考

入口：

```
scripts\fdd.exe <命令> [参数]
```

源环境可用 `py -3 scripts\fdd.py <命令>`。所有命令支持 `--json` 时，优先用 JSON 读取结果。

## 常用

```
status       --period FY26.9
import       --path <文件/文件夹/压缩包> --period FY26.9
pull         --folder <飞书文件夹token> --period FY26.9
companies
register     --name <文件夹里的企业简称> [--alias <其他叫法,逗号分隔>]
seed         [--template <xlsx>]
profile      --company <企业> --period FY26.9 [--save]
candidates   --company <企业> --period FY26.9 [--field <字段>]
explain      --company <企业> --period FY26.9 --field <字段>
approve      --company <企业> --period FY26.9 --candidate-id <id> --reason <依据> [--save-mapping]
recipe       --company <企业> --period FY26.9 --file <recipe.json>
apply        --period FY26.9 [--company <企业>]
onboard      --company <企业> --period FY26.9 [--json]
gap          --period FY26.9
missing      --period FY26.9 [--company <企业>]
retry        --company <企业> --period FY26.9
pages        --file <PDF> --page <页码> --out <图片路径>
plan         --kind control|bbb --period FY26.9 [--company <企业>] [--template <xlsx>]
export       --kind control|bbb --period FY26.9 [--company <企业>] [--simulation]
push         --folder <飞书文件夹token> [--period FY26.9]
verify       --period FY26.9
review       --company <企业> --period FY26.9 [--json]
dedupe       --period FY26.9
settings     [--template <xlsx>] [--fx "USD=6.7,HKD=0.85"]
check
```

## 企业名录

`settings --template` 成功后会把模板三张主表里的企业自动登记进来；换模板或补登记用 `seed`。

模板优先给共享盘上的那一份：`--template` 后面可以直接跟飞书文件链接或 file token，比如 `settings --template https://xxx.feishu.cn/file/boxcnXXXX`，它会下载到 `data\assets\ControlList.xlsx` 再登记。给本地路径也照样支持。下载后打不开的非 Excel 文件会给出告警，不会中断。

导入报告里的三种归属结果：

- `未登记企业：X，先登记再导入`：问用户企业简称和别名，`register --name X --alias ...` 后重跑 `import`。
- `不在企业文件夹内，已跳过`：文件没有放进“企业简称/企业简称+期间”文件夹，属正常噪声，不计入缺失。
- `目录内包含多个企业名` / `目录期间冲突`：不猜，交人工确认。

## 企业口径台账

共享 Base 里的口径表是权威，`ledger` 负责拉取和查询：

```
scripts\fdd.exe ledger --pull                          # 从共享台账刷新，开工先跑一次（台账+取数要求+汇率 三张一起）
scripts\fdd.exe ledger --company 震兑 --period FY26.9   # 看这家这一期登记了什么，连带改数要求与汇率
scripts\fdd.exe ledger --company 蓝卓 --apply           # 把取数要求里的加科目/费用去研发写进这家本机口径
scripts\fdd.exe ledger --all                           # 连未启用的行一起列
```

台账列：企业、期间、字段、表页、列标题、累计/当期、处理方式、启用、备注。`启用=是` 的行按它的表页和列标题取数；台账没登记才用本机 recipe。拉不动（未授权、断网）时用上次缓存，输出里会写拉取时间。

三张表一起拉：

- `台账`（tblI6aLqJ5dVcRLU）：字段与列标题，按它取数。
- `取数要求`（tblRXCQkqihHm25V）：编号 R01–R28，企业/表页/指标/类别/要求/来源/启用。引擎能自动转成科目的只有：资金加 `短期投资`、`其他权益工具投资`、`债权投资`、`可供出售金融资产`、`长期债券投资`、`Investment`；借款加 `一年内到期的非流动负债`、`其他非流动负债`、`董事借款`；费用去研发（要求里写“已含研发”且指标是费用）。其余条目原样出现在“待人工”里，按原文执行并在交付说明写清楚，不要自己扩展词表猜科目。
- `汇率`（tblS4B73tn2BXAsD）：币种/汇率/生效期间/备注。只有 `生效期间=当前` 或 `全部` 的行会覆盖本机 settings 的 `fx`，历史期行（如 FY23 的 USD 7.2）只作记录，不改现值。

`--apply` 只改这一家这一份 recipe，不动台账；企业还没登记（本期资料没到）时会直说等登记后再跑。`register` / `seed` 登记新企业时，若取数要求里有这家，加科目会自动带进口径（版本 1），来源记在 note。`check` 会显示“共享取数要求”条数与当前汇率来源，`--pull` 之后看到的数字才是共享表里的最新值。

## facts.json

`approve --file` 接受对象或数组。最少字段：

```json
[
  {
    "company_name": "Anyware",
    "period": "FY26.9",
    "field": "营业收入",
    "value": 1984237,
    "currency": "USD",
    "unit": 1,
    "kind": "flow",
    "start": "2026-01-01",
    "end": "2026-09-30",
    "scope": "合并",
    "source": "邮件正文",
    "sheet": "邮件正文",
    "cell": "收入",
    "reason": "企业邮件明确 USD、2026年1-9月"
  }
]
```

`kind` 只能是 `flow` 或 `stock`；时点余额用 `stock`，期间流量用 `flow`。单位 `1` 表示元，`1000000` 表示百万元。

## recipe.json

```json
{
  "components": {
    "funds": ["货币资金"],
    "expenses": ["总成本费用"],
    "expenses_core": ["期间费用合计"],
    "expenses_monthly": ["总成本费用"],
    "borrowings": ["短期借款", "长期借款"],
    "investments": ["长期股权投资", "其他权益工具投资"]
  },
  "note": "资金取货币资金；总费用取含 COGS 的总成本费用；非经口径只扣期间费用；月均成本费用按实际覆盖月份平均",
  "basis": {
    "months": 9,
    "start": "2026-01-01",
    "end": "2026-09-30",
    "label": "FY26.1-9"
  }
}
```

注意：`expenses` 用于 BBB 利润表“总费用”，`expenses_core` 用于“扣除非经后净利润”的四费口径（未填时同 `expenses`），`expenses_monthly` 用于 Control List 和 BBB 的每月现金消耗；三者不要混用。企业给的总成本费用含 COGS 时，`expenses` 用总成本费用，`expenses_core` 仍用期间费用/四费，避免非经口径重复扣 COGS。`basis` 必须和原始资料的覆盖期间一致。

## 云端文件夹

`pull` 和 `push` 需要飞书云文档文件夹 token。让用户给文件夹链接；token 是链接中 `/folder/` 后面的一段。没有授权时不要反复重试，先让用户在飞书完成授权。
