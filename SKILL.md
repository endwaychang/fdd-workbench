---
name: fdd-workbench
description: 投后财务工作台。用于处理企业季度财务资料（Excel、PDF、扫描件、压缩包、飞书云文档文件夹），按企业历史口径确认取数，生成 Control List 更新与 BBB 报表，并在交付前回查原始资料。用户提到投后财务、Control List、BBB、取数、财报出表、季度更新、FDD、财务工作台时使用。
---

# 财务工作台

所有取数和出表只通过本技能自带程序完成，不要手工改 Excel 或直接改数据库。

## 运行入口

Windows 优先运行：

```
scripts\fdd.exe <命令>
```

没有 exe 时退回：

```
py -3 scripts\fdd.py <命令>
```

数据默认放在 `%USERPROFILE%\FDD工作台`。

出 Control List 前必须有模板。先跑 `scripts\fdd.exe status --period <期间>` 看“模板存在”：

- 为“是”，直接往下走；
- 为“否”，让用户给出上期 Control List 的路径或飞书文件链接（共享盘那份优先），执行 `scripts\fdd.exe settings --template "<路径或链接>"`，再继续。给链接时会自动下载到本机 `data\assets\ControlList.xlsx`，并把模板里的企业一并登记。不要自己拼一份模板。

先读 `references/commands.md` 了解参数，不要凭记忆拼命令。

## 优先用共享文档

同一份东西既有共享版本又有本地副本时，用共享版本，并在交付时说明用的是哪一份。

| 内容 | 先用 | 退回本地 |
|---|---|---|
| 企业口径 | `scripts\fdd.exe ledger --pull --company <企业> --period <期间>`，读飞书企业口径台账 | 台账没登记这一家/这一期，用本机 recipe |
| 取数特殊要求 | 同一次 `ledger --pull` 一起拉共享“取数要求”表：加科目、费用去研发、合并范围、币种等逐条照做 | 本机 recipe 的 note |
| 汇率 | 同一次 `ledger --pull` 一起拉共享“汇率”表，`当前/全部` 两行自动覆盖本机 `fx`；历史期行不覆盖 | 本机 settings 的 fx |
| Control List 模板 | 共享盘上的文件链接：`settings --template "https://.../file/<token>"`，自动下载到 `data\assets` | 用户只给本机路径时用 `settings --template "<路径>"` |
| 本期资料 | 云文档文件夹：`scripts\fdd.exe pull --folder <文件夹token> --period <期间>` | 用户直接给本地路径或压缩包时用 `import` |
| 成品 | `scripts\fdd.exe push --folder <文件夹token> --path <outputs目录>` 推到共享文件夹 | 用户明确只要本机文件 |

台账是口径的权威：`启用`为是的行，按它写的表页和列标题取数；与上次口径不一致时，先把差异说清楚，再按台账出表，不要默默沿用旧口径。台账拉不动（未授权、断网）时用上次缓存，并说明“这次用的是 X 月 X 日的台账”。

取数要求同理：它列的是“这家这家必须这么取”，比默认口径优先。`ledger` 输出里“取数要求”段有内容就必须逐条落地；引擎能自动转成科目的只有资金加短期投资/其他权益工具投资/债权投资/可供出售金融资产/长期债券投资/Investment、借款加一年内到期的非流动负债/其他非流动负债/董事借款，以及费用去研发这几类，其余（合并范围、季报换算、剔除利息、备注非经）按原文人工执行并在交付说明里写明。汇率一律用共享表的数，不要用记忆里的 6.7/0.85。

## 判断要做什么

| 用户说 | 第一动作 |
|---|---|
| 导入本期资料、处理 FY26Q3、更新 Control List | `status --period <期间>`，再按“一期资料”流程走 |
| 给某家企业出 BBB | `plan --kind bbb --company <企业> --period <期间>`，确认后 `export` |
| 这家企业以前怎么取的 | `ledger --company <企业> --period <期间>` 看台账，再查 `profile`、`candidates`、`recipe` |
| 新企业 / 换了资料格式 | `profile` + `onboard`，把问题交给用户确认 |
| 资料解析失败、缺表、缺字段 | `explain` / `missing` / `retry`；仍无结果列人工，不猜数 |
| 风险提示、缺少资料 | `review` 会同时读三表和该企业该期间文件夹内可解析的 PDF/Word/PPT；材料未见到的项目列“需向企业索取”，不要编造 |

## 一期资料

1. 导入并核对文件归属。

```
scripts\fdd.exe import --path "<资料根目录或压缩包>" --period FY26.9
scripts\fdd.exe pull --folder <飞书云文档文件夹token> --period FY26.9
```

只把“企业简称”或“企业简称+期间”命名的文件夹当作一家企业的资料；不要按父目录或压缩包层级切企业。导入报告里：

- `未登记企业：X`：问用户这家企业的简称和别名，`scripts\fdd.exe register --name X --alias <其他叫法>` 后重跑导入；
- `不在企业文件夹内，已跳过`：文件没放进企业文件夹，正常噪声，不算缺失；
- `目录内包含多个企业名`、`目录期间冲突`：不猜，交人工。

导入后看 `status`，确认企业数和文件数。

2. 先看格式档案，再看候选。

```
scripts\fdd.exe profile --company <企业> --period FY26.9
scripts\fdd.exe candidates --company <企业> --period FY26.9
```

`profile` 与上期比较文件数、表页、扫描件、读取异常；`candidates` 开头会列“单季列、累计比上期小、变动超过 3 倍、正负翻转”等复核提示。出现提示必须回原始表核对，不能直接确认。首次确认完成后用 `profile --save` 存基准。

3. 确认取数。

```
scripts\fdd.exe approve --company <企业> --period FY26.9 --candidate-id <候选ID> --reason "<来源页/列/口径>" --save-mapping
```

同一企业多字段可用 `--file facts.json` 批量确认。`state=approved` 的数字才进入报表。

4. 保存企业口径。先 `ledger --pull --company <企业> --period <期间>` 看共享台账：台账已登记且仍适用的，直接按台账取数，不要另写一套；台账没有或口径要改的，先让负责人改台账，再按台账内容写 `recipe.json` 并执行下面命令，把口径落到本机。

```
scripts\fdd.exe recipe --company <企业> --period FY26.9 --file recipe.json
scripts\fdd.exe ledger --company <企业> --apply   # 取数要求里的加科目/费用去研发直接写进口径
```

共享“取数要求”表里这家企业有记录的，`--apply` 会把能自动转成科目的部分写进 `components`，剩下的原文在输出的“待人工”里逐条列出来；企业还没登记（本期资料没到）时它会直说等资料到了再跑。新企业第一次 `register` / `seed` 时也会按名称自动带上这些科目，不用重复跑。

`components.expenses` 是利润表“总费用”的组成科目，`components.expenses_core` 是“扣除非经”只应扣的四费口径（没有就默认同 `expenses`），`components.expenses_monthly` 是月均现金消耗的成本费用口径；三者可以不同。企业明确给“总成本费用（含 COGS）”时，`expenses` 用总成本费用，`expenses_core` 仍用四费/期间费用，避免非经口径重复扣 COGS。`basis.months/start/end` 记录资料实际覆盖期间，月均必须按 `basis.months` 除，不能按自然季度或全年硬除。

5. 出表。

```
scripts\fdd.exe plan --kind control --period FY26.9
scripts\fdd.exe export --kind control --period FY26.9
scripts\fdd.exe export --kind bbb --period FY26.9 --company <企业>
```

先 `plan` 看企业、数值和问题，再 `export`。Control List 保留模板原格式；BBB 输出年度汇总简表和“当前数据口径”页。成品在 `FDD_HOME\outputs`。

6. 回查并交付。

```
scripts\fdd.exe verify --period FY26.9
scripts\fdd.exe missing --period FY26.9
```

`verify` 不一致必须为 0；不一致或未回查项要逐条说明。交付时给出成品文件路径、覆盖企业、未取到字段及原因、需要用户拍板的事项。

## 新企业 / 换格式

1. 先 `profile` 看与上期差异，`apply` 看新法、旧法是否命中。
2. 用 `onboard --company <企业> --period <期间> --json` 生成问题清单，交给用户确认：三大表位置、累计/当期、币种单位、费用口径、资金范围、借款范围、期间覆盖月份。
3. 用户确认后再 `approve` 和 `recipe`，不要先写死默认口径。
4. 口径先落到共享台账（飞书 Base，`ledger --pull` 就是读它）：一行 = 企业 + 期间 + 字段 + 表页 + 列标题 + 累计/当期 + 处理方式 + 启用 + 备注。台账登记完，再按台账写本机 recipe；台账和 recipe 都没有就转人工，不猜数。

新企业还没进名录时，先 `register` 再导入；登记只写简称和别名，不改历史数据。

## 异常处理

| 情况 | 动作 |
|---|---|
| 扫描件 / 图片 PDF | `pages --file <文件> --page N --out p.png` 渲染后逐页读，来源写“第N页+科目行+列标题” |
| 加密、乱码、损坏 | 先按企业/期间取密码重试，再 `retry`；仍失败列人工，不猜数 |
| 结构变化 | `profile` 看差异，`apply` 对旧法；确认后重学映射 |
| 缺字段 | `missing` 看缺口，`explain` 看原因；整行缺失才算未提供，不用零替代 |
| 云文档未授权 | 让用户在飞书完成授权后重试，或改用本地文件夹 |
| 期间不是自然季度 | 用 `basis.months` 按实际覆盖月份平均，不能除 9/12 |

## 交付口径

- 只报已确认的数字；候选、推断、估算值不进成品。
- 同一企业同期间同字段只能有一个 approved 值。
- BBB 的“总费用”与“月均费用”分开：前者按利润表费用组成，后者按 `expenses_monthly` 的成本费用口径。
- 输出文件名保留期间和版本号；不要覆盖旧版本。
