# fdd-workbench

投后财务工作台技能。同事在豆包客户端装上后，直接说“处理这期资料”“给某家出 BBB”，技能负责导资料、按企业历史口径取数、出 Control List 和 BBB，并回查原始资料。

## 安装

最省事：打开知识库的[技能包下载](https://acnmgd1v4vqs.feishu.cn/wiki/YyfewuXJBiSQnTkMDjAcnF4onFn)页，把“让豆包自己装”那段话发给豆包，它自己取分卷、合并、装好并自检，不用点上传。

手动：下载 3 个分卷和合并脚本 → 合并成 `fdd-workbench.zip` → 豆包「技能 → 技能管理 → + 添加 → 上传技能」。提示替换同名技能是升级，直接替换。

**不要用仓库右上 Code → Download ZIP**：本仓库不放 `scripts/fdd.exe`，那样得到的包装上也跑不起来。

## 目录

| 路径 | 作用 |
|---|---|
| `SKILL.md` | 流程与判断规则，豆包读它决定跑哪条命令 |
| `references/commands.md` | 命令参数、facts.json 和 recipe.json 的写法 |
| `scripts/fdd.exe` | 打包好的引擎，同事机器不需要装 Python |
| `scripts/fdd.py`、`scripts/workbench/` | 引擎源码，改逻辑改这里 |

## 共享优先

- 企业口径：`ledger --pull` 从飞书企业口径台账拉一份，`启用=是` 的行按它的表页和列标题取数。
- 本期资料：`pull --folder <云文档文件夹token> --period <期间>`，或直接 `import` 本地目录。
- Control List 模板：放在共享盘，`settings --template <飞书文件链接>` 自动下载到 `data\assets`；也可以给本地路径。
- 成品：`push --folder <云文档文件夹token> --path <outputs目录>` 推回共享盘。

**本仓库不放** Control List 模板（含历史企业数据）、企业资料、验收样例。

## 改代码后发版

1. 改主仓 `workbench/` 下的源码；
2. `pwsh -File tools/build_exe.ps1` 重新打包，顺带把源码同步进技能目录；
3. `pwsh -File tools/package_skill.ps1` 切分卷、算 SHA，覆盖上传到共享盘并更新下载页的 SHA；
4. `pwsh -File tools/publish_skill_repo.ps1 -Push` 同步到本仓库；
5. 同事按下载页那段话重装一次即可，不需要手动比版本。

## 自测

```
scripts\fdd.exe check
scripts\fdd.exe ledger --pull
scripts\fdd.exe status --period FY26.9
```

## 多人完善

- 只调某家企业的取数口径：不用改代码，在会话里说“按台账更新 XX 的口径”，口径写进共享台账和本机 recipe，下期沿用。
- 改引擎或新增企业适配逻辑：fork 后提 PR，或直接加成本仓库协作者；合并后重新发版。
- 提 PR 前确认没有把企业资料、Control List 模板、验收样例放进仓库。
