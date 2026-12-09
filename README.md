# fdd-workbench

投后财务工作台技能。同事在豆包客户端装上后，直接说"处理这期资料""给某家出 BBB"，技能负责导资料、按企业历史口径取数、出 Control List 和 BBB，并回查原始资料。

## 安装

豆包「技能 → 技能管理 → 添加 → 上传技能」，选发给大家的 `fdd-workbench.zip`（分卷包合并后得到）。提示替换同名技能就点替换，那是升级。

不要用仓库 Code → Download ZIP：本仓库的 `scripts/fdd.exe` 不入库，下载到的包缺引擎跑不起来。客户端目前没有「通过 URL 创建」入口。

## 目录

| 路径 | 作用 |
|---|---|
| `SKILL.md` | 流程与判断规则，豆包读它决定跑哪条命令 |
| `references/commands.md` | 命令参数、facts.json 和 recipe.json 的写法 |
| `scripts/fdd.exe` | 打包好的引擎，同事机器不需要装 Python |
| `scripts/fdd.py`、`scripts/workbench/` | 引擎源码，改逻辑改这里 |

**本仓库不放** Control List 模板（含历史企业数据）、企业资料、验收样例。模板用 `settings --template <上期 Control List 路径>` 指到本地文件。

## 改代码后发版

1. 改主仓 `workbench/` 下的源码；
2. `pwsh -File tools/build_exe.ps1` 重新打包，顺带把源码同步进技能目录；
3. `pwsh -File tools/publish_skill_repo.ps1 -Push` 同步到本仓库；
4. 同事重新添加一次 URL，或重装 zip。

## 自测

```
scripts\fdd.exe check
scripts\fdd.exe status --period FY26.9
```

## 多人完善

- 只调某家企业的取数口径：不用改代码，在技能里跑 `recipe` / `approve`，口径存本地和企业口径台账，下期自动沿用。
- 改引擎或新增企业适配逻辑：fork 后提 PR，或直接加成本仓库协作者；合并后重新发版。
- 提 PR 前确认没有把企业资料、Control List 模板、验收样例放进仓库。
