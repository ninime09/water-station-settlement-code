# 水站结算系统（代码版）

每周水站配送费结算的全流程 Agent skill（Claude Code）+ 工作目录模板。
覆盖：原始订单 excel 预处理 → 逐期结算 → 资源表缺录交互补录 → 差异核对扣款 → 样式化最终结算表 + 差异台账。

> 📖 **非技术同学**：看手把手图文步骤 → [安装.md](安装.md)

## 这是「代码仓」——不含资源表

- ✅ 仓库里有：skill 代码 + 工作目录结构 + 使用说明
- ❌ 仓库里**没有**：`资源表/`（门店名单、配送定价等真实业务数据）
- 📦 **资源表由管理员单独发给你**，放进 `水站结算系统/资源表/`（放哪、要哪 6 个文件，见该目录下的 `资源表说明.md`）

## 一键安装（把下面整段发给你的 Agent）

> 请帮我安装「水站结算」skill：
> 1. 克隆/下载 https://github.com/ninime09/water-station-settlement-code
> 2. 把 `skill/` 下全部文件复制到 `~/.claude/skills/water-station-settlement/`（不存在就新建）
> 3. 把 `水站结算系统/` 整个文件夹复制到我的 `~/Documents/` 作为工作目录，记住路径
> 4. 安装依赖：`pip3 install pandas openpyxl`
> 5. 完成后提醒我：**把管理员单独发的 6 个资源表 csv 放进 `水站结算系统/资源表/`** 才能开始用

## 仓库结构

```
skill/                     ← 装到 ~/.claude/skills/water-station-settlement/
  SKILL.md _common.py preprocess.py settle.py diff.py
水站结算系统/
  资源表/                   空！放管理员单独发的 6 个 csv（见 资源表说明.md）
  待结算/                   每周把 4 个原始订单 excel 丢这里
  结算档案/ 最终汇总/        自动生成
  使用说明.md               员工日常操作说明
```

## 依赖
Python 3 + `pandas` + `openpyxl`；Claude Code（Agent）。

## 每周用法（简版）
资源表放齐后：把本周+往期3周共 **4 个** excel 放进 `待结算/` → 对 Agent 说「处理待结算的水站结算」并告知年份 → 去 `最终汇总/` 取最终表。详见 `水站结算系统/使用说明.md`。
