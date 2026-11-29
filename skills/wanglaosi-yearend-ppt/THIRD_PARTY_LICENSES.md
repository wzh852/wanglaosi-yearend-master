# 许可证与上游致谢声明（License & Third-Party Notices）

**本 Skill 目录（`skills/wanglaosi-yearend-ppt/`）采用 GNU Affero General Public License v3.0 (AGPL-3.0) 开源**（全文见同级 [LICENSE](LICENSE)）。

## 上游模板 / 视觉主题引用声明

本 Skill 默认内置的三套视觉主题引用并改编自开源项目 **Dashi PPT Skill（大师的 AI 小灶）**：
- **上游版权声明**：`Copyright (c) 2026 chuspeeism`
- **上游协议与仓库**：GNU Affero General Public License v3.0 (AGPL-3.0) · https://github.com/chuspeeism/dashi-ppt-skill
- **引用来源版本**：`main` 分支提交 `d2b75389ca056a3a8fb5b997b79a098acce0c189`（提交日期：2026-11-06）；本 Skill 改编日期：2026-11-29。

| 本 Skill 主题 ID | 风格名称 | 上游来源主题 | 主要修改说明（2026-11-29） |
| --- | --- | --- | --- |
| `dashi_research_light`（默认） | 冷白调研风 | `chuspeeism/dashi-ppt-skill` · `theme07` | 提取浅米纸底、炭黑主文字、草绿高亮与底部彩色微条码语言，重写为原生 ECMA-376 `.pptx` + HTML 黄金区居中渲染 |
| `dashi_atlas_dark` | 深色图谱风 | `chuspeeism/dashi-ppt-skill` · `theme06` | 提取黑底、`#C8F135` 荧光酸绿、建筑细线外框与方括号索引风格，重写为原生 `.pptx` + HTML 渲染 |
| `dashi_cobalt_magazine` | 深蓝杂志风 | `chuspeeism/dashi-ppt-skill` · `theme09` | 提取深海钴蓝底、`#46E3C6` 荧光薄荷、`#4A86FF` 电光蓝与杂志刊号视觉语言，重写为原生 `.pptx` + HTML 渲染 |

> 本 Skill 的其余基础构图骨架与 3 套经典备用调色板（`workplace_clean`、`gov_formal`、`executive_dark`）由本项目编写；全目录按 GNU AGPL-3.0 对外分发与授权。

---

## 说明与平台边界

- 仓库同级的 `wanglaosi-yearend-organizer`（含 `pypdf` 7.2.0 BSD-3-Clause 与 `xlrd` 2.0.2 BSD-3-Clause / Historical 4-Clause BSD）与 `wanglaosi-yearend-writer` 目录保持独立 MIT 授权，互不混包。
- 本 Skill 完全零外部依赖运行于 Python 3.8+（不强求 Chrome/Node/PowerPoint）；如目标机无 Python，可通过 `packaging/build_portable_bundle.sh` 离线分发打包。
