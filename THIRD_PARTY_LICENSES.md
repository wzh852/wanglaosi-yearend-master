# 第三方开源组件与许可证声明（Third-Party Notices）

`wanglaosi-yearend-master` 采用**按 Skill 分目录授权**：
- **`skills/wanglaosi-yearend-master/`、`skills/wanglaosi-yearend-organizer/` 与 `skills/wanglaosi-yearend-writer/`**：采用 **MIT License**（见根目录 [LICENSE](LICENSE) 及各自目录 `LICENSE`）。
- **`skills/wanglaosi-yearend-ppt/`**：因适配并引用了 `chuspeeism/dashi-ppt-skill` 的内置视觉主题（原仓库为 GNU AGPL-3.0），本目录单独采用 **GNU Affero General Public License v3.0 (AGPL-3.0)** 授权（全文见 [skills/wanglaosi-yearend-ppt/LICENSE](skills/wanglaosi-yearend-ppt/LICENSE)）。

为实现分享给他人即可离线读取文本 PDF 与老式 `.xls` 而不要求手工 `pip install`，我们在 `skills/wanglaosi-yearend-organizer/scripts/vendor/` 中内置了纯 Python、无 C 扩展的第三方库：

---

## 内置第三方库清单

| 组件名 | 版本 | 运行要求 | 许可证 | 用途 | 原始来源与许可文件 |
| --- | --- | --- | --- | --- | --- |
| `pypdf` | 7.2.0 | Python >= 3.10 | BSD-3-Clause | 离线纯 Python 读取与逐页定位文本 PDF | [pypdf_LICENSE](skills/wanglaosi-yearend-organizer/scripts/vendor/licenses/pypdf_LICENSE) · [pypdf_METADATA](skills/wanglaosi-yearend-organizer/scripts/vendor/licenses/pypdf_METADATA) |
| `xlrd` | 2.0.2 | Python >= 2.7 / 3.9+ | BSD-3-Clause + Historical 4-Clause BSD (David Giffin) | 离线纯 Python 读取老式 `.xls`（Excel 97–2003）结构化工作表与单元格 | [xlrd_LICENSE](skills/wanglaosi-yearend-organizer/scripts/vendor/licenses/xlrd_LICENSE) · [xlrd_METADATA](skills/wanglaosi-yearend-organizer/scripts/vendor/licenses/xlrd_METADATA) |

> This product includes software developed by David Giffin `<david@giffin.org>`.

---

## 平台与合规边界

- **macOS 原生兜底**：当系统为 Python 3.9（例如 macOS 默认系统 Python）或需要系统级兜底时，PDF 与 `.doc/.rtf` 可调用 macOS 原生 `/usr/bin/osascript` (`PDFKit`) 与 `/usr/bin/textutil`（系统自带，不打包入仓库）。
- **核心守门环境**：工作区目录锁（`fcntl.flock`）与 `O_NOFOLLOW` 防穿透守卫以 **macOS / Linux** 为主支持平台。
- **独立无 Python 运行包**：如目标电脑尚未安装 Python 3.10+，请使用 [packaging/build_portable_bundle.sh](packaging/build_portable_bundle.sh) 打包包含独立托管 Python 的解压即用目录包。
- **PPT 内置主题上游致谢与改编声明（AGPL-3.0）**：`skills/wanglaosi-yearend-ppt/` 中内置的三套默认视觉主题——`dashi_research_light`（冷白调研风，改编自 `theme07`）、`dashi_atlas_dark`（深色图谱风，改编自 `theme06`）与 `dashi_cobalt_magazine`（深蓝杂志风，改编自 `theme09`）——引用并适配自开源项目 **Dashi PPT Skill（大师的 AI 小灶，`chuspeeism/dashi-ppt-skill`）**：
  - 上游版权声明：`Copyright (c) 2026 chuspeeism`（GNU AGPL-3.0）
  - 上游仓库与参考版本：https://github.com/chuspeeism/dashi-ppt-skill （`main` @ `d2b75389ca056a3a8fb5b997b79a098acce0c189`，2026-11-06）
  - 变更与改编日期：2026-11-29（将其配色系统与视觉识别元素重新实现为纯 Python 原生 ECMA-376 `.pptx` 渲染及单文件 HTML 预览，并叠加 8 条通用黄金区居中排版铁律与 12 种汇报构图骨架；该 Skill 目录随上游遵循 GNU AGPL-3.0）。
- **其余组件边界**：`organizer` 与 `writer` 仅依赖 MIT / BSD 系列纯 Python 标准库与第三方解析器，未引入任何 AGPL-3.0 代码，从而合法兼容内置 `xlrd`（含 Historical 4-Clause BSD）。
