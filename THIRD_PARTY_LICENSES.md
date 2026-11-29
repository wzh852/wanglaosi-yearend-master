# 第三方开源组件与许可证声明（Third-Party Notices）

`wanglaosi-yearend-master` 仓库主体代码采用 **MIT License** 开源（全文见同级 `LICENSE`）。为实现分享给他人即可离线读取文本 PDF 与老式 `.xls` 而不要求手工 `pip install`，我们在 `skills/wanglaosi-yearend-organizer/scripts/vendor/` 中内置了纯 Python、无 C 扩展的第三方库：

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
- **独立无 Python 运行包**：如目标电脑尚未安装 Python 3.10+，请使用 [packaging/build_portable_bundle.sh](packaging/build_portable_bundle.sh) 打包包含独立托管 Python 3.12 的解压即用目录包。
- **参考经验边界**：社区其他开源 PPT Skill 仅借鉴公开工作流与架构设计经验，未引入任何 AGPL-3.0 或非商用限制源码/模板。
