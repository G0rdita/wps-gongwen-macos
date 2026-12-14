# WPS 公文排版 · macOS

面向 **Mac 版 WPS 文字** 的公文排版加载项。打开文档后，在「公文排版」选项卡中设置版式、整理标题和正文、插入页码、批量调整图片。

## 安装

1. 先在这台 Mac 上启动一次 WPS Office。
2. 到 [最新发布页](https://github.com/G0rdita/wps-gongwen-macos/releases/latest) 下载 `WPS-Gongwen-macOS` 的 `.pkg` 安装包，双击打开安装器，选择「仅为我安装」。
3. 完全退出并重新打开 WPS Office。打开一份文字文档，在顶部找到「公文排版」。

需要支持 JS 加载项的 macOS 版 WPS Office。安装包尚未经过 Apple Developer ID 签名和公证，部分 Mac 或受管理设备可能拦截安装。[Apple 关于 macOS 验证的说明](https://support.apple.com/zh-cn/102445)

## 功能

| 功能 | 操作 |
| --- | --- |
| 页面和正文 | 应用公文版式。用「正文 → 全文整理正文」为标题和正文分别套用预设，保留原有编号。正文默认固定 28 磅、首行缩进两个字符。 |
| 标题编号 | 点击一级至四级标题。保留手写编号，没有编号时自动续号。「手写编号转自动编号」可转换当前段或所选段落。 |
| 页码 | 支持横线奇右偶左、居中、居右、居左，以及「第 X 页」等样式。可处理横竖混排文档并统一页码高度。 |
| 图片 | 一键调整全文图片大小、加边框或居中。边框默认黑色 1 磅，颜色和粗细可调整。 |
| 公文部件 | 插入发文机关标识、红线、版记等常用部件。 |

[完整使用说明](使用说明.txt) · [源码与打包说明](源码说明.md)

## 上游与许可

Mac 加载项的新增代码采用 [MIT 许可证](LICENSE)。

部分公文版式与部件改编自 [小恐龙公文排版助手 xkonglong/gw](https://github.com/xkonglong/gw)。上游署名与许可见 [LICENSE-upstream.txt](LICENSE-upstream.txt)。
