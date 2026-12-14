# CommentExtractor 快速入门

适用于 Windows 用户。先从 [GitHub Releases](https://github.com/puqu123/CommentExtractor/releases) 下载当前发布的 Windows 主程序 ZIP，完整解压后运行 `CommentExtractor.exe`。不要移动或删除同目录的 `_internal` 文件夹；无需安装 Python。

## 1. 选择要提取的文件

### 文件自带 Word、Excel 或 PowerPoint 批注

点击“添加文件”选择一个或多个文件，或点击“添加文件夹”批量导入。也可以把文件拖进程序。支持 `.docx`、`.xlsx`、`.pptx`；旧版 `.doc` 需要本机安装 Microsoft Word，`.xls` 和 `.ppt` 请先另存为新格式。

### 开发评审 Word 正文里写了编号意见和截图

点击“评审 Word ＋ 原手册…”，分别选择开发评审 Word 和它评审的原手册。原手册用于帮助定位章节、图注和表注。保持“识别截图文字”选中；评审人可以填写，也可以留空。

选好原手册后默认读取页码，可取消勾选。读取页码需要本机安装 Microsoft Word，处理大手册会花更长时间。

## 2. 查看结果并选择是否接受

处理完成后，点击左侧文件查看意见。原文、评审人和评审意见是只读内容；在“是否接受”列按需选择“是”“否”或“重复”，也可以留空。相同问题只统计一次时，后续重复意见选“重复”。

开发评审截图定位需要选择原手册。普通 Word 批注的页码读取需要本机安装 Microsoft Word。截图定位可能有误，无法确定时不要直接按猜测结果填写。

## 3. 导出 Excel

左侧勾选需要导出的文件：

- **分别导出**：每个勾选文件各生成一份 Excel，文件名以原文件名加 `_评审意见提取` 结尾。
- **汇总导出**：把勾选文件的意见放入同一份 Excel。多人评审同一本手册时，导入各自返回的评审文件后使用此项。

原图如有导出附件，请将附件文件夹和 Excel 放在一起保存。Excel 中的“上下文截图”链接用于查看图片。

## 可选：增强 OCR

Windows OCR 已包含在主程序里。需要增强离线识别时，可另下 [v0.2.11 OCR 增强包](https://github.com/puqu123/CommentExtractor/releases/download/v0.2.11/CommentExtractor-v0.2.11-ocr-addon-win64.zip)。关闭程序后，把两个 ZIP 解压到同一目标文件夹，并合并 `CommentExtractor` 文件夹；不要解压成两层，也不要单独移动 `_internal` 中的文件。重新打开后，开发评审导入窗口默认选用已就绪的增强识别。

遇到提取失败时，先查看“处理记录”。文字反馈步骤见[问题反馈说明](SUPPORT.md)；完整功能说明见[使用说明](USAGE.md)。
