# 合并二进制位 PDF 工具

一个 Windows 桌面 GUI 小工具，用于把同一文件夹中的 PDF、图片以及 Office 文档整理并合并成一个 PDF 文件。程序会为每个文件生成标题页，再把对应内容追加到最终 PDF 中，适合资料归档、标准文件整理、批量文档汇总等日常办公场景。

## 功能特点

- 图形界面操作，不需要命令行基础
- 支持合并 PDF 文件
- 支持将 JPG、JPEG、PNG、BMP 图片转为 PDF 后合并
- 支持通过 Microsoft Office 将 Word、Excel、PowerPoint 转为 PDF 后合并
- 自动为每个文件生成标题页
- 自动输出运行日志，方便排查处理失败的文件

## 运行环境

- Windows 10/11
- Python 3.10 或更高版本
- 如需转换 Word、Excel、PowerPoint，需要本机已安装 Microsoft Office

## 安装依赖

首次使用前，双击运行：

```bat
install_dependencies.bat
```

也可以在命令行中执行：

```bat
python -m pip install -r requirements.txt
```

## 使用方法

1. 双击 `run.bat` 启动程序。
2. 在界面中选择需要合并的资料文件夹。
3. 设置输出 PDF 文件名。
4. 点击开始合并，等待处理完成。
5. 合并后的 PDF 会保存到所选资料文件夹中。

## 支持格式

- PDF：`.pdf`
- 图片：`.jpg`、`.jpeg`、`.png`、`.bmp`
- Word：`.doc`、`.docx`
- Excel：`.xls`、`.xlsx`
- PowerPoint：`.ppt`、`.pptx`

## 注意事项

- Office 文档转换依赖本机安装的 Microsoft Office 和 Windows COM 组件。
- 如果某个文件被占用、加密、损坏或 Office 无法打开，程序会跳过该文件并在日志中记录原因。
- 建议在合并前关闭正在编辑的 Word、Excel、PowerPoint 文件。
- 输出文件如果已经打开，可能会导致保存失败。

## 项目结构

```text
.
├── auto_merge_files.py
├── install_dependencies.bat
├── requirements.txt
├── run.bat
└── README.md
```

## 适用场景

- 批量整理工程资料、标准文件、学习资料
- 将扫描图片和 PDF 统一汇总
- 将多个 Office 文档转换并打包成一个归档 PDF

## 许可证

当前项目未指定开源许可证，默认保留作者所有权利。如需公开授权使用，请后续补充 LICENSE 文件。
