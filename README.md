# Windows 批量打印

选择多个文件和一台 Windows 打印机，按文件顺序批量提交。每页右上角会印上 6 磅浅灰页码，格式为 `当前页 / 本批总页数`。

## 使用

1. 打开 `BatchPrint.exe`（也可按下方步骤从源码运行）。
2. 点击 **添加文件**，选择要打印的文件。
3. 选择打印机，点击 **开始打印**。
4. 查看底部成功提交的文件数和页数。双击失败项可查看原因。

页码跨文件连续编号，每批从 1 开始。统计阶段无法读取的文件会跳过。如果文件在统计完成后提交失败，它原先分配的页码会保留为空缺，便于根据页码核对缺页。“已提交”表示任务已交给 Windows 打印系统。

支持 PDF、PNG、JPEG、BMP、TIFF、WebP、Word（DOC/DOCX）、Excel（XLS/XLSX）和 PowerPoint（PPT/PPTX）。处理 Office 文件需要安装对应的 Microsoft Office 应用，程序会先在临时目录导出 PDF。打印使用所选打印机的默认纸张和单双面配置。

## 从源码运行和打包

在 Windows 上安装 Python 3.12，然后在项目目录运行：

```powershell
python -m venv .venv
.venv\Scripts\python.exe -m pip install -r requirements.txt
.venv\Scripts\python.exe batch_print.py
```

打包独立的 Windows 可执行文件：

```powershell
.venv\Scripts\python.exe -m pip install pyinstaller==6.19.0
.venv\Scripts\python.exe -m PyInstaller --noconfirm BatchPrint.spec
```

生成的文件位于 `dist/BatchPrint.exe`。

## 许可证

项目源码采用 [MIT 许可证](LICENSE)。依赖库适用各自的许可证。
