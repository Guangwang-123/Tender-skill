# DOCX 视觉渲染

使用便携 LibreOffice 渲染 DOCX，不修改系统默认打开方式。

## 默认路径

便携 LibreOffice 默认放置在当前工作区：

```text
C:\Users\13707\Desktop\标书skill\tools\LibreOfficePortable
```

实际渲染使用：

```text
C:\Users\13707\Desktop\标书skill\tools\LibreOfficePortable\App\libreoffice\program\soffice.exe
```

若工作区副本不存在，脚本会降级使用 `C:\Users\13707\CodexTools\LibreOfficePortableLibreOfficePortable` 下的外置副本。

## 渲染命令

```powershell
python bid-tender-materials/scripts/render_with_portable_libreoffice.py 响应文件草稿骨架.docx --output_dir docx_render_preview
```

该脚本只在当前进程临时修改 `PATH`，不会修改系统环境变量。实际流程为：

1. 将 DOCX 复制到纯英文临时目录，规避便携版对非 ASCII 路径的兼容问题。
2. 使用 `LibreOfficeWriterPortable.exe` 转 PDF。
3. 使用 Poppler `pdfinfo/pdftoppm` 转 PNG。
4. 默认在 `docx_render_preview/` 下创建新的 `render_YYYYMMDD_HHMMSS/` 子目录，输出 PNG、可选 PDF 和 `render_manifest.txt`。

临时渲染目录默认保留在：

```text
C:\Users\13707\Desktop\标书skill\tools\render_work
```

若确实需要直接输出到 `docx_render_preview/`，可加 `--flat-output`。一般不建议这样做，因为旧预览页不会自动删除，可能造成新旧页混杂。

Poppler 默认路径：

```text
C:\Users\13707\Desktop\标书skill\tools\poppler\poppler-26.02.0\Library\bin
```

## 结果检查

- 检查封面是否居中、项目名称和采购编号是否正确。
- 检查偏差表和资料映射表是否溢出、重叠或乱码。
- 检查中文字体是否正常显示。

## 删除保护

安装包、便携 LibreOffice 目录、渲染 PNG/PDF、旧草稿和缓存都不直接清理。需要清理时先列出文件、原因和影响，询问用户是否删除；用户确认后再清理。
