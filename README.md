# Excel 填充 PDF 工具

用 GUI 选择 Excel 与 PDF，把 Excel 第一列（从第 2 行开始）的内容逐页叠加到 PDF。

## 安装

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

如果你看到 `externally-managed-environment` 报错，请确认已进入虚拟环境后再安装依赖。

## 运行

```bash
python main.py
```

## Windows 打包成 exe

说明：需要在 Windows 10 上打包，才能得到可运行的 `.exe`。

1. 安装 Python 3.10+（建议勾选 Add to PATH）。
2. 在项目目录双击运行 `build_windows.bat`。
3. 生成的可执行文件在 `dist/ExcelFillPDF.exe`。

如果你希望手动打包，可执行：

```bash
python -m venv .venv
.venv\Scripts\activate
python -m pip install -r requirements.txt
python -m pip install -r requirements-dev.txt
pyinstaller --onefile --windowed --name "ExcelFillPDF" --clean main.py
```

## 使用说明

- 选择 Excel 与 PDF 文件。
- 位置参数使用百分比：默认距顶部 30%，距右边 30%。
- Excel 第一列第 2 行对应 PDF 第 1 页；之后依次对应。
- 如果 Excel 行数超过 PDF 页数，多余内容会被忽略并直接保存。
