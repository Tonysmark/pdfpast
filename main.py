import io
import os
import tkinter as tk
from tkinter import filedialog, messagebox

from openpyxl import load_workbook
from pypdf import PdfReader, PdfWriter
from reportlab.lib import colors
from reportlab.pdfgen import canvas


DEFAULT_TOP_PERCENT = 30.0
DEFAULT_RIGHT_PERCENT = 30.0
DEFAULT_FONT_SIZE = 12


def read_excel_first_column_values(path):
    workbook = load_workbook(path, data_only=True)
    sheet = workbook.active
    values = []
    for row in range(2, sheet.max_row + 1):
        cell_value = sheet.cell(row=row, column=1).value
        values.append(cell_value)
    return values


def create_text_overlay(page_width, page_height, text, top_percent, right_percent, font_size):
    packet = io.BytesIO()
    c = canvas.Canvas(packet, pagesize=(page_width, page_height))
    c.setFillColor(colors.black)
    c.setFont("Helvetica", font_size)
    x = page_width * (1 - right_percent / 100.0)
    y = page_height * (1 - top_percent / 100.0)
    text_lines = str(text).splitlines()
    if not text_lines:
        text_lines = [""]
    line_height = font_size * 1.2
    for index, line in enumerate(text_lines):
        c.drawString(x, y - index * line_height, line)
    c.save()
    packet.seek(0)
    return PdfReader(packet)


def fill_pdf_with_excel(excel_path, pdf_path, output_path, top_percent, right_percent, font_size):
    values = read_excel_first_column_values(excel_path)
    pdf_reader = PdfReader(pdf_path)
    writer = PdfWriter()

    for page_index, page in enumerate(pdf_reader.pages):
        if page_index >= len(values):
            writer.add_page(page)
            continue

        value = values[page_index]
        if value is None or str(value).strip() == "":
            writer.add_page(page)
            continue

        text = str(value)
        page_width = float(page.mediabox.width)
        page_height = float(page.mediabox.height)
        overlay_pdf = create_text_overlay(
            page_width, page_height, text, top_percent, right_percent, font_size
        )
        page.merge_page(overlay_pdf.pages[0])
        writer.add_page(page)

    with open(output_path, "wb") as f:
        writer.write(f)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Excel 填充 PDF")
        self.geometry("520x320")
        self.resizable(False, False)

        self.excel_path_var = tk.StringVar()
        self.pdf_path_var = tk.StringVar()
        self.top_percent_var = tk.StringVar(value=str(DEFAULT_TOP_PERCENT))
        self.right_percent_var = tk.StringVar(value=str(DEFAULT_RIGHT_PERCENT))
        self.font_size_var = tk.StringVar(value=str(DEFAULT_FONT_SIZE))
        self.status_var = tk.StringVar(value="请选择 Excel 与 PDF 文件。")

        self._build_ui()

    def _build_ui(self):
        padx = 10
        pady = 8

        excel_label = tk.Label(self, text="Excel 文件")
        excel_label.grid(row=0, column=0, padx=padx, pady=pady, sticky="w")
        self.excel_entry = tk.Entry(self, textvariable=self.excel_path_var, width=45)
        self.excel_entry.grid(row=0, column=1, padx=padx, pady=pady, sticky="w")
        tk.Button(self, text="浏览", command=self._select_excel).grid(
            row=0, column=2, padx=padx, pady=pady
        )

        pdf_label = tk.Label(self, text="PDF 文件")
        pdf_label.grid(row=1, column=0, padx=padx, pady=pady, sticky="w")
        self.pdf_entry = tk.Entry(self, textvariable=self.pdf_path_var, width=45)
        self.pdf_entry.grid(row=1, column=1, padx=padx, pady=pady, sticky="w")
        tk.Button(self, text="浏览", command=self._select_pdf).grid(
            row=1, column=2, padx=padx, pady=pady
        )

        tk.Label(self, text="距顶部百分比").grid(row=2, column=0, padx=padx, pady=pady, sticky="w")
        tk.Entry(self, textvariable=self.top_percent_var, width=10).grid(
            row=2, column=1, padx=padx, pady=pady, sticky="w"
        )

        tk.Label(self, text="距右边百分比").grid(row=3, column=0, padx=padx, pady=pady, sticky="w")
        tk.Entry(self, textvariable=self.right_percent_var, width=10).grid(
            row=3, column=1, padx=padx, pady=pady, sticky="w"
        )

        tk.Label(self, text="字号 (pt)").grid(row=4, column=0, padx=padx, pady=pady, sticky="w")
        tk.Entry(self, textvariable=self.font_size_var, width=10).grid(
            row=4, column=1, padx=padx, pady=pady, sticky="w"
        )

        tk.Button(self, text="开始填充", command=self._run).grid(
            row=5, column=1, padx=padx, pady=pady, sticky="w"
        )

        tk.Label(self, textvariable=self.status_var, fg="blue").grid(
            row=6, column=0, columnspan=3, padx=padx, pady=pady, sticky="w"
        )

        excel_label.bind("<Button-1>", lambda _event: self._select_excel())
        self.excel_entry.bind("<Button-1>", lambda _event: self._select_excel())
        pdf_label.bind("<Button-1>", lambda _event: self._select_pdf())
        self.pdf_entry.bind("<Button-1>", lambda _event: self._select_pdf())

    def _select_excel(self):
        path = filedialog.askopenfilename(
            title="选择 Excel 文件", filetypes=[("Excel 文件", "*.xlsx *.xls")]
        )
        if path:
            self.excel_path_var.set(path)

    def _select_pdf(self):
        path = filedialog.askopenfilename(
            title="选择 PDF 文件", filetypes=[("PDF 文件", "*.pdf")]
        )
        if path:
            self.pdf_path_var.set(path)

    def _parse_float(self, value, name):
        try:
            return float(value)
        except ValueError as exc:
            raise ValueError(f"{name} 需要是数字。") from exc

    def _parse_int(self, value, name):
        try:
            return int(value)
        except ValueError as exc:
            raise ValueError(f"{name} 需要是整数。") from exc

    def _run(self):
        excel_path = self.excel_path_var.get().strip()
        pdf_path = self.pdf_path_var.get().strip()

        if not excel_path or not os.path.exists(excel_path):
            messagebox.showerror("错误", "请选择有效的 Excel 文件。")
            return
        if not pdf_path or not os.path.exists(pdf_path):
            messagebox.showerror("错误", "请选择有效的 PDF 文件。")
            return

        try:
            top_percent = self._parse_float(self.top_percent_var.get().strip(), "距顶部百分比")
            right_percent = self._parse_float(self.right_percent_var.get().strip(), "距右边百分比")
            font_size = self._parse_int(self.font_size_var.get().strip(), "字号")
        except ValueError as exc:
            messagebox.showerror("错误", str(exc))
            return

        if not (0 <= top_percent <= 100) or not (0 <= right_percent <= 100):
            messagebox.showerror("错误", "百分比需要在 0 到 100 之间。")
            return
        if font_size <= 0:
            messagebox.showerror("错误", "字号需要大于 0。")
            return

        default_name = os.path.splitext(os.path.basename(pdf_path))[0] + "_filled.pdf"
        default_path = os.path.join(os.path.dirname(pdf_path), default_name)
        output_path = filedialog.asksaveasfilename(
            title="保存输出 PDF",
            defaultextension=".pdf",
            initialfile=default_name,
            initialdir=os.path.dirname(pdf_path),
            filetypes=[("PDF 文件", "*.pdf")],
        )
        if not output_path:
            return

        self.status_var.set("处理中，请稍候...")
        self.update_idletasks()

        try:
            fill_pdf_with_excel(
                excel_path, pdf_path, output_path, top_percent, right_percent, font_size
            )
        except Exception as exc:  # noqa: BLE001
            messagebox.showerror("错误", f"处理失败：{exc}")
            self.status_var.set("处理失败。")
            return

        self.status_var.set(f"完成：{output_path}")
        messagebox.showinfo("完成", f"已保存到：{output_path}")


if __name__ == "__main__":
    app = App()
    app.mainloop()
