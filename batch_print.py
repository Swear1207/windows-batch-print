import ctypes
from contextlib import closing
from ctypes import wintypes
from pathlib import Path
import queue
import tempfile
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from PIL import Image, ImageOps, ImageWin
import pypdfium2 as pdfium
import pythoncom
from win32com.client import DispatchEx
import win32print
import win32ui
import win32con


IMAGES = {".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp"}
OFFICE = {".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx"}
SUPPORTED = IMAGES | OFFICE | {".pdf"}


def export_office(source, destination):
    suffix = source.suffix.lower()
    program = {
        ".doc": "Word", ".docx": "Word", ".xls": "Excel", ".xlsx": "Excel",
        ".ppt": "PowerPoint", ".pptx": "PowerPoint",
    }[suffix]
    try:
        app = DispatchEx(program + ".Application")
    except pythoncom.com_error as exc:
        raise RuntimeError(f"需要安装可自动化的 Microsoft {program}") from exc
    document = None
    security = None
    try:
        security = app.AutomationSecurity
        app.AutomationSecurity = 3
        if program == "Word":
            app.DisplayAlerts = 0
            document = app.Documents.Open(str(source), ConfirmConversions=False,
                                          ReadOnly=True, AddToRecentFiles=False)
            document.ExportAsFixedFormat(str(destination), 17)
        elif program == "Excel":
            app.DisplayAlerts = False
            document = app.Workbooks.Open(str(source), UpdateLinks=0, ReadOnly=True,
                                          AddToMru=False)
            document.ExportAsFixedFormat(0, str(destination))
        else:
            document = app.Presentations.Open(str(source), True, False, False)
            document.SaveCopyAs(str(destination), 32)
    finally:
        try:
            if document is not None:
                if program == "PowerPoint":
                    document.Close()
                else:
                    document.Close(False)
        finally:
            try:
                if security is not None:
                    app.AutomationSecurity = security
            finally:
                app.Quit()


def printer_names():
    flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
    return sorted({entry[2] for entry in win32print.EnumPrinters(flags)}, key=str.casefold)


class DocInfo(ctypes.Structure):
    _fields_ = [
        ("size", ctypes.c_int), ("name", wintypes.LPCWSTR),
        ("output", wintypes.LPCWSTR), ("data_type", wintypes.LPCWSTR),
        ("flags", wintypes.DWORD),
    ]


def start_document(dc, title, output):
    start = ctypes.WinDLL("gdi32", use_last_error=True).StartDocW
    start.argtypes = [wintypes.HDC, ctypes.POINTER(DocInfo)]
    start.restype = ctypes.c_int
    info = DocInfo(ctypes.sizeof(DocInfo), title, output, None, 0)
    hwnd = dc.GetSafeHdc()
    if start(hwnd, ctypes.byref(info)) <= 0:
        raise ctypes.WinError(ctypes.get_last_error())


def draw_page(dc, image, page_label):
    width = dc.GetDeviceCaps(win32con.HORZRES)
    height = dc.GetDeviceCaps(win32con.VERTRES)
    dpi_x = dc.GetDeviceCaps(win32con.LOGPIXELSX)
    dpi_y = dc.GetDeviceCaps(win32con.LOGPIXELSY)
    header = round(dpi_y * 0.23) if page_label else 0
    height -= header
    area_width, area_height = width / dpi_x, height / dpi_y
    normal = min(area_width / image.width, area_height / image.height)
    rotated = min(area_width / image.height, area_height / image.width)
    if rotated > normal * 1.01:
        image = image.transpose(Image.Transpose.ROTATE_90)
        normal = rotated
    draw_width = max(1, min(width, round(image.width * normal * dpi_x)))
    draw_height = max(1, min(height, round(image.height * normal * dpi_y)))
    x, y = (width - draw_width) // 2, header + (height - draw_height) // 2
    if "A" in image.getbands() or "transparency" in image.info:
        rgba = image.convert("RGBA")
        background = Image.new("RGB", rgba.size, "white")
        background.paste(rgba, mask=rgba.getchannel("A"))
        image = background
    else:
        image = image.convert("RGB")
    dc.StartPage()
    ImageWin.Dib(image).draw(dc.GetSafeHdc(), (x, y, x + draw_width, y + draw_height))
    if page_label:
        font = win32ui.CreateFont({"name": "Arial", "height": -max(1, round(dpi_y * 6 / 72))})
        previous = dc.SelectObject(font)
        previous_color = dc.SetTextColor(0xB8B8B8)
        try:
            text_width, text_height = dc.GetTextExtent(page_label)
            dc.TextOut(max(0, width - round(dpi_x * 0.12) - text_width),
                       max(0, (header - text_height) // 2), page_label)
        finally:
            dc.SetTextColor(previous_color)
            dc.SelectObject(previous)
    dc.EndPage()


def open_raster(source):
    is_pdf = source.suffix.lower() == ".pdf"
    return is_pdf, pdfium.PdfDocument(source) if is_pdf else Image.open(source)


def page_count(is_pdf, document):
    count = len(document) if is_pdf else getattr(document, "n_frames", 1)
    if not count:
        raise ValueError("文件没有可打印的页面")
    return count


def print_raster(source, printer, title, output=None, *, offset=0, total=None, expected=None):
    is_pdf, raster = open_raster(source)
    with closing(raster) as document:
        count = page_count(is_pdf, document)
        if expected is not None and count != expected:
            raise ValueError("文件页数在提交前发生变化，请重新添加文件")
        total = count if total is None else total
        dc = win32ui.CreateDC()
        try:
            dc.CreatePrinterDC(printer)
            start_document(dc, title, output)
            try:
                for index in range(count):
                    label = f"{offset + index + 1} / {total}"
                    if is_pdf:
                        with closing(document[index]) as page:
                            scale = min(300 / 72, 4500 / max(page.get_size()))
                            with closing(page.render(scale=scale)) as bitmap:
                                draw_page(dc, bitmap.to_pil(), label)
                    else:
                        document.seek(index)
                        draw_page(dc, ImageOps.exif_transpose(document), label)
                dc.EndDoc()
            except BaseException:
                try:
                    dc.AbortDoc()
                except win32ui.error:
                    pass
                raise
        finally:
            dc.DeleteDC()


class BatchPrint:
    def __init__(self, root):
        self.root = root
        self.files = {}
        self.events = queue.Queue()
        self.busy = False
        root.title("批量打印")
        root.geometry("820x530")
        root.minsize(650, 420)
        root.configure(background="#eef2f6")
        root.protocol("WM_DELETE_WINDOW", self.close)

        style = ttk.Style()
        style.theme_use("clam")
        style.configure(".", font=("Microsoft YaHei UI", 10))
        style.configure("Treeview", rowheight=31, background="white",
                        fieldbackground="white", foreground="#193044")
        style.configure("Action.TButton", background="#176b61", foreground="white",
                        padding=(20, 9))
        style.map("Action.TButton", background=[("disabled", "#758b87"), ("active", "#13574f")])
        style.configure("TButton", padding=(10, 5))

        header = tk.Frame(root, background="#142c3d", padx=24, pady=16)
        header.pack(fill="x")
        tk.Label(header, text="批量打印", font=("Microsoft YaHei UI", 22, "bold"),
                 foreground="white", background="#142c3d").pack(anchor="w")
        tk.Label(header, text="PDF、图片、Word、Excel、PowerPoint",
                 font=("Microsoft YaHei UI", 10), foreground="#c0d6de",
                 background="#142c3d").pack(anchor="w", pady=(4, 0))

        body = ttk.Frame(root, padding=(20, 15))
        body.pack(fill="both", expand=True)
        printer_row = ttk.Frame(body)
        printer_row.pack(fill="x")
        ttk.Label(printer_row, text="打印机").pack(side="left", padx=(0, 10))
        self.printer = ttk.Combobox(printer_row, state="readonly")
        self.printer.pack(side="left", fill="x", expand=True)
        refresh = ttk.Button(printer_row, text="刷新", command=self.refresh)
        refresh.pack(side="left", padx=(8, 0))

        toolbar = ttk.Frame(body)
        toolbar.pack(fill="x", pady=(12, 7))
        add = ttk.Button(toolbar, text="添加文件…", command=self.add_files)
        remove = ttk.Button(toolbar, text="移除所选", command=self.remove)
        clear = ttk.Button(toolbar, text="清空", command=self.clear)
        for button in (add, remove, clear):
            button.pack(side="left", padx=(0, 7))
        self.count = ttk.Label(toolbar, text="0 个文件")
        self.count.pack(side="right")

        listing = ttk.Frame(body)
        listing.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(listing, columns=("file", "status"), show="headings")
        self.tree.heading("file", text="文件")
        self.tree.heading("status", text="打印状态")
        self.tree.column("file", width=470)
        self.tree.column("status", width=180, minwidth=120)
        self.tree.pack(side="left", fill="both", expand=True)
        scroll = ttk.Scrollbar(listing, orient="vertical", command=self.tree.yview)
        scroll.pack(side="right", fill="y")
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.tag_configure("failed", foreground="#a12835")
        self.tree.tag_configure("sent", foreground="#176b61")
        self.tree.bind("<Double-1>", self.details)

        footer = ttk.Frame(body)
        footer.pack(fill="x", pady=(12, 0))
        self.status = ttk.Label(footer, text="请选择要打印的文件")
        self.status.pack(side="left")
        self.submit = ttk.Button(footer, text="开始打印", style="Action.TButton", command=self.start)
        self.submit.pack(side="right")
        self.controls = (refresh, add, remove, clear, self.submit)
        self.refresh()

    def refresh(self):
        try:
            names = printer_names()
            try:
                default = win32print.GetDefaultPrinter()
            except win32print.error:
                default = ""
            previous = self.printer.get()
            self.printer.configure(values=names)
            self.printer.set(previous if previous in names else
                             default if default in names else next(iter(names), ""))
            if not names:
                self.status.configure(text="未检测到打印机")
        except win32print.error as exc:
            messagebox.showerror("读取打印机失败", str(exc), parent=self.root)

    def add_files(self):
        paths = filedialog.askopenfilenames(
            parent=self.root, title="选择要打印的文件",
            filetypes=[("可打印文件", " ".join("*" + ext for ext in sorted(SUPPORTED))),
                       ("所有文件", "*.*")],
        )
        existing = {str(path).casefold() for path, _ in self.files.values()}
        unsupported = []
        for name in paths:
            path = Path(name)
            if path.suffix.lower() not in SUPPORTED:
                unsupported.append(path.name)
            elif str(path).casefold() not in existing:
                item = self.tree.insert("", "end", values=(path.name, "待打印"))
                self.files[item] = (path, "")
                existing.add(str(path).casefold())
        self.update_count()
        if unsupported:
            messagebox.showwarning("不支持的文件格式", "\n".join(unsupported), parent=self.root)

    def remove(self):
        for item in self.tree.selection():
            self.tree.delete(item)
            del self.files[item]
        self.update_count()

    def clear(self):
        self.tree.delete(*self.tree.get_children())
        self.files.clear()
        self.update_count()

    def update_count(self):
        self.count.configure(text=f"{len(self.files)} 个文件")

    def details(self, event):
        item = self.tree.identify_row(event.y)
        if item in self.files:
            path, error = self.files[item]
            messagebox.showinfo("文件详情", f"{path}\n\n{error}" if error else str(path),
                                parent=self.root)

    def start(self):
        printer = self.printer.get()
        if not self.files or not printer:
            messagebox.showinfo("批量打印", "请选择文件和打印机。", parent=self.root)
            return
        self.busy = True
        self.submitted_pages = 0
        self.printer.configure(state="disabled")
        for control in self.controls:
            control.configure(state="disabled")
        jobs = [(item, path) for item, (path, _) in self.files.items()]
        for item, path in jobs:
            self.files[item] = (path, "")
            self.tree.item(item, values=(path.name, "等待提交"), tags=())
        threading.Thread(target=self.run_jobs, args=(jobs, printer), daemon=True).start()
        self.root.after(80, self.poll)

    def run_jobs(self, jobs, printer):
        pythoncom.CoInitialize()
        try:
            with tempfile.TemporaryDirectory(prefix="batch-print-") as directory:
                prepared = []
                total = 0
                for index, (item, path) in enumerate(jobs, 1):
                    self.events.put(("checking", item, f"正在统计页数 {index}/{len(jobs)}"))
                    try:
                        source = path
                        if path.suffix.lower() in OFFICE:
                            source = Path(directory) / f"{index}.pdf"
                            export_office(path, source)
                        is_pdf, raster = open_raster(source)
                        with closing(raster):
                            count = page_count(is_pdf, raster)
                    except Exception as exc:
                        self.events.put(("failed", item, str(exc) or type(exc).__name__))
                    else:
                        prepared.append((item, path.name, source, total, count))
                        total += count
                        self.events.put(("ready", item, count))
                for item, title, source, offset, count in prepared:
                    self.events.put(("working", item, f"正在提交第 {offset + 1}–{offset + count} 页，共 {total} 页"))
                    try:
                        print_raster(source, printer, title, offset=offset, total=total, expected=count)
                    except Exception as exc:
                        self.events.put(("failed", item, str(exc) or type(exc).__name__))
                    else:
                        self.events.put(("sent", item, count))
        finally:
            pythoncom.CoUninitialize()
            self.events.put(("done", "", ""))

    def poll(self):
        while True:
            try:
                state, item, detail = self.events.get_nowait()
            except queue.Empty:
                break
            if state == "done":
                self.busy = False
                self.printer.configure(state="readonly")
                for control in self.controls:
                    control.configure(state="normal")
                failed = sum(bool(error) for _, error in self.files.values())
                summary = f"已提交 {len(self.files) - failed} 个文件，共 {self.submitted_pages} 页"
                if failed:
                    summary += f"，失败 {failed} 个。双击失败项查看详情"
                self.status.configure(text=summary)
            else:
                path, _ = self.files[item]
                label = {
                    "checking": "正在统计页数", "ready": f"待提交 · {detail} 页",
                    "working": "正在提交", "sent": f"已提交 · {detail} 页", "failed": "失败",
                }[state]
                self.tree.item(item, values=(path.name, label), tags=(state,))
                if state in ("checking", "working"):
                    self.status.configure(text=detail)
                elif state == "sent":
                    self.submitted_pages += detail
                elif state == "failed":
                    self.files[item] = (path, detail)
        if self.busy:
            self.root.after(80, self.poll)

    def close(self):
        if self.busy:
            messagebox.showinfo("正在打印", "请等待本批文件提交完成。", parent=self.root)
        else:
            self.root.destroy()


if __name__ == "__main__":
    window = tk.Tk()
    BatchPrint(window)
    window.mainloop()
