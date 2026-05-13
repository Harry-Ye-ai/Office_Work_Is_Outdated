#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Office Assistant

A small Tkinter desktop app that combines office utilities:
- Merge multiple PDF files in a chosen order.
- Batch add a prefix to file names by extension.
"""

from __future__ import annotations

from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from office_tools import (
    CONVERSION_TARGET_FORMATS,
    ConversionResult,
    RenamePlanItem,
    apply_rename_plan,
    build_prefix_rename_plan,
    convert_file,
    merge_pdf_files,
)

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except ImportError:  # pragma: no cover - optional dependency
    DND_FILES = None
    TkinterDnD = None


APP_TITLE = "Office Work Is Outdated"


class PDFMergerFrame(ttk.Frame):
    def __init__(self, master: tk.Misc):
        super().__init__(master, padding=16)
        self.pdf_files: list[str] = []
        self._build_ui()
        self.refresh_listbox()

    def _build_ui(self) -> None:
        header = ttk.Frame(self)
        header.pack(fill="x", pady=(0, 12))

        ttk.Label(header, text="PDF 合并", style="Title.TLabel").pack(anchor="w")
        ttk.Label(header, text="添加多个 PDF，调整顺序后合并为一个文件。").pack(anchor="w", pady=(4, 0))

        body = ttk.Frame(self)
        body.pack(fill="both", expand=True)

        list_frame = ttk.Frame(body)
        list_frame.pack(side="left", fill="both", expand=True)

        scrollbar = ttk.Scrollbar(list_frame, orient="vertical")
        scrollbar.pack(side="right", fill="y")

        self.listbox = tk.Listbox(
            list_frame,
            selectmode=tk.EXTENDED,
            activestyle="dotbox",
            yscrollcommand=scrollbar.set,
            height=14,
        )
        self.listbox.pack(fill="both", expand=True)
        scrollbar.config(command=self.listbox.yview)

        if DND_FILES is not None:
            try:
                self.listbox.drop_target_register(DND_FILES)
                self.listbox.dnd_bind("<<Drop>>", self.drop_files)
            except tk.TclError:
                pass

        buttons = ttk.Frame(body)
        buttons.pack(side="right", fill="y", padx=(12, 0))

        ttk.Button(buttons, text="添加 PDF", command=self.add_files).pack(fill="x", pady=3)
        ttk.Button(buttons, text="删除选中", command=self.remove_selected).pack(fill="x", pady=3)
        ttk.Button(buttons, text="上移", command=self.move_up).pack(fill="x", pady=3)
        ttk.Button(buttons, text="下移", command=self.move_down).pack(fill="x", pady=3)
        ttk.Button(buttons, text="清空", command=self.clear_all).pack(fill="x", pady=3)

        actions = ttk.Frame(self)
        actions.pack(fill="x", pady=(14, 0))
        ttk.Button(actions, text="合并 PDF", style="Primary.TButton", command=self.merge_pdfs).pack(side="right")

    def refresh_listbox(self) -> None:
        self.listbox.delete(0, tk.END)

        if not self.pdf_files:
            self.listbox.insert(tk.END, "可拖入 PDF 文件，或点击“添加 PDF”")
            self.listbox.itemconfig(0, fg="#777777")
            return

        for index, file_path in enumerate(self.pdf_files, start=1):
            self.listbox.insert(tk.END, f"{index}. {Path(file_path).name}")

    def add_pdf_file(self, file_path: str) -> None:
        path = Path(file_path)
        if not path.exists() or path.suffix.lower() != ".pdf":
            return

        full_path = str(path.resolve())
        if full_path not in self.pdf_files:
            self.pdf_files.append(full_path)

    def add_files(self) -> None:
        files = filedialog.askopenfilenames(title="选择 PDF 文件", filetypes=[("PDF files", "*.pdf")])
        for file_path in files:
            self.add_pdf_file(file_path)
        self.refresh_listbox()

    def drop_files(self, event: tk.Event) -> None:
        dropped_files = self.winfo_toplevel().tk.splitlist(event.data)
        for file_path in dropped_files:
            self.add_pdf_file(file_path)
        self.refresh_listbox()

    def remove_selected(self) -> None:
        if not self.pdf_files:
            return
        selected_indices = list(self.listbox.curselection())
        if not selected_indices:
            messagebox.showwarning("提示", "请先选择要删除的文件。")
            return

        for index in reversed(selected_indices):
            del self.pdf_files[index]
        self.refresh_listbox()

    def move_up(self) -> None:
        selected_indices = list(self.listbox.curselection())
        if not selected_indices:
            return

        moved_indices: list[int] = []
        for index in selected_indices:
            if index > 0:
                self.pdf_files[index - 1], self.pdf_files[index] = self.pdf_files[index], self.pdf_files[index - 1]
                moved_indices.append(index - 1)
            else:
                moved_indices.append(index)

        self.refresh_listbox()
        for index in moved_indices:
            self.listbox.selection_set(index)

    def move_down(self) -> None:
        selected_indices = list(self.listbox.curselection())
        if not selected_indices:
            return

        moved_indices: list[int] = []
        for index in reversed(selected_indices):
            if index < len(self.pdf_files) - 1:
                self.pdf_files[index + 1], self.pdf_files[index] = self.pdf_files[index], self.pdf_files[index + 1]
                moved_indices.append(index + 1)
            else:
                moved_indices.append(index)

        self.refresh_listbox()
        for index in moved_indices:
            self.listbox.selection_set(index)

    def clear_all(self) -> None:
        self.pdf_files.clear()
        self.refresh_listbox()

    def merge_pdfs(self) -> None:
        if len(self.pdf_files) < 2:
            messagebox.showwarning("提示", "至少需要选择两个 PDF 文件。")
            return

        output_path = filedialog.asksaveasfilename(
            title="保存合并后的 PDF",
            defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf")],
            initialfile="merged.pdf",
        )
        if not output_path:
            return

        try:
            merge_pdf_files(self.pdf_files, output_path)
        except Exception as exc:
            messagebox.showerror("错误", f"合并失败：\n{exc}")
            return

        messagebox.showinfo("完成", f"PDF 合并完成：\n{output_path}")


class RenamerFrame(ttk.Frame):
    def __init__(self, master: tk.Misc):
        super().__init__(master, padding=16)
        self.folder_var = tk.StringVar()
        self.extension_var = tk.StringVar(value="pdf")
        self.prefix_var = tk.StringVar()
        self.recursive_var = tk.BooleanVar(value=False)
        self.current_plan: list[RenamePlanItem] = []
        self._build_ui()

    def _build_ui(self) -> None:
        ttk.Label(self, text="批量重命名", style="Title.TLabel").pack(anchor="w")
        ttk.Label(self, text="按扩展名筛选文件，并给文件名批量添加前缀。").pack(anchor="w", pady=(4, 12))

        form = ttk.Frame(self)
        form.pack(fill="x")
        form.columnconfigure(1, weight=1)

        ttk.Label(form, text="文件夹").grid(row=0, column=0, sticky="w", pady=5)
        ttk.Entry(form, textvariable=self.folder_var).grid(row=0, column=1, sticky="ew", padx=8, pady=5)
        ttk.Button(form, text="浏览", command=self.browse_folder).grid(row=0, column=2, sticky="ew", pady=5)

        ttk.Label(form, text="扩展名").grid(row=1, column=0, sticky="w", pady=5)
        ttk.Entry(form, textvariable=self.extension_var, width=16).grid(row=1, column=1, sticky="w", padx=8, pady=5)

        ttk.Label(form, text="前缀").grid(row=2, column=0, sticky="w", pady=5)
        ttk.Entry(form, textvariable=self.prefix_var).grid(row=2, column=1, columnspan=2, sticky="ew", padx=8, pady=5)

        ttk.Checkbutton(form, text="包含子文件夹", variable=self.recursive_var).grid(
            row=3, column=1, sticky="w", padx=8, pady=5
        )

        toolbar = ttk.Frame(self)
        toolbar.pack(fill="x", pady=(12, 8))
        ttk.Button(toolbar, text="预览", command=self.preview).pack(side="left")
        ttk.Button(toolbar, text="执行重命名", style="Primary.TButton", command=self.apply).pack(side="right")

        table_frame = ttk.Frame(self)
        table_frame.pack(fill="both", expand=True)

        columns = ("source", "target", "status")
        self.tree = ttk.Treeview(table_frame, columns=columns, show="headings", height=12)
        self.tree.heading("source", text="原文件")
        self.tree.heading("target", text="新文件名")
        self.tree.heading("status", text="状态")
        self.tree.column("source", width=260, anchor="w")
        self.tree.column("target", width=260, anchor="w")
        self.tree.column("status", width=140, anchor="w")

        scrollbar = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        self.tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

    def browse_folder(self) -> None:
        folder = filedialog.askdirectory(title="选择要处理的文件夹")
        if folder:
            self.folder_var.set(folder)

    def preview(self) -> None:
        try:
            self.current_plan = build_prefix_rename_plan(
                self.folder_var.get(),
                self.extension_var.get(),
                self.prefix_var.get(),
                self.recursive_var.get(),
            )
        except Exception as exc:
            messagebox.showerror("错误", str(exc))
            return

        self.refresh_tree()
        if not self.current_plan:
            messagebox.showinfo("提示", "没有找到符合条件的文件。")

    def refresh_tree(self) -> None:
        for item_id in self.tree.get_children():
            self.tree.delete(item_id)

        for item in self.current_plan:
            status = "可重命名" if item.action == "rename" else f"跳过：{item.reason}"
            self.tree.insert("", "end", values=(item.source.name, item.target.name, status))

    def apply(self) -> None:
        if not self.current_plan:
            self.preview()
            if not self.current_plan:
                return

        ready_count = sum(1 for item in self.current_plan if item.action == "rename")
        if ready_count == 0:
            messagebox.showinfo("提示", "没有可重命名的文件。")
            return

        confirmed = messagebox.askyesno("确认", f"将重命名 {ready_count} 个文件，是否继续？")
        if not confirmed:
            return

        summary = apply_rename_plan(self.current_plan)
        self.preview()
        messagebox.showinfo(
            "完成",
            f"成功重命名：{summary.renamed}\n跳过：{summary.skipped}\n失败：{summary.errors}",
        )


class FileConverterFrame(ttk.Frame):
    def __init__(self, master: tk.Misc):
        super().__init__(master, padding=16)
        self.files: list[str] = []
        self.target_format_var = tk.StringVar(value="pdf")
        self.output_folder_var = tk.StringVar()
        self._build_ui()
        self.refresh_listbox()

    def _build_ui(self) -> None:
        header = ttk.Frame(self)
        header.pack(fill="x", pady=(0, 12))

        ttk.Label(header, text="格式转换", style="Title.TLabel").pack(anchor="w")
        ttk.Label(header, text="拖入文件，选择目标格式，然后批量转换到指定文件夹。").pack(anchor="w", pady=(4, 0))

        body = ttk.Frame(self)
        body.pack(fill="both", expand=True)

        list_frame = ttk.Frame(body)
        list_frame.pack(side="left", fill="both", expand=True)

        scrollbar = ttk.Scrollbar(list_frame, orient="vertical")
        scrollbar.pack(side="right", fill="y")

        self.listbox = tk.Listbox(
            list_frame,
            selectmode=tk.EXTENDED,
            activestyle="dotbox",
            yscrollcommand=scrollbar.set,
            height=10,
        )
        self.listbox.pack(fill="both", expand=True)
        scrollbar.config(command=self.listbox.yview)

        if DND_FILES is not None:
            try:
                self.listbox.drop_target_register(DND_FILES)
                self.listbox.dnd_bind("<<Drop>>", self.drop_files)
            except tk.TclError:
                pass

        side = ttk.Frame(body)
        side.pack(side="right", fill="y", padx=(12, 0))

        ttk.Button(side, text="添加文件", command=self.add_files).pack(fill="x", pady=3)
        ttk.Button(side, text="删除选中", command=self.remove_selected).pack(fill="x", pady=3)
        ttk.Button(side, text="清空", command=self.clear_all).pack(fill="x", pady=3)

        options = ttk.Frame(self)
        options.pack(fill="x", pady=(14, 8))
        options.columnconfigure(1, weight=1)

        ttk.Label(options, text="目标格式").grid(row=0, column=0, sticky="w", pady=5)
        self.format_combo = ttk.Combobox(
            options,
            textvariable=self.target_format_var,
            values=CONVERSION_TARGET_FORMATS,
            state="readonly",
            width=14,
        )
        self.format_combo.grid(row=0, column=1, sticky="w", padx=8, pady=5)

        ttk.Label(options, text="输出文件夹").grid(row=1, column=0, sticky="w", pady=5)
        ttk.Entry(options, textvariable=self.output_folder_var).grid(row=1, column=1, sticky="ew", padx=8, pady=5)
        ttk.Button(options, text="浏览", command=self.browse_output_folder).grid(row=1, column=2, sticky="ew", pady=5)

        actions = ttk.Frame(self)
        actions.pack(fill="x", pady=(0, 8))
        ttk.Button(actions, text="转换文件", style="Primary.TButton", command=self.convert_files).pack(side="right")

        result_frame = ttk.Frame(self)
        result_frame.pack(fill="both", expand=True)

        columns = ("source", "status", "target", "message")
        self.result_tree = ttk.Treeview(result_frame, columns=columns, show="headings", height=8)
        self.result_tree.heading("source", text="源文件")
        self.result_tree.heading("status", text="状态")
        self.result_tree.heading("target", text="输出")
        self.result_tree.heading("message", text="说明")
        self.result_tree.column("source", width=180, anchor="w")
        self.result_tree.column("status", width=70, anchor="w")
        self.result_tree.column("target", width=260, anchor="w")
        self.result_tree.column("message", width=220, anchor="w")

        result_scrollbar = ttk.Scrollbar(result_frame, orient="vertical", command=self.result_tree.yview)
        self.result_tree.configure(yscrollcommand=result_scrollbar.set)
        self.result_tree.pack(side="left", fill="both", expand=True)
        result_scrollbar.pack(side="right", fill="y")

    def refresh_listbox(self) -> None:
        self.listbox.delete(0, tk.END)

        if not self.files:
            self.listbox.insert(tk.END, "可拖入文件，或点击“添加文件”")
            self.listbox.itemconfig(0, fg="#777777")
            return

        for index, file_path in enumerate(self.files, start=1):
            self.listbox.insert(tk.END, f"{index}. {Path(file_path).name}")

    def add_file(self, file_path: str) -> None:
        path = Path(file_path)
        if not path.exists() or not path.is_file():
            return

        full_path = str(path.resolve())
        if full_path not in self.files:
            self.files.append(full_path)

    def add_files(self) -> None:
        files = filedialog.askopenfilenames(title="选择要转换的文件", filetypes=[("All files", "*.*")])
        for file_path in files:
            self.add_file(file_path)
        self.refresh_listbox()

    def drop_files(self, event: tk.Event) -> None:
        dropped_files = self.winfo_toplevel().tk.splitlist(event.data)
        for file_path in dropped_files:
            self.add_file(file_path)
        self.refresh_listbox()

    def remove_selected(self) -> None:
        if not self.files:
            return
        selected_indices = list(self.listbox.curselection())
        if not selected_indices:
            messagebox.showwarning("提示", "请先选择要删除的文件。")
            return

        for index in reversed(selected_indices):
            del self.files[index]
        self.refresh_listbox()

    def clear_all(self) -> None:
        self.files.clear()
        self.refresh_listbox()
        self.clear_results()

    def browse_output_folder(self) -> None:
        folder = filedialog.askdirectory(title="选择输出文件夹")
        if folder:
            self.output_folder_var.set(folder)

    def clear_results(self) -> None:
        for item_id in self.result_tree.get_children():
            self.result_tree.delete(item_id)

    def convert_files(self) -> None:
        if not self.files:
            messagebox.showwarning("提示", "请先添加要转换的文件。")
            return

        output_folder = self.output_folder_var.get().strip()
        if not output_folder:
            messagebox.showwarning("提示", "请先选择输出文件夹。")
            return

        self.clear_results()
        results: list[ConversionResult] = []
        for file_path in self.files:
            result = convert_file(file_path, self.target_format_var.get(), output_folder)
            results.append(result)
            target_text = ", ".join(path.name for path in result.targets)
            self.result_tree.insert(
                "",
                "end",
                values=(result.source.name, result.status, target_text, result.message),
            )

        success_count = sum(1 for result in results if result.status == "success")
        error_count = len(results) - success_count
        messagebox.showinfo("完成", f"转换完成：{success_count}\n失败/跳过：{error_count}")


class OfficeAssistantApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("860x620")
        self.root.minsize(760, 520)
        self._configure_style()
        self._build_ui()

    def _configure_style(self) -> None:
        style = ttk.Style(self.root)
        if "vista" in style.theme_names():
            style.theme_use("vista")

        style.configure("Title.TLabel", font=("Microsoft YaHei UI", 16, "bold"))
        style.configure("Primary.TButton", padding=(12, 6))
        style.configure("TButton", padding=(10, 5))

    def _build_ui(self) -> None:
        notebook = ttk.Notebook(self.root)
        notebook.pack(fill="both", expand=True)

        notebook.add(PDFMergerFrame(notebook), text="PDF 合并")
        notebook.add(RenamerFrame(notebook), text="批量重命名")
        notebook.add(FileConverterFrame(notebook), text="格式转换")


def create_root() -> tk.Tk:
    if TkinterDnD is not None:
        return TkinterDnD.Tk()
    return tk.Tk()


def main() -> None:
    root = create_root()
    OfficeAssistantApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
