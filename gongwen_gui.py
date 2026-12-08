# -*- coding: utf-8 -*-
"""公文排版工具（图形界面版）

双击运行后选择 Word 文件，自动排成党政机关公文格式。
也支持命令行：gongwen-format.exe 输入.docx

打包：见 packaging/build_exe.ps1
"""
import os
import sys
import traceback

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(BASE_DIR, "scripts"))

try:
    import tkinter as tk
    from tkinter import filedialog, messagebox
except Exception:  # pragma: no cover
    tk = None

import format_gongwen


def make_output_path(input_path: str) -> str:
    stem, _ = os.path.splitext(input_path)
    return stem + "_公文格式.docx"


def run_convert(input_path: str, output_path: str, strict: bool = False) -> dict:
    """调用排版脚本，返回报告。"""
    return format_gongwen.convert(input_path, output_path, strict, None)


def describe_report(report: dict) -> str:
    counts = report.get("counts") or {}
    lines = []
    if counts:
        names = {
            "title": "标题",
            "subtitle": "副标题",
            "to": "主送机关",
            "h1": "一级标题",
            "h2": "二级标题",
            "h3": "三级标题",
            "h4": "四级标题",
            "body": "正文段落",
            "attach": "附件说明",
            "sig": "署名",
            "date": "成文日期",
            "copynum": "份号",
            "secret": "密级",
            "urgent": "紧急程度",
            "signer": "签发人",
            "docnum": "发文字号",
            "docnum_signer": "发文字号+签发人",
            "redhead_plain": "发文机关标志",
        }
        parts = [f"{names.get(k, k)} {v}" for k, v in counts.items() if v]
        lines.append("识别到：" + "、".join(parts))
    subs = report.get("substitutions") or []
    if subs:
        lines.append("")
        lines.append("字体替换（本机缺少规范字体）：")
        lines.extend("· " + s for s in subs)
    if report.get("warning"):
        lines.append("")
        lines.append("提示：" + report["warning"])
    return "\n".join(lines)


class App:
    def __init__(self, root: "tk.Tk"):
        self.root = root
        self.last_dir = os.path.expanduser("~")
        self.last_output = None

        root.title("公文排版工具")
        root.geometry("520x320")
        root.minsize(480, 300)
        root.configure(bg="#f5f5f5")

        try:
            icon_path = os.path.join(BASE_DIR, "assets", "app.ico")
            if os.path.exists(icon_path):
                root.iconbitmap(default=icon_path)
        except Exception:
            pass

        title = tk.Label(root, text="党政机关公文排版", font=("Microsoft YaHei", 18, "bold"),
                         bg="#f5f5f5", fg="#b21818")
        title.pack(pady=(24, 4))

        desc = tk.Label(root, text="选择 Word 文件，自动排成公文格式（.docx）",
                        font=("Microsoft YaHei", 10), bg="#f5f5f5", fg="#555555")
        desc.pack()

        btn = tk.Button(root, text="选择 Word 文件并排版", font=("Microsoft YaHei", 12, "bold"),
                        bg="#b21818", fg="white", activebackground="#8f1313",
                        activeforeground="white", relief="flat", padx=20, pady=10,
                        cursor="hand2", command=self.pick_file)
        btn.pack(pady=24)

        self.status = tk.Label(root, text="", font=("Microsoft YaHei", 9),
                               bg="#f5f5f5", fg="#333333", wraplength=460, justify="left")
        self.status.pack(padx=20)

        self.open_btn = tk.Button(root, text="打开输出文件夹", font=("Microsoft YaHei", 9),
                                  state="disabled", command=self.open_folder)
        self.open_btn.pack(pady=(12, 0))

        self.strict_var = tk.BooleanVar(value=False)
        chk = tk.Checkbutton(root, text="严格使用规范字体名（发给已装公文字体的单位时勾选）",
                             variable=self.strict_var, font=("Microsoft YaHei", 9),
                             bg="#f5f5f5", activebackground="#f5f5f5")
        chk.pack(pady=(10, 0))

        tip = tk.Label(root, text="提示：本机缺少方正小标宋等字体时，会自动用等效字体替换。",
                       font=("Microsoft YaHei", 8), bg="#f5f5f5", fg="#999999")
        tip.pack(pady=(6, 10))

    def pick_file(self):
        path = filedialog.askopenfilename(
            title="选择要排版的 Word 文件",
            initialdir=self.last_dir,
            filetypes=[("Word 文档", "*.docx"), ("所有文件", "*.*")],
        )
        if not path:
            return
        self.last_dir = os.path.dirname(path)
        self.convert(path)

    def convert(self, path):
        if not path.lower().endswith(".docx"):
            messagebox.showwarning("格式不支持", "目前只支持 .docx 文件。\n如果是 .doc，请先用 Word 另存为 .docx。")
            return

        out = make_output_path(path)
        if os.path.exists(out):
            if not messagebox.askyesno("文件已存在", f"{os.path.basename(out)} 已存在，是否覆盖？"):
                return

        self.status.config(text="正在排版，请稍候…", fg="#333333")
        self.root.update_idletasks()

        try:
            report = run_convert(path, out, self.strict_var.get())
            self.last_output = out
            self.open_btn.config(state="normal")
            msg = describe_report(report)
            self.status.config(text="排版完成！\n" + msg, fg="#1a7f37")
            messagebox.showinfo("排版完成", f"已生成：\n{out}\n\n{msg}")
        except SystemExit as e:
            self.status.config(text=f"排版失败：{e}", fg="#b21818")
            messagebox.showerror("排版失败", str(e))
        except Exception:
            err = traceback.format_exc()
            self.status.config(text="排版失败，请查看弹窗中的错误信息。", fg="#b21818")
            messagebox.showerror("排版失败", err[-1500:])

    def open_folder(self):
        if self.last_output and os.path.exists(self.last_output):
            try:
                os.startfile(os.path.dirname(self.last_output))
            except Exception:
                pass


def main():
    # 命令行模式（便于自动化测试）
    if len(sys.argv) > 1 and sys.argv[1].lower().endswith(".docx"):
        inp = os.path.abspath(sys.argv[1])
        out = make_output_path(inp)
        report = format_gongwen.convert(inp, out, False, None)
        print("OK", out)
        print(describe_report(report))
        return 0

    if tk is None:
        sys.stderr.write("当前环境不支持图形界面，请使用命令行模式。\n")
        return 1
    root = tk.Tk()
    App(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())
