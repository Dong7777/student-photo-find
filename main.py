import os
import re
import sys
import json
import stat
import shutil
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from pathlib import Path

import openpyxl


# 支持的图片格式
IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".bmp"}


def get_app_dir():
    """获取程序所在目录，打包成 exe 后也能正常使用"""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


APP_DIR = get_app_dir()
CONFIG_PATH = APP_DIR / "config.json"


def load_config():
    """读取上一次保存的配置"""
    if not CONFIG_PATH.exists():
        return {}

    try:
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def save_config(config):
    """保存配置到 config.json"""
    try:
        with open(CONFIG_PATH, "w", encoding="utf-8") as f:
            json.dump(config, f, ensure_ascii=False, indent=4)
    except Exception:
        pass


def to_text(value):
    """Excel 内容安全转字符串"""
    if value is None:
        return ""

    if isinstance(value, float) and value.is_integer():
        return str(int(value))

    return str(value).strip()


def clean_filename(name):
    """去掉 Windows 文件名非法字符"""
    return re.sub(r'[\\/:*?"<>|]', "", name).strip()


def remove_readonly(func, path, exc_info):
    """删除只读文件时使用"""
    try:
        os.chmod(path, stat.S_IWRITE)
        func(path)
    except Exception:
        raise PermissionError(
            f"无法删除文件：{path}\n\n"
            f"文件可能正在被打开、预览，或者没有权限访问。"
        )


def clear_folder(folder_path):
    """清空文件夹内容，但保留文件夹本身"""
    folder_path = Path(folder_path)

    if not folder_path.exists():
        folder_path.mkdir(parents=True, exist_ok=True)
        return

    for item in folder_path.iterdir():
        try:
            if item.is_file() or item.is_symlink():
                try:
                    item.chmod(stat.S_IWRITE)
                except Exception:
                    pass

                item.unlink()

            elif item.is_dir():
                shutil.rmtree(item, onerror=remove_readonly)

        except PermissionError:
            raise PermissionError(
                f"无法清空文件：{item}\n\n"
                f"请关闭正在打开的图片、Excel、资源管理器预览窗口后重试。"
            )


def get_unique_path(path):
    """如果文件重名，自动生成 xxx_2.jpg"""
    path = Path(path)

    if not path.exists():
        return path

    parent = path.parent
    stem = path.stem
    suffix = path.suffix

    index = 2
    while True:
        new_path = parent / f"{stem}_{index}{suffix}"
        if not new_path.exists():
            return new_path
        index += 1


def is_parent_or_same(parent, child):
    """判断 parent 是否等于 child，或者 parent 是否是 child 的上级目录"""
    try:
        parent = Path(parent).resolve()
        child = Path(child).resolve()
        return parent == child or parent in child.parents
    except Exception:
        return False


def get_initial_dir(path_text):
    """文件选择窗口默认打开的位置"""
    if not path_text:
        return str(APP_DIR)

    path = Path(path_text)

    if path.is_file():
        return str(path.parent)

    if path.is_dir():
        return str(path)

    if path.parent.exists():
        return str(path.parent)

    return str(APP_DIR)


class PhotoExportApp:
    def __init__(self, root):
        self.root = root
        self.root.title("学籍照片导出程序")
        self.root.geometry("760x560")
        self.root.resizable(False, False)

        self.config = load_config()

        self.excel_path = tk.StringVar(
            value=self.config.get("excel_path", "")
        )

        self.photo_dir = tk.StringVar(
            value=self.config.get("photo_dir", "")
        )

        self.output_dir = tk.StringVar(
            value=self.config.get("output_dir", str(APP_DIR / "result"))
        )

        self.match_col = tk.StringVar(
            value=self.config.get("match_col", "E列：编号")
        )

        self.create_ui()

    def create_ui(self):
        title = tk.Label(
            self.root,
            text="学籍照片导出程序",
            font=("Microsoft YaHei", 18, "bold")
        )
        title.pack(pady=15)

        frame = tk.Frame(self.root)
        frame.pack(fill="x", padx=25)

        self.create_row(frame, 0, "Excel表格：", self.excel_path, self.choose_excel)
        self.create_row(frame, 1, "照片文件夹：", self.photo_dir, self.choose_photo_dir)
        self.create_row(frame, 2, "导出文件夹：", self.output_dir, self.choose_output_dir)

        tk.Label(frame, text="匹配照片列：", width=12, anchor="e").grid(row=3, column=0, pady=8)

        match_combo = ttk.Combobox(
            frame,
            textvariable=self.match_col,
            width=25,
            state="readonly",
            values=[
                "A列：序号",
                "B列：班级",
                "C列：姓名",
                "D列：名次",
                "E列：编号"
            ]
        )
        match_combo.grid(row=3, column=1, sticky="w", padx=6)
        match_combo.bind("<<ComboboxSelected>>", lambda event: self.save_current_config())

        info = tk.Label(
            self.root,
            text=(
                "固定表格格式：A列序号，B列班级，C列姓名，D列名次，E列编号\n"
                "匹配规则：用上面选择的列内容，去匹配照片文件名\n"
                "命名规则：名次 + 姓名 + 班级 + 班\n"
                "说明：如果班级本身已经带“班”字，程序不会重复添加\n"
                "导出前会自动清空导出文件夹\n"
                "未找到学生：保存到 nofound.xlsx，包含 名次、姓名、班级、编号\n"
                "程序会自动记住上一次选择的文件和文件夹"
            ),
            justify="left",
            fg="#555555",
            font=("Microsoft YaHei", 10)
        )
        info.pack(anchor="w", padx=35, pady=10)

        self.progress = ttk.Progressbar(
            self.root,
            length=680,
            mode="determinate"
        )
        self.progress.pack(pady=8)

        btn_frame = tk.Frame(self.root)
        btn_frame.pack(pady=5)

        self.start_btn = tk.Button(
            btn_frame,
            text="开始导出",
            width=16,
            height=2,
            bg="#1677ff",
            fg="white",
            font=("Microsoft YaHei", 11, "bold"),
            command=self.start_export
        )
        self.start_btn.pack(side="left", padx=8)

        clear_btn = tk.Button(
            btn_frame,
            text="清空日志",
            width=12,
            height=2,
            command=self.clear_log
        )
        clear_btn.pack(side="left", padx=8)

        log_frame = tk.Frame(self.root)
        log_frame.pack(fill="both", expand=True, padx=35, pady=10)

        self.log_text = tk.Text(log_frame, height=14)
        self.log_text.pack(side="left", fill="both", expand=True)

        scroll = tk.Scrollbar(log_frame, command=self.log_text.yview)
        scroll.pack(side="right", fill="y")

        self.log_text.config(yscrollcommand=scroll.set)

    def create_row(self, parent, row, label_text, var, command):
        label = tk.Label(parent, text=label_text, width=12, anchor="e")
        label.grid(row=row, column=0, pady=8)

        entry = tk.Entry(parent, textvariable=var, width=70)
        entry.grid(row=row, column=1, padx=6)

        button = tk.Button(parent, text="选择", command=command)
        button.grid(row=row, column=2)

    def save_current_config(self):
        """保存当前选择"""
        config = {
            "excel_path": self.excel_path.get().strip(),
            "photo_dir": self.photo_dir.get().strip(),
            "output_dir": self.output_dir.get().strip(),
            "match_col": self.match_col.get().strip()
        }
        save_config(config)

    def choose_excel(self):
        path = filedialog.askopenfilename(
            title="选择 Excel 表格",
            initialdir=get_initial_dir(self.excel_path.get()),
            filetypes=[("Excel 文件", "*.xlsx")]
        )
        if path:
            self.excel_path.set(path)
            self.save_current_config()

    def choose_photo_dir(self):
        path = filedialog.askdirectory(
            title="选择照片文件夹",
            initialdir=get_initial_dir(self.photo_dir.get())
        )
        if path:
            self.photo_dir.set(path)
            self.save_current_config()

    def choose_output_dir(self):
        path = filedialog.askdirectory(
            title="选择导出文件夹",
            initialdir=get_initial_dir(self.output_dir.get())
        )
        if path:
            self.output_dir.set(path)
            self.save_current_config()

    def log(self, text):
        self.log_text.insert("end", text + "\n")
        self.log_text.see("end")
        self.root.update_idletasks()

    def clear_log(self):
        self.log_text.delete("1.0", "end")

    def get_match_col_index(self):
        """把 A/B/C/D/E 转成 Excel 列号"""
        value = self.match_col.get()

        if value.startswith("A列"):
            return 1
        if value.startswith("B列"):
            return 2
        if value.startswith("C列"):
            return 3
        if value.startswith("D列"):
            return 4
        if value.startswith("E列"):
            return 5

        return 5

    def start_export(self):
        excel_path = self.excel_path.get().strip()
        photo_dir = self.photo_dir.get().strip()
        output_dir = self.output_dir.get().strip()

        if not excel_path:
            messagebox.showwarning("提示", "请选择 Excel 表格")
            return

        if not photo_dir:
            messagebox.showwarning("提示", "请选择照片文件夹")
            return

        if not output_dir:
            messagebox.showwarning("提示", "请选择导出文件夹")
            return

        if not os.path.exists(excel_path):
            messagebox.showerror("错误", "Excel 文件不存在")
            return

        if not os.path.isdir(photo_dir):
            messagebox.showerror("错误", "照片文件夹不存在")
            return

        # 防止把程序所在目录作为导出目录
        if Path(output_dir).resolve() == APP_DIR.resolve():
            messagebox.showerror(
                "危险操作已阻止",
                "导出文件夹不能选择程序所在目录。\n\n"
                "因为导出前会清空导出文件夹，建议选择单独的 result 文件夹。"
            )
            return

        # 防止清空照片源文件夹
        if is_parent_or_same(output_dir, photo_dir):
            messagebox.showerror(
                "危险操作已阻止",
                "导出文件夹不能是照片文件夹，也不能是照片文件夹的上级目录。\n\n"
                "建议导出到单独的 result 文件夹。"
            )
            return

        # 防止清空 Excel 所在文件夹
        if is_parent_or_same(output_dir, excel_path):
            messagebox.showerror(
                "危险操作已阻止",
                "导出文件夹不能是 Excel 表格所在目录，也不能是它的上级目录。\n\n"
                "否则清空导出文件夹时可能删除 Excel 表格。"
            )
            return

        confirm = messagebox.askyesno(
            "确认导出",
            "开始导出前会先清空导出文件夹中的所有内容。\n\n是否继续？"
        )

        if not confirm:
            return

        self.save_current_config()

        self.clear_log()
        self.progress["value"] = 0
        self.start_btn.config(state="disabled")

        try:
            match_col_index = self.get_match_col_index()
            self.export_photos(excel_path, photo_dir, output_dir, match_col_index)

        except Exception as e:
            messagebox.showerror("程序出错", str(e))
            self.log(f"程序出错：{e}")

        finally:
            self.start_btn.config(state="normal")

    def export_photos(self, excel_path, photo_dir, output_dir, match_col_index):
        excel_path = Path(excel_path)
        photo_dir = Path(photo_dir)
        output_dir = Path(output_dir)

        self.log("正在清空导出文件夹...")
        clear_folder(output_dir)

        self.log("已清空导出文件夹")
        self.log("正在读取 Excel 表格...")
        self.log(f"当前匹配列：{self.match_col.get()}")

        student_book = openpyxl.load_workbook(excel_path, data_only=True)
        student_sheet = student_book.active

        self.log("正在扫描照片文件夹...")

        image_files = []

        for root, dirs, files in os.walk(photo_dir):
            root_path = Path(root)

            for file in files:
                image_path = root_path / file
                if image_path.suffix.lower() in IMAGE_EXTS:
                    image_files.append(image_path)

        self.log(f"共扫描到 {len(image_files)} 张照片")

        nofound_book = openpyxl.Workbook()
        nofound_sheet = nofound_book.active
        nofound_sheet.title = "未找到照片"

        nofound_sheet.cell(1, 1).value = "名次"
        nofound_sheet.cell(1, 2).value = "姓名"
        nofound_sheet.cell(1, 3).value = "班级"
        nofound_sheet.cell(1, 4).value = "编号"

        nofound_row = 2

        success_count = 0
        nofound_count = 0

        total = max(student_sheet.max_row - 1, 1)

        for i in range(2, student_sheet.max_row + 1):
            # 固定列：
            # A列：序号
            # B列：班级
            # C列：姓名
            # D列：名次
            # E列：编号
            xuhao = to_text(student_sheet.cell(i, 1).value)
            banji = to_text(student_sheet.cell(i, 2).value)
            name = to_text(student_sheet.cell(i, 3).value)
            mingci = to_text(student_sheet.cell(i, 4).value)
            bianhao = to_text(student_sheet.cell(i, 5).value)

            match_value = to_text(student_sheet.cell(i, match_col_index).value)

            # 空行跳过
            if xuhao == "" and banji == "" and name == "" and mingci == "" and bianhao == "":
                continue

            # 匹配值为空，记录到 nofound
            if match_value == "":
                nofound_sheet.cell(nofound_row, 1).value = mingci
                nofound_sheet.cell(nofound_row, 2).value = name
                nofound_sheet.cell(nofound_row, 3).value = banji
                nofound_sheet.cell(nofound_row, 4).value = bianhao
                nofound_row += 1
                nofound_count += 1

                self.log(f"匹配值为空：名次={mingci}，姓名={name}，班级={banji}，编号={bianhao}")
                self.progress["value"] = int((i - 1) / total * 100)
                self.root.update_idletasks()
                continue

            found_image = None

            # 用选择的列内容匹配照片文件名
            for image_path in image_files:
                if match_value in image_path.name:
                    found_image = image_path
                    break

            if found_image:
                ext = found_image.suffix

                # 图片新名称：名次 + 姓名 + 班级 + 班
                # 如果班级本身已经以“班”结尾，就不重复添加
                banji_name = banji if banji.endswith("班") else f"{banji}班"
                new_name = f"{mingci}{name}{banji_name}{ext}"
                new_name = clean_filename(new_name)

                if new_name == "":
                    new_name = f"{name}{bianhao}{ext}"
                    new_name = clean_filename(new_name)

                dst_path = output_dir / new_name
                dst_path = get_unique_path(dst_path)

                try:
                    shutil.copyfile(found_image, dst_path)
                except PermissionError:
                    raise PermissionError(
                        f"无法复制照片到：{dst_path}\n\n"
                        f"请确认 result 文件夹里的图片没有被打开或预览。"
                    )

                success_count += 1
                self.log(f"已导出：{dst_path.name}")

            else:
                nofound_sheet.cell(nofound_row, 1).value = mingci
                nofound_sheet.cell(nofound_row, 2).value = name
                nofound_sheet.cell(nofound_row, 3).value = banji
                nofound_sheet.cell(nofound_row, 4).value = bianhao
                nofound_row += 1
                nofound_count += 1

                self.log(
                    f"未找到：名次={mingci}，姓名={name}，班级={banji}，编号={bianhao}，匹配值={match_value}"
                )

            self.progress["value"] = int((i - 1) / total * 100)
            self.root.update_idletasks()

        nofound_path = output_dir / "nofound.xlsx"
        nofound_book.save(nofound_path)

        student_book.close()

        self.progress["value"] = 100

        self.log("")
        self.log("处理完成！")
        self.log(f"成功导出：{success_count} 张")
        self.log(f"未找到：{nofound_count} 人")
        self.log(f"nofound 文件：{nofound_path}")

        messagebox.showinfo(
            "完成",
            f"处理完成！\n\n"
            f"成功导出：{success_count} 张\n"
            f"未找到：{nofound_count} 人\n\n"
            f"nofound.xlsx 已保存到导出文件夹。"
        )


if __name__ == "__main__":
    root = tk.Tk()
    app = PhotoExportApp(root)
    root.mainloop()