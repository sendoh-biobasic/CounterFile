import multiprocessing
multiprocessing.freeze_support()

import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import os

class App:
    def __init__(self, root):
        self.root = root
        self.root.title("计数文件EXPORT 自动生成工具")
        self.root.geometry("760x520")

        # 文件路径
        self.export_path = ""
        self.export1114_path = ""
        self.thermo_path = ""

        tk.Button(root, text="选择 EXPORT.xlsx", width=36, command=self.select_export).pack(pady=6)
        tk.Button(root, text="选择 新EXPORT.xlsx", width=36, command=self.select_export1114).pack(pady=6)
        tk.Button(root, text="选择 Thermo Database V10.xlsx", width=36, command=self.select_thermo).pack(pady=6)

        tk.Button(root, text="开始执行", width=36, bg="lightgreen", command=self.run_process).pack(pady=10)

        # 日志窗口
        self.log = scrolledtext.ScrolledText(root, width=95, height=20)
        self.log.pack(pady=8)

    def log_write(self, msg):
        self.log.insert(tk.END, msg + "\n")
        self.log.see(tk.END)
        self.root.update()

    def select_export(self):
        path = filedialog.askopenfilename(title="选择 EXPORT.xlsx", filetypes=[("Excel 文件", "*.xlsx")])
        if path:
            self.export_path = path
            self.log_write(f"已选择 EXPORT: {path}")

    def select_export1114(self):
        path = filedialog.askopenfilename(title="选择 新EXPORT.xlsx", filetypes=[("Excel 文件", "*.xlsx")])
        if path:
            self.export1114_path = path
            self.log_write(f"已选择 新EXPORT: {path}")

    def select_thermo(self):
        path = filedialog.askopenfilename(title="选择 Thermo Database V10.xlsx", filetypes=[("Excel 文件", "*.xlsx")])
        if path:
            self.thermo_path = path
            self.log_write(f"已选择 Thermo Database V10: {path}")

    def run_process(self):
        try:
            # 检查文件路径
            if not self.export_path or not self.export1114_path or not self.thermo_path:
                messagebox.showerror("错误", "请先选择 EXPORT.xlsx、新EXPORT.xlsx 与 Thermo Database V10.xlsx 三个文件")
                return

            self.log_write("开始处理文件...")

            # Step1 正确读取，无需指定 sheet 名（原文件确实是 Sheet1）
            df_export = pd.read_excel(self.export_path, engine="openpyxl")

            df_1114 = pd.read_excel(self.export1114_path, engine="openpyxl")
            df_thermo = pd.read_excel(self.thermo_path, sheet_name="2025 Orders", engine="openpyxl")

            df_1114 = df_1114.dropna(how="all")
            rows_to_write = len(df_1114)
            self.log_write(f"新EXPORT 有效行数：{rows_to_write}")

            # ====== 以下保留你原有的逻辑（无改动） ======
            while len(df_export) < 3:
                df_export.loc[len(df_export)] = [""] * len(df_export.columns)

            def safe_get_template(col_idx):
                try:
                    return df_export.at[2, df_export.columns[col_idx]]
                except Exception:
                    return ""

            default_type = safe_get_template(3)
            default_num = safe_get_template(5)
            default_um = safe_get_template(10)

            def col_by_index(df, idx):
                try:
                    return df.columns[idx]
                except:
                    return None

            col_E = col_by_index(df_export, 4)
            col_F = col_by_index(df_export, 5)
            col_G = col_by_index(df_export, 6)
            col_I = col_by_index(df_export, 8)
            col_J = col_by_index(df_export, 9)
            col_L = col_by_index(df_export, 11)
            col_M = col_by_index(df_export, 12)
            col_O = col_by_index(df_export, 14)

            col_N = col_by_index(df_1114, 13)
            col_Q = col_by_index(df_1114, 16)
            col_R = col_by_index(df_1114, 17)
            col_S = col_by_index(df_1114, 18)
            col_T = col_by_index(df_1114, 19)
            col_U = col_by_index(df_1114, 20)

            df_export.iloc[3:, :] = ""

            needed_rows = 2 + rows_to_write
            if len(df_export) < needed_rows:
                for _ in range(needed_rows - len(df_export)):
                    df_export.loc[len(df_export)] = [""] * len(df_export.columns)

            def safe_assign(dest_df, dest_col, start_idx, values):
                if dest_col is None:
                    self.log_write(f"目标列不存在，跳过写入: {dest_col}")
                    return
                dest_df.loc[start_idx:start_idx + len(values) - 1, dest_col] = values

            start_idx = 2

            if col_E and col_N: safe_assign(df_export, col_E, start_idx, df_1114[col_N].values)
            if col_G and col_Q: safe_assign(df_export, col_G, start_idx, df_1114[col_Q].values)
            if col_I and col_R: safe_assign(df_export, col_I, start_idx, df_1114[col_R].values)
            if col_O and col_R: safe_assign(df_export, col_O, start_idx, df_1114[col_R].values)
            if col_L and col_T: safe_assign(df_export, col_L, start_idx, df_1114[col_T].values)
            if col_M and col_U: safe_assign(df_export, col_M, start_idx, df_1114[col_U].values)

            if col_J and col_S:
                safe_assign(df_export, col_J, start_idx, df_1114[col_S].values)
                self.log_write("已完成列复制 (含 S → J)")

            self.log_write("已完成列复制 (N/Q/R/T/U/S -> E/G/I/L/M/J)")

            col_Type = col_by_index(df_export, 3)
            col_Num = col_by_index(df_export, 5)
            col_UM = col_by_index(df_export, 10)

            if col_Type: df_export.loc[start_idx:start_idx + rows_to_write - 1, col_Type] = default_type
            if col_Num: df_export.loc[start_idx:start_idx + rows_to_write - 1, col_Num] = default_num
            if col_UM: df_export.loc[start_idx:start_idx + rows_to_write - 1, col_UM] = default_um

            self.log_write("已自动填充 Type / Num / U/M")

            thermo_D = col_by_index(df_thermo, 3)
            thermo_M = col_by_index(df_thermo, 12)

            thermo_map = {}
            if thermo_D and thermo_M:
                thermo_map = dict(zip(df_thermo[thermo_D], df_thermo[thermo_M]))

            match_count = 0
            if col_I and col_F and thermo_map:
                for idx in range(start_idx, start_idx + rows_to_write):
                    key_value = df_export.at[idx, col_I]
                    if pd.isna(key_value):
                        df_export.at[idx, col_F] = ""
                        continue
                    if key_value in thermo_map:
                        df_export.at[idx, col_F] = thermo_map[key_value]
                        match_count += 1
                    else:
                        key_str = str(key_value)
                        df_export.at[idx, col_F] = thermo_map.get(key_str, "")

            self.log_write(f"Thermo 匹配完成：匹配到 {match_count} 条")

            # ============================================================
            # 关键：强制写成 sheet_name="Invoice"
            # ============================================================
            folder = os.path.dirname(self.export_path)
            base = os.path.splitext(os.path.basename(self.export_path))[0]
            target_path = os.path.join(folder, base + ".xlsx")

            try:
                with pd.ExcelWriter(target_path, engine="openpyxl") as writer:
                    df_export.to_excel(writer, index=False, sheet_name="Invoice")

                self.log_write(f"已成功保存 (工作表名 Invoice)：{target_path}")
                messagebox.showinfo("完成", "处理完成！文件已成功保存。")
                return

            except PermissionError:
                self.log_write("PermissionError：文件占用，改用临时文件替换...")

                tmp_path = os.path.join(folder, f"{base}.__tmp__.xlsx")
                with pd.ExcelWriter(tmp_path, engine="openpyxl") as writer:
                    df_export.to_excel(writer, index=False, sheet_name="Invoice")

                try:
                    os.replace(tmp_path, target_path)
                    self.log_write(f"替换成功 (工作表 Invoice)：{target_path}")
                    messagebox.showinfo("完成", "处理完成（采用临时文件替换）")
                except Exception as e_replace:
                    self.log_write(f"替换失败：{str(e_replace)}")
                    messagebox.showerror("保存失败", f"无法覆盖原文件，请关闭 Excel 后手动改名：\n{tmp_path}")

        except Exception as e:
            self.log_write(f"错误：{str(e)}")
            messagebox.showerror("错误", str(e))


if __name__ == "__main__":
    root = tk.Tk()
    app = App(root)
    root.mainloop()
