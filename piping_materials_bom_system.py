"""
管線材料數量表編輯系統 - 改進版
修復材料清單顯示問題
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import sqlite3
from pathlib import Path
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter


class PipingMaterialsBOMSystem:
    """管線材料BOM編輯系統"""

    # 標準管徑尺寸清單
    STANDARD_SIZES = [
        '1/2"', '3/4"', '1"', '1-1/4"', '1-1/2"', '2"', '2-1/2"', '3"',
        '4"', '6"', '8"', '10"', '12"', '14"', '16"', '18"', '20"', '22"',
        '24"', '26"', '30"', '36"'
    ]

    # 材料表類型定義
    MATERIAL_TABLE_TYPES = {
        'CS_PIPE-有縫': {
            'display_name': 'CS_PIPE-有縫 (碳鋼管-有縫)',
            'excel_title': '碳鋼管-有縫',
            'items': ['PIPE'],
            'filter_spec': lambda spec: any(kw in spec.upper() for kw in ['SAW', 'EFW', 'WELDED']),
            'unit': 'M',
            'remarks': '6M/支'
        },
        'CS_PIPE-無縫': {
            'display_name': 'CS_PIPE-無縫 (碳鋼管-無縫)',
            'excel_title': '碳鋼管 -無縫',
            'items': ['PIPE'],
            'filter_spec': lambda spec: 'SMLS' in spec.upper(),
            'unit': 'M',
            'remarks': '6M/支'
        },
        'BW_FITTING': {
            'display_name': 'BW_FITTING (對焊配件)',
            'excel_title': 'BW-FITTING -永安',
            'items': ['ELBOW', 'TEE', 'REDUCER', 'CAP', 'ELBOLET', 'SWEEPOLET', 'SOCKOLET', 'THREDOLET'],
            'filter_spec': lambda spec: 'BW' in spec.upper() and 'SW' not in spec.upper(),
            'unit': 'PC',
            'remarks': ''
        },
        'FLANGE': {
            'display_name': 'FLANGE (法蘭)',
            'excel_title': 'FLANGE-永安',
            'items': ['FLANGE', 'FLANGE FLANGE'],
            'filter_spec': lambda spec: True,
            'unit': 'PC',
            'remarks': ''
        },
        'GASKET': {
            'display_name': 'GASKET (墊片)',
            'excel_title': 'GASKET-永安',
            'items': ['GASKET'],
            'filter_spec': lambda spec: True,
            'unit': 'PC',
            'remarks': ''
        },
        'SW_FITTING': {
            'display_name': 'SW_FITTING (承插焊配件)',
            'excel_title': 'SW-FITTING  -永安',
            'items': ['ELBOW', 'TEE', 'COUPLING', 'UNION', 'NIPPLE', 'SWAGE NIPPLE', 'PLUG'],
            'filter_spec': lambda spec: 'SW' in spec.upper(),
            'unit': 'PC',
            'remarks': ''
        },
        'VALVE': {
            'display_name': 'VALVE (閥門)',
            'excel_title': 'VALVE -永安',
            'items': ['BALL VALVE', 'GATE VALVE', 'CHECK VALVE', 'GLOBE VALVE', 'NEEDLE VALVE'],
            'filter_spec': lambda spec: True,
            'unit': 'PC',
            'remarks': ''
        }
    }

    def __init__(self, root, db_path):
        """初始化系統"""
        self.root = root
        self.db_path = db_path
        self.conn = None
        self.cursor = None

        # 當前狀態
        self.current_table_type = None
        self.materials_list = []  # 當前材料清單
        self.next_item_number = 1

        # 設置窗口
        self.root.title("管線材料數量表編輯系統")
        self.root.geometry("1400x900")  # 增加窗口高度

        # 連接數據庫
        self.connect_database()

        # 創建GUI
        self.create_widgets()

    def connect_database(self):
        """連接到SQLite數據庫"""
        try:
            self.conn = sqlite3.connect(self.db_path)
            self.cursor = self.conn.cursor()
        except sqlite3.Error as e:
            messagebox.showerror("錯誤", f"無法連接到數據庫：\n{str(e)}")
            self.root.destroy()

    def create_widgets(self):
        """創建所有GUI元件"""

        # 主標題
        title_frame = ttk.Frame(self.root, padding=5)
        title_frame.pack(fill="x")

        ttk.Label(
            title_frame,
            text="管線材料數量表編輯系統",
            font=("Arial", 16, "bold")
        ).pack()

        # 創建Notebook（分頁）
        notebook = ttk.Notebook(self.root)
        notebook.pack(fill="both", expand=True, padx=10, pady=5)

        # 主要編輯頁面
        self.main_frame = ttk.Frame(notebook, padding=5)
        notebook.add(self.main_frame, text="編輯材料表")

        # 創建主要編輯區域
        self.create_main_editing_area()

        # 狀態欄
        self.status_label = ttk.Label(
            self.root,
            text="就緒",
            relief="sunken",
            anchor="w"
        )
        self.status_label.pack(side="bottom", fill="x")

    def create_main_editing_area(self):
        """創建主要編輯區域 - 改進版"""

        # ===== 創建上方選擇區域和下方清單區域的分隔 =====

        # 上方區域（選擇和輸入）- 使用固定高度
        top_frame = ttk.Frame(self.main_frame)
        top_frame.pack(fill="x", side="top")

        # ===== 步驟1: 選擇材料表類型 =====
        step1_frame = ttk.LabelFrame(top_frame, text="步驟1: 選擇材料表類型", padding=5)
        step1_frame.pack(fill="x", pady=2)

        self.table_type_var = tk.StringVar()

        # 使用Grid佈局讓選項橫向排列，節省空間
        radio_container = ttk.Frame(step1_frame)
        radio_container.pack(fill="x")

        col = 0
        for key, info in self.MATERIAL_TABLE_TYPES.items():
            rb = ttk.Radiobutton(
                radio_container,
                text=info['display_name'],
                variable=self.table_type_var,
                value=key,
                command=self.on_table_type_changed
            )
            rb.grid(row=0, column=col, sticky="w", padx=10, pady=2)
            col += 1

        # ===== 步驟2: 專案資訊 =====
        step2_frame = ttk.LabelFrame(top_frame, text="步驟2: 專案資訊", padding=5)
        step2_frame.pack(fill="x", pady=2)

        info_grid = ttk.Frame(step2_frame)
        info_grid.pack(fill="x")

        # 專案名稱
        ttk.Label(info_grid, text="專案名稱:").grid(row=0, column=0, sticky="w", padx=5, pady=1)
        self.project_name_var = tk.StringVar(value="永安至通霄第二條海底輸氣管線陸域統包工程")
        ttk.Entry(info_grid, textvariable=self.project_name_var, width=50).grid(row=0, column=1, sticky="ew", padx=5, pady=1)

        # 業主名稱
        ttk.Label(info_grid, text="業主名稱:").grid(row=1, column=0, sticky="w", padx=5, pady=1)
        self.owner_name_var = tk.StringVar(value="台灣中油股份有限公司液化工程處")
        ttk.Entry(info_grid, textvariable=self.owner_name_var, width=50).grid(row=1, column=1, sticky="ew", padx=5, pady=1)

        # 合約編號、版本、日期
        row2_frame = ttk.Frame(info_grid)
        row2_frame.grid(row=2, column=0, columnspan=2, sticky="ew", pady=1)

        ttk.Label(row2_frame, text="合約編號:").pack(side="left", padx=5)
        self.contract_no_var = tk.StringVar(value="E4669")
        ttk.Entry(row2_frame, textvariable=self.contract_no_var, width=15).pack(side="left", padx=5)

        ttk.Label(row2_frame, text="版本:").pack(side="left", padx=5)
        self.revision_var = tk.StringVar(value="B")
        ttk.Entry(row2_frame, textvariable=self.revision_var, width=10).pack(side="left", padx=5)

        ttk.Label(row2_frame, text="日期:").pack(side="left", padx=5)
        self.date_var = tk.StringVar(value=datetime.now().strftime("%Y/%m/%d"))
        ttk.Entry(row2_frame, textvariable=self.date_var, width=15).pack(side="left", padx=5)

        info_grid.columnconfigure(1, weight=1)

        # ===== 步驟3: 選擇材料並加入 =====
        step3_frame = ttk.LabelFrame(top_frame, text="步驟3: 選擇材料並加入", padding=5)
        step3_frame.pack(fill="x", pady=2)

        # 第一行：等級和尺寸
        select_row = ttk.Frame(step3_frame)
        select_row.pack(fill="x", pady=2)

        ttk.Label(select_row, text="等級:", font=("Arial", 10, "bold")).pack(side="left", padx=5)
        self.grade_var = tk.StringVar()
        self.grade_combo = ttk.Combobox(select_row, textvariable=self.grade_var, width=15, state="readonly")
        self.grade_combo.pack(side="left", padx=5)
        self.grade_combo.bind('<<ComboboxSelected>>', self.on_grade_changed)

        ttk.Label(select_row, text="尺寸:", font=("Arial", 10, "bold")).pack(side="left", padx=15)
        self.size_var = tk.StringVar()
        self.size_combo = ttk.Combobox(select_row, textvariable=self.size_var, width=15, state="readonly")
        self.size_combo['values'] = self.STANDARD_SIZES
        self.size_combo.pack(side="left", padx=5)
        self.size_combo.bind('<<ComboboxSelected>>', self.on_size_changed)

        # 第二行：規格顯示（減少高度）
        spec_row = ttk.Frame(step3_frame)
        spec_row.pack(fill="x", pady=2)

        ttk.Label(spec_row, text="規格:", font=("Arial", 10, "bold")).pack(anchor="w", padx=5)
        self.spec_text = tk.Text(spec_row, height=2, wrap="word", state="disabled")  # 減少高度從3到2
        self.spec_text.pack(fill="x", padx=5, pady=2)

        # 第三行：數量和備註
        quantity_row = ttk.Frame(step3_frame)
        quantity_row.pack(fill="x", pady=2)

        ttk.Label(quantity_row, text="數量:").pack(side="left", padx=5)
        self.quantity_var = tk.StringVar()
        ttk.Entry(quantity_row, textvariable=self.quantity_var, width=15).pack(side="left", padx=5)

        self.unit_label = ttk.Label(quantity_row, text="單位: -")
        self.unit_label.pack(side="left", padx=5)

        ttk.Label(quantity_row, text="備註:").pack(side="left", padx=20)
        self.remarks_var = tk.StringVar()
        ttk.Entry(quantity_row, textvariable=self.remarks_var, width=30).pack(side="left", padx=5)

        # 按鈕
        ttk.Button(quantity_row, text="➕ 加入清單", command=self.add_material).pack(side="left", padx=10)
        ttk.Button(quantity_row, text="🔄 重設", command=self.reset_inputs).pack(side="left", padx=5)

        # ===== 下方區域（材料清單）- 使用所有剩餘空間 =====
        bottom_frame = ttk.Frame(self.main_frame)
        bottom_frame.pack(fill="both", expand=True, side="bottom", pady=5)

        list_frame = ttk.LabelFrame(bottom_frame, text="當前材料清單", padding=5)
        list_frame.pack(fill="both", expand=True)

        # Treeview
        tree_container = ttk.Frame(list_frame)
        tree_container.pack(fill="both", expand=True)

        vsb = ttk.Scrollbar(tree_container, orient="vertical")
        vsb.pack(side="right", fill="y")

        hsb = ttk.Scrollbar(tree_container, orient="horizontal")
        hsb.pack(side="bottom", fill="x")

        self.tree = ttk.Treeview(
            tree_container,
            columns=('item', 'grade', 'size', 'name', 'unit', 'quantity', 'remarks'),
            show='headings',
            yscrollcommand=vsb.set,
            xscrollcommand=hsb.set,
            height=15  # 設置最小顯示行數
        )

        self.tree.heading('item', text='項目')
        self.tree.heading('grade', text='等級')
        self.tree.heading('size', text='尺寸')
        self.tree.heading('name', text='名稱')
        self.tree.heading('unit', text='單位')
        self.tree.heading('quantity', text='數量')
        self.tree.heading('remarks', text='備註')

        self.tree.column('item', width=50, anchor='center')
        self.tree.column('grade', width=60, anchor='center')
        self.tree.column('size', width=80, anchor='center')
        self.tree.column('name', width=450)
        self.tree.column('unit', width=50, anchor='center')
        self.tree.column('quantity', width=80, anchor='center')
        self.tree.column('remarks', width=100)

        self.tree.pack(fill="both", expand=True)

        vsb.config(command=self.tree.yview)
        hsb.config(command=self.tree.xview)

        # 列表操作按鈕
        list_button_frame = ttk.Frame(list_frame)
        list_button_frame.pack(fill="x", pady=5)

        ttk.Button(list_button_frame, text="⬆️ 上移", command=self.move_up).pack(side="left", padx=5)
        ttk.Button(list_button_frame, text="⬇️ 下移", command=self.move_down).pack(side="left", padx=5)
        ttk.Button(list_button_frame, text="✏️ 編輯", command=self.edit_item).pack(side="left", padx=5)
        ttk.Button(list_button_frame, text="🗑️ 刪除", command=self.delete_item).pack(side="left", padx=5)
        ttk.Button(list_button_frame, text="🔄 全部清除", command=self.clear_all).pack(side="left", padx=20)

        ttk.Button(
            list_button_frame,
            text="💾 匯出Excel",
            command=self.export_excel
        ).pack(side="right", padx=5)

        self.record_count_label = ttk.Label(list_button_frame, text="記錄數: 0")
        self.record_count_label.pack(side="right", padx=10)

    def on_table_type_changed(self):
        """材料表類型改變時的處理"""
        table_type = self.table_type_var.get()
        if not table_type:
            return

        self.current_table_type = table_type

        # 更新單位標籤
        table_info = self.MATERIAL_TABLE_TYPES[table_type]
        self.unit_label.config(text=f"單位: {table_info['unit']}")

        # 更新備註
        self.remarks_var.set(table_info['remarks'])

        # 載入該類型可用的等級
        self.load_available_grades()

        # 清空規格和尺寸
        self.spec_text.config(state="normal")
        self.spec_text.delete("1.0", "end")
        self.spec_text.config(state="disabled")

        self.status_label.config(text=f"已選擇: {table_info['display_name']}")

    def load_available_grades(self):
        """載入當前材料表類型可用的等級"""
        if not self.current_table_type:
            return

        table_info = self.MATERIAL_TABLE_TYPES[self.current_table_type]
        items = table_info['items']
        filter_func = table_info['filter_spec']

        # 從數據庫查詢可用等級
        placeholders = ','.join(['?' for _ in items])
        query = f"""
            SELECT DISTINCT service_class 
            FROM materials 
            WHERE item IN ({placeholders})
            ORDER BY service_class
        """

        self.cursor.execute(query, items)
        grades = [row[0] for row in self.cursor.fetchall()]

        # 進一步過濾規格
        filtered_grades = set()
        for grade in grades:
            for item in items:
                query = """
                    SELECT specification 
                    FROM materials 
                    WHERE service_class=? AND item=?
                """
                self.cursor.execute(query, (grade, item))
                for row in self.cursor.fetchall():
                    if filter_func(row[0]):
                        filtered_grades.add(grade)
                        break

        # 更新等級下拉選單
        self.grade_combo['values'] = sorted(list(filtered_grades))
        if filtered_grades:
            self.grade_var.set('')

    def on_grade_changed(self, event=None):
        """等級改變時的處理"""
        # 清空規格顯示
        self.spec_text.config(state="normal")
        self.spec_text.delete("1.0", "end")
        self.spec_text.config(state="disabled")

    def on_size_changed(self, event=None):
        """尺寸改變時的處理"""
        grade = self.grade_var.get()
        size = self.size_var.get()

        if not grade or not size or not self.current_table_type:
            return

        # 查找符合條件的規格
        spec = self.find_specification(grade, size)

        # 顯示規格
        self.spec_text.config(state="normal")
        self.spec_text.delete("1.0", "end")
        if spec:
            self.spec_text.insert("1.0", spec)
        else:
            self.spec_text.insert("1.0", "找不到符合條件的規格")
        self.spec_text.config(state="disabled")

    def find_specification(self, grade, size):
        """查找符合條件的規格"""
        table_info = self.MATERIAL_TABLE_TYPES[self.current_table_type]
        items = table_info['items']
        filter_func = table_info['filter_spec']

        # 清理尺寸字符串（移除引號）
        size_clean = size.replace('"', '').strip()

        # 查詢所有可能的規格
        for item in items:
            query = """
                SELECT size1, size2, specification 
                FROM materials 
                WHERE service_class=? AND item=?
            """
            self.cursor.execute(query, (grade, item))

            for row in self.cursor.fetchall():
                size1, size2, specification = row

                # 檢查規格過濾
                if not filter_func(specification):
                    continue

                # 檢查尺寸是否匹配
                if self.size_matches(size_clean, size1, size2):
                    return specification

        return None

    def size_matches(self, target_size, size1, size2):
        """檢查尺寸是否匹配"""
        if not size1:
            return False

        # 處理size1範圍
        size1_str = str(size1).strip()

        # 如果size1就是目標尺寸
        if target_size in size1_str.replace(' ', ''):
            return True

        # 如果是範圍（例如 "2-1/2 — 24"）
        if '—' in size1_str or '-' in size1_str:
            # 簡化判斷：如果目標尺寸出現在範圍字符串中
            if target_size in size1_str.replace(' ', ''):
                return True

        return False

    def add_material(self):
        """加入材料到清單"""
        # 驗證輸入
        if not self.current_table_type:
            messagebox.showwarning("提示", "請先選擇材料表類型")
            return

        grade = self.grade_var.get()
        size = self.size_var.get()
        quantity = self.quantity_var.get()

        if not grade:
            messagebox.showwarning("提示", "請選擇等級")
            return

        if not size:
            messagebox.showwarning("提示", "請選擇尺寸")
            return

        if not quantity:
            messagebox.showwarning("提示", "請輸入數量")
            return

        # 驗證數量是否為數字
        try:
            float(quantity)
        except ValueError:
            messagebox.showwarning("提示", "數量必須是數字")
            return

        # 獲取規格
        spec = self.find_specification(grade, size)
        if not spec:
            messagebox.showwarning("提示", "找不到符合條件的規格")
            return

        # 獲取單位和備註
        table_info = self.MATERIAL_TABLE_TYPES[self.current_table_type]
        unit = table_info['unit']
        remarks = self.remarks_var.get()

        # 加入清單
        material = {
            'item': str(self.next_item_number),
            'grade': grade,
            'size': size,
            'name': spec,
            'unit': unit,
            'quantity': quantity,
            'remarks': remarks
        }

        self.materials_list.append(material)
        self.next_item_number += 1

        # 更新樹狀視圖
        self.refresh_tree()

        # 清空數量輸入（保留其他選項）
        self.quantity_var.set('')

        self.status_label.config(text=f"已加入材料，共 {len(self.materials_list)} 項")

    def refresh_tree(self):
        """刷新樹狀視圖"""
        # 清空現有項目
        for item in self.tree.get_children():
            self.tree.delete(item)

        # 重新插入所有材料
        for material in self.materials_list:
            self.tree.insert('', 'end', values=(
                material['item'],
                material['grade'],
                material['size'],
                material['name'],
                material['unit'],
                material['quantity'],
                material['remarks']
            ))

        # 更新記錄數
        self.record_count_label.config(text=f"記錄數: {len(self.materials_list)}")

    def reset_inputs(self):
        """重設輸入欄位"""
        self.quantity_var.set('')
        self.spec_text.config(state="normal")
        self.spec_text.delete("1.0", "end")
        self.spec_text.config(state="disabled")

    def move_up(self):
        """上移選中項目"""
        selection = self.tree.selection()
        if not selection:
            return

        item = selection[0]
        idx = self.tree.index(item)

        if idx == 0:
            return

        # 交換材料列表中的位置
        self.materials_list[idx], self.materials_list[idx-1] = \
            self.materials_list[idx-1], self.materials_list[idx]

        # 重新編號
        self.renumber_items()

        # 刷新顯示
        self.refresh_tree()

        # 重新選中
        new_item = self.tree.get_children()[idx-1]
        self.tree.selection_set(new_item)
        self.tree.see(new_item)

    def move_down(self):
        """下移選中項目"""
        selection = self.tree.selection()
        if not selection:
            return

        item = selection[0]
        idx = self.tree.index(item)

        if idx == len(self.materials_list) - 1:
            return

        # 交換材料列表中的位置
        self.materials_list[idx], self.materials_list[idx+1] = \
            self.materials_list[idx+1], self.materials_list[idx]

        # 重新編號
        self.renumber_items()

        # 刷新顯示
        self.refresh_tree()

        # 重新選中
        new_item = self.tree.get_children()[idx+1]
        self.tree.selection_set(new_item)
        self.tree.see(new_item)

    def renumber_items(self):
        """重新編號所有項目"""
        for i, material in enumerate(self.materials_list, 1):
            material['item'] = str(i)

    def edit_item(self):
        """編輯選中項目"""
        selection = self.tree.selection()
        if not selection:
            messagebox.showwarning("提示", "請選擇要編輯的項目")
            return

        item = selection[0]
        idx = self.tree.index(item)
        material = self.materials_list[idx]

        # 創建編輯對話框
        dialog = tk.Toplevel(self.root)
        dialog.title("編輯材料")
        dialog.geometry("500x250")
        dialog.transient(self.root)
        dialog.grab_set()

        # 數量
        ttk.Label(dialog, text="數量:").grid(row=0, column=0, sticky="w", padx=10, pady=10)
        quantity_var = tk.StringVar(value=material['quantity'])
        ttk.Entry(dialog, textvariable=quantity_var, width=30).grid(row=0, column=1, sticky="ew", padx=10, pady=10)

        # 備註
        ttk.Label(dialog, text="備註:").grid(row=1, column=0, sticky="w", padx=10, pady=10)
        remarks_var = tk.StringVar(value=material['remarks'])
        ttk.Entry(dialog, textvariable=remarks_var, width=30).grid(row=1, column=1, sticky="ew", padx=10, pady=10)

        def save_changes():
            try:
                float(quantity_var.get())
            except ValueError:
                messagebox.showwarning("提示", "數量必須是數字")
                return

            material['quantity'] = quantity_var.get()
            material['remarks'] = remarks_var.get()
            self.refresh_tree()
            dialog.destroy()

        # 按鈕
        button_frame = ttk.Frame(dialog)
        button_frame.grid(row=2, column=0, columnspan=2, pady=20)

        ttk.Button(button_frame, text="確定", command=save_changes).pack(side="left", padx=5)
        ttk.Button(button_frame, text="取消", command=dialog.destroy).pack(side="left", padx=5)

        dialog.columnconfigure(1, weight=1)

    def delete_item(self):
        """刪除選中項目"""
        selection = self.tree.selection()
        if not selection:
            messagebox.showwarning("提示", "請選擇要刪除的項目")
            return

        if messagebox.askyesno("確認", "確定要刪除選中的項目嗎？"):
            item = selection[0]
            idx = self.tree.index(item)

            # 從列表中刪除
            del self.materials_list[idx]

            # 重新編號
            self.renumber_items()

            # 更新下一個項目編號
            self.next_item_number = len(self.materials_list) + 1

            # 刷新顯示
            self.refresh_tree()

            self.status_label.config(text=f"已刪除項目，剩餘 {len(self.materials_list)} 項")

    def clear_all(self):
        """清除所有材料"""
        if not self.materials_list:
            return

        if messagebox.askyesno("確認", "確定要清除所有材料嗎？"):
            self.materials_list.clear()
            self.next_item_number = 1
            self.refresh_tree()
            self.status_label.config(text="已清空材料清單")

    def export_excel(self):
        """匯出Excel"""
        if not self.current_table_type:
            messagebox.showwarning("提示", "請先選擇材料表類型")
            return

        if not self.materials_list:
            messagebox.showwarning("提示", "材料清單為空，無法匯出")
            return

        # 選擇保存位置
        table_info = self.MATERIAL_TABLE_TYPES[self.current_table_type]
        default_filename = f"E{self.contract_no_var.get()}-管線材料數量表-{self.current_table_type}-永安-{datetime.now().strftime('%Y%m%d')}-REV{self.revision_var.get()}.xlsx"

        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
            initialfile=default_filename
        )

        if not file_path:
            return

        try:
            self.create_excel_file(file_path)
            messagebox.showinfo("成功", f"已成功匯出Excel文件：\n{file_path}")
            self.status_label.config(text=f"已匯出: {Path(file_path).name}")
        except Exception as e:
            messagebox.showerror("錯誤", f"匯出失敗：\n{str(e)}")

    def create_excel_file(self, file_path):
        """創建Excel文件"""
        wb = openpyxl.Workbook()
        ws = wb.active

        table_info = self.MATERIAL_TABLE_TYPES[self.current_table_type]
        ws.title = table_info['excel_title'][:31]  # Excel工作表名稱限制31字元

        # 設置樣式
        header_font = Font(name='Arial', size=12, bold=True)
        normal_font = Font(name='Arial', size=12)
        title_font = Font(name='Arial', size=20, bold=True)

        center_align = Alignment(horizontal='center', vertical='center')
        left_align = Alignment(horizontal='left', vertical='center')

        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )

        medium_border_top = Border(
            left=Side(style='medium'),
            right=Side(style='medium'),
            top=Side(style='medium'),
            bottom=Side(style='thin')
        )

        medium_border_bottom = Border(
            left=Side(style='medium'),
            right=Side(style='medium'),
            top=Side(style='thin'),
            bottom=Side(style='medium')
        )

        # 第1行：公司名稱
        ws['A1'] = '富台工程股份有限公司'
        ws['A1'].font = title_font
        ws['A1'].alignment = center_align
        ws.merge_cells('A1:I1')

        # 第2行：材料表標題
        ws['A2'] = table_info['excel_title']
        ws['A2'].font = Font(name='Arial', size=16, bold=True, underline='single')
        ws['A2'].alignment = center_align
        ws.merge_cells('A2:I2')

        # 第3行：業主名稱和合約編號
        ws['A3'] = f"業主名稱： {self.owner_name_var.get()}"
        ws['A3'].font = normal_font
        ws.merge_cells('A3:F3')

        ws['G3'] = f"CONTRACT  NO.：{self.contract_no_var.get()}"
        ws['G3'].font = normal_font
        ws.merge_cells('G3:I3')

        # 第4行：工程名稱和版本
        ws['A4'] = f"工程名稱：  {self.project_name_var.get()}"
        ws['A4'].font = normal_font
        ws.merge_cells('A4:F4')

        ws['G4'] = f"REV. ：{self.revision_var.get()}"
        ws['G4'].font = normal_font
        ws.merge_cells('G4:I4')

        # 第5行：日期
        ws['G5'] = f"DATE：{self.date_var.get()}"
        ws['G5'].font = normal_font
        ws.merge_cells('G5:I5')

        # 第6行：中文標題
        headers_chinese = ['項目', '尺寸', '名稱', '單位', '總數量', '單價', '總價', '等級', '備註']
        for col_idx, header in enumerate(headers_chinese, 1):
            cell = ws.cell(row=6, column=col_idx)
            cell.value = header
            cell.font = header_font
            cell.alignment = center_align
            cell.border = medium_border_top

        # 第7行：英文標題
        headers_english = ['Item', 'size', 'Description', 'Unit', 'Quantity', 'Unit Price', 'Amount', 'Class', 'Remarks']
        for col_idx, header in enumerate(headers_english, 1):
            cell = ws.cell(row=7, column=col_idx)
            cell.value = header
            cell.font = Font(name='Arial', size=12)
            cell.alignment = center_align
            cell.border = medium_border_bottom

        # 資料行
        for row_idx, material in enumerate(self.materials_list, 8):
            # 項目
            cell = ws.cell(row=row_idx, column=1)
            cell.value = int(material['item'])
            cell.alignment = center_align
            cell.border = thin_border

            # 尺寸
            cell = ws.cell(row=row_idx, column=2)
            cell.value = material['size']
            cell.alignment = center_align
            cell.border = thin_border

            # 名稱
            cell = ws.cell(row=row_idx, column=3)
            cell.value = material['name']
            cell.alignment = left_align
            cell.border = thin_border

            # 單位
            cell = ws.cell(row=row_idx, column=4)
            cell.value = material['unit']
            cell.alignment = center_align
            cell.border = thin_border

            # 總數量
            cell = ws.cell(row=row_idx, column=5)
            try:
                cell.value = float(material['quantity'])
            except:
                cell.value = material['quantity']
            cell.alignment = center_align
            cell.border = thin_border

            # 單價（空白）
            cell = ws.cell(row=row_idx, column=6)
            cell.value = None
            cell.border = thin_border

            # 總價（空白）
            cell = ws.cell(row=row_idx, column=7)
            cell.value = None
            cell.border = thin_border

            # 等級
            cell = ws.cell(row=row_idx, column=8)
            cell.value = material['grade']
            cell.alignment = center_align
            cell.border = thin_border

            # 備註
            cell = ws.cell(row=row_idx, column=9)
            cell.value = material['remarks'] if material['remarks'] else None
            cell.alignment = center_align
            cell.border = thin_border

        # 設置列寬
        ws.column_dimensions['A'].width = 8
        ws.column_dimensions['B'].width = 12
        ws.column_dimensions['C'].width = 80
        ws.column_dimensions['D'].width = 8
        ws.column_dimensions['E'].width = 12
        ws.column_dimensions['F'].width = 12
        ws.column_dimensions['G'].width = 15
        ws.column_dimensions['H'].width = 10
        ws.column_dimensions['I'].width = 12

        # 設置行高
        for row in range(1, 8):
            ws.row_dimensions[row].height = 20

        # 保存文件
        wb.save(file_path)

    def on_closing(self):
        """關閉應用時的處理"""
        if self.materials_list:
            if messagebox.askyesno("確認", "材料清單還有資料，確定要退出嗎？"):
                if self.conn:
                    self.conn.close()
                self.root.destroy()
        else:
            if self.conn:
                self.conn.close()
            self.root.destroy()


def main():
    """主程式入口"""
    # 數據庫路徑（使用絕對路徑）
    db_path = r"C:\Users\2993\Futai_Modularization_project\pythonProject1\piping_materials_all.db"

    # 檢查數據庫文件是否存在
    if not Path(db_path).exists():
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror("錯誤", f"找不到數據庫文件：\n{db_path}\n\n請確認路徑是否正確")
        return

    # 創建主窗口
    root = tk.Tk()
    app = PipingMaterialsBOMSystem(root, db_path)

    # 設置關閉事件
    root.protocol("WM_DELETE_WINDOW", app.on_closing)

    # 啟動主循環
    root.mainloop()


if __name__ == "__main__":
    main()