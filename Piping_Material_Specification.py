import pandas as pd
import sqlite3
import re

# ===== 定義多字ITEM的配對規則 =====
MULTI_WORD_PATTERNS = {
    'SWAGE': 'NIPPLE',
    'BOLT &': 'NUT',
    'GATE': 'VALVE',
    'GLOBE': 'VALVE',
    'CHECK': 'VALVE',
    'BALL': 'VALVE',
    'NEEDLE': 'VALVE',
    'SPECTACLE': 'BLIND',
    'BLANK &': 'SPACER',
    'BLIND': 'FLANGE'
}

# Sheet到Service Class的對應關係
SHEET_SERVICE_CLASS_MAPPING = {
    # 1R1B
    'Sheet31': '1R1B', 'Sheet32': '1R1B', 'Sheet33': '1R1B', 'Sheet34': '1R1B',
    # 6P3
    'Sheet35': '6P3', 'Sheet36': '6P3', 'Sheet37': '6P3', 'Sheet38': '6P3',
    # 9R1B
    'Sheet39': '9R1B', 'Sheet40': '9R1B', 'Sheet41': '9R1B', 'Sheet42': '9R1B', 'Sheet43': '9R1B',
    # D6
    'Sheet44': 'D6', 'Sheet45': 'D6', 'Sheet46': 'D6', 'Sheet47': 'D6', 'Sheet48': 'D6',
    # D5
    'Sheet49': 'D5', 'Sheet50': 'D5', 'Sheet51': 'D5', 'Sheet52': 'D5',
    # L2
    'Sheet53': 'L2', 'Sheet54': 'L2', 'Sheet55': 'L2'
}


def clean_text(text):
    """清理文字：移除換行符、多餘空白、nan"""
    if pd.isna(text) or text is None:
        return ''
    text = str(text).strip().replace('\n', '').replace('nan', '')
    return text


def is_header_row(item, size1, size2, spec):
    """判斷是否為表頭行"""
    if item == 'ITEM' or size1 == 'SIZE 1' or size2 == 'SIZE 2' or spec == 'SPECIFICATION':
        return True
    return False


def is_page_number(item):
    """判斷是否為頁碼"""
    if not item:
        return False
    # 匹配 "- 28 -" 這種格式
    if re.match(r'^-\s*\d+\s*-$', item):
        return True
    return False


def extract_service_class_from_sheet(df, sheet_name):
    """
    從Sheet內容中提取Service Class
    格式通常是: "SERVICE CLASS: 1R1B"
    """
    # 優先使用預定義的對應表
    if sheet_name in SHEET_SERVICE_CLASS_MAPPING:
        return SHEET_SERVICE_CLASS_MAPPING[sheet_name]

    # 檢查前5行，尋找 "SERVICE CLASS:" 標記
    for i in range(min(5, len(df))):
        row = df.iloc[i]
        for col in row:
            text = clean_text(col)
            # 匹配 "SERVICE CLASS: XXXX" 格式
            match = re.search(r'SERVICE\s+CLASS\s*:\s*([A-Z0-9]+)', text, re.IGNORECASE)
            if match:
                return match.group(1)

    # 如果找不到，返回Sheet名稱作為識別
    return sheet_name


def infer_item_from_spec(original_item, spec):
    """
    ★★★ 核心函數：根據SPECIFICATION的開頭推斷正確的ITEM名稱 ★★★
    """
    if not spec:
        return original_item

    spec_upper = spec.upper().strip()

    # 第一輪：精確匹配MULTI_WORD_PATTERNS中定義的多字ITEM
    for first_word, second_word in MULTI_WORD_PATTERNS.items():
        combined = f"{first_word} {second_word}"
        if spec_upper.startswith(combined + ',') or spec_upper.startswith(combined + ' '):
            return combined

    # 第二輪：檢查是否是其他類型的複合名稱
    compound_descriptors = ['WELD NECK', 'SOCKET WELD', 'THREADED', 'SLIP ON',
                            'LAP JOINT', 'TOP ENTRY', 'SWING', 'LIFT', 'TILTING DISC']

    for descriptor in compound_descriptors:
        if spec_upper.startswith(descriptor):
            # 優先找完整的多字ITEM（如BALL VALVE）
            for first_word, second_word in MULTI_WORD_PATTERNS.items():
                combined = f"{first_word} {second_word}"
                if combined in spec_upper:
                    descriptor_pos = spec_upper.find(descriptor)
                    combined_pos = spec_upper.find(combined)
                    if combined_pos > descriptor_pos:
                        return combined

            # 如果沒有多字ITEM，再找單字ITEM
            for first_word, second_word in MULTI_WORD_PATTERNS.items():
                if second_word in spec_upper:
                    descriptor_pos = spec_upper.find(descriptor)
                    second_word_pos = spec_upper.find(second_word)
                    if second_word_pos > descriptor_pos:
                        is_part_of_multi = False
                        for fw, sw in MULTI_WORD_PATTERNS.items():
                            if f"{fw} {sw}" in spec_upper:
                                if spec_upper.find(f"{fw} {sw}") <= second_word_pos:
                                    is_part_of_multi = True
                                    break
                        if not is_part_of_multi:
                            return second_word

            common_items = ['FLANGE', 'NIPPLE']
            for item_name in common_items:
                if item_name in spec_upper:
                    descriptor_pos = spec_upper.find(descriptor)
                    item_pos = spec_upper.find(item_name)
                    if item_pos > descriptor_pos:
                        return item_name

    # 第三輪：檢查是否以MULTI_WORD_PATTERNS的第二個字單獨開頭
    for first_word, second_word in MULTI_WORD_PATTERNS.items():
        combined = f"{first_word} {second_word}"
        if (spec_upper.startswith(second_word + ',') or spec_upper.startswith(second_word + ' ')) \
                and not spec_upper.startswith(combined):
            return second_word

    # 第四輪：檢查是否以MULTI_WORD_PATTERNS的第一個字單獨開頭
    for first_word, second_word in MULTI_WORD_PATTERNS.items():
        combined = f"{first_word} {second_word}"
        if (spec_upper.startswith(first_word + ',') or spec_upper.startswith(first_word + ' ')) \
                and not spec_upper.startswith(combined):
            return first_word

    # 第五輪：檢查是否有其他常見ITEM
    common_items = ['PIPE', 'ELBOW', 'TEE', 'CAP', 'REDUCER', 'UNION', 'COUPLING',
                    'PLUG', 'SOCKOLET', 'THREDOLET', 'ELBOLET', 'SWEEPOLET',
                    'GASKET']

    for item_name in common_items:
        if spec_upper.startswith(item_name + ',') or spec_upper.startswith(item_name + ' '):
            return item_name

    return original_item if original_item else 'UNKNOWN'


def explore_sheets(file_path):
    """探索Excel中所有Sheet的結構"""
    xls = pd.ExcelFile(file_path)
    print("=== Excel檔案中的所有Sheet ===")
    print(f"總共 {len(xls.sheet_names)} 個Sheet\n")

    # 找出Sheet31-55
    target_sheets = []
    for sheet_name in xls.sheet_names:
        match = re.match(r'Sheet(\d+)', sheet_name)
        if match:
            sheet_num = int(match.group(1))
            if 31 <= sheet_num <= 55:
                target_sheets.append(sheet_name)

    print(f"Sheet31-55 共有 {len(target_sheets)} 個Sheet")

    # 使用預定義的對應表進行分組
    print("\n=== Service Class分組 ===")
    service_class_groups = {}

    for sheet_name in sorted(target_sheets, key=lambda x: int(re.search(r'\d+', x).group())):
        service_class = extract_service_class_from_sheet(None, sheet_name)

        if service_class not in service_class_groups:
            service_class_groups[service_class] = []
        service_class_groups[service_class].append(sheet_name)

    for sc in ['1R1B', '6P3', '9R1B', 'D6', 'D5', 'L2']:
        if sc in service_class_groups:
            sheets = service_class_groups[sc]
            print(f"\n{sc}: ({len(sheets)} Sheets)")
            sheet_nums = [re.search(r'\d+', s).group() for s in sheets]
            print(f"  Sheet{sheet_nums[0]}-{sheet_nums[-1]}: {', '.join(sheets)}")

    return service_class_groups


def parse_materials_by_service_class(file_path, sheet_names, service_class):
    """
    解析指定Service Class的材料規格
    """
    all_data = []

    for sheet_name in sheet_names:
        df = pd.read_excel(file_path, sheet_name=sheet_name, header=None)
        df.columns = ['ITEM', 'SIZE1', 'SIZE2', 'SPECIFICATION']
        df = df.iloc[1:].reset_index(drop=True)
        all_data.append(df)

    df = pd.concat(all_data, ignore_index=True)

    results = []
    current_item = None
    i = 0

    while i < len(df):
        row = df.iloc[i]
        item = clean_text(row['ITEM'])
        size1 = clean_text(row['SIZE1'])
        size2 = clean_text(row['SIZE2'])
        spec = clean_text(row['SPECIFICATION'])

        if is_header_row(item, size1, size2, spec):
            i += 1
            continue

        if is_page_number(item):
            i += 1
            continue

        if size1:
            item_parts = []
            if item:
                item_parts.append(item)

            temp_i = i + 1
            while temp_i < len(df):
                next_row = df.iloc[temp_i]
                next_item = clean_text(next_row['ITEM'])
                next_size1 = clean_text(next_row['SIZE1'])

                if next_size1:
                    break

                if next_item:
                    for first_word, second_word in MULTI_WORD_PATTERNS.items():
                        if item_parts and item_parts[-1] in [first_word, second_word]:
                            if next_item in [first_word, second_word]:
                                item_parts.append(next_item)
                                temp_i += 1
                                break
                    else:
                        break
                else:
                    break

            tentative_item = ' '.join(item_parts) if item_parts else current_item

            spec_buffer = [spec] if spec else []

            j = i + 1
            while j < len(df):
                next_row = df.iloc[j]
                next_item = clean_text(next_row['ITEM'])
                next_size1 = clean_text(next_row['SIZE1'])
                next_spec = clean_text(next_row['SPECIFICATION'])

                if next_size1:
                    break

                if next_item:
                    is_part_of_multi_word = False
                    for first_word, second_word in MULTI_WORD_PATTERNS.items():
                        if tentative_item and (tentative_item == first_word or tentative_item.startswith(first_word)):
                            if next_item == second_word or next_item.startswith(second_word):
                                is_part_of_multi_word = True
                                break

                    if is_part_of_multi_word:
                        if next_spec:
                            spec_buffer.append(next_spec)
                        i += 1
                        j += 1
                    else:
                        break
                else:
                    if next_spec:
                        spec_buffer.append(next_spec)
                        i += 1
                        j += 1
                    else:
                        break

            full_spec = ' '.join(spec_buffer).strip()

            if full_spec:
                final_item = infer_item_from_spec(tentative_item, full_spec)

                results.append({
                    'service_class': service_class,
                    'item': final_item,
                    'size1': size1,
                    'size2': size2,
                    'specification': full_spec
                })

                current_item = final_item

        i += 1

    return pd.DataFrame(results)


def create_database(db_path='piping_materials_all.db'):
    """建立資料庫（支援多個Service Class）"""
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()

    # 建立通用材料表
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS materials (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            service_class TEXT NOT NULL,
            item TEXT NOT NULL,
            size1 TEXT,
            size2 TEXT,
            specification TEXT
        )
    ''')

    # 建立索引
    cursor.execute('CREATE INDEX IF NOT EXISTS idx_service_class ON materials(service_class)')
    cursor.execute('CREATE INDEX IF NOT EXISTS idx_item ON materials(item)')

    conn.commit()
    conn.close()
    print(f"資料庫 {db_path} 建立完成！")


def import_to_database(df, db_path='piping_materials_all.db', clear_existing=False):
    """匯入資料到資料庫"""
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()

    if clear_existing:
        cursor.execute("DELETE FROM materials")
        print("已清空舊資料")

    df.to_sql('materials', conn, if_exists='append', index=False)

    # 統計
    cursor.execute(
        "SELECT service_class, COUNT(*) as count FROM materials GROUP BY service_class ORDER BY service_class")
    sc_counts = cursor.fetchall()

    cursor.execute(
        "SELECT service_class, item, COUNT(*) as count FROM materials GROUP BY service_class, item ORDER BY service_class, item")
    item_counts = cursor.fetchall()

    conn.close()

    print(f"\n成功匯入 {len(df)} 筆資料！")
    print("\n=== Service Class統計 ===")
    for sc, count in sc_counts:
        print(f"{sc}: {count} 筆")

    print("\n=== 各Service Class的ITEM統計 ===")
    current_sc = None
    for sc, item, count in item_counts:
        if sc != current_sc:
            print(f"\n{sc}:")
            current_sc = sc
        print(f"  {item}: {count} 筆")


# ===== 主程式 =====
if __name__ == '__main__':
    excel_path = r'C:\Users\2993\Downloads\11.YT2-SP-01-0002-001_Piping Material Specification_R2.xlsx'

    print("=" * 80)
    print("解析Piping Material Specification (Sheet31-55)")
    print("=" * 80)

    # Step 1: 顯示Service Class分組
    print("\n【步驟1】Service Class分組:\n")
    service_class_groups = explore_sheets(excel_path)

    # Step 2: 解析所有Service Class的資料
    print("\n" + "=" * 80)
    print("【步驟2】開始解析資料...")
    print("=" * 80 + "\n")

    all_results = []

    for service_class in ['1R1B', '6P3', '9R1B', 'D6', 'D5', 'L2']:
        if service_class in service_class_groups:
            sheet_names = service_class_groups[service_class]
            print(f"\n正在解析 {service_class} ({len(sheet_names)} 個Sheet)...")
            df = parse_materials_by_service_class(excel_path, sheet_names, service_class)
            all_results.append(df)
            print(f"  ✓ 完成：{len(df)} 筆資料")

    # 合併所有結果
    final_df = pd.concat(all_results, ignore_index=True)

    print(f"\n" + "=" * 80)
    print(f"【解析完成】總共 {len(final_df)} 筆資料")
    print("=" * 80)

    # 顯示摘要
    print("\n=== 各Service Class資料筆數 ===")
    summary = final_df.groupby('service_class').size()
    for sc, count in summary.items():
        print(f"{sc}: {count} 筆")

    # 儲存為CSV
    csv_filename = 'piping_materials_all.csv'
    final_df.to_csv(csv_filename, index=False, encoding='utf-8-sig')
    print(f"\n✓ 已儲存為 {csv_filename}")

    # 也為每個Service Class單獨儲存
    print("\n=== 為每個Service Class建立獨立CSV ===")
    for service_class in ['1R1B', '6P3', '9R1B', 'D6', 'D5', 'L2']:
        df_sc = final_df[final_df['service_class'] == service_class]
        if len(df_sc) > 0:
            filename = f'materials_{service_class}.csv'
            df_sc.to_csv(filename, index=False, encoding='utf-8-sig')
            print(f"  ✓ {filename} ({len(df_sc)} 筆)")

    # 建立資料庫
    print("\n" + "=" * 80)
    print("【步驟3】建立資料庫...")
    print("=" * 80)
    create_database()

    # 匯入資料
    print("\n【步驟4】匯入資料到資料庫...")
    import_to_database(final_df, clear_existing=True)

    print("\n" + "=" * 80)
    print("【完成】所有資料已成功解析並匯入！")
    print("=" * 80)
    print(f"\n輸出檔案：")
    print(f"  • piping_materials_all.csv (所有資料)")
    print(f"  • materials_1R1B.csv, materials_6P3.csv, ... (各Service Class)")
    print(f"  • piping_materials_all.db (SQLite資料庫)")
    print()