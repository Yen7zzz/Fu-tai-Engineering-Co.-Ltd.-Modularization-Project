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


def infer_item_from_spec(original_item, spec):
    """
    ★★★ 核心函數：根據SPECIFICATION的開頭推斷正確的ITEM名稱 ★★★
    這是最可靠的判斷方式！

    邏輯：
    1. 精確匹配MULTI_WORD_PATTERNS中定義的多字ITEM（如BLIND FLANGE, SWAGE NIPPLE）
    2. 如果規格是其他類型的FLANGE/VALVE等（如WELD NECK FLANGE），匹配單字ITEM
    3. 匹配其他常見單字ITEM
    """
    if not spec:
        return original_item

    spec_upper = spec.upper().strip()

    # 第一輪：精確匹配MULTI_WORD_PATTERNS中定義的多字ITEM
    # 這些是固定的組合，如 BLIND FLANGE, SWAGE NIPPLE, GATE VALVE
    for first_word, second_word in MULTI_WORD_PATTERNS.items():
        combined = f"{first_word} {second_word}"
        if spec_upper.startswith(combined + ',') or spec_upper.startswith(combined + ' '):
            return combined

    # 第二輪：檢查是否是其他類型的複合名稱（如WELD NECK FLANGE, SOCKET WELD FLANGE）
    # 這些情況下，ITEM應該是基礎類型（FLANGE, VALVE等），而不是多字ITEM
    # 策略：如果規格包含某個第二個字（如FLANGE），但不是我們定義的多字ITEM，
    # 就返回這個第二個字

    # 先檢查是否包含常見的複合描述詞
    compound_descriptors = ['WELD NECK', 'SOCKET WELD', 'THREADED', 'SLIP ON',
                            'LAP JOINT', 'TOP ENTRY', 'SWING', 'LIFT', 'TILTING DISC']

    for descriptor in compound_descriptors:
        if spec_upper.startswith(descriptor):
            # 這是複合名稱，找出後面跟的是哪個ITEM
            # ★ 關鍵修正：優先找多字ITEM（如BALL VALVE），而不是單字ITEM（VALVE）★

            # 先檢查是否有完整的多字ITEM
            for first_word, second_word in MULTI_WORD_PATTERNS.items():
                combined = f"{first_word} {second_word}"
                # 檢查完整的多字ITEM是否出現在descriptor之後
                if combined in spec_upper:
                    descriptor_pos = spec_upper.find(descriptor)
                    combined_pos = spec_upper.find(combined)
                    if combined_pos > descriptor_pos:
                        return combined

            # 如果沒有多字ITEM，再找單字ITEM
            for first_word, second_word in MULTI_WORD_PATTERNS.items():
                if second_word in spec_upper:
                    # 確認這個second_word出現在descriptor之後
                    descriptor_pos = spec_upper.find(descriptor)
                    second_word_pos = spec_upper.find(second_word)
                    if second_word_pos > descriptor_pos:
                        # 再次確認不是多字ITEM的一部分
                        is_part_of_multi = False
                        for fw, sw in MULTI_WORD_PATTERNS.items():
                            if f"{fw} {sw}" in spec_upper:
                                if spec_upper.find(f"{fw} {sw}") <= second_word_pos:
                                    is_part_of_multi = True
                                    break
                        if not is_part_of_multi:
                            return second_word

            # 如果在MULTI_WORD_PATTERNS中找不到，檢查其他常見ITEM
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
        # 確保不是多字ITEM的一部分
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

    # 如果都不匹配，返回原始ITEM
    return original_item if original_item else 'UNKNOWN'


def read_all_sheets(file_path, sheet_names):
    """讀取多個Sheet並合併"""
    all_data = []

    for sheet_name in sheet_names:
        df = pd.read_excel(file_path, sheet_name=sheet_name, header=None)
        df.columns = ['ITEM', 'SIZE1', 'SIZE2', 'SPECIFICATION']

        # 跳過第一行標題
        df = df.iloc[1:].reset_index(drop=True)
        all_data.append(df)

    # 合併所有Sheet
    combined_df = pd.concat(all_data, ignore_index=True)
    return combined_df


def parse_1r1b_materials(file_path, sheet_names=['Sheet31', 'Sheet32', 'Sheet33', 'Sheet34']):
    """
    解析1R1B的所有材料規格（Sheet31-34）

    ★★★ 新邏輯：先收集完整SPECIFICATION，再根據SPECIFICATION判斷ITEM ★★★

    步驟：
    1. 找到有SIZE1的行（這是新資料的開始）
    2. 收集當前行和後續行的所有SPECIFICATION
    3. 根據完整SPECIFICATION的開頭推斷正確的ITEM名稱
    4. 這樣可以可靠地區分 NIPPLE vs SWAGE NIPPLE, BLIND vs BLIND FLANGE 等
    """
    # 讀取所有Sheet
    df = read_all_sheets(file_path, sheet_names)

    results = []
    current_item = None  # 記住當前的ITEM（用於沒有ITEM的行）
    i = 0

    while i < len(df):
        row = df.iloc[i]
        item = clean_text(row['ITEM'])
        size1 = clean_text(row['SIZE1'])
        size2 = clean_text(row['SIZE2'])
        spec = clean_text(row['SPECIFICATION'])

        # 過濾表頭
        if is_header_row(item, size1, size2, spec):
            i += 1
            continue

        # 過濾頁碼
        if is_page_number(item):
            i += 1
            continue

        # ★★★ 核心邏輯：當有SIZE1時，這是新資料 ★★★
        if size1:
            # Step 1: 先收集所有相關的ITEM欄位資料（處理跨行ITEM）
            item_parts = []
            if item:
                item_parts.append(item)

            # 檢查是否有跨行的ITEM（下一行有ITEM但沒SIZE1）
            temp_i = i + 1
            while temp_i < len(df):
                next_row = df.iloc[temp_i]
                next_item = clean_text(next_row['ITEM'])
                next_size1 = clean_text(next_row['SIZE1'])

                if next_size1:
                    # 遇到新的SIZE1，停止
                    break

                if next_item:
                    # 有ITEM但沒SIZE1，可能是跨行ITEM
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

            # 暫存可能的ITEM名稱（從ITEM欄位組合而來）
            tentative_item = ' '.join(item_parts) if item_parts else current_item

            # Step 2: 收集完整的SPECIFICATION（包括當前行和後續續接行）
            spec_buffer = [spec] if spec else []

            j = i + 1
            while j < len(df):
                next_row = df.iloc[j]
                next_item = clean_text(next_row['ITEM'])
                next_size1 = clean_text(next_row['SIZE1'])
                next_spec = clean_text(next_row['SPECIFICATION'])

                # 如果遇到新的SIZE1，停止
                if next_size1:
                    break

                # 如果有ITEM，檢查是否是多字ITEM的一部分
                if next_item:
                    is_part_of_multi_word = False
                    for first_word, second_word in MULTI_WORD_PATTERNS.items():
                        if tentative_item and (tentative_item == first_word or tentative_item.startswith(first_word)):
                            if next_item == second_word or next_item.startswith(second_word):
                                is_part_of_multi_word = True
                                break

                    if is_part_of_multi_word:
                        # 是多字ITEM的一部分，繼續收集規格
                        if next_spec:
                            spec_buffer.append(next_spec)
                        i += 1
                        j += 1
                    else:
                        # 不是多字ITEM的一部分，停止
                        break
                else:
                    # 沒有ITEM，只收集規格
                    if next_spec:
                        spec_buffer.append(next_spec)
                        i += 1
                        j += 1
                    else:
                        break

            # Step 3: 組合完整規格
            full_spec = ' '.join(spec_buffer).strip()

            # Step 4: ★★★ 根據完整SPECIFICATION推斷正確的ITEM ★★★
            if full_spec:
                final_item = infer_item_from_spec(tentative_item, full_spec)

                results.append({
                    'item': final_item,
                    'size1': size1,
                    'size2': size2,
                    'specification': full_spec
                })

                # 更新current_item
                current_item = final_item

        i += 1

    return pd.DataFrame(results)


def create_database(db_path='piping_materials.db'):
    """建立資料庫"""
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()

    # 建立1R1B材料表
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS materials_1R1B (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            item TEXT NOT NULL,
            size1 TEXT,
            size2 TEXT,
            specification TEXT
        )
    ''')

    conn.commit()
    conn.close()
    print(f"資料庫 {db_path} 建立完成！")


def import_to_database(df, db_path='piping_materials.db', table_name='materials_1R1B'):
    """匯入資料到資料庫"""
    conn = sqlite3.connect(db_path)

    # 清空舊資料
    cursor = conn.cursor()
    cursor.execute(f"DELETE FROM {table_name}")

    # 匯入新資料
    df.to_sql(table_name, conn, if_exists='append', index=False)

    # 統計各ITEM的數量
    cursor.execute(f"SELECT item, COUNT(*) as count FROM {table_name} GROUP BY item ORDER BY item")
    item_counts = cursor.fetchall()

    conn.close()

    print(f"成功匯入 {len(df)} 筆資料到 {table_name}！\n")
    print("各ITEM數量統計：")
    for item, count in item_counts:
        print(f"  {item}: {count} 筆")


# ===== 主程式 =====
if __name__ == '__main__':
    # 檔案路徑
    excel_path = r'C:\Users\2993\Downloads\11.YT2-SP-01-0002-001_Piping Material Specification_R2.xlsx'

    print("=== 解析1R1B材料規格（Sheet31-34）===\n")

    # 解析資料
    df_1r1b = parse_1r1b_materials(excel_path)

    # 顯示結果
    print(f"解析完成！共 {len(df_1r1b)} 筆資料\n")

    # 檢查多字ITEM
    print("=== 多字ITEM檢查 ===")
    multi_word_items = df_1r1b[df_1r1b['item'].str.contains(' ', na=False)]
    print(f"找到 {len(multi_word_items)} 筆多字ITEM：")
    for item in multi_word_items['item'].unique():
        count = len(df_1r1b[df_1r1b['item'] == item])
        print(f"  {item}: {count} 筆")

    # 檢查關鍵ITEM
    print("\n=== 關鍵ITEM檢查 ===")

    # NIPPLE vs SWAGE NIPPLE
    nipple = df_1r1b[df_1r1b['item'] == 'NIPPLE']
    swage_nipple = df_1r1b[df_1r1b['item'] == 'SWAGE NIPPLE']
    print(f"NIPPLE: {len(nipple)} 筆")
    print(f"SWAGE NIPPLE: {len(swage_nipple)} 筆")

    # FLANGE vs BLIND FLANGE
    flange = df_1r1b[df_1r1b['item'] == 'FLANGE']
    blind_flange = df_1r1b[df_1r1b['item'] == 'BLIND FLANGE']
    print(f"FLANGE: {len(flange)} 筆")
    print(f"BLIND FLANGE: {len(blind_flange)} 筆")

    # 顯示FLANGE的規格類型
    if len(flange) > 0:
        print("\nFLANGE規格類型：")
        for idx, row in flange.iterrows():
            spec_prefix = row['specification'][:40] if len(row['specification']) > 40 else row['specification']
            print(f"  {row['size1']}: {spec_prefix}...")

    # VALVE相關
    gate_valve = df_1r1b[df_1r1b['item'] == 'GATE VALVE']
    globe_valve = df_1r1b[df_1r1b['item'] == 'GLOBE VALVE']
    check_valve = df_1r1b[df_1r1b['item'] == 'CHECK VALVE']
    ball_valve = df_1r1b[df_1r1b['item'] == 'BALL VALVE']
    needle_valve = df_1r1b[df_1r1b['item'] == 'NEEDLE VALVE']
    valve = df_1r1b[df_1r1b['item'] == 'VALVE']
    print(f"\nGATE VALVE: {len(gate_valve)} 筆")
    print(f"GLOBE VALVE: {len(globe_valve)} 筆")
    print(f"CHECK VALVE: {len(check_valve)} 筆")
    print(f"BALL VALVE: {len(ball_valve)} 筆")
    print(f"NEEDLE VALVE: {len(needle_valve)} 筆")
    print(f"VALVE (單獨): {len(valve)} 筆")

    # 顯示BALL VALVE的規格
    if len(ball_valve) > 0:
        print("\nBALL VALVE規格：")
        for idx, row in ball_valve.iterrows():
            spec_prefix = row['specification'][:50] if len(row['specification']) > 50 else row['specification']
            print(f"  {row['size1']}: {spec_prefix}...")

    print("\n=== 前20筆資料 ===")
    print(df_1r1b.head(20).to_string(index=False))

    print("\n=== 最後10筆資料 ===")
    print(df_1r1b.tail(10).to_string(index=False))

    # 儲存為CSV
    df_1r1b.to_csv('1R1B_parsed_final.csv', index=False, encoding='utf-8-sig')
    print(f"\n已儲存為 1R1B_parsed_final.csv")

    # 建立資料庫
    print("\n=== 建立資料庫 ===")
    create_database()

    # 匯入資料
    print("\n=== 匯入資料 ===")
    import_to_database(df_1r1b)

    print("\n=== 完成！===")