"""
快速啟動腳本 - 管線材料數量表編輯系統
雙擊此文件即可啟動程式

使用說明：
1. 確保已安裝 Python 3.7 或更新版本
2. 確保已安裝 openpyxl 套件
3. 確保數據庫文件路徑正確
4. 雙擊此文件啟動
"""

import sys
import os
from pathlib import Path


def check_requirements():
    """檢查系統需求"""
    print("=" * 70)
    print("管線材料數量表編輯系統 - 啟動檢查")
    print("=" * 70)
    print()

    # 檢查Python版本
    print("檢查 Python 版本...")
    if sys.version_info < (3, 7):
        print(f"❌ 錯誤：需要 Python 3.7 或更高版本")
        print(f"   當前版本：Python {sys.version}")
        input("\n按 Enter 鍵退出...")
        return False
    print(f"✅ Python 版本：{sys.version.split()[0]}")

    # 檢查tkinter
    print("\n檢查 Tkinter 模組...")
    try:
        import tkinter
        print("✅ Tkinter 已安裝")
    except ImportError:
        print("❌ 錯誤：找不到 Tkinter 模組")
        print("   請安裝：conda install -c anaconda tk")
        input("\n按 Enter 鍵退出...")
        return False

    # 檢查sqlite3
    print("\n檢查 SQLite3 模組...")
    try:
        import sqlite3
        print("✅ SQLite3 已安裝")
    except ImportError:
        print("❌ 錯誤：找不到 SQLite3 模組")
        input("\n按 Enter 鍵退出...")
        return False

    # 檢查openpyxl
    print("\n檢查 openpyxl 模組...")
    try:
        import openpyxl
        print("✅ openpyxl 已安裝")
    except ImportError:
        print("❌ 錯誤：找不到 openpyxl 模組")
        print("   請安裝：pip install openpyxl --break-system-packages")
        print("   或：conda install openpyxl")
        input("\n按 Enter 鍵退出...")
        return False

    # 檢查數據庫文件
    print("\n檢查數據庫文件...")
    db_path = Path(r"C:\Users\2993\Futai_Modularization_project\pythonProject1\piping_materials_all.db")

    if not db_path.exists():
        print(f"❌ 錯誤：找不到數據庫文件")
        print(f"   路徑：{db_path}")
        print()
        print("請執行以下步驟：")
        print("1. 確認數據庫文件是否存在")
        print("2. 或修改此腳本中的 db_path 變數為正確路徑")
        input("\n按 Enter 鍵退出...")
        return False
    print(f"✅ 數據庫文件：{db_path.name}")

    # 檢查主程式文件
    print("\n檢查主程式文件...")
    main_script = Path(__file__).parent / "piping_materials_bom_system.py"

    if not main_script.exists():
        print(f"❌ 錯誤：找不到主程式文件")
        print(f"   路徑：{main_script}")
        input("\n按 Enter 鍵退出...")
        return False
    print(f"✅ 主程式文件：{main_script.name}")

    print()
    print("=" * 70)
    print("✅ 所有檢查通過！")
    print("=" * 70)
    print()

    return True


def main():
    """主程式入口"""
    try:
        # 執行檢查
        if not check_requirements():
            return

        print("正在啟動系統...")
        print()

        # 導入並運行主程式
        from piping_materials_bom_system import main as run_main
        run_main()

    except KeyboardInterrupt:
        print("\n\n程式已被用戶中斷")
    except Exception as e:
        print(f"\n\n❌ 啟動失敗：{str(e)}")
        print()
        import traceback
        traceback.print_exc()
        input("\n按 Enter 鍵退出...")


if __name__ == "__main__":
    main()
