import sys
sys.path.insert(0, '/usr/local/lib/python3.11/dist-packages')

import openpyxl
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
import datetime

SRC = '/root/.claude/uploads/1db07409-6d1e-5d98-92a7-465fca194ddc/7fbaceb7-_________1.xlsx'
OUT = '/tmp/claude-0/-home-user-sacure/1db07409-6d1e-5d98-92a7-465fca194ddc/scratchpad/見積書_有限会社石.xlsx'

wb = load_workbook(SRC)
ws_tpl = wb['テンプレ']
ws = wb.copy_worksheet(ws_tpl)
ws.title = '有限会社石_261106'

def sc(coord, value):
    cell = ws[coord]
    if isinstance(cell, MergedCell):
        return
    cell.value = value

# ---- ヘッダー情報 ----
sc('J2', datetime.datetime(2026, 11, 6))
sc('B3', '有限会社石　御中')
sc('D6', 'ホテル残置物の撤去処分（1棟）')
sc('D7', '台東区上野7丁目14-8')
sc('D8', '別途協議')
sc('D9', '１ヶ月')
sc('I10', '　担当:村田')

# ---- 明細 ----
# アーク不動産書式：カテゴリー行 + 詳細行

# 説明行（タイトル行）
sc('C21', '残置物の撤去処分')
sc('G21', None); sc('H21', None); sc('I21', None)

# --- 1. 作業費 ---
sc('C22', '1.　作業費')
sc('G22', None); sc('H22', None); sc('I22', None)

sc('B23', 1)
sc('C23', '　　作業員（荷降ろし・仕分け・搬出）')
sc('G23', 15)  # 5名×3日
sc('H23', '人')
sc('I23', 20000)

# --- 2. 車両運搬費 ---
sc('C24', '2.　車両運搬費')
sc('G24', None); sc('H24', None); sc('I24', None)

sc('B25', 2)
sc('C25', '　　2トン車')
sc('G25', 6)
sc('H25', '台')
sc('I25', 26000)

sc('B26', 3)
sc('C26', '　　人員機材運搬')
sc('G26', 2)
sc('H26', '台')
sc('I26', 15000)

# --- 3. 処分費 ---
sc('C27', '3.　処分費')
sc('G27', None); sc('H27', None); sc('I27', None)

sc('B28', 4)
sc('C28', '　　廃棄物（ベッド×41台・テーブル×52台・椅子×10脚等　粗大ごみ）')
sc('G28', 1)
sc('H28', '式')
sc('I28', 280000)

sc('B29', 5)
sc('C29', '　　廃棄物（枕・リネン・備品類　40室分）')
sc('G29', 1)
sc('H29', '式')
sc('I29', 50000)

sc('B30', 6)
sc('C30', '　　廃棄物（蛍光灯・産業廃棄物）')
sc('G30', 20)
sc('H30', '本')
sc('I30', 750)

# --- 4. その他 ---
sc('C31', '4.　その他')
sc('G31', None); sc('H31', None); sc('I31', None)

sc('B32', 7)
sc('C32', '　　2階非常階段搬出費（追加作業費）')
sc('G32', 1)
sc('H32', '式')
sc('I32', 20000)

# ---- 備考 ----
sc('B37', '・テレビ34台は東京都家電回収対応のため本見積には含みません。')
sc('B38', '・羽毛布団は別途ご相談いただければ追加対応可能です。')
sc('B39', '・金庫は内容物確認後、追加費用が生じる場合があります。')
sc('B40', '・重量・品目数は概算です。実績により変動する場合があります。')
sc('B41', '・作業期間は1〜2日を想定。')

wb.save(OUT)
print('保存完了:', OUT)

subtotal = (15*20000) + (6*26000) + (2*15000) + 280000 + 50000 + (20*750) + 20000
tax = int(subtotal * 0.1)
total = subtotal + tax
print(f'小計: {subtotal:,}円')
print(f'消費税: {tax:,}円')
print(f'合計: {total:,}円')
