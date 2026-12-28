"""
TSMC Excel 每日更新腳本 - 2026-07-01
執行：python update_excel_daily.py
"""
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from datetime import date

EXCEL_PATH = r"C:\Users\K748\OneDrive - 財團法人中華民國對外貿易發展協會\FET\Stock分析\TSMC_股市分析報告.xlsx"

def make_border():
    s = Side(style="thin")
    return Border(left=s, right=s, top=s, bottom=s)

def style_cell(cell, bg="FFFFFF", align="center", bold=False, color="000000"):
    cell.font = Font(name="Arial", size=10, bold=bold, color=color)
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.alignment = Alignment(horizontal=align, vertical="center")
    cell.border = make_border()

today_str = '2026-12-28'
tw_price = 'NT$2,120（12/24收，除息後第10個交易日；12/25休市；對12/23收盤2,065為+55、+2.66%；開2,100、高2,140、低2,095，實體20元紅K；結束連2日下跌、收盤為12/22以來最高；收回MA10、恰回到填息價2,120，仍在MA5、MA20、MA60、MA120之下；MACD柱+16.36（還原+16.83）正柱第4日、KD黃金交叉延續（K 61.53／D 55.12）、RSI 47.44在40–50；外資轉買3,014張、投信轉買134張、自營買超652張（第9日）、三大合計+3,800張；字面與實質皆為量縮上漲；雙條件1/2、維持看空、轉弱程度維持持平）'
change_pct = '+2.66%（12/24收，對12/23收盤2,065；相對大盤+0.60pp（精算+0.6005），恢復相對強勢；加權+768.89點、+2.06%收38,040.02，全市場成交5,882.95億）；12/23為-3.73%'
nyse_price = 'US$348.11（12/24收盤；半日市13:00 ET收盤，-0.50%對12/23收盤；費半-0.90%；12/25美股休市；ADR同日口徑溢價+8.51%（匯率33.04），前報同日口徑+12.16%，屬兩地時差；盤後約347.10（約-0.29%，12/24 4:59 PM EST））'
volume = '14,879（12/24收，-42.81%；為前報基準33,391張的0.45倍且上漲＝字面量縮上漲（跌深反彈），以留在窗口內四日均量33,228.5張衡量為0.45倍＝實質亦為量縮上漲，兩讀法一致；11/24以來最低量、耶誕連假前；新5日均量29,559張；2026年237日中由大到小第230）；12/23為26,017張'
news_summary = """連假後首報（台股12/24單日，12/25台美休市）：12/24加權上漲768.89點（+2.06%），台積電收2,120（+55、+2.66%）紅K，結束連2日下跌，收回MA10、恰回到填息價2,120，仍在MA5、MA20、MA60、MA120之下，MACD正柱與KD黃金交叉延續；超額+0.60pp恢復相對強勢；外資轉買3,014張（全市場外資買超253.00億元、方向相同）、投信轉買134張、自營買超652張（第9日），三大合計+3,800張；外資台指期淨空擴大至99,484口；量14,879張為11/24以來最低，字面與實質皆為量縮上漲（跌深反彈）；W4後首日P/C可比方向、45.46%升至59.95%；12/23夜盤偏強訊號開、收皆兌現（偏強開16/20、收13/20），12/24夜盤-6無新訊號；美股12/24半日市費半-0.90%、ADR-0.50%；台積電公告Q4法說會於2027年1月14日14:00召開（公開資訊觀測站重大訊息），12月營收訂1月8日公布（官網行事曆摘要）；據中央社綜合外電報導，川普12/27改口不簽署、亦不否決晶片出口管制法案，預計2027年1月2日生效；據中央社報導，中國商務部12/25稱必將堅決反制；華邦電12/28公告資訊系統遭未授權存取（重大訊息）；雙條件1/2、維持看空，轉弱程度維持持平。"""
change_color = '00B050'
try:
    wb = load_workbook(EXCEL_PATH)
    ws = wb["每日更新記錄"]

    # 若最後一行日期 = 今日，更新該行；否則新增一行（避免重複 row）
    last_row = ws.max_row
    last_date = ws.cell(last_row, 1).value
    target_row = last_row if last_date == today_str else last_row + 1
    mode = "更新" if target_row == last_row else "新增"

    row_data = [
        today_str,
        tw_price,
        change_pct,
        nyse_price,
        volume,
        news_summary,
        "Yahoo Finance / Bloomberg"
    ]
    bg = "E9F2FB" if target_row % 2 == 0 else "FFFFFF"
    for col, val in enumerate(row_data, 1):
        c = ws.cell(row=target_row, column=col, value=val)
        if col == 3:
            style_cell(c, bg=bg, align="center", color=change_color, bold=True)
        elif col == 6:
            style_cell(c, bg=bg, align="left")
        else:
            style_cell(c, bg=bg)

    ws["A2"] = f"最後更新：{today_str}"
    wb["封面總覽"]["A3"] = f"報告更新日期：{today_str}"
    wb.save(EXCEL_PATH)
    print(f"Excel {mode}成功：第 {target_row} 行（{today_str}）")
except Exception as e:
    print(f"Excel 更新失敗：{e}")
