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

today_str = '2026-12-15'
tw_price = 'NT$2,050（12/14收，除息後第2個交易日；對12/11收盤2,010為+40、+1.99%；開2,045、高2,080、低2,030，實體5元小紅K；止跌、結束連6日下跌；盤中開始回補2,035–2,110缺口、無新缺口；收盤續位於全部五條均線之下；MACD柱-24.48（還原-22.83）、KD死亡交叉延續（K 15.98／D 28.25）、RSI 38.38；外資買超2,186張（轉買，結束連7日賣超）、投信賣超232張（轉賣）、自營買超1,334張（轉買）、三大合計+3,288張；字面與實質皆為量縮上漲；雙條件1/2、維持看空、轉弱程度由加劇改判持平）'
change_pct = '+1.99%（12/14收，對12/11收盤2,010；相對大盤+1.41pp（精算+1.4094），相對強勢延續；加權+213.78點、+0.58%收37,028.17，全市場成交6,390.77億）；12/11為-4.74%'
nyse_price = 'US$323.20（12/14收盤；正常全日交易，-2.35%對12/11收盤；費半-3.07%；ADR同日口徑溢價+4.18%（匯率33.04），前報同日口徑+9.00%；盤後約324.15（約+0.29%，7:59 PM EST））'
volume = '29,131（12/14收，-26.87%；為前報基準34,409張的0.85倍且上漲＝字面量縮上漲（跌深反彈），以留在窗口內四日均量34,353.75張衡量為0.85倍＝實質亦為量縮上漲，兩讀法一致；新5日均量33,309張；2026年229日中由大到小第159）；12/11為39,833張'
news_summary = """12/14加權反彈213.78點（+0.58%），台積電收2,050（+40、+1.99%）小紅K，止跌、結束連6日下跌，盤中最高2,080開始回補2,035–2,110缺口、無新缺口，收盤續位於全部五條均線之下，MACD負柱擴大、KD死亡交叉延續、RSI 38.38續在40之下；超額+1.41pp相對強勢延續；外資轉買2,186張（結束連7日賣超）、投信轉賣232張、自營轉買1,334張，三大合計+3,288張；外資台指期淨空收斂至91,932口；字面與實質皆為量縮上漲（跌深反彈）；12/11夜盤偏強訊號開、收皆兌現（偏強開12/16、收9/16），12/14夜盤-25為偏弱新訊號、由12/16報告計分；重建首日P/C 60.67%只讀水位；美股12/14回落，費半-3.07%、ADR-2.35%；川普G20點名台積電；雙條件1/2、維持看空、轉弱程度由加劇改判持平。"""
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
