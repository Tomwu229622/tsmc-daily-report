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

today_str = '2026-12-14'
tw_price = 'NT$2,010（12/11收，除息後第1個交易日；對12/10收盤2,110為-100、-4.74%；跳空開低2,010、高2,035、低2,000，收盤＝開盤的十字線；連6日下跌、收盤為11/20以來最低；留下2,035–2,110新向下缺口；收盤續位於全部五條均線之下；MACD柱-21.09（還原-19.68）、KD死亡交叉延續（K 16.83／D 34.38）、RSI 34.56；外資賣超7,111張（第7日，門檻內）、投信買超69張（轉買）、自營賣超250張（轉賣）、三大合計-7,292張；字面與實質皆為放量下跌；雙條件1/2、維持看空、轉弱程度改判加劇）'
change_pct = '-4.74%（12/11收，對12/10收盤2,110；相對大盤+0.57pp（精算+0.5737），恢復相對強勢；加權-2,065.73點、-5.31%收36,814.39，全市場成交6,196.79億）；12/10為-0.14%（官方口徑）'
nyse_price = 'US$330.97（12/11收盤；正常全日交易，+2.07%對12/10收盤；費半+4.24%；ADR同日口徑溢價+9.00%（匯率33.096→half-up 33.10），前報同日口徑+1.46%；盤後約331.97（約+0.30%，7:59 PM EST））'
volume = '39,833（12/11收，+41.17%；為前報基準32,250張的1.24倍且下跌＝字面放量下跌（賣壓延續），以留在窗口內四日均量33,053.5張衡量為1.21倍＝實質亦為放量下跌，兩讀法一致；12/01以來最大量；新5日均量34,409張；2026年228日中由大到小第90）；12/10為28,217張'
news_summary = """12/11加權重挫2,065.73點（-5.31%），台積電跳空開低100元、收2,010（-4.74%）十字線，連6日下跌、收盤為11/20以來最低，留下2,035–2,110新向下缺口，跌破11/23收盤2,030，收盤續位於全部五條均線之下，MACD負柱擴大、KD死亡交叉延續、RSI 34.56跌回40之下；超額+0.57pp恢復相對強勢；外資賣超7,111張（第7日、門檻內）、投信轉買69張、自營轉賣250張，三大合計-7,292張；外資台指期淨空收斂至96,653口；字面與實質皆為放量下跌；12/10夜盤偏弱訊號開、收皆兌現（偏弱開24/27、收20/27），12/11夜盤+33為偏強新訊號、由12/15報告計分；F2結算日P/C 55.75%只讀水位；美股12/11反彈，費半+4.24%、ADR+2.07%；TipRanks均值正式替換為550.00；雙條件1/2、維持看空、轉弱程度改判加劇。"""
change_color = 'FF0000'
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
