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

today_str = '2026-12-11'
tw_price = 'NT$2,110（12/10收，除息交易日NT$7.0；對除息參考價2,112.99為-2.99、-0.14%（官方口徑），對12/09收盤2,120為-10、-0.47%（原始口徑）；開2,160＝最高、收2,110＝最低，實體50元黑K、無上下影線；當日未填息（盤中最高2,160曾越過2,120）；連5日下跌、收盤為11/23以來最低；收盤續位於全部五條均線之下；2,235–2,255向下缺口未回補、無新缺口；MACD柱翻負-4.61（還原-3.72）、KD死亡交叉延續（K 23.82／D 43.16）、RSI 40.36；外資賣超4,966張（第6日，門檻內）、投信賣超391張（轉賣）、自營買超245張、三大合計-5,112張；字面與實質皆為量縮下跌；雙條件1/2、維持看空、轉弱程度維持持平）'
change_pct = '-0.14%（12/10收，官方口徑：對除息參考價2,112.99；原始口徑對12/09收盤為-0.47%；相對大盤-0.78pp（精算-0.7804），轉為落後；加權+246.83點、+0.64%收38,880.12，全市場成交6,063.75億）；12/09為-0.47%'
nyse_price = 'US$324.26（12/10收盤；正常全日交易，ADR除息交易日：原始口徑-5.03%對12/09收盤，stockanalysis還原口徑-4.79%；費半-4.69%；美國11月CPI年增3.7%後美股重挫；ADR同日口徑溢價+1.46%（匯率33.008→half-up 33.01），前報同日口徑+6.36%；盤後約322.25（約-0.62%，7:59 PM EST））'
volume = '28,217（12/10收，-6.68%；為前報基準31,634張的0.89倍且下跌＝字面量縮下跌（無量探底），以留在窗口內四日均量33,258.75張衡量為0.85倍＝實質亦為量縮下跌，兩讀法一致；12/03以來最小量；新5日均量32,250張；2026年227日中由大到小第164；除息日量能可能含調節）；12/09為30,236張'
news_summary = """12/10台積電除息7元後收2,110（官方口徑-0.14%、原始口徑-0.47%），開2,160＝最高、收在最低的50元黑K，當日未填息，連5日下跌、收盤為11/23以來最低，收盤續位於全部五條均線之下，2,235–2,255向下缺口未回補，MACD柱翻負（兩口徑皆成立）、KD死亡交叉延續；超額-0.78pp轉為落後；外資賣超4,966張（第6日、門檻內）、投信轉賣391張、自營續買245張，三大合計-5,112張；外資台指期淨空擴大至100,001口（連3日）；字面與實質皆為量縮下跌；12/09夜盤偏強訊號開盤兌現、收盤未兌現（偏強開11/15、收8/15），12/10夜盤-67為偏弱新訊號、由12/14報告計分；W2結算後重建首日P/C 54.83%可比、較前日上升；台積電11月營收約5,619億元、年增63.5%；美國11月CPI年增3.7%，美股12/10費半-4.69%、ADR-5.03%（含除息）；雙條件1/2、維持看空、轉弱程度維持持平。"""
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
