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

today_str = '2026-12-09'
tw_price = 'NT$2,130（12/08收，-0.47%；開2,125／高2,150／低2,105，實體5元的紅K（上影20、下影20，收盤高於開盤但低於前收）；連3日下跌、收盤為11/23以來最低；收盤續位於全部五條均線之下：續在MA5 2,231、MA10 2,219與MA20 2,209.75之下；2,235–2,255向下缺口未回補、無新缺口；MACD柱+13.35、KD死亡交叉延續（K 46.59／D 62.39）、RSI 41.61；外資賣超11,325張（第4日，重回門檻之外）、投信賣超184張（第6日）、自營買超911張、三大合計-10,598張；字面與實質皆為放量下跌；雙條件0/2、維持看空、轉弱程度維持加劇）'
change_pct = '-0.47%（12/08收；相對大盤-0.70pp（精算-0.7001），延續落後第2日；加權+90.53點、+0.23%收38,976.81，結束連2日下跌，全市場成交6,299.35億）；12/07為-5.31%'
nyse_price = 'US$337.64（12/08收盤；正常全日交易，-0.93%對12/07收盤；費半-0.65%；ADR同日口徑溢價+4.56%（匯率32.979→half-up 32.98），前報同日口徑+4.98%；盤後約337（約-0.19%，7:59 PM EST））'
volume = '39,129（12/08收，+12.99%；為前報基準31,849張的1.23倍且下跌＝字面放量下跌（賣壓延續），以留在窗口內四日均量29,749.0張衡量為1.32倍＝實質亦為放量下跌，兩讀法一致；12/01以來最大量；新5日均量31,625張；2026年225日中由大到小第93）；12/07為34,632張'
news_summary = """12/08台積電收2,130（-0.47%），開低後收小紅K、連3日下跌、收盤為11/23以來最低，收盤續位於全部五條均線之下，2,235–2,255向下缺口未回補，KD死亡交叉延續、MACD柱縮至+13.35；超額-0.70pp延續落後；外資賣超擴大至11,325張（第4日、重回門檻之外）、投信賣超縮小至184張、自營續買，三大合計-10,598張；外資台指期淨空擴大107口、結束連4日收斂；字面與實質皆為放量下跌；12/07夜盤偏弱訊號開、收皆兌現（23/26、19/26），12/08夜盤-6無新訊號；P/C 54.86%→50.57%（三條件皆成立、可比方向）；美股12/08費半-0.65%、ADR-0.93%；據中央社綜合外電報導，美國司法部12/8起訴涉與Megaspeed合作轉運輝達晶片伺服器的中國籍商人；TipRanks均值連兩日563.75、正式替換570.00；雙條件0/2、維持看空、轉弱程度維持加劇。"""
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
