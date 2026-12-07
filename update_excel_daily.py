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

today_str = '2026-12-07'
tw_price = 'NT$2,260（12/04收，-2.38%；開2,330／高2,335／低2,255，實體70元的黑K（上影5、下影5）；結束連2日上漲、收盤為11/27以來最低；跌回MA5 2,289之下、守在MA10 2,218與MA20 2,222.25之上；2,180–2,205向上缺口未回補、無新缺口；MACD柱+48.46、KD黃金交叉延續（K 78.98／D 73.04）、RSI 50.02守在50；外資賣超6,848張（第2日）、投信賣超336張（第4日）、自營賣超634張、三大合計-7,818張；量縮下跌＝無量探底（字面與實質一致）；雙條件1/2、維持看空、轉弱程度由緩和改判持平）'
change_pct = '-2.38%（12/04收；相對大盤+0.19pp（精算+0.1921），恢復相對強勢；加權-1,079.63點、-2.57%收40,963.46，為11/27以來最低收盤，全市場成交8,833.72億）；12/03為+0.22%'
nyse_price = 'US$358.41（12/04收盤；正常全日交易，-4.69%對12/03收盤；費半-6.40%；ADR同日口徑溢價+4.61%（匯率32.981→half-up 32.98），前報同日口徑+7.05%；盤後約352（約-1.8%，7:59 PM EST））'
volume = '29,038（12/04收，+15.52%；為前報基準41,076張的0.71倍且下跌＝量縮下跌（無量探底），以留在窗口內四日均量40,719張衡量亦同；新5日均量38,383張；2026年223日中由大到小第156）；12/03為25,137張'
news_summary = """12/04台積電收2,260（-2.38%），開高走低收黑K、結束連2日上漲、收盤為11/27以來最低，跌回MA5之下，惟守在MA10／MA20之上、2,180–2,205向上缺口未回補；超額+0.19pp恢復相對強勢；外資賣超擴大至6,848張、投信賣超第4日、自營轉賣，三大合計-7,818張；外資台指期淨空連3日收斂3,102口；12/03夜盤無訊號不計分、12/04夜盤-19偏弱新訊號（由12/8報告計分）；12/04為F1結算日、P/C 57.90%只讀水位；美股12/04費半-6.40%、ADR-4.69%；SEC原件顯示輝達延後提交季報、重估台灣受管制產品出貨；據中央社報導，川普12/4出席台積電亞利桑那動土稱總投資3650億美元，台積電公關稱在美投資總額2650億美元（兩說並陳）；維持看空、轉弱程度由緩和改判持平。"""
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
