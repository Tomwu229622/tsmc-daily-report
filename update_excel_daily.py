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

today_str = '2026-12-23'
tw_price = 'NT$2,145（12/22收，除息後第8個交易日；對12/21收盤2,195為-50、-2.28%；開2,165、高2,180、低2,135，實體20元黑K；結束連4日上漲；僅站上1日即跌回MA20＝布林中軌之下，仍在MA60、MA120之下，續在MA5、MA10之上；MACD柱+20.41（還原+21.29）正柱第2日、KD黃金交叉延續（K 66.57／D 48.39）、RSI 48.50跌回40–50；外資賣超6,569張（由買轉賣）、投信買超343張（第2日）、自營買超744張（第7日）、三大合計-5,482張；字面與實質皆為量縮下跌；雙條件1/2、維持看空、轉弱程度由緩和改判持平）'
change_pct = '-2.28%（12/22收，對12/21收盤2,195；相對大盤-0.12pp（精算-0.1190），轉為落後；加權-853.20點、-2.16%收38,667.49，全市場成交7,313.93億）；12/21為+3.29%'
nyse_price = 'US$347.09（12/22收盤；正常全日交易，-3.06%對12/21收盤；費半-4.57%；ADR同日口徑溢價+7.19%（匯率33.12），前報同日口徑+7.76%；盤後約347.25（約+0.05%，7:59 PM EST））'
volume = '23,705（12/22收，-17.81%；為前報基準38,906張的0.61倍且下跌＝字面量縮下跌（無量探底），以留在窗口內四日均量39,592.75張衡量為0.60倍＝實質亦為量縮下跌，兩讀法一致；新5日均量36,415張；2026年235日中由大到小第196）；12/21為28,842張'
news_summary = """12/22加權下跌853.20點（-2.16%），台積電收2,145（-50、-2.28%）黑K，結束連4日上漲，僅站上1日即跌回MA20＝布林中軌之下、RSI跌回40–50，續在MA60、MA120之下，仍在MA5、MA10之上，MACD正柱與KD黃金交叉延續；超額-0.12pp轉為落後；外資由買轉賣6,569張（門檻內）、投信買超343張（第2日）、自營買超744張（第7日），三大合計-5,482張；外資台指期淨空收斂至105,166口（結束連5日擴大）；字面與實質皆為量縮下跌（無量探底）；本報無夜盤計分（偏強開15/19、收12/19），12/22夜盤-5無新訊號；F3後第2日P/C由56.04%升至61.35%（可比方向）；美股12/22費半-4.57%、ADR-3.06%；據中央社綜合外電報導，晶片出口管制法案送抵白宮，同一報導引述華爾街日報，川普對是否簽署回說「再看看」；據中央社報導，中國商務部發言人揚言反制；據中央社報導，引經濟部公布資料，11月外銷訂單年增79.4%；雙條件1/2、維持看空，轉弱程度由緩和改判持平。"""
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
