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

today_str = '2026-12-30'
tw_price = 'NT$2,140（12/29收，除息後第12個交易日；對12/28收盤2,120為+20元、+0.94%；開2,150、高2,155、低2,125，開高走低、實體10元黑K；收盤為12/22以來最高，收回MA5與MA20（僅高於MA20原始值2.75元）、守在MA10之上（第3日）與填息價2,120之上，仍在MA60、MA120之下；MACD柱+21.58（還原+21.72）正柱第6日、KD黃金交叉延續（K 67.16／D 60.94）、RSI 49.07在40–50；外資賣超654張（第2日，門檻內）、投信買超689張（第3日）、自營買超952張（第11日）、三大合計+987張；字面與實質皆為量縮上漲＝跌深反彈；雙條件1/2、維持看空、轉弱程度維持持平）'
change_pct = '+0.94%（12/29收，+20元；相對大盤-1.44pp（精算-1.4440），由相對強勢轉為落後；加權+904.10點、+2.39%收38,774.44，全市場成交5,451.98億）；12/28為0.00%'
nyse_price = 'US$342.59（12/29收盤，-1.56%對12/28收盤；費半-1.94%；ADR同日口徑溢價+5.75%（匯率33.03），前報同日口徑+8.45%，屬兩地時差；盤後約343.81（約+0.36%，12/29 7:59 PM EST））'
volume = '18,055（12/29收，-6.66%；為前報基準22,557張的0.80倍且收漲＝字面量縮上漲（跌深反彈），以留在窗口內四日均量20,986.25張衡量為0.86倍＝實質亦為量縮上漲，兩讀法一致；新5日均量20,400張；2026年239日中由大到小第224）；12/28為19,344張'
news_summary = """12/29加權上漲904.10點（+2.39%）收38,774.44，台積電收2,140（+0.94%）黑K，收盤為12/22以來最高，收回MA5與MA20、守在MA10（第3日）與填息價之上，仍在MA60、MA120之下，MACD正柱與KD黃金交叉延續；超額-1.44pp由相對強勢轉為落後；外資賣超654張（第2日；全市場外資買超224.44億元、方向相反）、投信買超689張（第3日）、自營買超952張（第11日），三大合計+987張；外資台指期淨空擴大3,362口至101,994口；量18,055張，字面與實質皆為量縮上漲＝跌深反彈；12/29非結算日、總未平倉增幅超出區間，P/C 63.76%只讀水位；12/28夜盤偏強訊號開、收皆兌現（偏強開17/21、收14/21），12/29夜盤+1無新訊號；美股12/29費半-1.94%、ADR-1.56%、美光-4.54%；據Fortune轉述The Commercial Times報導，台積電2027年資本支出將達800億美元（媒體傳聞、公司未證實）；據中央社報導，經濟部長龔明鑫稱晶片出口管制法案對台灣影響屬於中性；據中央社報導，集邦預期2027年第1季一般DRAM合約價季增收斂至3%至8%、NAND Flash季減3%至8%；據中央社轉引路透社報導，中國在一夜之間購買超過70萬公噸美國黃豆；雙條件1/2（收盤恰等於緩和門檻2,140、惟外資當日非買超）、維持看空，轉弱程度維持持平。"""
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
