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

today_str = '2026-12-31'
tw_price = 'NT$2,175（12/30收，除息後第13個交易日；對12/29收盤2,140為+35元、+1.64%；開2,135、高2,180、低2,130，開低走高、實體40元紅K；連2日上漲、收盤為12/21以來最高，在MA5、MA10（第4日）、MA20（第2日）與填息價2,120之上，仍在MA60、MA120之下；MACD柱+27.82（還原+27.83）正柱第7日、KD黃金交叉延續（K 72.16／D 64.68）、RSI 51.88收回50之上；外資買超127張（由賣轉買）、投信買超275張（第4日）、自營買超1,219張（第12日）、三大合計+1,621張；字面與實質皆為量縮上漲＝跌深反彈；雙條件1/2、維持看空、轉弱程度由持平改判緩和）'
change_pct = '+1.64%（12/30收，+35元；相對大盤+0.86pp（精算+0.8580），由落後轉為相對強勢；加權+301.47點、+0.78%收39,075.91，全市場成交4,750.19億）；12/29為+0.94%'
nyse_price = 'US$341.38（12/30收盤，-0.35%對12/29收盤；費半-1.49%；ADR同日口徑溢價+3.75%（匯率33.05），前報同日口徑+5.75%，屬兩地時差；盤後約341.03（約-0.10%，12/30 7:59 PM EST））'
volume = '17,018（12/30收，-5.74%；為前報基準20,400張的0.83倍且收漲＝字面量縮上漲（跌深反彈），以留在窗口內四日均量19,573.75張衡量為0.87倍＝實質亦為量縮上漲，兩讀法一致；新5日均量19,063張；2026年240日中由大到小第226）；12/29為18,055張'
news_summary = """12/30加權上漲301.47點（+0.78%）收39,075.91，台積電收2,175（+1.64%）紅K，連2日上漲、收盤為12/21以來最高，在MA5、MA10、MA20與填息價之上，仍在MA60、MA120之下，MACD正柱與KD黃金交叉延續、RSI收回50之上；超額+0.86pp由落後轉為相對強勢；外資買超127張（由賣轉買；全市場外資賣超164.41億元、方向相反）、投信買超275張（第4日）、自營買超1,219張（第12日），三大合計+1,621張；外資台指期淨空擴大2,558口至104,552口；量17,018張，字面與實質皆為量縮上漲＝跌深反彈；12/30為202612W5結算日，P/C 45.84%只讀水位；12/30夜盤個股期較現貨-32，為偏弱新訊號，由2027/1/4報告計分；美股12/30費半-1.49%、ADR-0.35%、輝達-2.46%；聯準會12/8–9會議紀要（12/30公布）載，幾乎所有與會者認為後續再升息可能適當；據經濟日報綜合外電報導，勒索軟體集團The Gentlemen 12/28將台積電列入資料外洩名單，尚無入侵證據、公司未證實；BIS 12/30更正實體清單規則，相關限制不適用於Accton Technology Corporation；據中央社轉引路透社報導，2名知情人士稱Google預計明年在台積電等晶圓代工廠的產量將與輝達大致相當，台積電不評論；雙條件1/2、維持看空，轉弱程度由持平改判緩和（收盤≥2,130與外資當日買超皆成立）；2027/1/1台美休市，下一報為2027/1/4。"""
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
