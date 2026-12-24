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

today_str = '2026-12-24'
tw_price = 'NT$2,065（12/23收，除息後第9個交易日；對12/22收盤2,145為-80、-3.73%；開2,125、高2,135、低2,060，實體60元黑K；連2日下跌、收盤為12/16以來最低；跌破MA5、MA10，五條均線全數失守，跌回填息價2,120之下；MACD柱+13.51（還原+14.18）正柱第3日、KD黃金交叉延續（K 58.96／D 51.91）、RSI 43.12在40–50；外資賣超3,410張（第2日、門檻內）、投信賣超66張、自營買超437張（第8日）、三大合計-3,039張；字面與實質皆為量縮下跌；雙條件1/2、維持看空、轉弱程度維持持平）'
change_pct = '-3.73%（12/23收，對12/22收盤2,145；相對大盤-0.12pp（精算-0.1184），落後第2日；加權-1,396.36點、-3.61%收37,271.13，全市場成交7,329.87億）；12/22為-2.28%'
nyse_price = 'US$349.85（12/23收盤；正常全日交易，+0.80%對12/22收盤；費半+1.75%；ADR同日口徑溢價+12.16%（匯率33.10），前報同日口徑+7.19%，屬兩地時差；盤後約348.08（約-0.51%，7:59 PM EST））'
volume = '26,017（12/23收，+9.75%；為前報基準36,415張的0.71倍且下跌＝字面量縮下跌（無量探底），以留在窗口內四日均量35,234.75張衡量為0.74倍＝實質亦為量縮下跌，兩讀法一致；新5日均量33,391張；2026年236日中由大到小第186）；12/22為23,705張'
news_summary = """12/23加權下跌1,396.36點（-3.61%），台積電收2,065（-80、-3.73%）黑K，連2日下跌，跌破MA5、MA10、五條均線全數失守並跌回填息價2,120之下，12/17向上缺口2,025–2,060上緣恰觸及未回補，MACD正柱與KD黃金交叉延續；超額-0.12pp落後第2日；外資賣超3,410張（門檻內；全市場外資買超104.37億元、方向相反）、投信賣超66張、自營買超437張（第8日），三大合計-3,039張；外資台指期淨空收斂至98,603口（連2日）；字面與實質皆為量縮下跌（無量探底）；202612W4結算日P/C 45.46%只讀水位；本報無夜盤計分（偏強開15/19、收12/19），12/23夜盤+62偏強新訊號；美股12/23費半+1.75%、ADR+0.80%；美國11月PCE年增3.8%、Q3 GDP三估4.3%（BEA）；據中央社綜合外電報導，川普傳簡訊給華爾街日報稱晶片出口管制法案很可能引發大規模貿易戰；據中央社綜合外電報導，路透社引述知情人士報導中國考慮擴大稀土出口限制；據中央社報導，美中貿易休戰延長至2027年7月10日；台積電公告發行綠債69億元（重大訊息）；雙條件1/2、維持看空，轉弱程度維持持平。"""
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
