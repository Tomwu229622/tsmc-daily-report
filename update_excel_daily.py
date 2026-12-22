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

today_str = '2026-12-22'
tw_price = 'NT$2,195（12/21收，除息後第7個交易日；對12/18收盤2,125為+70、+3.29%；開2,160、高2,200、低2,145，實體35元紅K；連4日上漲、收盤為12/04以來最高；收回MA20＝布林中軌（結束連10日在下）、MA5重新站上MA10，仍在MA60、MA120之下；MACD柱+14.83（還原+15.93）翻正、KD黃金交叉延續（K 61.31／D 39.30）、RSI 52.28收回50；外資買超6,388張（第2日）、投信買超583張（轉買）、自營買超1,972張（第6日）、三大合計+8,943張；字面與實質皆為量縮上漲；雙條件1/2、維持看空、轉弱程度由持平改判緩和）'
change_pct = '+3.29%（12/21收，對12/18收盤2,125；相對大盤+0.48pp（精算+0.4757），相對強勢延續；加權+1,083.31點、+2.82%收39,520.69，全市場成交7,536.53億）；12/18為+1.67%'
nyse_price = 'US$358.04（12/21收盤；正常全日交易，+0.84%對12/18收盤；費半-0.67%；ADR同日口徑溢價+7.76%（匯率33.032→33.03），前報同日口徑+10.65%；盤後約355.00（約-0.85%，7:59 PM EST））'
volume = '28,842（12/21收，-46.93%；為前報基準38,964張的0.74倍且上漲＝字面量縮上漲（跌深反彈），以留在窗口內四日均量41,422.50張衡量為0.70倍＝實質亦為量縮上漲，兩讀法一致；新5日均量38,906張；2026年234日中由大到小第169）；12/18為54,350張'
news_summary = """12/21加權大漲1,083.31點（+2.82%），台積電收2,195（+70、+3.29%）紅K，連4日上漲、收盤為12/04以來最高，收回MA20＝布林中軌、MA5重新站上MA10，MACD柱翻正、KD黃金交叉第3日、RSI收回50，仍在MA60、MA120之下；超額+0.48pp相對強勢延續；外資買超6,388張（第2日）、投信轉買583張、自營買超1,972張（第6日），三大合計+8,943張；外資台指期淨空連5日擴大至107,488口；字面與實質皆為量縮上漲（跌深反彈）；12/18夜盤偏強訊號開、收皆兌現（偏強開15/19、收12/19），12/21夜盤+6無新訊號；F3後重建首日P/C由38.01%升至56.04%（可比方向）；美股12/21費半-0.67%、ADR+0.84%；據中央社綜合外電報導，美國眾議院12/21通過晶片出口管制法案、將送交川普簽署（引路透社）；據中央社報導，歐盟對MATCH Act表示遺憾；雙條件1/2、維持看空，轉弱程度由持平改判緩和。"""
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
