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

today_str = '2026-12-21'
tw_price = 'NT$2,125（12/18收，除息後第6個交易日；對12/17收盤2,090為+35、+1.67%；開2,155、高2,165、低2,105，開高走低黑K；連3日上漲；完全回補2,035–2,110缺口、收盤2,125≥2,120完成填息；收回MA10、仍在MA20、MA60、MA120之下；MACD柱-4.00（還原-2.69）、KD黃金交叉延續（K 43.01／D 28.30）、RSI 46.90；外資買超6,480張（轉買）、投信賣超2,788張（轉賣）、自營買超881張（第5日）、三大合計+4,573張；字面與實質皆為放量上漲；本報補做、涵蓋12/15–12/18四日：12/15收2,000、12/16收2,020、12/17收2,090；雙條件1/2、維持看空、轉弱程度持平（字面讀法））'
change_pct = '+1.67%（12/18收，對12/17收盤2,090；相對大盤+1.23pp（精算+1.2300），恢復相對強勢；加權+170.15點、+0.44%收38,437.38，全市場成交10,597.04億）；四日逐日-2.44%、+1.00%、+3.47%、+1.67%，四日累計+3.66%（對12/14收盤2,050）'
nyse_price = 'US$355.06（12/18收盤；正常全日交易，-0.56%對12/17收盤；費半+0.14%；ADR同日口徑溢價+10.65%（匯率33.105→33.11），前報同日口徑+4.18%；四日累計+9.86%（對12/14收盤323.20）；盤後約357.00（約+0.55%，7:59 PM EST））'
volume = '54,350（12/18收，+59.66%；為前一日基準36,061張的1.51倍且上漲＝字面放量上漲（承接），以留在窗口內四日均量35,117.75張衡量為1.55倍＝實質亦為放量上漲，兩讀法一致；新5日均量38,964張；2026年233日中由大到小第31）；四日12/15 36,161、12/16 41,137、12/17 34,042張'
news_summary = """補做報：本報涵蓋12/15、12/16、12/17、12/18四個交易日（12/16、12/17、12/18三份日報未產製，12/21補做）。台積電12/15收2,000（-50、-2.44%，放量下跌、新向下缺口2,015–2,030），12/16收2,020（+1.00%）、12/17收2,090（+3.47%，新向上缺口2,025–2,060、KD黃金交叉）、12/18收2,125（+35、+1.67%），連3日上漲；四日累計+3.66%（加權+3.81%）；12/18完全回補2,035–2,110缺口、收盤填息、收回MA10，仍在MA20、MA60、MA120之下；外資12/18轉買6,480張（四日合計-7,087張），自營連5日買超；12/18超額+1.23pp；外資台指期淨空連4日擴大至104,631口；夜盤偏強開14/18、收11/18，偏弱開26/29、收21/29，12/18夜盤+60偏強新訊號；台積電宣布德州設先進晶圓廠（據中央社：2奈米、資本支出約226億美元）；央行升息半碼；美股四日費半+14.72%、ADR+9.86%；雙條件四日皆1/2、維持看空，轉弱程度12/15加劇、其後持平（12/18依字面判持平，當日買超讀法為緩和）。"""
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
