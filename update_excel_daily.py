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

today_str = '2026-12-01'
tw_price = 'NT$2,280（11/30收，+100、+4.59%；開2,225（跳空+45）／高2,295／低2,205，實體55元的紅K；收回MA20 2,210.50（結束連10日在下）、守在MA5 2,197與MA10 2,146之上；2,170–2,230缺口完全回補並留下2,180–2,205向上缺口；MACD柱+23.75、KD黃金交叉延續（K 65.41／D 49.85）、RSI 52.02站上50；外資由賣轉買3,663張（結束連12日賣超）、投信買超1,292張、自營買超145張、三大合計+5,100張；放量上漲（字面與實質一致）；雙條件1/2、維持看空、轉弱程度維持緩和（進一步緩和））'
change_pct = '+4.59%（11/30收，相對大盤-0.02pp（精算-0.0212），轉為落後；加權+1,811.47點、+4.61%收41,119.55，全市場成交10,444.33億）；11/27為+1.63%'
nyse_price = 'US$365.37（11/30收盤；正常全日交易，+3.40%對11/27半日市收盤；費半+2.74%；ADR同日口徑溢價+5.60%（匯率32.946→half-up 32.95），前報同日口徑+6.78%；盤後約366.5（約+0.3%，7:59 PM EST））'
volume = '67,300（11/30收，+58.33%；為前報基準51,177張的1.32倍＝放量上漲，剔除11/24鎖漲停極小量的對照基準亦為放量上漲；新5日均量50,765張；2026年219日中由大到小第17）；11/27為42,505張'
news_summary = """11/30台積電跳空收2,280(+4.59%)、收回MA20、2,170–2,230缺口完全回補並留下2,180–2,205向上缺口、放量上漲、RSI站上50；外資由賣轉買3,663張結束連12日賣超、投信續買；漲幅略小於加權（超額-0.02pp）；外資台指期淨空再創窗口最大；P/C可比方向46.67%→60.44%；美股11/30費半+2.74%、ADR+3.40%（對11/27半日市）；據中央社引Politico黃仁勳國會約談改由外委會主導；維持看空、轉弱程度維持緩和（進一步緩和）。"""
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
