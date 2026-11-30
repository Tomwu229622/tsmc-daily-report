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

today_str = '2026-11-30'
tw_price = 'NT$2,180（11/27收，+35、+1.63%；開2,145（平開）／高2,180／低2,135，收在最高的紅K、實體35元；收回MA10 2,139.50、守在MA5 2,147之上、MA5上穿MA10；2,170–2,230缺口開始回補（尚餘2,180–2,230）；MACD柱+3.27翻正、KD黃金交叉延續（K 50.42／D 42.06）、RSI 45.38；外資賣超8,710張（回到門檻內、較前日縮小9,424張）、投信買超912張、自營買超592張、三大合計-7,206張；量縮上漲（字面與實質一致）；雙條件1/2、維持看空、轉弱程度改判緩和）'
change_pct = '+1.63%（11/27收，相對大盤+1.23pp（精算+1.2326），恢復相對強勢；加權+156.27點、+0.40%收39,308.08，全市場成交6,946.61億）；11/26為-0.23%'
nyse_price = 'US$353.34（11/27收盤；感恩節翌日半日市13:00 ET收盤，+3.21%對11/25收盤；費半+4.69%；ADR同日口徑溢價+6.78%（匯率32.935→half-up 32.94），前報混合日期口徑+5.18%；收盤後延長時段約353（約-0.1%，4:57 PM EST）；半日市成交量偏低屬制度因素）'
volume = '42,505（11/27收，-7.38%；為前報基準60,312張的0.70倍＝量縮上漲，剔除11/24鎖漲停極小量的對照基準亦為量縮上漲；新5日均量51,177張；2026年218日中由大到小第72）；11/26為45,893張'
news_summary = """11/27台積電平開後收在最高2,180(+1.63%)、收回MA10且MA5上穿MA10、2,170–2,230缺口開始回補、MACD柱翻正、相對轉強；外資賣超8,710張回到門檻內、投信續買；量縮上漲；外資台指期淨空再創窗口最大；美股11/27半日市費半+4.69%、ADR+3.21%（對11/25）；據工商時報證交所專家會議稱達共識；主計總處上修2026年GDP成長至13.28%；維持看空、轉弱程度改判緩和。"""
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
