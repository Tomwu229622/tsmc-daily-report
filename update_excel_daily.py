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

today_str = '2026-12-02'
tw_price = 'NT$2,280（12/01收，平盤0.00%；開2,270（低開10）／高2,335／低2,270，實體10元、上影55元的小紅K；守在MA5 2,207、MA10 2,157與MA20 2,209.75之上；2,180–2,205向上缺口未回補、無新缺口；MACD柱+36.53、KD黃金交叉延續（K 71.92／D 57.20）、RSI 52.02守在50；外資由買轉賣1,149張（門檻內）、投信賣超490張（結束連6日買超）、自營買超186張、三大合計-1,453張；平盤＝觀望（字面與實質一致）；雙條件1/2、維持看空、轉弱程度維持緩和（未再進一步緩和））'
change_pct = '0.00%（12/01收，平盤；相對大盤-1.02pp（精算-1.0226），延續落後第2日；加權+420.49點、+1.02%收41,540.04，全市場成交10,428.33億）；11/30為+4.59%'
nyse_price = 'US$378.32（12/01收盤；正常全日交易，+3.54%對11/30收盤；費半+4.71%；ADR同日口徑溢價+9.32%（匯率32.943→half-up 32.94），前報同日口徑+5.60%；盤後約378（約+0.0%，7:59 PM EST））'
volume = '40,250（12/01收，-40.19%；為前報基準50,765張的0.79倍且平盤＝觀望，剔除11/24鎖漲停極小量的對照基準亦同；新5日均量56,172張（已不含11/24）；2026年220日中由大到小第88）；11/30為67,300張'
news_summary = """12/01台積電盤中上攻2,335後回落收平盤2,280、守在MA5／MA10／MA20之上、2,180–2,205向上缺口未回補、MACD柱擴大；外資由買轉賣1,149張（門檻內）、投信結束連6日買超；加權+1.02%、超額-1.02pp延續落後；外資台指期淨空再創窗口最大；P/C可比方向60.44%→72.42%；美股12/01費半+4.71%、ADR+3.54%；12/01夜盤個股期較現貨+46（偏強新訊號，待12/3報告計分）；據中央社引CNBC黃仁勳書面聲明稱未轉運；維持看空、轉弱程度維持緩和（未再進一步緩和）。"""
change_color = '000000'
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
