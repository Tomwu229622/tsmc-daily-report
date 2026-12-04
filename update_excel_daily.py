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

today_str = '2026-12-03'
tw_price = 'NT$2,310（12/02收，+1.32%；開2,340（跳空開高60）／高2,350／低2,280，開高走低、實體30元的黑K（上影10、下影30）；收盤為11/13以來最高；守在MA5 2,239、MA10 2,170.50與MA20 2,212.25之上，MA5上穿MA20；2,180–2,205向上缺口未回補、無新缺口；MACD柱+47.56、KD黃金交叉延續（K 77.77／D 64.06）、RSI 53.97守在50；外資由賣轉買6,172張、投信賣超347張（第2日）、自營賣超402張、三大合計+5,423張；量縮上漲＝跌深反彈（字面與實質一致）；雙條件1/2、維持看空、轉弱程度維持緩和並較前報進一步緩和）'
change_pct = '+1.32%（12/02收；相對大盤+2.01pp（精算+2.0092），恢復相對強勢；加權-288.03點、-0.69%收41,252.01，結束連4日上漲，全市場成交10,224.53億）；12/01為0.00%'
nyse_price = 'US$370.61（12/02收盤；正常全日交易，-2.04%對12/01收盤；費半-2.59%；ADR同日口徑溢價+5.86%（匯率32.991→half-up 32.99），前報同日口徑+9.32%；盤後約370（約-0.2%，7:59 PM EST））'
volume = '30,189（12/02收，-25.00%；為前報基準56,172張的0.54倍且上漲＝量縮上漲（跌深反彈），以留在窗口內四日均量48,987張衡量亦同；新5日均量45,227張；2026年221日中由大到小第149）；12/01為40,250張'
news_summary = """12/02台積電跳空開高2,340後走低收2,310（+1.32%），加權-0.69%而台積電逆勢上漲、超額+2.01pp恢復相對強勢；守在MA5／MA10／MA20之上、MA5上穿MA20、2,180–2,205向上缺口未回補；外資由賣轉買6,172張、外資台指期淨空收斂2,509口；惟收黑K、量縮上漲、投信賣超第2日；12/01夜盤偏強訊號開、收皆兌現（偏強紀錄10/14、8/14）；12/02為W1結算日、P/C 57.11%只讀水位；美股12/02費半-2.59%、ADR-2.04%；據中央社編譯路透，眾院外委會主席稱輝達法務長說詞多處與黃仁勳矛盾；據中央社，盧特尼克同意12/17閉門作證；維持看空、轉弱程度維持緩和並較前報進一步緩和。"""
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
