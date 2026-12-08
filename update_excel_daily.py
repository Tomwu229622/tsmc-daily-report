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

today_str = '2026-12-08'
tw_price = 'NT$2,140（12/07收，-5.31%；開2,215／高2,235／低2,140，實體75元的黑K（上影20、無下影，收在最低）；連2日下跌、收盤為11/23以來最低；收盤位於全部五條均線之下：跌回MA10 2,229與MA20 2,217.50之下、續在MA5 2,261之下；2,180–2,205向上缺口完全回補、新向下缺口2,235–2,255；MACD柱+28.14、KD重新死亡交叉（K 64.78／D 70.29）、RSI 42.19跌破50；外資賣超3,972張（第3日）、投信賣超3,044張（第5日）、自營買超910張、三大合計-6,106張；字面量縮下跌、實質放量下跌（兩讀法不同）；雙條件1/2、維持看空、轉弱程度由持平改判加劇）'
change_pct = '-5.31%（12/07收；相對大盤-0.24pp（精算-0.2389），轉為落後；加權-2,077.18點、-5.07%收38,886.28，為11/25以來最低收盤，媒體稱史上收盤第4大跌點，全市場成交6,914.08億）；12/04為-2.38%'
nyse_price = 'US$340.80（12/07收盤；正常全日交易，-4.91%對12/04收盤；費半-3.96%；ADR同日口徑溢價+4.98%（匯率32.955→half-up 32.96），前報同日口徑+4.61%；盤後約342（約+0.35%，7:59 PM EST））'
volume = '34,632（12/07收，+19.26%；為前報基準38,383張的0.90倍且下跌＝字面量縮下跌（無量探底），以留在窗口內四日均量31,153.5張衡量為1.11倍＝實質放量下跌（賣壓延續），兩讀法不同；新5日均量31,849張；2026年224日中由大到小第115）；12/04為29,038張'
news_summary = """12/07台積電收2,140（-5.31%），跳空開低後收在最低、連2日下跌、收盤為11/23以來最低，收盤位於全部五條均線之下（跌破MA10、MA20與布林中軌），2,180–2,205向上缺口完全回補並形成2,235–2,255新向下缺口，KD重新死亡交叉、RSI跌破50；超額-0.24pp轉為落後；外資賣超縮小至3,972張、投信賣超擴大至3,044張（第5日）、自營轉買，三大合計-6,106張；外資台指期淨空連4日收斂6,608口；12/04夜盤偏弱訊號開、收皆兌現（22/25、18/25），12/07夜盤-10偏弱新訊號（由12/9報告計分）；P/C 57.90%→54.86%（重建首日三條件皆成立、可比方向）；美股12/07費半-3.96%、ADR-4.91%；據中央社報導，國會公布輝達法務長證詞、與黃仁勳說法矛盾，黃仁勳12/10赴眾院情報委閉門作證；維持看空、轉弱程度由持平改判加劇。"""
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
