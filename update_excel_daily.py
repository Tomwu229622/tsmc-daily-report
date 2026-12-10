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

today_str = '2026-12-10'
tw_price = 'NT$2,120（12/09收，-0.47%；開2,110／高2,135／低2,100，實體10元的紅K（上影15、下影10，收盤高於開盤但低於前收）；連4日下跌、收盤為11/23以來最低；收盤續位於全部五條均線之下，MA5跌破MA10與MA20；2,235–2,255向下缺口未回補、無新缺口；MACD柱+2.77、KD死亡交叉延續（K 33.72／D 52.83）、RSI 41.00；外資賣超3,792張（第5日，回到門檻內）、投信買超151張（結束連6日賣超）、自營買超110張、三大合計-3,531張；字面與實質皆為量縮下跌；雙條件1/2、維持看空、轉弱程度由加劇改判持平；12/10除息7元、參考價2,112.99）'
change_pct = '-0.47%（12/09收；相對大盤+0.41pp（精算+0.4119），恢復相對強勢；加權-343.52點、-0.88%收38,633.29，全市場成交5,667.31億）；12/08為-0.47%'
nyse_price = 'US$341.43（12/09收盤；正常全日交易，+1.12%對12/08收盤；費半+3.29%；FOMC升息1碼至4%–4.25%；ADR同日口徑溢價+6.36%（匯率33.016→half-up 33.02），前報同日口徑+4.56%；盤後約342.64（約+0.36%，7:59 PM EST）；ADR於12/10除息）'
volume = '30,236（12/09收，-22.73%；為前報基準31,625張的0.96倍且下跌＝字面量縮下跌（無量探底），以留在窗口內四日均量31,984.0張衡量為0.95倍＝實質亦為量縮下跌，兩讀法一致；12/04以來最小量；新5日均量31,634張；2026年226日中由大到小第150）；12/08為39,129張'
news_summary = """12/09台積電收2,120（-0.47%），開低後收小紅K、連4日下跌、收盤為11/23以來最低，收盤續位於全部五條均線之下、MA5跌破MA10與MA20，2,235–2,255向下缺口未回補，KD死亡交叉延續、MACD柱縮至+2.77；超額+0.41pp恢復相對強勢；外資賣超縮小至3,792張（第5日、回到門檻內）、投信轉買151張、自營續買，三大合計-3,531張；外資台指期淨空擴大378口（連2日）；字面與實質皆為量縮下跌；12/08夜盤-6不計分，12/09夜盤原始+36（除息調整+43）為偏強新訊號、由12/11報告對除息參考價2,112.99計分；W2結算日P/C 52.61%只讀水位；FOMC 12/9以12-0升息1碼至4%–4.25%；財政部11月出口927.3億美元、年增44.8%；美股12/09費半+3.29%、ADR+1.12%；12/10除息7元（參考價2,112.99）；雙條件1/2、維持看空、轉弱程度由加劇改判持平。"""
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
