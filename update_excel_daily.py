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

today_str = '2026-12-04'
tw_price = 'NT$2,315（12/03收，+0.22%；開2,300／高2,330／低2,280，實體15元的紅K（上影15、下影20）；連2日上漲、收盤為11/13以來最高；守在MA5 2,273、MA10 2,192與MA20 2,216之上；2,180–2,205向上缺口未回補、無新缺口；MACD柱+53.62、KD黃金交叉延續（K 82.11／D 70.08）、RSI 54.30守在50；外資由買轉賣655張、投信賣超444張（第3日）、自營買超58張、三大合計-1,041張；量縮上漲＝跌深反彈（字面與實質一致）；雙條件1/2、維持看空、轉弱程度維持緩和、未再進一步緩和）'
change_pct = '+0.22%（12/03收；相對大盤-1.70pp（精算-1.7012），轉為落後；加權+791.08點、+1.92%收42,043.09，為11/13以來最高收盤，全市場成交7,834.12億）；12/02為+1.32%'
nyse_price = 'US$376.05（12/03收盤；正常全日交易，+1.47%對12/02收盤；費半+3.90%；ADR同日口徑溢價+7.05%（匯率32.946→half-up 32.95），前報同日口徑+5.86%；盤後約378（約+0.5%，7:59 PM EST））'
volume = '25,137（12/03收，-16.73%；為前報基準45,227張的0.56倍且上漲＝量縮上漲（跌深反彈），以留在窗口內四日均量45,061張衡量亦同；11/24以來最小量；新5日均量41,076張；2026年222日中由大到小第179）；12/02為30,189張'
news_summary = """12/03台積電收2,315（+0.22%），連2日上漲、收盤為11/13以來最高，惟加權+1.92%之日僅小漲、超額-1.70pp轉為落後；守在MA5／MA10／MA20之上、2,180–2,205向上缺口未回補；外資由買轉賣655張、投信賣超第3日、量縮至11/24以來最小；外資台指期淨空連2日收斂1,387口；12/02夜盤無訊號不計分、12/03夜盤+3無新訊號；12/03為W1結算後重建首日、P/C 71.83%只讀水位；美股12/03費半+3.90%、ADR+1.47%；據中央社報導，黃仁勳12/3參院聽證稿稱承認輝達晶片曾遭不當走私到中國；據中央社綜合外電，參院銀行委員會表決授權若盧特尼克缺席17日聽證即發傳票；川普12/4赴鳳凰城出席台積電第5期動土（結果由12/7報告反映）；維持看空、轉弱程度維持緩和、未再進一步緩和。"""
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
