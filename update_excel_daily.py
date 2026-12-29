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

today_str = '2026-12-29'
tw_price = 'NT$2,120（12/28收，除息後第11個交易日；對12/24收盤2,120為平盤0.00%；開2,100、高2,135、低2,090，開低走高、實體20元紅K；守在MA10之上（第2日）、恰等於填息價2,120，仍在MA5、MA20、MA60、MA120之下；MACD柱+18.10（還原+18.40）正柱第5日、KD黃金交叉延續（K 63.24／D 57.83）、RSI 47.44在40–50；外資由買轉賣805張（門檻內）、投信買超919張（第2日）、自營買超75張（第10日）、三大合計+189張；字面與實質皆為量縮平盤＝觀望；雙條件1/2、維持看空、轉弱程度維持持平）'
change_pct = '0.00%（12/28收，平盤；相對大盤+0.45pp（精算+0.4461），相對強勢延續第2日；加權-169.68點、-0.45%收37,870.34，全市場成交5,467.16億）；12/24為+2.66%'
nyse_price = 'US$348.03（12/28收盤，-0.02%對12/24收盤；費半+0.84%；ADR同日口徑溢價+8.45%（匯率33.03），前報同日口徑+8.51%，大致持平；盤後約348.51（約+0.14%，12/28 7:57 PM EST））'
volume = '19,344（12/28收，+30.01%；為前報基準29,559張的0.65倍且收平盤＝字面量縮平盤（觀望），以留在窗口內四日均量23,360.75張衡量為0.83倍＝實質亦為量縮平盤，兩讀法一致；新5日均量22,557張；2026年238日中由大到小第218）；12/24為14,879張'
news_summary = """12/28加權下跌169.68點（-0.45%）收37,870.34，台積電收平盤2,120紅K，守在MA10之上（第2日）、恰等於填息價，仍在MA5、MA20、MA60、MA120之下，MACD正柱與KD黃金交叉延續；超額+0.45pp相對強勢延續；外資由買轉賣805張（全市場外資買超17.06億元、方向相反）、投信買超919張（第2日）、自營買超75張（第10日），三大合計+189張；外資台指期淨空收斂852口至98,632口；量19,344張，字面與實質皆為量縮平盤＝觀望；202612F4結算日P/C 44.20%只讀水位；本報無夜盤計分（偏強開16/20、收13/20），12/28夜盤+36為偏強新訊號、由12/30報告計分；美股12/28費半+0.84%、ADR-0.02%；中國外交部發言人毛宁12/28稱晶片出口管制法案若落地實施必將堅決反制（官網原文）；據中央社報導，新加坡總檢察署12/28控告Megaspeed 2項罪名；據經濟日報報導，傳出台積電先進製程明年再漲價約5%至10%，公司不評論；據中央社綜合外電報導，美軍12/28空襲古巴哈瓦那軍事設施，川普對後續行動前後說法不同；雙條件1/2、維持看空，轉弱程度維持持平。"""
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
