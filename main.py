import pandas as pd
import pathlib
import matplotlib.pyplot as plt
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Image, Spacer
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont

pdfmetrics.registerFont(UnicodeCIDFont('HeiseiMin-W3'))

plt.rcParams['font.family'] = 'Yu Gothic'

file_path = pathlib.Path(__file__).parent / "sales_report_data"
file_path.mkdir(exist_ok=True)
output_path = pathlib.Path(__file__).parent / "result"
output_path.mkdir(exist_ok=True)

df_fukuoka = pd.read_excel(file_path / 'fukuoka_sales.xlsx')
df_osaka = pd.read_excel(file_path / 'osaka_sales.xlsx')
df_tokyo = pd.read_excel(file_path / 'tokyo_sales.xlsx')

df_all = pd.concat([df_fukuoka,df_osaka,df_tokyo],ignore_index=True)
df_all['日付'] = pd.to_datetime(df_all['日付'])
df_all['売上'] = df_all['単価']*df_all['数量']

local = df_all.groupby('支店')['売上'].sum().reset_index()
monthly = df_all.groupby(df_all['日付'].dt.strftime('%Y-%m'))['売上'].sum().reset_index()
item = df_all.groupby('商品')['売上'].sum().reset_index()

#Excel出力
with pd.ExcelWriter(output_path / 'result.xlsx') as writer:
    local.to_excel(writer,sheet_name='支店別の売上合計', index=False)
    item.to_excel(writer,sheet_name='商品別の売上合計', index=False)
    monthly.to_excel(writer,sheet_name='月別売上推移', index=False)

#グラフ作成
ax1 = local.plot.bar(x='支店', y='売上', rot=0)
ax1.set_ylabel('売上（百万円）')
plt.savefig(output_path / 'result_local.png')
ax2 = monthly.plot.line(x='日付', y='売上', rot=0)
ax2.set_ylabel('売上（百万円）')
plt.savefig(output_path /'result_monthly.png')

#PDF作成
pdf_path = str(output_path / 'sales_report.pdf')
doc = SimpleDocTemplate(pdf_path,pagesize=A4)
styles = getSampleStyleSheet()
elements = []

title_style = styles["Title"]
title_style.fontName = 'HeiseiMin-W3'
title = Paragraph("営業レポート（2025年1〜3月）", title_style)
elements.append(title)
elements.append(Spacer(1, 10))

elements.append(Image(output_path / "result_local.png", width=150*mm, height=90*mm))
elements.append(Image(output_path / "result_monthly.png", width=150*mm, height=90*mm))

doc.build(elements)