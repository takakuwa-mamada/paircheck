"""Static Excel workbooks with explicit text writes for all user input."""
import csv
import io
import xlsxwriter
from engine import extract, read_table, reconcile

TITLE = '#142F42'
TEAL = '#08766C'
AMBER = '#A84B11'
MONEY = '#,##0" 円";[Red]-#,##0" 円";0" 円"'
OPT = {'in_memory': True, 'strings_to_formulas': False, 'strings_to_urls': False}


def sample_files():
    names = ('青葉デザイン', '水辺書房', '灯台商会', '大空物流', '小路工房', '森の実食品',
             '東洋印刷', '朝日企画', '若草商店', '港文具', 'さくら製作所', '三日月工芸')
    amounts = (42000, 64000, 55000, 120000, 27500, 38400, 72000, 33000, 48600, 82500, 92400, 66000)
    out = io.BytesIO()
    book = xlsxwriter.Workbook(out, OPT)
    ws = book.add_worksheet('請求一覧')
    ws.set_column('A:C', 22)
    ws.freeze_panes(1, 0)
    ws.write_row(0, 0, ['請求番号','取引先','請求額'], book.add_format({'bg_color':TEAL,'font_color':'white','bold':1}))
    yen = book.add_format({'num_format': MONEY})
    receipts = io.StringIO(newline='')
    writer = csv.writer(receipts)
    writer.writerow(['照合ID', '振込名義', '入金額'])
    for n, (name, value) in enumerate(zip(names, amounts), 1):
        key = f'INV-{n:04d}'
        ws.write_row(n, 0, [key, name])
        ws.write_number(n, 2, value, yen)
        if n == 3:
            value -= 330
        if n == 5:
            value += 330
        if n == 7:
            key = 'INV-0070'
        if n == 8:
            key = 'ＩＮＶ－０００８'
        if n == 4:
            writer.writerow([key, name, '50,000'])
            value -= 50000
        writer.writerow([key, name, f'{value:,}'])
    ws.autofilter(0,0,len(names),2)
    book.close()
    return {'invoices.xlsx': out.getvalue(), 'receipts.csv': receipts.getvalue().encode('utf-8-sig')}


def sample_result(files):
    a = extract(read_table('invoices.xlsx', files['invoices.xlsx']), '請求番号','請求額','取引先')
    b = extract(read_table('receipts.csv', files['receipts.csv']), '照合ID','入金額','振込名義')
    return reconcile(a,b)


def report(data):
    out = io.BytesIO()
    book = xlsxwriter.Workbook(out, OPT)
    def fmt(**kwargs):
        return book.add_format({'font_name':'Yu Gothic','font_size':10,'valign':'vcenter',**kwargs})
    banner = fmt(bg_color=TITLE, font_color='white', font_size=15, bold=True, indent=1)
    sub = fmt(bg_color='#E5F4F2', font_color='#145D59', indent=1)
    head = fmt(bg_color=TEAL, font_color='white', bold=True, indent=1)
    flag = fmt(bg_color='#FFF2DF', font_color=AMBER, bold=True, indent=1)
    ok = fmt(bg_color='#E8F7EF', font_color=TEAL, bold=True, indent=1)
    body = [fmt(bg_color=bg, font_color=TITLE, indent=1, text_wrap=True)
            for bg in ('#FFFFFF','#F3F7FA')]
    yen = [fmt(bg_color=bg, font_color=TITLE, indent=1, num_format=MONEY, align='right')
           for bg in ('#FFFFFF','#F3F7FA')]

    def page(title, subtitle, headers, widths, rows, money=(), status=None, color=TEAL):
        sheet = book.add_worksheet(title)
        sheet.hide_gridlines(2)
        sheet.set_tab_color(color)
        sheet.set_landscape()
        sheet.fit_to_pages(1, 0)
        sheet.repeat_rows(0, 2)
        sheet.set_footer('&LPairCheck     /     &A&R&P   /   &N')
        for col, w in enumerate(widths):
            sheet.set_column(col, col, w)
        end = len(headers) - 1
        sheet.merge_range(0,0,0,end,'PairCheck    /    '+title,banner)
        sheet.merge_range(1,0,1,end,subtitle,sub)
        sheet.write_row(2,0,headers,head)
        for i, h in enumerate((38,28,26)):
            sheet.set_row(i,h)
        n = 0
        for n, values in enumerate(rows,1):
            sheet.set_row(n+2, 46 if status is not None else 32)
            for j, v in enumerate(values):
                style = (yen if j in money else body)[n%2]
                if j == status:
                    style = ok if v=='一致' else flag
                if isinstance(v,str):
                    sheet.write_string(n+2,j,v,style)
                elif v is None:
                    sheet.write_blank(n+2,j,None,style)
                else:
                    sheet.write_number(n+2,j,v,style)
        sheet.freeze_panes(3, 1)
        if n:
            sheet.autofilter(2,0,n+2,end)
        else:
            sheet.merge_range(3,0,3,end,'該当する明細はありません。',ok)
        return sheet

    items, count = data['items'], data['pending']
    summary = [
        ['請求一覧',data['counts'][0],data['totals'][0],f"金額不明 {data['invalid'][0]} 行。読めた金額のみ集計。"],
        ['入金明細',data['counts'][1],data['totals'][1],f"金額不明 {data['invalid'][1]} 行。読めた金額のみ集計。"],
        ['全体差額',None,data['gap'],'入金 − 請求。金額不明があれば差額は空欄。'],
        ['照合単位',len(items),None,'請求番号ごとに集約。番号の空欄は行ごとに独立。'],
        ['一致',len(items)-count,None,'同一番号の分割入金は合算。名義は参考情報。'],
        ['要確認',count,None,'「要確認」シートで元の行番号を確認。'],
    ]
    sheet = page('サマリー','件数と金額はファイル全体が対象です。差額がゼロでも、番号別の差異をご確認ください。',
                 ['区分','行数・件数','金額','集計の考え方'],[23,18,24,64],summary,(2,))
    sheet.write(8,0,'要確認',flag if count else ok)
    def lines(part):
        s = ', '.join(str(x['line']) for x in part[:20])
        return s + (' ほか（元データ参照）' if len(part)>20 else '')
    for name, subset in [('要確認', items[:count]),('全件',items)]:
        rows = ([x['key'], x['name'], x['reason'], x['a'], x['b'], x['diff'],
                 lines(x['inv']),lines(x['pay']),x['hint']] for x in subset)
        page(name, '差額は入金 − 請求。片側のみ・判定保留は差額を空欄にしています。行番号は見出しを1行目としたレコード番号です。',
             ['請求番号','取引先・名義','判定','請求額','入金額','差額','請求の行','入金の行','確認ポイント'],
             [20,26,23,22,22,22,16,16,58],rows,(3,4,5),2,AMBER if name=='要確認' else TEAL)
    for name, side in [('請求元データ','inv'),('入金元データ','pay')]:
        ordered = sorted(((r,x['reason']) for x in items for r in x[side]),key=lambda v:v[0]['line'])
        rows = ([r['line'],r['raw'],r['id'],r['name'],r['source'],r['value'],reason] for r,reason in ordered)
        page(name,'選択した列のみを表示しています。番号は前後空白を取り、Unicode NFKCで正規化しています。',
             ['元行','番号（原文）','照合番号','取引先・名義','金額（原文）','金額（円）','照合単位の判定'],
             [12,22,22,28,24,23,26],rows,(5,),6,TITLE)
    book.close()
    return out.getvalue()
