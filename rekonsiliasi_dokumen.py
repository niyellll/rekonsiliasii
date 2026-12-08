from collections import defaultdict
from decimal import Decimal
import argparse
from pathlib import Path
import re

import openpyxl
import xlsxwriter
from rekonsiliasi import YEARS, document_year, normalize

parser = argparse.ArgumentParser(description='Rekonsiliasi PR dan SRV berdasarkan rujukan faktur dan nama produk.')
parser.add_argument('template', type=Path, help='Workbook input dengan tab PR dan SRV')
parser.add_argument('report_srv', type=Path, help='Report SRV dengan tab tahunan 2023–2025')
parser.add_argument('rekap_pr', type=Path, help='Rekap PR dengan tab PR 2022-2025 dan kolom remark')
parser.add_argument('referensi_srv', type=Path, help='Workbook detail retur untuk faktur SRV yang belum ada di report')
parser.add_argument('output_dir', type=Path, help='Folder tujuan untuk template kosong dan hasil')
args = parser.parse_args()
root = args.output_dir
root.mkdir(parents=True, exist_ok=True)
source = openpyxl.load_workbook(args.template, read_only=True, data_only=True)
report = openpyxl.load_workbook(args.report_srv, read_only=True, data_only=True)
headers = {side: list(next(source[side].values))[:width] for side,width in [('PR',5),('SRV',8)]}
detail = defaultdict(list)
rejected = []
group = defaultdict(lambda: defaultdict(list))

for side, sheets, cols in [
    ('PR', [source['PR']], (1,2,3,4)),
    ('SRV', [source['SRV'], *[report[str(y)] for y in range(2023, 2026)]], (2,5,6,7)),
]:
    dt, product, qty, price = cols
    for sheet in sheets:
        for line, raw in enumerate(sheet.values, 1):
            row = raw[:len(headers[side])]
            if line == 1 or not (row[0] or row[product]):
                continue
            year = document_year(row[dt])
            reason = None
            if not isinstance(row[product], str) or not normalize(row[product]) or not all(isinstance(row[i], (int,float)) for i in (qty,price)):
                reason = 'Produk, QTY, atau Price tidak valid'
            elif year not in YEARS:
                reason = 'Di luar 2022–2025' if year else 'Tanggal tidak valid'
            if reason:
                rejected.append((side,sheet.title,line,row[0],row[dt],row[product],row[qty],row[price],reason))
                continue
            detail[side].append(row)
            group[year,normalize(row[product])][side].append((row[product],Decimal(str(row[qty])),Decimal(str(row[price]))))

pr_original = openpyxl.load_workbook(args.rekap_pr, read_only=True, data_only=True)
references = defaultdict(set)
ref_pattern = re.compile(r'(?<![A-Z0-9])SR-[A-Z]{2,5}/[0-9]{2}/[0-9]{2}/[0-9]{5}(?![0-9])', re.I)
for row in list(pr_original['PR 2022-2025'].values)[1:]:
    invoice, remark = row[1], row[3]
    if invoice and isinstance(remark, str):
        references[str(invoice).strip().upper()].update(m.group().upper() for m in ref_pattern.finditer(remark))
for row in source['PR'].iter_rows(min_row=2, min_col=1, max_col=6, values_only=True):
    if row[0] and isinstance(row[5], str):
        references[str(row[0]).strip().upper()].update(m.group().upper() for m in ref_pattern.finditer(row[5]))
pr_links = {doc: refs for doc, refs in references.items() if refs}
srv_links = defaultdict(set)
for doc, refs in pr_links.items():
    for ref in refs:
        srv_links[ref].add(doc)

# Restore referenced SRV documents absent from the principal's detail, keeping provenance.
known_srv = {str(row[0]).upper() for row in detail['SRV']}
supplemental = {}
reference_book = openpyxl.load_workbook(args.referensi_srv, read_only=True, data_only=True)
for sheet in reference_book:
    if not sheet.title.startswith('Rincian Detail Retur'):
        continue
    for line, row in enumerate(sheet.values, 1):
        ref = str(row[1]).strip().upper()
        if ref in srv_links and ref not in known_srv and isinstance(row[6], str) and document_year(row[3]) in YEARS and all(isinstance(v, (int,float)) for v in row[7:9]):
            restored = row[1:9]
            detail['SRV'].append(restored)
            supplemental[ref] = sheet.title
            group[document_year(row[3]),normalize(row[6])]['SRV'].append((row[6],Decimal(str(row[7])),Decimal(str(row[8]))))

linked = defaultdict(lambda: defaultdict(list))
for side, document_col, product_col, qty_col, price_col in [('PR',0,2,3,4),('SRV',0,5,6,7)]:
    for row in detail[side]:
        doc = str(row[document_col]).strip().upper()
        refs = pr_links.get(doc, ()) if side=='PR' else [doc] if doc in srv_links else ()
        if side=='PR' and len(refs)>1:
            rejected.append((side,'PR',None,doc,row[1],row[2],row[3],row[4],'Lebih dari satu No SRV pada dokumen PR'))
            continue
        for ref in refs:
            linked[ref,normalize(row[product_col])][side].append(row)

def setup(book, name, columns, widths):
    ws = book.add_worksheet(name)
    head = book.add_format({'bg_color':'#382962','font_color':'white','bold':True,'valign':'vcenter','text_wrap':True})
    ws.write_row(0,0,columns,head)
    ws.set_row(0,31)
    ws.freeze_panes(1,0)
    ws.hide_gridlines(2)
    ws.set_tab_color('#755ADF')
    for i,w in enumerate(widths):
        ws.set_column(i,i,w)
    return ws

def details(book, filled):
    for side, widths in [('PR',[22,16,61,14,20]),('SRV',[25,35,16,25,30,61,14,20])]:
        labels = ['No SRV (jika ada)'] if side=='PR' else ['No PR terkait', 'Sumber detail']
        ws = setup(book,side,[*headers[side],*labels],[*widths,26,*([37] if side=='SRV' else [])])
        rows = detail[side] if filled else []
        for i,row in enumerate(rows,1):
            doc = str(row[0]).strip().upper()
            if side=='PR':
                extra = [' | '.join(sorted(pr_links.get(doc, ())))]
            else:
                extra = [' | '.join(sorted(srv_links.get(doc, ()))), 'BELUM ADA NRP' if doc in supplemental else 'Template SRV' if document_year(row[2])==2022 else 'Report SRV']
            ws.write_row(i,0,[*row,*extra])
        ws.autofilter(0,0,len(rows),len(widths)+len(labels)-1)

options = {'strings_to_formulas':False,'strings_to_urls':False,'default_date_format':'dd/mm/yyyy'}
with xlsxwriter.Workbook(root/'Template_Input_SRV_PR.xlsx',options) as book:
    details(book,False)

with xlsxwriter.Workbook(root/'Hasil_Subtotal_SRV_PR_2022-2025.xlsx',options) as book:
    currency=book.add_format({'num_format':'"Rp" #,##0.00;[Red]("Rp" #,##0.00);"-"'})
    alert=book.add_format({'bg_color':'#FFF1D8','font_color':'#75471D'})
    matched=book.add_format({'bg_color':'#E2F5ED','font_color':'#176B50'})
    overview=setup(book,'Ringkasan',['Tahun','Nama di kedua sumber','Harga sama seluruhnya','Daftar harga berbeda','Hanya SRV','Hanya PR','Nilai SRV','Nilai PR','Selisih PR - SRV','Nilai SRV nama sama','Nilai PR nama sama','Selisih nama sama'],[12,20,20,21,14,14,23,23,23,23,23,23])
    doc_ws=setup(book,'Rekon per No SRV',['No SRV','No PR terkait','No PR untuk barang ini','Produk SRV','Produk PR','QTY SRV','QTY PR','Subtotal SRV','Subtotal PR','Selisih PR - SRV','Status'],[24,54,42,52,52,14,14,23,23,23,25])
    for i,((ref,name),sides) in enumerate(sorted(linked.items()),1):
        a,b = (sides.get(side,[]) for side in ('SRV','PR'))
        aq,bq = sum(r[6] for r in a),sum(r[3] for r in b)
        av=sum(Decimal(str(r[6]))*Decimal(str(r[7])) for r in a)
        bv=sum(Decimal(str(r[3]))*Decimal(str(r[4])) for r in b)
        status='Nama cocok' if a and b else 'Hanya SRV' if a else 'Hanya PR'
        doc_ws.write_row(i,0,[ref,' | '.join(sorted(srv_links[ref])),' | '.join(sorted({str(r[0]) for r in b})),
                              ' | '.join(sorted({r[5] for r in a})),' | '.join(sorted({r[2] for r in b})),aq,bq])
        doc_ws.write_number(i,7,float(av),currency)
        doc_ws.write_number(i,8,float(bv),currency)
        doc_ws.write_formula(i,9,f'=I{i+1}-H{i+1}',currency,float(bv-av))
        doc_ws.write(i,10,status,matched if a and b else alert)
    doc_ws.autofilter(0,0,len(linked),10)
    doc_ws.freeze_panes(1,2)
    result=setup(book,'Subtotal Produk',['Tahun','Nama normalisasi','Produk SRV','Produk PR','Harga SRV','Harga PR','QTY SRV','QTY PR','Subtotal SRV','Subtotal PR','Selisih PR - SRV','Status'],[12,55,56,56,29,29,14,14,23,23,23,27])
    yearly={y:[0]*11 for y in YEARS}
    for i,((year,name),sides) in enumerate(sorted(group.items(),key=lambda item:(item[0][0],len(item[1])!=2,item[0][1])),1):
        a,b=(sides.get(side,[]) for side in ('SRV','PR'))
        pa,pb=({r[2] for r in side} for side in (a,b))
        qa,qb=(sum(r[1] for r in side) for side in (a,b))
        va,vb=(sum(q*p for _,q,p in side) for side in (a,b))
        both=bool(a and b)
        status=('Harga sama' if len(pa)==1 else 'Daftar harga sama') if both and pa==pb else 'Harga berbeda' if both else 'Hanya SRV' if a else 'Hanya PR'
        result.write_row(i,0,[year,name,*[' | '.join(sorted({r[0] for r in side})) for side in (a,b)],*[' | '.join(format(p,'f') for p in sorted(prices)) for prices in (pa,pb)],float(qa),float(qb)])
        result.write_number(i,8,float(va),currency)
        result.write_number(i,9,float(vb),currency)
        result.write_formula(i,10,f'=J{i+1}-I{i+1}',currency,float(vb-va))
        result.write(i,11,status,matched if both and pa==pb else alert if both else None)
        totals=yearly[year]
        fields=(int(both),int(both and pa==pb),int(both and pa!=pb),int(bool(a and not b)),int(bool(b and not a)),va,vb,vb-va,va if both else 0,vb if both else 0,(vb-va) if both else 0)
        for j,n in enumerate(fields):
            totals[j]+=n
    result.autofilter(0,0,len(group),11)
    result.freeze_panes(1,2)
    for i,(year,totals) in enumerate(yearly.items(),1):
        overview.write_row(i,0,[year,*totals[:5]])
        for j,val in enumerate(totals[5:],6):
            overview.write_number(i,j,float(val),currency)
        print(year,totals[:5])
    overview.autofilter(0,0,len(YEARS),11)
    details(book,True)
    audit=setup(book,'Pengecualian',['Sumber','Sheet','Baris','Dokumen','Tanggal','Produk','QTY','Price','Alasan'],[13,16,12,23,16,57,13,17,30])
    for i,row in enumerate(rejected,1):
        audit.write_row(i,0,row)
    audit.autofilter(0,0,len(rejected),8)
    method=setup(book,'Petunjuk',['Cara membaca hasil'],[115])
    for i,line in enumerate([
        'PR mengikuti tab PR unggahan. SRV 2022 mengikuti tab SRV unggahan. SRV 2023–2025 diambil dari report SRV asli.',
        'Rekon per No SRV memakai rujukan di kolom remark PR. Semua nomor PR terkait ditampilkan pada baris SRV.',
        'Subtotal per nomor SRV memakai nama normalisasi. Data tanpa rujukan dokumen tetap tersedia pada Subtotal Produk.',
        'Detail SRV yang dirujuk tetapi tidak tersedia di report asli diambil dari BELUM ADA NRP. Sumber dicatat di tab SRV.',
        'Periode memakai tanggal dokumen. Nama produk dicocokkan setelah kapital, tanda baca, dan gramasi diabaikan.',
        'Subtotal setiap sumber adalah penjumlahan QTY × Price per baris. Harga berbeda ditandai dan tetap ditampilkan berdampingan.',
        'Angka varian dipertahankan. Selisih = PR dikurangi SRV. Grup hanya satu sumber ditampilkan untuk pemeriksaan.',
    ],1):
        method.write(i,0,line)
print('Dokumen PR dengan rujukan:',len(pr_links),'Tambahan dokumen SRV:',len(supplemental),'Grup dokumen:',len(linked))
print({side:len(rows) for side,rows in detail.items()},len(rejected))
