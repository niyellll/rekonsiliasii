"""Rekonsiliasi detail SRV dan PR untuk 2022–2025."""
import argparse
from collections import defaultdict
from datetime import date, datetime
from difflib import SequenceMatcher
from pathlib import Path
import re
import unicodedata

from openpyxl import load_workbook
import xlsxwriter
from xlsxwriter.utility import xl_rowcol_to_cell

YEARS = range(2022, 2026)
WEIGHT = re.compile(r'(?<!\d)\d+(?:[.,]\d+)?\s*(?:kg|gr(?:am)?|g|mg|ml|ltr|liter|l|oz)\b')
NUMBER = re.compile(r'\d+(?:\.\d+)*')


def normalize(name):
    name = unicodedata.normalize('NFKC', name).casefold()
    name = WEIGHT.sub(' ', name)
    name = re.sub(r'[^\w.]|(?<!\d)\.|\.(?!\d)', ' ', name)
    return ' '.join(name.split())


def document_year(value):
    if isinstance(value, date):
        return value.year
    for pattern in ('%d-%b-%y', '%d-%b-%Y', '%d/%m/%Y', '%Y-%m-%d'):
        try:
            return datetime.strptime(str(value).strip(), pattern).year
        except ValueError:
            continue
    return None


def read_source(path, source):
    wb = load_workbook(path, read_only=True, data_only=True)
    groups = defaultdict(list)
    details = []
    exceptions = []
    sheets = [str(year) for year in YEARS] if source == 'SRV' else ['PR 2022-2025']
    headers = None
    for sheet in sheets:
        rows = wb[sheet].values
        header = [str(v or '').strip() for v in next(rows)]
        cols = {v.casefold(): i for i, v in enumerate(header)}
        name, qty, price, dated = [cols[v] for v in (
            ('product', 'qty', 'price', 'date faktur') if source == 'SRV'
            else ('itemname', 'qty', 'price', 'tanggal'))]
        headers = header[:price + 1]
        if source == 'SRV':
            headers[0] = 'No Faktur'
        for line, raw in enumerate(rows, 2):
            values = raw[:price + 1]
            if not any(values):
                continue
            if not values[0] and not values[name]:
                continue
            year = document_year(values[dated])
            product, quantity, unit_price = values[name], values[qty], values[price]
            if not isinstance(product, str) or not normalize(product) or not isinstance(quantity, (int, float)) or not isinstance(unit_price, (int, float)):
                reason = 'Nama, QTY, atau Price tidak valid'
            elif year not in YEARS:
                reason = 'Di luar periode' if year else 'Tanggal tidak valid'
            else:
                key = (year, unit_price, normalize(product))
                entry = (sheet, line, values, product.strip(), quantity, unit_price, year, key)
                groups[key].append(entry)
                details.append(entry)
                continue
            exceptions.append((source, sheet, line, str(values[0] or ''), values[dated], product, quantity, unit_price, reason))
    wb.close()
    return headers, groups, details, exceptions


def fuzzy_candidates(left, right):
    buckets = defaultdict(list)
    for key in right:
        year, price, name = key
        buckets[year, price, tuple(NUMBER.findall(name))].append(key)
    options = {}
    for key in left:
        year, price, name = key
        matches = []
        for candidate in buckets[year, price, tuple(NUMBER.findall(name))]:
            other = candidate[2]
            score = SequenceMatcher(None, name, other, autojunk=False).ratio()
            if score >= .90:
                matches.append((score, candidate))
        if matches:
            options[key] = sorted(matches, reverse=True)
    return options


def pair_groups(srv, pr):
    exact = srv.keys() & pr.keys()
    left, right = srv.keys() - exact, pr.keys() - exact
    forward, reverse = fuzzy_candidates(left, right), fuzzy_candidates(right, left)

    def clear(options):
        return len(options) == 1 or options[0][0] - options[1][0] >= .04

    pairs = [(key, key, 'Cocok', 1, '') for key in exact]
    taken_left, taken_right = set(), set()
    for key, options in forward.items():
        score, other = options[0]
        back = reverse[other]
        # Require a unique mutual best candidate and protect short variant tokens.
        differing = set(key[2].split()) ^ set(other[2].split())
        if clear(options) and clear(back) and back[0][1] == key and score >= .94 and not any(len(token) <= 2 for token in differing):
            pairs.append((key, other, 'Nama mirip', score, ''))
            taken_left.add(key)
            taken_right.add(other)
    for keys, candidates, side in [(left - taken_left, forward, 'SRV'), (right - taken_right, reverse, 'PR')]:
        for key in keys:
            options = candidates.get(key, [])
            note = ' | '.join(f'{other[2]} ({score:.0%})' for score, other in options[:4])
            status = f'Perlu cek {side}' if options else f'Hanya {side}'
            pairs.append((key if side == 'SRV' else None, key if side == 'PR' else None, status, None, note))
    return sorted(pairs, key=lambda row: ((row[0] or row[1])[0], row[2], (row[0] or row[1])[2], (row[0] or row[1])[1]))


def summarize(entries):
    return (' | '.join(sorted({entry[3] for entry in entries})),
            sum(entry[4] for entry in entries))


def build(srv_path, pr_path, output):
    sh, srv, sd, se = read_source(srv_path, 'SRV')
    ph, pr, pd, pe = read_source(pr_path, 'PR')
    pairs = pair_groups(srv, pr)
    with xlsxwriter.Workbook(output, {'strings_to_formulas': False, 'strings_to_urls': False, 'default_date_format': 'dd/mm/yyyy'}) as wb:
        header = wb.add_format({'bold': True, 'bg_color': '#34265E', 'font_color': 'white', 'text_wrap': True, 'valign': 'vcenter'})
        amount = wb.add_format({'num_format': '"Rp" #,##0.00;[Red]("Rp" #,##0.00);"Rp" 0.00'})
        quantity = wb.add_format({'num_format': '#,##0.####;[Red](#,##0.####);0'})
        stripe = wb.add_format({'bg_color': '#F5F2FC'})
        alert = wb.add_format({'bg_color': '#FDEBEF', 'font_color': '#9B2346'})
        statuses = {
            'Cocok': wb.add_format({'bg_color': '#D9F3EB', 'font_color': '#125948'}),
            'Nama mirip': wb.add_format({'bg_color': '#DFEAFF', 'font_color': '#244980'}),
            'Hanya SRV': wb.add_format({'bg_color': '#EEE7FD', 'font_color': '#4D347F'}),
            'Hanya PR': wb.add_format({'bg_color': '#FFF0D9', 'font_color': '#794B14'}),
        }
        percent = wb.add_format({'num_format': '0%'})

        def sheet(name, headings, widths):
            ws = wb.add_worksheet(name)
            ws.write_row(0, 0, headings, header)
            ws.set_row(0, 33)
            ws.hide_gridlines(2)
            ws.set_zoom(90)
            ws.set_tab_color('#7761D9')
            for col, width in enumerate(widths):
                ws.set_column(col, col, width)
            ws.freeze_panes(1, 0)
            return ws

        def bands(ws, last_row, ranges):
            if last_row:
                for first, last in ranges:
                    ws.conditional_format(1, first, last_row, last, {
                        'type': 'formula', 'criteria': '=MOD(ROW(),2)=0', 'format': stripe,
                    })

        summary = sheet('Ringkasan', ['Tahun', 'Grup cocok', 'Grup SRV sendiri', 'Grup PR sendiri', 'QTY SRV', 'QTY PR', 'Nilai SRV', 'Nilai PR', 'Selisih PR - SRV', 'Nilai SRV cocok', 'Nilai PR cocok', 'Selisih cocok'], [12, 16, 18, 18, 14, 14, 21, 21, 22, 21, 21, 21])
        summary.set_zoom(100)
        summary.set_column('E:F', 15, quantity)
        summary.set_column('G:L', 23, amount)
        ids = {'SRV': {}, 'PR': {}}
        for idx, year in enumerate(YEARS, 1):
            ws = sheet(str(year), ['ID Grup', 'Status', 'Produk SRV', 'Produk PR', 'Price', 'QTY SRV', 'QTY PR', 'Subtotal SRV', 'Subtotal PR', 'Selisih QTY PR - SRV', 'Selisih nilai PR - SRV', 'Kemiripan', 'Kandidat untuk ditinjau'], [15, 19, 56, 56, 15, 13, 13, 20, 20, 17, 20, 14, 62])
            ws.freeze_panes(1, 2)
            ws.set_column('E:E', 20, amount)
            ws.set_column('F:G', 14, quantity)
            ws.set_column('H:I', 22, amount)
            ws.set_column('K:K', 23, amount)
            count = [0, 0, 0]
            sq = pq = sv = pv = matched_s = matched_p = 0
            selected = [pair for pair in pairs if (pair[0] or pair[1])[0] == year]
            for row, (left, right, status, score, note) in enumerate(selected, 1):
                group_id = f'{year}-{row:04}'
                price = (left or right)[1]
                ln, lq = summarize(srv.get(left, ()))
                rn, rq = summarize(pr.get(right, ()))
                for side, key in [('SRV', left), ('PR', right)]:
                    if key:
                        ids[side][key] = group_id
                ws.write_row(row, 0, [group_id, status, ln, rn, price, lq, rq])
                ws.write(row, 1, status, statuses.get(status, alert))
                r = row + 1
                for col, formula, value in [
                    (7, f'=E{r}*F{r}', price*lq), (8, f'=E{r}*G{r}', price*rq),
                    (9, f'=G{r}-F{r}', rq-lq), (10, f'=I{r}-H{r}', price*(rq-lq)),
                ]:
                    ws.write_formula(row, col, formula, amount if col != 9 else quantity, value)
                if score is not None:
                    ws.write_number(row, 11, score, percent)
                ws.write(row, 12, note)
                count[0 if left and right else 1 if left else 2] += 1
                sq += lq
                pq += rq
                sv += price*lq
                pv += price*rq
                if left and right:
                    matched_s += price*lq
                    matched_p += price*rq
            ws.autofilter(0, 0, len(selected), 12)
            if selected:
                ws.conditional_format(1, 10, len(selected), 10, {
                    'type': 'cell', 'criteria': '!=', 'value': 0, 'format': alert,
                })
            bands(ws, len(selected), [(0, 0), (2, 12)])
            summary.write_row(idx, 0, [year, *count, sq, pq])
            for col, value in enumerate([sv, pv, pv-sv, matched_s, matched_p, matched_p-matched_s], 6):
                summary.write_number(idx, col, value, amount)

        summary.conditional_format(1, 8, len(YEARS), 8, {
            'type': 'cell', 'criteria': '!=', 'value': 0, 'format': alert,
        })
        bands(summary, len(YEARS), [(0, 11)])
        summary.autofilter(0, 0, len(YEARS), 11)
        chart = wb.add_chart({'type': 'column'})
        for col, color in [(6, '#7355EB'), (7, '#31AB98')]:
            chart.add_series({
                'name': ['Ringkasan', 0, col],
                'categories': ['Ringkasan', 1, 0, len(YEARS), 0],
                'values': ['Ringkasan', 1, col, len(YEARS), col],
                'fill': {'color': color}, 'border': {'none': True},
            })
        chart.set_title({'name': 'Nilai retur SRV dan PR per tahun'})
        chart.set_y_axis({'name': 'Rupiah', 'num_format': '#,##0'})
        chart.set_legend({'position': 'bottom'})
        chart.set_size({'width': 735, 'height': 345})
        summary.insert_chart('A8', chart)

        for side, headers, entries in [('SRV', sh, sd), ('PR', ph, pd)]:
            qty_col = [h.lower() for h in headers].index('qty')
            ws = sheet(f'Detail {side}', ['Sheet sumber', 'Baris sumber', 'Tahun', 'ID Grup', *headers, 'QTY × Price'], [19, 14, 10, 15, *[23]*len(headers), 20])
            ws.freeze_panes(1, 4)
            ws.set_tab_color('#299685')
            for index, label in enumerate(headers, 4):
                column = label.casefold()
                if column in {'product', 'itemname', 'remark', 'customer', 'vendor'}:
                    ws.set_column(index, index, 48)
                elif column in {'dpp', 'ppn', 'amount', 'price'}:
                    ws.set_column(index, index, 22, amount)
                elif column in {'qty', 'qtyitem1'}:
                    ws.set_column(index, index, 15, quantity)
            ws.set_column(4 + len(headers), 4 + len(headers), 23, amount)
            bands(ws, len(entries), [(0, 4 + len(headers))])
            for row, (origin, line, values, _, qty, price, year, key) in enumerate(entries, 1):
                ws.write_row(row, 0, [origin, line, year, ids[side][key], *values])
                q = xl_rowcol_to_cell(row, 4 + qty_col)
                p = xl_rowcol_to_cell(row, 3 + len(headers))
                ws.write_formula(row, 4 + len(headers), f'={q}*{p}', amount, qty*price)
            ws.autofilter(0, 0, len(entries), 4 + len(headers))
        by_name = {'SRV': defaultdict(list), 'PR': defaultdict(list)}
        for side, groups in [('SRV', srv), ('PR', pr)]:
            for year, price, normal_name in groups:
                by_name[side][year, normal_name].append(price)
        ws = sheet('Cek Beda Harga', ['Tahun', 'Nama setelah normalisasi', 'Price SRV', 'Price PR', 'ID Grup SRV', 'ID Grup PR'], [12, 55, 31, 31, 32, 32])
        row = 0
        for year, name in sorted(by_name['SRV'].keys() & by_name['PR'].keys()):
            left, right = (sorted(by_name[side][year, name]) for side in ('SRV', 'PR'))
            if left == right:
                continue
            row += 1
            ws.write_row(row, 0, [year, name,
                ' | '.join(map(str, left)), ' | '.join(map(str, right)),
                ' | '.join(ids['SRV'][year, price, name] for price in left),
                ' | '.join(ids['PR'][year, price, name] for price in right)])
        ws.set_tab_color('#C67F32')
        bands(ws, row, [(0, 5)])
        ws.autofilter(0, 0, row, 5)
        ws = sheet('Pengecualian', ['Sumber', 'Sheet', 'Baris', 'Dokumen', 'Tanggal', 'Produk', 'QTY', 'Price', 'Alasan'], [12, 19, 12, 22, 18, 55, 12, 14, 35])
        for row, values in enumerate(se + pe, 1):
            ws.write_row(row, 0, values)
        ws.set_tab_color('#C67F32')
        ws.set_column('G:G', 14, quantity)
        ws.set_column('H:H', 22, amount)
        bands(ws, len(se + pe), [(0, 8)])
        ws.autofilter(0, 0, len(se + pe), 8)
        ws = sheet('Metode', ['Cara membaca hasil'], [115])
        for row, line in enumerate([
            'SRV: tab detail 2022–2025, kolom A:H. PR: tab PR 2022-2025, kolom A:S.',
            'Tahun dihitung dari Date Faktur (SRV) dan tanggal dokumen (PR). Seluruh vendor dan divisi pada tab detail PR dipakai.',
            'Kelompok dihitung per tahun dan harga identik. Nama dibersihkan dari kapitalisasi, tanda baca, dan gramasi.',
            'Kode angka varian dipertahankan. Nama mirip otomatis hanya jika kandidat terbaik timbal balik dan cukup jelas.',
            'Perlu cek = ada kandidat nama mirip dengan tahun dan harga sama, tetapi belum memenuhi aturan pasangan otomatis.',
            'Subtotal = QTY × Price sebelum diskon atau pajak. Selisih = PR dikurangi SRV. Satuan sumber dipakai apa adanya.',
            'QTY PR memakai kolom qty. Perbedaan satuan (mis. BOX dan PCS) perlu ditinjau pada tab Detail PR.',
            'File BELUM ADA NRP merupakan referensi dan berada di luar dua sumber yang dihitung.',
            'ID Grup menghubungkan tab tahunan dengan setiap baris sumber. Baris kosong dan footer tanpa dokumen/produk dilewati.',
            'Cek Beda Harga menunjukkan nama normal yang sama dengan daftar harga berbeda. Tab ini hanya untuk peninjauan.',
            'Ringkasan mencakup setiap grup, termasuk grup dengan pasangan yang belum ditemukan.',
        ], 1):
            ws.write(row, 0, line)
    return len(sd), len(pd), len(se), len(pe)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('srv', type=Path)
    parser.add_argument('pr', type=Path)
    parser.add_argument('output', type=Path)
    args = parser.parse_args()
    print('Baris detail SRV, PR dan pengecualian SRV, PR:', *build(args.srv, args.pr, args.output))
