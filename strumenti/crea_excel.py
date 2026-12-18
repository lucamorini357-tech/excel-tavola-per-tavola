"""Crea i file Excel degli esercizi, uno per tavola, in sito-excel/excel/.

Uso (dalla cartella del repository):
    node strumenti/esporta_esercizi.js > /tmp/esercizi.json
    python3 strumenti/crea_excel.py /tmp/esercizi.json

I dati e i risultati attesi vengono dal sito stesso (data.js + engine.js),
così il file Excel resta sempre allineato agli esercizi online.
"""
import json
import re
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart3D, Reference
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

TITLES = [['Le basi', 'Celle, formule, $ e F4'], ['Somme e conteggi', 'SOMMA, MEDIA, CONTA'], ['Con condizioni', 'SOMMA.SE, CONTA.PIÙ.SE'], ['Logica', 'SE, PIÙ.SE, E/O, SE.ERRORE'], ['Cercare dati', 'CERCA.VERT, CERCA.X, INDICE'], ['Formattazione', 'Formati, regole, convalida'], ['Tabelle', 'Ctrl+T, filtri, totali'], ['Tabelle pivot', 'Righe, colonne, valori'], ['Grafici', 'Quale, come, pulizia'], ['Progetto finale', 'La dashboard dello studio']]
LIVELLO = {1: 'Base', 2: 'Allenamento', 3: 'Sfida'}
CHART_NAMES = {'colonne': 'Istogramma', 'barre': 'Barre', 'linee': 'Linee', 'torta': 'Torta', 'dispersione': 'Dispersione'}

FONT = 'Arial'
F = Font(name=FONT, size=10)
FB = Font(name=FONT, size=10, bold=True)
FH = Font(name=FONT, size=10, bold=True, color='FFFFFF')
FT = Font(name=FONT, size=16, bold=True)
FM = Font(name=FONT, size=9, italic=True, color='5B6170')
BLUE = PatternFill('solid', fgColor='2340D0')
GREY = PatternFill('solid', fgColor='F2F3F5')
YELLOW = PatternFill('solid', fgColor='FFF2A8')
PALE_Y = PatternFill('solid', fgColor='FFF9D9')
thin = Side(style='thin', color='C9CDD6')
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
TG = Side(style='medium', color='2340D0')
TGBOX = Border(left=TG, right=TG, top=TG, bottom=TG)
WRAP = Alignment(wrap_text=True, vertical='top')
DATE_RX = re.compile(r'^(\d{2})/(\d{2})/(\d{4})$')


def expand(rng):
    if not rng:
        return []
    a, b = rng.split(':') if ':' in rng else (rng, rng)
    ca, ra = split(a)
    cb, rb = split(b)
    return [f'{get_column_letter(c)}{r}' for r in range(ra, rb + 1) for c in range(ca, cb + 1)]


def split(ref):
    m = re.match(r'^\$?([A-Z]+)\$?(\d+)$', ref)
    return column_index_from_string(m.group(1)), int(m.group(2))


def q(name):
    return "'" + name.replace("'", "''") + "'"


def xl_str(s):
    return '"' + str(s).replace('"', '""') + '"'


def cell_ok(ref, want):
    """Condizione Excel (in inglese, come la vuole il file) che è VERA se la cella ha il valore atteso."""
    if isinstance(want, dict) and 'err' in want:
        return f'ISERROR({ref})'
    if isinstance(want, bool):
        return f'IFERROR({ref}={"TRUE" if want else "FALSE"},FALSE)'
    if isinstance(want, (int, float)):
        return f'IFERROR(ABS({ref}-({want!r}))<0.000001,FALSE)'
    if want == '':
        return f'IFERROR({ref}="",FALSE)'
    return f'IFERROR({ref}={xl_str(want)},FALSE)'


def safe_sheet_title(s):
    s = re.sub(r'[\\/*?:\[\]]', '-', s)
    return s[:31]


def autosize(ws, min_w=8, max_w=40):
    widths = {}
    for row in ws.iter_rows():
        for c in row:
            if c.value is None or (isinstance(c.value, str) and c.value.startswith('=')):
                continue
            v = c.value.strftime('%d/%m/%Y') if isinstance(c.value, datetime) else str(c.value)
            widths[c.column_letter] = max(widths.get(c.column_letter, 0), len(v))
    for col, w in widths.items():
        ws.column_dimensions[col].width = max(min_w, min(max_w, w + 3))


def to_value(v):
    if isinstance(v, str):
        m = DATE_RX.match(v)
        if m:
            return datetime(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    return v


def is_pct(sheet, ref):
    pct = sheet['pct']
    col = re.match(r'[A-Z]+', ref).group(0)
    row = int(ref[len(col):])
    return ref in pct or (col in pct and row > 1)


def build_practice(wb, sheet, exercises):
    ws = wb.create_sheet(safe_sheet_title(sheet['name']))
    ws.sheet_properties.tabColor = '2340D0'
    cells = sheet['cells']
    hdr = set(sheet['hdr'])
    for ref, v in cells.items():
        c = ws[ref]
        c.value = to_value(v)
        c.font = F
        c.border = BOX
        if isinstance(c.value, datetime):
            c.number_format = 'DD/MM/YYYY'
        elif isinstance(v, (int, float)) and is_pct(sheet, ref):
            c.number_format = '0%'
        col, row = split(ref)
        if (row == 1 or ref in hdr) and isinstance(v, str) and v:
            c.font = FB
            c.fill = GREY
    # celle da compilare
    for ex in exercises:
        if ex.get('type'):
            continue
        targets = [ex['target']] + expand(ex.get('copy'))
        nums = [v for v in ex['exp'].values() if isinstance(v, (int, float)) and not isinstance(v, bool)]
        num_fmt = '#,##0.00' if any(isinstance(v, float) and v != int(v) for v in nums) else '#,##0'
        for i, ref in enumerate(targets):
            c = ws[ref]
            c.fill = YELLOW if i == 0 else PALE_Y
            c.border = TGBOX if i == 0 else BOX
            c.font = F
            if is_pct(sheet, ref):
                c.number_format = '0.0%'
            elif nums:
                c.number_format = num_fmt
        n = ex['id']
        ws[ex['target']].comment = Comment(f"Esercizio {n}: {ex['title']}", 'Corso Excel')
    # tabelle Excel (Tavola 6)
    for tb in sheet['tables']:
        last = get_column_letter(tb['c0'] + len(tb['cols']))
        t = Table(displayName=tb['name'], ref=f"{get_column_letter(tb['c0'] + 1)}{tb['r0']}:{last}{tb['r1']}")
        t.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
        ws.add_table(t)
    autosize(ws)
    ws.freeze_panes = 'A2'
    return ws


def status_formula(ws_name, ex):
    s = q(ws_name)
    t = f"{s}!{ex['target']}"
    targets = [ex['target']] + expand(ex.get('copy'))
    first = cell_ok(t, ex['exp'][ex['target']])
    rest = [cell_ok(f'{s}!{r}', ex['exp'][r]) for r in targets[1:]]
    ok = '"✓ giusto"'
    if rest:
        last = targets[-1]
        not_copied = f'NOT(_xlfn.ISFORMULA({s}!{last}))'
        ok = (f'IF(AND({",".join(rest)}),"✓ giusto",IF({not_copied},"✗ ora copia la formula fino a {last}",'
              f'"✗ la prima cella è giusta, ma copiata sbaglia: controlla i $"))')
    return (f'=IF(NOT(_xlfn.ISFORMULA({t})),IF({t}="","da fare","✗ serve una formula, non un valore"),'
            f'IF({first},{ok},"✗ riprova"))')


def answer_formula(ref, want):
    if isinstance(want, (int, float)):
        return f'=IF({ref}="","da fare",IF(IFERROR(ABS({ref}-{want})<0.5,FALSE),"✓ giusto","✗ riprova"))'
    return f'=IF({ref}="","da fare",IF(TRIM(LOWER({ref}))={xl_str(str(want).lower())},"✓ giusto","✗ riprova"))'


def chart_ok_formula(ref, oks):
    conds = ','.join(f'{ref}={xl_str(CHART_NAMES[k])}' for k in oks)
    return f'=IF({ref}="","da fare",IF(OR({conds}),"✓ va bene","✗ non è il più adatto: riprova"))'


def build(n, T, PIV, out_dir):
    wb = Workbook()
    ws = wb.active
    ws.title = 'Esercizi'
    ws.sheet_properties.tabColor = '17191E'
    title, sub = TITLES[n]
    ws['A1'] = f'Tavola {n} · {title}'
    ws['A1'].font = FT
    ws['A2'] = f'{sub}. Gli stessi esercizi del sito, da fare in Excel.'
    ws['A2'].font = F
    legend = [
        ('Come si usa', None),
        ('Celle gialle', 'Sono le celle da compilare nel foglio di lavoro. Il bordo blu indica la prima cella, dove scrivi la formula; quelle più chiare sono dove la copi.'),
        ('Colonna Stato', 'Si aggiorna da sola: «da fare», «✓ giusto» oppure «✗ riprova». Fai gli esercizi in ordine: alcuni usano i risultati di quelli prima.'),
        ('Colonna Risposta', 'Solo per gli esercizi senza formula: scrivi qui la risposta, o scegli «Sì» quando hai finito.'),
        ('Bloccata?', 'Guarda la colonna Suggerimento. Le soluzioni sono nel foglio «Soluzioni», in fondo.'),
    ]
    r = 4
    for k, v in legend:
        ws.cell(r, 1, k).font = FB
        ws.cell(r, 1).alignment = Alignment(vertical='top')
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        if v:
            c = ws.cell(r, 3, v)
            c.font = F
            c.alignment = Alignment(wrap_text=True, vertical='top')
            ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)
            ws.row_dimensions[r].height = 27
        r += 1
    ws['A4'].font = Font(name=FONT, size=11, bold=True)
    ws['A5'].fill = YELLOW
    head_row = r + 1
    heads = ['N°', 'Livello', 'Esercizio', 'Consegna', 'Cella', 'Copia fino a', 'Risposta', 'Stato', 'Suggerimento']
    for j, h in enumerate(heads, 1):
        c = ws.cell(head_row, j, h)
        c.font = FH
        c.fill = BLUE
        c.alignment = Alignment(vertical='center')
    widths = [6, 12, 28, 70, 9, 12, 18, 30, 55]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    sheet = T.get('sheet')
    prac = build_practice(wb, sheet, T['ex']) if sheet else None
    pname = prac.title if prac else None
    yes_no = DataValidation(type='list', formula1='"Sì,No"', allow_blank=True)
    chart_dv = DataValidation(type='list', formula1='"' + ','.join(CHART_NAMES.values()) + '"', allow_blank=True)
    ws.add_data_validation(yes_no)
    ws.add_data_validation(chart_dv)
    extra_sheets = {}

    def data_sheet():
        if 'dati' not in extra_sheets:
            d = wb.create_sheet('Dati')
            cols = ['Progetto', 'Persona', 'Fase', 'Mese', 'Ore', 'Costo']
            for j, h in enumerate(cols, 1):
                d.cell(1, j, h)
            for i, row in enumerate(PIV, 2):
                for j, h in enumerate(cols, 1):
                    d.cell(i, j, row[h]).font = F
            t = Table(displayName='Dati', ref=f'A1:F{len(PIV) + 1}')
            t.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
            d.add_table(t)
            autosize(d)
            extra_sheets['dati'] = d
        return extra_sheets['dati']

    def chart_sheet():
        if 'graf' not in extra_sheets:
            g = wb.create_sheet('Grafici')
            g['A1'] = 'Dati per i grafici: seleziona un blocco e usa Inserisci > Grafici.'
            g['A1'].font = FB
            g.column_dimensions['A'].width = 22
            extra_sheets['graf'] = g
            extra_sheets['graf_row'] = 3
        return extra_sheets['graf']

    sol_rows = []
    r = head_row + 1
    for k, ex in enumerate(T['ex'], 1):
        typ = ex.get('type')
        consegna = ex['q']
        cella = copia = ''
        risposta_cell = ws.cell(r, 7)
        stato = None
        if not typ:
            cella, copia = ex['target'], (expand(ex['copy'])[-1] if ex.get('copy') else '')
            consegna = f"Foglio «{pname}». " + consegna.replace('verrà copiata', 'va copiata').replace('come con il quadratino di riempimento', 'trascinando il quadratino di riempimento')
            stato = status_formula(pname, ex)
            risposta_cell.fill = GREY
            sol_rows.append((ex['id'], ex['title'], ex['target'], ex['sol']))
        elif typ == 'lab':
            lab = wb.create_sheet('Laboratorio F4')
            lab['A1'] = 'larg. × lung.'
            lab['A1'].font = FB
            for j, v in enumerate([3, 4, 5, 6]):
                c = lab.cell(1, j + 2, v)
                c.font, c.fill = FB, GREY
            for i, v in enumerate([2.5, 3, 3.5, 4]):
                c = lab.cell(i + 2, 1, v)
                c.font, c.fill = FB, GREY
            for rr in range(2, 6):
                for cc in range(2, 6):
                    c = lab.cell(rr, cc)
                    c.fill = YELLOW if (rr, cc) == (2, 2) else PALE_Y
                    c.border = TGBOX if (rr, cc) == (2, 2) else BOX
            lab.column_dimensions['A'].width = 14
            consegna = ('Foglio «Laboratorio F4». Le larghezze dei locali sono in A2:A5, le lunghezze in B1:E1. '
                        'Scrivi in B2 una sola formula che moltiplica larghezza per lunghezza e copiala in tutto B2:E5: '
                        'ogni cella deve dare la superficie giusta. Parti da =A2*B1 e usa F4 per mettere i $ dove servono.')
            cella, copia = 'B2', 'E5'
            conds = ','.join(cell_ok(f"'Laboratorio F4'!{get_column_letter(cc)}{rr}", w * l)
                             for rr, w in zip(range(2, 6), [2.5, 3, 3.5, 4]) for cc, l in zip(range(2, 6), [3, 4, 5, 6]))
            stato = (f"=IF(NOT(_xlfn.ISFORMULA('Laboratorio F4'!B2)),\"da fare\","
                     f"IF(AND({conds}),\"✓ giusto\",\"✗ qualche cella è sbagliata: controlla i $\"))")
            risposta_cell.fill = GREY
            sol_rows.append((ex['id'], ex['title'], 'B2', '=$A2*B$1'))
        elif typ in ('flt', 'pv'):
            if typ == 'flt':
                consegna = (f"Foglio «{pname}», tabella Registro (fai prima l'esercizio della colonna Costo). Usa le frecce dei filtri; "
                            "per la riga totali: Struttura tabella > Riga Totale. " + consegna.replace('della tabella qui sotto', 'della tabella'))
                want = ex['answer']
            else:
                data_sheet()
                w = ex['want']
                parts = [f"Righe: {w['rows']}"]
                if w.get('cols'):
                    parts.append(f"Colonne: {w['cols']}")
                parts.append(f"Valori: {w['agg']} di {'un campo qualsiasi' if w['val'] == '*' else w['val']}")
                if w.get('filter'):
                    parts.append(f"Filtri: {w['filter']} = {w['fval']}")
                if w.get('pct'):
                    parts.append('Mostra valori come: % del totale complessivo')
                consegna = (f"Foglio «Dati»: Inserisci > Tabella pivot, su un nuovo foglio. {ex['q']} "
                            f"({'; '.join(parts)}). Poi rispondi: {ex['ask']['q']}")
                want = ex['ask']['a']
                sol_rows.append((ex['id'], ex['title'], 'pivot', '; '.join(parts) + f" → risposta: {want}"))
            risposta_cell.fill = YELLOW
            risposta_cell.border = TGBOX
            stato = answer_formula(risposta_cell.coordinate, want)
            if typ == 'flt':
                sol_rows.append((ex['id'], ex['title'], 'filtri', f'Risposta: {want}'))
        elif typ == 'ch':
            g = chart_sheet()
            r0 = extra_sheets['graf_row']
            g.cell(r0, 1, f"Esercizio {ex['id']}").font = FB
            d = ex['data']
            if 'points' in d:
                g.cell(r0 + 1, 1, ex.get('xl', 'X')).font = FB
                g.cell(r0 + 1, 2, ex.get('yl', 'Y')).font = FB
                for i, (x, y) in enumerate(d['points']):
                    g.cell(r0 + 2 + i, 1, x).font = F
                    g.cell(r0 + 2 + i, 2, y).font = F
                rows = len(d['points'])
                ncol = 2
            else:
                g.cell(r0 + 1, 1, '')
                for j, s in enumerate(d['series']):
                    g.cell(r0 + 1, 2 + j, s['name'] + (f" ({ex['unit']})" if ex.get('unit') else '')).font = FB
                for i, lab_ in enumerate(d['labels']):
                    g.cell(r0 + 2 + i, 1, lab_).font = F
                    for j, s in enumerate(d['series']):
                        g.cell(r0 + 2 + i, 2 + j, s['values'][i]).font = F
                rows = len(d['labels'])
                ncol = 1 + len(d['series'])
            blk = f"A{r0 + 1}:{get_column_letter(ncol)}{r0 + 1 + rows}"
            extra_sheets['graf_row'] = r0 + rows + 4
            consegna = f"Foglio «Grafici», dati in {blk}. {ex['q']} Crea il grafico in Excel e scegli qui il tipo."
            chart_dv.add(risposta_cell)
            risposta_cell.fill = YELLOW
            risposta_cell.border = TGBOX
            stato = chart_ok_formula(risposta_cell.coordinate, ex['ok'])
            sol_rows.append((ex['id'], ex['title'], 'grafico', ' oppure '.join(CHART_NAMES[o] for o in ex['ok']) + '. ' + ex['why']))
        elif typ == 'chfix':
            g = chart_sheet()
            r0 = extra_sheets['graf_row']
            g.cell(r0, 1, f"Esercizio {ex['id']}").font = FB
            g.cell(r0 + 1, 2, 'Ore').font = FB
            for i, (lab_, v) in enumerate(zip(['Uffici Nord', 'Villa Lago', 'Scuola Parma', 'Casa Corte'], [38, 73, 48, 58])):
                g.cell(r0 + 2 + i, 1, lab_).font = F
                g.cell(r0 + 2 + i, 2, v).font = F
            ch = BarChart3D()
            ch.type = 'bar'
            ch.title = 'Grafico 1'
            ch.varyColors = True
            ch.add_data(Reference(g, min_col=2, min_row=r0 + 1, max_row=r0 + 5), titles_from_data=True)
            ch.set_categories(Reference(g, min_col=1, min_row=r0 + 2, max_row=r0 + 5))
            ch.width, ch.height = 16, 8
            ch.roundedCorners = False
            ch.x_axis.delete = False
            ch.y_axis.delete = False
            g.add_chart(ch, f'D{r0}')
            extra_sheets['graf_row'] = r0 + 18
            consegna = ("Foglio «Grafici»: c'è un grafico uscito «di default» (3D, colori a caso, legenda inutile). "
                        "Sistemalo in Excel con il pulsante + e il pannello Formato: titolo che dica il messaggio, barre ordinate dalla più lunga, "
                        "etichette dati, un solo colore con una barra evidenziata, via griglia, asse dei valori, 3D e legenda. Poi scegli «Sì».")
            yes_no.add(risposta_cell)
            risposta_cell.fill = YELLOW
            risposta_cell.border = TGBOX
            stato = f'=IF({risposta_cell.coordinate}="Sì","✓ fatto","da fare")'
        else:  # cf, dv, todo
            if typ == 'cf':
                consegna = (f"Foglio «{pname}». Seleziona {ex['range']}, poi Home > Formattazione condizionale > Nuova regola > "
                            f"Utilizza una formula. {ex['q']}")
                sol_rows.append((ex['id'], ex['title'], ex['range'], ex['sol']))
            elif typ == 'dv':
                consegna = f"Foglio «{pname}». Dati > Convalida dati. {ex['q']}"
                w = ex['want']
                sol = {'Elenco': 'Consenti: Elenco · Origine: =$J$2:$J$6',
                       'Numero intero': 'Consenti: Numero intero · Dati: tra · Minimo 1 · Massimo 500 · più un messaggio di errore',
                       'Personalizzato': f"Consenti: Personalizzato · Formula: {w.get('formula', '')}"}[w['allow']]
                sol_rows.append((ex['id'], ex['title'], 'convalida', sol))
            else:
                consegna = 'Nel foglio «' + (pname or '') + '»:\n' + '\n'.join(f'{i}. {s}' for i, s in enumerate(ex['steps'], 1))
            consegna += ' Quando hai finito scegli «Sì».' if typ != 'todo' else '\nQuando hai finito tutti i passi scegli «Sì».'
            yes_no.add(risposta_cell)
            risposta_cell.fill = YELLOW
            risposta_cell.border = TGBOX
            stato = f'=IF({risposta_cell.coordinate}="Sì","✓ fatto","da fare")'

        vals = [k, LIVELLO[ex['d']], ex['title'], consegna, cella, copia, None, stato, ex.get('hint', '')]
        for j, v in enumerate(vals, 1):
            if j == 7:
                continue
            c = ws.cell(r, j, v)
            if j != 8 and isinstance(v, str) and v.startswith('='):
                c.data_type = 's'
                c.quotePrefix = True
            c.font = FB if j in (3, 8) else F
            c.alignment = WRAP
        risposta_cell.font = F
        risposta_cell.alignment = WRAP
        for j in range(1, 10):
            ws.cell(r, j).border = BOX
        r += 1

    last = r - 1
    rng = f'H{head_row + 1}:H{last}'
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'LEFT(H{head_row + 1},1)="✓"'], font=Font(color='11804A', bold=True), fill=PatternFill('solid', fgColor='E6F5EC')))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'LEFT(H{head_row + 1},1)="✗"'], font=Font(color='C2342A', bold=True), fill=PatternFill('solid', fgColor='FCEBEA')))
    ws['H2'] = f'=COUNTIF({rng},"✓*")&" di {last - head_row} completati"'
    ws['H2'].font = Font(name=FONT, size=12, bold=True, color='2340D0')
    ws.freeze_panes = ws.cell(head_row + 1, 1)

    # soluzioni (come testo, per non svelarle nella griglia)
    so = wb.create_sheet('Soluzioni')
    so['A1'] = 'Soluzioni: guardale solo dopo averci provato.'
    so['A1'].font = FB
    for j, h in enumerate(['Esercizio', 'Titolo', 'Dove', 'Soluzione'], 1):
        c = so.cell(3, j, h)
        c.font, c.fill = FH, BLUE
    for i, row in enumerate(sol_rows, 4):
        for j, v in enumerate(row, 1):
            c = so.cell(i, j, v)
            if isinstance(v, str) and v.startswith('='):
                c.data_type = 's'
                c.quotePrefix = True
            c.font = F
            c.alignment = WRAP
    for col, w in zip('ABCD', [11, 32, 12, 80]):
        so.column_dimensions[col].width = w
    so.sheet_state = 'visible'

    for wsx in wb.worksheets:
        wsx.sheet_view.zoomScale = 110
        wsx.page_setup.orientation = 'landscape'
        wsx.page_setup.fitToWidth = 1
        wsx.page_setup.fitToHeight = 0
        wsx.sheet_properties.pageSetUpPr.fitToPage = True
    path = out_dir / f'tavola-{n}.xlsx'
    wb.save(path)
    return path


def main():
    data = json.load(open(sys.argv[1]))
    out_dir = Path(__file__).resolve().parent.parent / 'sito-excel' / 'excel'
    out_dir.mkdir(exist_ok=True)
    for T in data['T']:
        print(build(T['n'], T, data['PIV'], out_dir))


if __name__ == '__main__':
    main()
