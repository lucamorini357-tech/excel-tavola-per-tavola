"""Crea i file Excel degli esercizi, uno per tavola, in sito-excel/excel/.

Ogni file ha un foglio per ogni esercizio (dati, celle gialle da compilare,
consegna e stato che si aggiorna da solo) e, in fondo, un solo foglio Soluzioni.
La Tavola 10 ha in più i fogli di dati (Registro, Tariffe, Commesse) che gli
esercizi devono leggere: è proprio l'argomento della tavola.

Uso (dalla cartella del repository):
    node strumenti/esporta_esercizi.js > /tmp/esercizi.json
    python3 strumenti/crea_excel.py /tmp/esercizi.json

I dati e i risultati attesi vengono dal sito stesso (data.js + engine.js),
così il file Excel resta allineato agli esercizi online.
"""
import json
import math
import re
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart3D, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

LIVELLO = {1: 'Base', 2: 'Allenamento', 3: 'Sfida'}
TAB_COLOR = {1: '9FB0F0', 2: '4F66DC', 3: '17191E'}
CHART_NAMES = {'colonne': 'Istogramma', 'barre': 'Barre', 'linee': 'Linee', 'torta': 'Torta', 'dispersione': 'Dispersione'}
PIV_COLS = ['Progetto', 'Persona', 'Fase', 'Mese', 'Ore', 'Costo']

FONT = 'Arial'
F = Font(name=FONT, size=10)
FB = Font(name=FONT, size=10, bold=True)
FH = Font(name=FONT, size=11, bold=True, color='FFFFFF')
FHINT = Font(name=FONT, size=10, italic=True, color='5B6170')
FSTATO = Font(name=FONT, size=11, bold=True)
BLUE = PatternFill('solid', fgColor='2340D0')
GREY = PatternFill('solid', fgColor='F2F3F5')
NOTE = PatternFill('solid', fgColor='F7F8FA')
YELLOW = PatternFill('solid', fgColor='FFF2A8')
PALE_Y = PatternFill('solid', fgColor='FFF9D9')
thin = Side(style='thin', color='C9CDD6')
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
TG = Side(style='medium', color='2340D0')
TGBOX = Border(left=TG, right=TG, top=TG, bottom=TG)
WRAP = Alignment(wrap_text=True, vertical='top')
DATE_RX = re.compile(r'^(\d{2})/(\d{2})/(\d{4})$')


# ---------- utilità ----------
def split(ref):
    m = re.match(r'^\$?([A-Z]+)\$?(\d+)$', ref)
    return column_index_from_string(m.group(1)), int(m.group(2))


def expand(rng):
    if not rng:
        return []
    a, b = rng.split(':') if ':' in rng else (rng, rng)
    ca, ra = split(a)
    cb, rb = split(b)
    return [f'{get_column_letter(c)}{r}' for r in range(ra, rb + 1) for c in range(ca, cb + 1)]


def xl_str(s):
    return '"' + str(s).replace('"', '""') + '"'


def as_text(cell, v):
    """Scrive un testo che comincia con = senza che Excel lo prenda per una formula."""
    cell.value = v
    if isinstance(v, str) and v.startswith('='):
        cell.data_type = 's'
        cell.quotePrefix = True


def to_value(v):
    if isinstance(v, str):
        m = DATE_RX.match(v)
        if m:
            return datetime(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    return v


def is_pct(sheet, ref):
    pct = sheet.get('pct', [])
    col = re.match(r'[A-Z]+', ref).group(0)
    return ref in pct or (col in pct and int(ref[len(col):]) > 1)


def sheet_title(k, title, used):
    t = title.replace('Sfida: ', 'Sfida - ')
    t = re.sub(r'[\\/*?:\[\]]', '-', t)
    name = f'{k}. {t}'[:31].rstrip()
    while name in used:
        name = name[:29] + str(len(used))
    used.add(name)
    return name


def col_widths(ws, min_w=9, max_w=34):
    widths = {}
    for row in ws.iter_rows():
        for c in row:
            if c.value is None or (isinstance(c.value, str) and c.value.startswith('=') and c.data_type == 'f'):
                continue
            v = c.value.strftime('%d/%m/%Y') if isinstance(c.value, datetime) else str(c.value)
            widths[c.column_letter] = max(widths.get(c.column_letter, 0), len(v))
    for col, w in widths.items():
        ws.column_dimensions[col].width = max(min_w, min(max_w, w + 3))


# ---------- controlli (formule in inglese: openpyxl scrive il file in quella lingua, Excel le mostra in italiano) ----------
def cell_ok(ref, want):
    if isinstance(want, dict) and 'err' in want:
        return f'ISERROR({ref})'
    if isinstance(want, bool):
        return f'IFERROR({ref}={"TRUE" if want else "FALSE"},FALSE)'
    if isinstance(want, (int, float)):
        return f'IFERROR(ABS({ref}-({want!r}))<0.000001,FALSE)'
    if want == '':
        return f'IFERROR({ref}="",FALSE)'
    return f'IFERROR({ref}={xl_str(want)},FALSE)'


def formula_status(ex):
    t = ex['target']
    targets = [t] + expand(ex.get('copy'))
    ok = '"✓ giusto"'
    if len(targets) > 1:
        last = targets[-1]
        rest = ','.join(cell_ok(r, ex['exp'][r]) for r in targets[1:])
        ok = (f'IF(AND({rest}),"✓ giusto",IF(NOT(_xlfn.ISFORMULA({last})),"✗ ora copia la formula fino a {last}",'
              f'"✗ la prima cella è giusta, ma copiata sbaglia: controlla i $"))')
    return (f'=IF(NOT(_xlfn.ISFORMULA({t})),IF({t}="","da fare","✗ serve una formula, non un valore scritto a mano"),'
            f'IF({cell_ok(t, ex["exp"][t])},{ok},"✗ il risultato non torna: riprova"))')


def answer_status(ref, want):
    if isinstance(want, (int, float)):
        return f'=IF({ref}="","da fare",IF(IFERROR(ABS({ref}-{want})<0.5,FALSE),"✓ giusto","✗ riprova"))'
    return f'=IF({ref}="","da fare",IF(TRIM(LOWER({ref}))={xl_str(str(want).lower())},"✓ giusto","✗ riprova"))'


# ---------- dati nei fogli ----------
def write_cells(ws, sheet, cells, hdr=()):
    hdr = set(hdr)
    for ref, v in cells.items():
        c = ws[ref]
        c.value = to_value(v)
        c.font = F
        c.border = BOX
        if isinstance(c.value, datetime):
            c.number_format = 'DD/MM/YYYY'
        elif isinstance(v, (int, float)) and not isinstance(v, bool):
            c.number_format = '0.0%' if is_pct(sheet, ref) else ('#,##0.##' if isinstance(v, float) and v != int(v) else '#,##0')
        _, row = split(ref)
        if (row == 1 or ref in hdr) and isinstance(v, str) and v:
            c.font = FB
            c.fill = GREY


def mark_targets(ws, sheet, ex):
    targets = [ex['target']] + expand(ex.get('copy'))
    nums = [v for v in ex['exp'].values() if isinstance(v, (int, float)) and not isinstance(v, bool)]
    num_fmt = '#,##0.00' if any(isinstance(v, float) and v != int(v) for v in nums) else '#,##0'
    for i, ref in enumerate(targets):
        c = ws[ref]
        c.value = None
        c.fill = YELLOW if i == 0 else PALE_Y
        c.border = TGBOX if i == 0 else BOX
        c.font = F
        if is_pct(sheet, ref):
            c.number_format = '0.0%'
        elif nums:
            c.number_format = num_fmt


def add_table(ws, name, ref):
    t = Table(displayName=name, ref=ref)
    t.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
    ws.add_table(t)


def last_row(ws):
    r = 1
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None or c.fill.fgColor.rgb in ('00FFF2A8', '00FFF9D9'):
                r = max(r, c.row)
    return r


# ---------- riquadro della consegna, sotto i dati ----------
class Block:
    def __init__(self, ws, start, ncols):
        self.ws, self.r, self.ncols = ws, start, max(ncols, 8)
        for col in range(2, self.ncols + 1):
            letter = get_column_letter(col)
            if letter not in ws.column_dimensions or not ws.column_dimensions[letter].width:
                ws.column_dimensions[letter].width = 11
        if (ws.column_dimensions['A'].width or 0) < 15:
            ws.column_dimensions['A'].width = 15
        self.chars = sum((ws.column_dimensions[get_column_letter(c)].width or 11) for c in range(2, self.ncols + 1))

    def title(self, text):
        ws = self.ws
        c = ws.cell(self.r, 1, text)
        c.font, c.fill = FH, BLUE
        for col in range(2, self.ncols + 1):
            ws.cell(self.r, col).fill = BLUE
        ws.row_dimensions[self.r].height = 22
        c.alignment = Alignment(vertical='center')
        self.r += 1

    def row(self, label, text, font=F, merge=True):
        ws = self.ws
        lab = ws.cell(self.r, 1, label)
        lab.font = FB
        lab.alignment = Alignment(vertical='top')
        lab.fill = NOTE
        c = ws.cell(self.r, 2)
        as_text(c, text)
        c.font = font
        c.alignment = WRAP
        for col in range(2, self.ncols + 1):
            ws.cell(self.r, col).fill = NOTE
        if merge:
            ws.merge_cells(start_row=self.r, start_column=2, end_row=self.r, end_column=self.ncols)
            lines = sum(max(1, math.ceil(len(part) * 0.95 / self.chars)) for part in str(text).split('\n'))
            ws.row_dimensions[self.r].height = max(16, 13 * lines + 4)
        self.r += 1
        return c

    def answer(self, label='Risposta'):
        c = self.row(label, None, merge=False)
        c.fill = YELLOW
        c.border = TGBOX
        return c

    def status(self, formula):
        c = self.row('Stato', None, font=FSTATO, merge=False)
        c.value = formula  # questa è una formula vera, non un testo
        c.alignment = Alignment(vertical='top')
        ref = c.coordinate
        self.ws.merge_cells(start_row=c.row, start_column=2, end_row=c.row, end_column=self.ncols)
        self.ws.row_dimensions[c.row].height = 20
        self.ws.conditional_formatting.add(ref, FormulaRule(formula=[f'LEFT({ref},1)="✓"'], font=Font(color='11804A', bold=True), fill=PatternFill('solid', fgColor='E6F5EC')))
        self.ws.conditional_formatting.add(ref, FormulaRule(formula=[f'LEFT({ref},1)="✗"'], font=Font(color='C2342A', bold=True), fill=PatternFill('solid', fgColor='FCEBEA')))
        return c


def excel_text(q):
    return (q.replace('La formula verrà copiata', 'Poi copia la formula')
             .replace('verrà copiata', 'va copiata')
             .replace('come con il quadratino di riempimento', 'trascinando il quadratino di riempimento')
             .replace('del foglio Riepilogo', 'di questo foglio')
             .replace('sotto la griglia', 'in basso'))


# ---------- un file per tavola ----------
def build(n, T, PIV, out_dir):
    wb = Workbook()
    wb.remove(wb.active)
    sheet = T.get('sheet')
    used = set()
    sols = []
    total = len(T['ex'])

    for k, ex in enumerate(T['ex'], 1):
        typ = ex.get('type')
        ws = wb.create_sheet(sheet_title(k, ex['title'], used))
        ws.sheet_properties.tabColor = TAB_COLOR[ex['d']]
        consegna = excel_text(ex['q'])
        hint = ex.get('hint', '')
        ncols = sheet['cols'] if sheet else 8
        tname = None

        if sheet and typ in (None, 'cf', 'dv', 'flt', 'todo'):
            write_cells(ws, sheet, ex['snap'], sheet.get('hdr', []))
            for tb in sheet.get('tables', []):
                tname = tb['name'] if k == 1 else f"{tb['name']}{k}"
                last = get_column_letter(tb['c0'] + len(tb['cols']))
                add_table(ws, tname, f"{get_column_letter(tb['c0'] + 1)}{tb['r0']}:{last}{tb['r1']}")
            if not typ:
                mark_targets(ws, sheet, ex)

        if typ == 'lab':
            ws['A1'] = 'larg. × lung.'
            ws['A1'].font = FB
            for j, v in enumerate([3, 4, 5, 6]):
                c = ws.cell(1, j + 2, v)
                c.font, c.fill, c.border = FB, GREY, BOX
            for i, v in enumerate([2.5, 3, 3.5, 4]):
                c = ws.cell(i + 2, 1, v)
                c.font, c.fill, c.border = FB, GREY, BOX
            for rr in range(2, 6):
                for cc in range(2, 6):
                    c = ws.cell(rr, cc)
                    c.fill = YELLOW if (rr, cc) == (2, 2) else PALE_Y
                    c.border = TGBOX if (rr, cc) == (2, 2) else BOX
            ncols = 5
        elif typ == 'pv':
            for j, h in enumerate(PIV_COLS, 1):
                ws.cell(1, j, h)
            for i, row in enumerate(PIV, 2):
                for j, h in enumerate(PIV_COLS, 1):
                    ws.cell(i, j, row[h]).font = F
            add_table(ws, f'Dati{k}', f'A1:F{len(PIV) + 1}')
            ncols = 8
        elif typ == 'ch':
            d = ex['data']
            if 'points' in d:
                ws['A1'], ws['B1'] = ex.get('xl', 'X'), ex.get('yl', 'Y')
                for i, (x, y) in enumerate(d['points'], 2):
                    ws.cell(i, 1, x).font = F
                    ws.cell(i, 2, y).font = F
                cols = 2
            else:
                for j, s in enumerate(d['series'], 2):
                    ws.cell(1, j, s['name'] + (f" ({ex['unit']})" if ex.get('unit') else ''))
                for i, lab in enumerate(d['labels'], 2):
                    ws.cell(i, 1, lab).font = F
                    for j, s in enumerate(d['series'], 2):
                        ws.cell(i, j, s['values'][i - 2]).font = F
                cols = 1 + len(d['series'])
            for j in range(1, cols + 1):
                ws.cell(1, j).font, ws.cell(1, j).fill = FB, GREY
            ncols = 8
        elif typ == 'chfix':
            ws['B1'] = 'Ore'
            ws['B1'].font = FB
            for i, (lab, v) in enumerate(zip(['Uffici Nord', 'Villa Lago', 'Scuola Parma', 'Casa Corte'], [38, 73, 48, 58]), 2):
                ws.cell(i, 1, lab).font = F
                ws.cell(i, 2, v).font = F
            ch = BarChart3D()
            ch.type = 'bar'
            ch.title = 'Grafico 1'
            ch.varyColors = True
            ch.add_data(Reference(ws, min_col=2, min_row=1, max_row=5), titles_from_data=True)
            ch.set_categories(Reference(ws, min_col=1, min_row=2, max_row=5))
            ch.width, ch.height = 15, 7.5
            ch.roundedCorners = False
            ch.x_axis.delete = False
            ch.y_axis.delete = False
            ws.add_chart(ch, 'D1')
            ncols = 10

        col_widths(ws)
        start = last_row(ws) + 3
        if typ == 'chfix':
            start = max(start, 18)
        b = Block(ws, start, ncols)
        b.title(f"Esercizio {k} di {total} · {LIVELLO[ex['d']]} · {re.sub(r'^Sfida: ', '', ex['title'])}")

        if not typ:
            copy = expand(ex.get('copy'))
            b.row('Consegna', consegna)
            b.row('Dove', f"Scrivi la formula nella cella gialla {ex['target']}" + (f", poi copiala fino a {copy[-1]}." if copy else '.'))
            if tname and tname != 'Registro':
                b.row('Attenzione', f"In questo foglio la tabella si chiama «{tname}»: in un file ogni tabella ha un nome diverso. Dove la consegna dice Registro, scrivi {tname} (per esempio {tname}[Ore]).")
            b.status(formula_status(ex))
            sol = re.sub(r'\bRegistro\b', tname, ex['sol']) if tname else ex['sol']
            sols.append((k, ex['title'], ex['target'], sol))
        elif typ == 'lab':
            b.row('Consegna', 'Le larghezze dei locali sono in A2:A5, le lunghezze in B1:E1. Scrivi in B2 una sola formula che moltiplica larghezza per lunghezza e copiala in tutto B2:E5: ogni cella deve dare la superficie. Parti da =A2*B1 e usa F4 per mettere i $ dove servono.')
            conds = ','.join(cell_ok(f'{get_column_letter(cc)}{rr}', w * l) for rr, w in zip(range(2, 6), [2.5, 3, 3.5, 4]) for cc, l in zip(range(2, 6), [3, 4, 5, 6]))
            b.status(f'=IF(NOT(_xlfn.ISFORMULA(B2)),"da fare",IF(AND({conds}),"✓ giusto","✗ qualche cella è sbagliata: controlla i $"))')
            hint = 'Le larghezze stanno sempre in colonna A, le lunghezze sempre in riga 1: quale parte di ogni riferimento deve restare ferma?'
            sols.append((k, ex['title'], 'B2', '=$A2*B$1'))
        elif typ == 'flt':
            b.row('Consegna', 'Usa le frecce dei filtri della tabella qui sopra. ' + consegna.replace('della tabella qui sotto', 'della tabella'))
            b.row('Come', 'Ordina e filtra con le frecce nelle intestazioni. La riga totali si accende da Struttura tabella > Riga Totale: somma solo le righe visibili.')
            a = b.answer()
            b.status(answer_status(a.coordinate, ex['answer']))
            sols.append((k, ex['title'], 'filtri', f"Risposta: {ex['answer']}"))
        elif typ == 'pv':
            w = ex['want']
            parts = [f"Righe: {w['rows']}"]
            if w.get('cols'):
                parts.append(f"Colonne: {w['cols']}")
            parts.append(f"Valori: {w['agg']} di {'un campo qualsiasi' if w['val'] == '*' else w['val']}")
            if w.get('filter'):
                parts.append(f"Filtri: {w['filter']} = {w['fval']}")
            if w.get('pct'):
                parts.append('Mostra valori come: % del totale complessivo')
            b.row('Consegna', f"{ex['q']} Poi rispondi: {ex['ask']['q']}")
            b.row('Come', 'Clicca una cella della tabella qui sopra, poi Inserisci > Tabella pivot > Foglio di lavoro esistente e scegli la cella H1. Trascina i campi nelle aree.')
            a = b.answer()
            b.status(answer_status(a.coordinate, ex['ask']['a']))
            sols.append((k, ex['title'], 'pivot', '; '.join(parts) + f". Risposta: {ex['ask']['a']}"))
        elif typ == 'ch':
            b.row('Consegna', consegna)
            b.row('Come', 'Seleziona i dati qui sopra, intestazioni comprese, e scegli Inserisci > Grafici. Prova più tipi, poi scegli qui sotto quello più adatto.')
            a = b.answer('Tipo scelto')
            dv = DataValidation(type='list', formula1='"' + ','.join(CHART_NAMES.values()) + '"', allow_blank=True)
            ws.add_data_validation(dv)
            dv.add(a)
            conds = ','.join(f'{a.coordinate}={xl_str(CHART_NAMES[o])}' for o in ex['ok'])
            b.status(f'=IF({a.coordinate}="","da fare",IF(OR({conds}),"✓ va bene","✗ non è il più adatto: riprova"))')
            sols.append((k, ex['title'], 'grafico', ' oppure '.join(CHART_NAMES[o] for o in ex['ok']) + '. ' + ex['why']))
        else:
            if typ == 'chfix':
                consegna = ('Il grafico qui sopra è uscito «di default». Sistemalo con il pulsante + accanto al grafico e il pannello Formato: '
                            'titolo che dica il messaggio, barre ordinate dalla più lunga, etichette dati, un solo colore con una barra evidenziata, '
                            'via griglia, asse dei valori, effetto 3D e legenda.')
                sols.append((k, ex['title'], 'grafico', 'Titolo con il messaggio, barre ordinate, etichette dati, un colore solo con la barra principale evidenziata; niente 3D, legenda, griglia, asse dei valori e sfondo.'))
            elif typ == 'cf':
                consegna = f"Seleziona {ex['range']}, poi Home > Formattazione condizionale > Nuova regola > Utilizza una formula. {consegna}"
                sols.append((k, ex['title'], ex['range'], ex['sol']))
            elif typ == 'dv':
                consegna = f'Dati > Convalida dati. {consegna}'
                w = ex['want']
                sols.append((k, ex['title'], 'convalida', {'Elenco': 'Consenti: Elenco · Origine: =$J$2:$J$6',
                                                           'Numero intero': 'Consenti: Numero intero · Dati: tra · Minimo 1 · Massimo 500 · più un messaggio di errore',
                                                           'Personalizzato': f"Consenti: Personalizzato · Formula: {w.get('formula', '')}"}[w['allow']]))
            else:
                consegna = 'Costruisci la dashboard con i dati di questo foglio:\n' + '\n'.join(f'{i}. {s}' for i, s in enumerate(ex['steps'], 1))
            b.row('Consegna', consegna)
            a = b.answer('Fatto?')
            dv = DataValidation(type='list', formula1='"Sì,No"', allow_blank=True)
            ws.add_data_validation(dv)
            dv.add(a)
            b.status(f'=IF({a.coordinate}="Sì","✓ fatto","da fare: quando hai finito scegli Sì")')
        if hint:
            b.row('Suggerimento', hint, font=FHINT)

    # fogli di dati della Tavola 10: le formule degli esercizi li leggono
    for o in T.get('others', []):
        ws = wb.create_sheet(o['name'])
        ws.sheet_properties.tabColor = '11804A'
        write_cells(ws, {}, o['cells'])
        col_widths(ws)
        ws.freeze_panes = 'A2'

    so = wb.create_sheet('Soluzioni')
    so.sheet_properties.tabColor = 'C2342A'
    so['A1'] = f'Tavola {n} · Soluzioni. Guardale solo dopo averci provato davvero.'
    so['A1'].font = Font(name=FONT, size=12, bold=True)
    for j, h in enumerate(['Foglio', 'Esercizio', 'Dove', 'Soluzione'], 1):
        c = so.cell(3, j, h)
        c.font, c.fill = FH, BLUE
    for i, row in enumerate(sols, 4):
        for j, v in enumerate(row, 1):
            c = so.cell(i, j)
            as_text(c, v)
            c.font = Font(name='Consolas', size=10) if j == 4 else F
            c.alignment = WRAP
            c.border = BOX
    for col, w in zip('ABCD', [8, 34, 12, 90]):
        so.column_dimensions[col].width = w

    for wsx in wb.worksheets:
        wsx.sheet_view.zoomScale = 110
        wsx.page_setup.orientation = 'landscape'
        wsx.page_setup.fitToWidth = 1
        wsx.page_setup.fitToHeight = 0
        wsx.sheet_properties.pageSetUpPr.fitToPage = True
    wb.active = 0
    path = out_dir / f'tavola-{n}.xlsx'
    wb.save(path)
    return path


def main():
    data = json.load(open(sys.argv[1]))
    out_dir = Path(__file__).resolve().parent.parent / 'sito-excel' / 'excel'
    out_dir.mkdir(exist_ok=True)
    for old in out_dir.glob('tavola-*.xlsx'):
        old.unlink()
    for T in data['T']:
        print(build(T['n'], T, data['PIV'], out_dir))


if __name__ == '__main__':
    main()
