"""Convierte el Excel del equipo (Incidentes_DVEN_2026_5.xlsx, diseño v12) en la plantilla vacía v13
que usa la página para 'Descargar Excel': mismo diseño, sin datos, con la clasificación CTP/STP/Operacional."""
import sys, re, copy, warnings
from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import Rule
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.styles import Font
from openpyxl.worksheet.cell_range import MultiCellRange
warnings.filterwarnings('ignore')
SRC, OUT = sys.argv[1], sys.argv[2]
wb = load_workbook(SRC)
NF = 100
FIELDS_IN = ['B8', 'D8', 'G8', 'B10', 'D10', 'G10', 'B12', 'D15', 'E15', 'D17', 'E17', 'D19', 'D21', 'E21', 'D23']

# ---------- 1. fichas: limpiar datos y restaurar fórmulas/combinaciones desde Flash 1 ----------
M = wb['Flash 1']
model_f = {c.coordinate: c.value for row in M.iter_rows(min_row=1, max_row=45) for c in row if isinstance(c.value, str) and c.value.startswith('=')}
model_merges = sorted(str(m) for m in M.merged_cells.ranges)
def for_n(f, n):
    f = f.replace('FLASH N° 1 ', f'FLASH N° {n} ')
    return re.sub(r'Calc!\$([A-Z]+)\$2\b', lambda m: f'Calc!${m.group(1)}${n + 1}', f)
fixed = 0
for n in range(1, NF + 1):
    ws = wb[f'Flash {n}']
    for m in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(m))
    for rng in model_merges: ws.merge_cells(rng)
    for k, f in model_f.items():
        exp = for_n(f, n)
        if ws[k].value != exp: fixed += (n > 1 and k != 'D23'); ws[k].value = exp
    for k in FIELDS_IN:
        if k != 'D23': ws[k].value = None
    for r in range(28, 43):
        for col in 'CDEFGI': ws[f'{col}{r}'].value = None
print('fórmulas restauradas en fichas:', fixed)

# ---------- 2. fichas: fila 10 con la clasificación (v13) ----------
CLAS_F = ('=IF(B10="","",IF(OR(B10="INCIDENTE OPERACIONAL / DAÑO MATERIAL",B10="EVENTO SIGNIFICATIVO SIN LESIÓN",LEFT(B10,7)="REPORTE"),'
          '"INCIDENTE OPERACIONAL",""))')
ev0 = wb['Eventos']
def dxf_of(ws, text):
    for rng, rules in ws.conditional_formatting._cf_rules.items():
        for r in rules:
            if any(text in f for f in (r.formula or [])): return r.dxf
DX_RED, DX_YEL, DX_GRY = dxf_of(ev0, '"Falta información"'), dxf_of(ev0, '"Con pendientes"'), dxf_of(ev0, '"Sin medidas definidas"')
NAVY = ev0['B7'].font.color.rgb if ev0['B7'].font and ev0['B7'].font.color else 'FF13324F'
def dx(base, navy=False):
    d = copy.deepcopy(base)
    if navy: d.font = Font(name=d.font.name if d.font else 'Calibri', bold=True, color=NAVY)
    return d
for n in range(1, NF + 1):
    ws = wb[f'Flash {n}']
    for m in ('D9:F9', 'G9:I9', 'D10:F10', 'G10:I10'):
        ws.unmerge_cells(m)
    lab, inp = copy.copy(ws['D9']._style), copy.copy(ws['D10']._style)
    for col in 'DEFGHI':
        ws[f'{col}9']._style = copy.copy(lab); ws[f'{col}10']._style = copy.copy(inp)
        ws[f'{col}9'].value = None; ws[f'{col}10'].value = None
    ws['D9'] = 'CTP / STP / Incidente operacional *'; ws['E9'] = 'Asesor del área *'; ws['H9'] = 'Responsable de la investigación * (en MAYÚSCULAS)'
    for m in ('E9:G9', 'H9:I9', 'E10:G10', 'H10:I10'): ws.merge_cells(m)
    ws['D10'] = CLAS_F
    ws['D10'].alignment = copy.copy(ws['D15'].alignment)
    b = ws['B43'].value
    b = b.replace('&IF(D10="","Asesor · ","")&IF(G10="","Responsable investigación · ","")',
                  '&IF(D10="","CTP / STP / Incidente operacional · ","")&IF(E10="","Asesor · ","")&IF(H10="","Responsable investigación · ","")')
    ws['B43'] = b
    # validaciones (las listas originales estaban en extLst y se pierden: se recrean)
    keep = [d for d in ws.data_validations.dataValidation if d.type != 'list']
    for d in keep:
        if str(d.sqref) == 'G10': d.sqref = MultiCellRange('H10'); d.formula1 = 'EXACT(H10,UPPER(H10))'
    ws.data_validations.dataValidation = keep
    def lst(cells, ref, title, msg='Elige una opción de la lista.'):
        d = DataValidation(type='list', formula1=ref, allow_blank=True, showErrorMessage=True, showInputMessage=True,
                           errorTitle='Dato no válido', error=msg, promptTitle=title, prompt='Elige de la lista.')
        d.add(cells); ws.add_data_validation(d)
    lst('G8', 'Listas!$A$2:$A$11', 'Dirección / Superintendencia'); lst('B10', 'Listas!$N$2:$N$8', 'Tipo de incidente')
    lst('D10', 'Listas!$Y$2:$Y$4', 'CTP / STP / Incidente operacional'); lst('E10', 'Listas!$M$2:$M$10', 'Asesor del área')
    lst('D15', 'Listas!$V$2:$V$4', 'Correo formal / Nota interna'); lst('D17', 'Listas!$U$2:$U$4', 'Árbol de decisión')
    lst('E17', 'Listas!$B$2:$B$5', 'Calificación del evento'); lst('D19', 'Listas!$C$2:$C$7', 'Metodología aplicada')
    lst('D21', 'Listas!$W$2:$W$4', 'Informe final / RP / Zyght'); lst('D23', 'Listas!$X$2:$X$4', 'Verificación de adherencia y calidad')
    lst('G28:G42', 'Listas!$D$2:$D$4', 'Estado de la medida')
    # formato condicional: obligatorios con D10/E10/H10 + colores de la clasificación
    cf = ws.conditional_formatting; new = []
    for rng, rules in cf._cf_rules.items():
        sq = str(rng.sqref)
        if 'D10' in sq.split() or 'G10' in sq.split():
            sq = ' '.join(('D10 E10' if t == 'D10' else 'H10' if t == 'G10' else t) for t in sq.split())
        for r in rules: new.append((sq, r))
    cf._cf_rules.clear()
    for sq, r in new: cf.add(sq, r)
    for val, d in (('CTP', dx(DX_RED)), ('STP', dx(DX_YEL, True)), ('INCIDENTE OPERACIONAL', dx(DX_GRY))):
        cf.add('D10', Rule(type='expression', formula=[f'D10="{val}"'], dxf=d, stopIfTrue=True))

# ---------- 3. Listas ----------
L = wb['Listas']
ases = [L[f'M{r}'].value for r in range(2, 26) if L[f'M{r}'].value and 'FRANCHESCA' not in L[f'M{r}'].value]
for r in range(2, 26): L[f'M{r}'] = ases[r - 2] if r - 2 < len(ases) else None
L['Y1'] = 'CTP / STP / Incidente operacional'; L['Y1']._style = copy.copy(L['X1']._style)
for i, v in enumerate(['CTP', 'STP', 'INCIDENTE OPERACIONAL'], 2): L[f'Y{i}'] = v; L[f'Y{i}']._style = copy.copy(L[f'X{i}']._style)
L.column_dimensions['Y'].width = 24

# ---------- 4. Calc y CalcM: fórmulas desde la fila modelo (corrige los #REF) ----------
C = wb['Calc']
C['Q1'] = 'clasificacion'; C['Q1']._style = copy.copy(C['O1']._style)
for r in range(2, NF + 2):
    n = r - 1; fs = f"'Flash {n}'!"
    C[f'L{r}'] = f'=IF({fs}E10="","",{fs}E10)'
    C[f'S{r}'] = f'=IF({fs}H10="","",UPPER({fs}H10))'
    C[f'T{r}'] = f'=IF({fs}E21="","",{fs}E21)'
    C[f'Q{r}'] = f'=IF({fs}D10="","",{fs}D10)'; C[f'Q{r}']._style = copy.copy(C[f'O{r}']._style)
    ak = C[f'AK{r}'].value
    assert f'+(L{r}="")' in ak, ak
    C[f'AK{r}'] = ak.replace(f'+(L{r}="")', f'+(Q{r}="")+(L{r}="")')
CM = wb['CalcM']
cols = {'C': 'C', 'D': 'D', 'E': 'E', 'F': 'F', 'G': 'G', 'H': 'I'}
for n in range(1, NF + 1):
    for k in range(15):
        r = 2 + (n - 1) * 15 + k; fr = 28 + k
        for col, src in cols.items():
            CM[f'{col}{r}'] = f'=IF(\'Flash {n}\'!{src}{fr}="","",\'Flash {n}\'!{src}{fr})'
bad = [c.coordinate for ws in wb.worksheets for row in ws.iter_rows() for c in row if isinstance(c.value, str) and '#REF' in c.value]
print('#REF restantes:', bad)

# ---------- 5. Eventos: columna CTP / STP / Incidente operacional antes de Descripción ----------
E = ev0
EVM = [str(m) for m in E.merged_cells.ranges]
for m in EVM: E.unmerge_cells(m)
for r in range(1, 130):
    for col in range(14, 5, -1):
        s, d = E.cell(r, col), E.cell(r, col + 1)
        d.value = s.value; d._style = copy.copy(s._style)
    f = E.cell(r, 6)
    f.value = None
    f._style = copy.copy(E.cell(r, 8 if 6 <= r <= 126 else 5)._style)
for m in EVM: E.merge_cells({'J4:L4': 'K4:M4'}.get(m, m))
for col, w in zip('ABCDEFGHIJKLMNO', [2, 8, 13.43, 20, 24, 16, 58, 18, 18, 13, 14, 20, 15, 2, 6]):
    E.column_dimensions[col].width = w; E.column_dimensions[col].hidden = (col == 'O')
E['F6'] = 'CTP / STP / Incidente operacional'
HR = 6
for rr in range(7, 127):
    g = lambda c: f'INDEX(Calc!${c}$2:${c}$101,$O{rr})'
    E[f'B{rr}'] = f'=IF($O{rr}="","",{g("C")})'
    E[f'C{rr}'] = f'=IF($O{rr}="","",{g("E")})'
    E[f'D{rr}'] = f'=IF($O{rr}="","",{g("F")})'
    E[f'E{rr}'] = f'=IF($O{rr}="","",{g("G")})'
    E[f'F{rr}'] = f'=IF($O{rr}="","",IF({g("Q")}="INCIDENTE OPERACIONAL","OPERACIONAL",{g("Q")}))'
    E[f'G{rr}'] = f'=IF($O{rr}="","",UPPER(LEFT({g("N")},360))&IF(LEN({g("N")})>360,"…",""))'
    E[f'H{rr}'] = f'=IF($O{rr}="","",IF({g("AK")}=0,"Completa","Falta información"))'
    E[f'I{rr}'] = f'=IF($O{rr}="","",{g("U")})'
    E[f'J{rr}'] = f'=IF($O{rr}="","",IF({g("Z")}=0,"Sin medidas",{g("AA")}&" de "&{g("Z")}&" realizadas"))'
    E[f'K{rr}'] = f'=IF($O{rr}="","",{g("AE")})'
    E[f'L{rr}'] = f'=IF($O{rr}="","",{g("AF")})'
    E[f'M{rr}'] = f'=IF($O{rr}="","",HYPERLINK("#\'"&{g("B")}&"\'!A1","Abrir / editar"))'
E.auto_filter.ref = 'B6:M126'
E.print_area = 'A1:M129'
E.freeze_panes = 'A7'
cf = E.conditional_formatting; old = [(str(rng.sqref), r) for rng, rules in cf._cf_rules.items() for r in rules]; cf._cf_rules.clear()
SH = {'G': 'H', 'H': 'I', 'J': 'K', 'K': 'L'}
for sq, r in old:
    if sq.startswith('B7:F126'):
        cf.add('B7:E126 G7:G126 J7:K126 M7:M126', r); continue
    col = sq[0]; nc = SH[col]
    r.formula = [re.sub(rf'\b{col}7\b', f'{nc}7', x) for x in r.formula]
    cf.add(sq.replace(col, nc), r)
for val, d in (('CTP', dx(DX_RED)), ('STP', dx(DX_YEL, True)), ('OPERACIONAL', dx(DX_GRY))):
    cf.add('F7:F126', Rule(type='expression', formula=[f'F7="{val}"'], dxf=d))
for im in E._images:
    if im.anchor._from.col >= 5: im.anchor._from.col += 1

# ---------- 6. libro ----------
wb.active = 0
for ws in wb.worksheets: ws.sheet_view.tabSelected = (ws.title == 'Eventos')
wb.calculation.fullCalcOnLoad = True
wb.save(OUT)
print('ok', OUT)
