# Convierte el Libro Azul.xlsm del usuario en "Libro Azul.xlsx" sin macros, con Power Query a GitHub.
#   python3 build_v2.py <Libro Azul.xlsm> <carpeta data> <salida.xlsx> <Section1_v2.m>
import sys, os, re, io, json, gzip, zipfile, shutil, pandas as pd, numpy as np
sys.path.insert(0, os.path.dirname(__file__))
from inyectar import inyectar
from openpyxl import load_workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.utils import get_column_letter as L

src, data, out, mfile = sys.argv[1:5]
NAVY, ORANGE, RED, GREEN = '1B2A38', 'F36F21', 'C62828', '2E7D32'
ORD = ['11', '12', '1', '2', '3', '4', '5', '6', '7', '8', '9', '10']
MONEY = '$#,##0;-$#,##0;$0'

# ---------- 1) copia liviana del original (sin datos grandes, sin VBA, sin registros de caché) ----------
zi = zipfile.ZipFile(src); files = {n: zi.read(n) for n in zi.namelist()}
def solo_encabezado(x):
    x = x.decode()
    i = x.index('<sheetData>') if '<sheetData>' in x else x.index('<sheetData')
    j = x.index('</sheetData>')
    sd = x[i:j]
    m = re.search(r'<row [^>]*r="1"[^>]*>.*?</row>', sd, re.S)
    start = sd[:sd.index('>') + 1]
    return (x[:i] + start + (m.group(0) if m else '') + x[j:]).encode()
wbx = files['xl/workbook.xml'].decode(); wbr = files['xl/_rels/workbook.xml.rels'].decode()
rid = dict(re.findall(r'Id="([^"]+)"[^>]*Target="([^"]+)"', wbr)); rid.update({b: a for a, b in re.findall(r'Target="([^"]+)"[^>]*Id="([^"]+)"', wbr)})
hoja = {n: 'xl/' + rid[r] for n, r in re.findall(r'<sheet name="([^"]+)"[^>]*r:id="([^"]+)"', wbx)}
for h in ['Base', 'Detalle']: files[hoja[h]] = solo_encabezado(files[hoja[h]])
for n in list(files):
    if 'pivotCacheRecords' in n: del files[n]
for n in list(files):
    if n.startswith('xl/pivotCache/_rels/'):
        files[n] = re.sub(r'<Relationship [^>]*pivotCacheRecords[^>]*/>', '', files[n].decode()).encode()
    if n.startswith('xl/pivotCache/pivotCacheDefinition'):
        x = files[n].decode()
        x = re.sub(r'\sr:id="[^"]*"', '', x, count=1)
        x = x.replace('<pivotCacheDefinition ', '<pivotCacheDefinition saveData="0" refreshOnLoad="1" ', 1) if 'saveData=' not in x else x
        x = re.sub(r'<worksheetSource [^>]*sheet="Base"[^>]*/>', '<worksheetSource name="BaseLibroAzul"/>', x)
        files[n] = x.encode()
ct = files['[Content_Types].xml'].decode()
ct = re.sub(r'<Override [^>]*pivotCacheRecords[^>]*/>', '', ct); files['[Content_Types].xml'] = ct.encode()
small = out + '.small.xlsm'
with zipfile.ZipFile(small, 'w', zipfile.ZIP_DEFLATED) as z:
    for n, b in files.items(): z.writestr(n, b)

# ---------- 2) datos ----------
def gz(p, num=()):
    d = pd.read_csv(p, dtype=str, keep_default_na=False, compression='infer')
    for c in num:
        if c in d: d[c] = pd.to_numeric(d[c], errors='coerce')
    return d
MED = ['Cantidad total reg.', 'Val/Mon.so.CO', 'Cantidad total reg. Original Plan', 'Plan Original USD', 'Cant. Flex', 'Flexible $', 'Estandar UN', 'Estandar USD', 'HK Real',
       'Cant. 21-22', 'Real 21-22 USD', 'Real 21-22 Q', 'Cant. 22-23', 'Real 22-23 USD', 'Real 22-23 Q', 'Cant. 23-24', 'Real 23-24 USD', 'Real 23-24 Q',
       'Cant. 24-25', 'Real 24-25 USD', 'Real 24-25 Q', 'Cant. 25-26', 'Real 25-26 USD', 'Real 25-26 Q', 'R - F', 'R - O']
base = gz(f'{data}/excel/base_completa.csv.gz', MED)
det = gz(f'{data}/excel/detalle_completo.csv.gz', ['Real', 'Flexible', 'Cantidad'])
cats = gz(f'{data}/categorias.csv')
com = gz(f'{data}/comentarios.csv', ['Real', 'Flexible', 'R - F'])
meta = json.load(open(f'{data}/meta.json', encoding='utf-8'))
fil = json.load(open(f'{data}/filtros.json', encoding='utf-8')).get('principal', {})
catalogos = {os.path.basename(p)[:-7]: gz(p) for p in sorted(__import__('glob').glob(f'{data}/excel/catalogos/*.csv.gz'))}

g = base[base['Val/Mon.so.CO'].notna()].assign(a=lambda d: d['Val/Mon.so.CO'].abs()).groupby('Período')['a'].sum()
todos = [p for p in ORD if p in set(base['Período'])]
per = [p for p in ORD if g.get(p, 0) > 0.5]
pertxt = 'TODOS' if len(per) == len(todos) else '+'.join(per)
coordtxt = '+'.join(fil.get('Coordinador/Jefe', [])) or 'TODOS'
bf = base[base['Período'].isin(per)]
for c, vs in fil.items(): bf = bf[bf[c].isin(vs)]
M8 = [('Real', 'Val/Mon.so.CO'), ('Flexible', 'Flexible $'), ('Original', 'Plan Original USD'), ('R 25-26', 'Real 25-26 USD'), ('R 24-25', 'Real 24-25 USD'), ('R 23-24', 'Real 23-24 USD'), ('R 22-23', 'Real 22-23 USD'), ('R 21-22', 'Real 21-22 USD')]
la = bf.groupby(['Clasificacion Costo', 'Rubro Libro Azul'])[[s for _, s in M8]].sum().reset_index()
la.columns = ['Clasificacion Costo', 'Rubro Libro Azul'] + [n for n, _ in M8]
rows = []
for cc, gg in la.groupby('Clasificacion Costo', sort=True):
    rows += [r.to_dict() for _, r in gg.sort_values('Rubro Libro Azul').iterrows()]
    t = {'Clasificacion Costo': cc + ' Total', 'Rubro Libro Azul': None}; t.update({n: gg[n].sum() for n, _ in M8}); rows.append(t)
t = {'Clasificacion Costo': 'Grand Total', 'Rubro Libro Azul': None}; t.update({n: la[n].sum() for n, _ in M8}); rows.append(t)
LA = pd.DataFrame(rows); LA['R - F'] = LA.Real - LA.Flexible; LA['R - O'] = LA.Real - LA.Original
LA = LA[['Clasificacion Costo', 'Rubro Libro Azul', 'Real', 'Flexible', 'R - F', 'Original', 'R - O', 'R 25-26', 'R 24-25', 'R 23-24', 'R 22-23', 'R 21-22']]
LA['Corte'] = meta.get('corte', ''); LA['Archivo origen'] = meta.get('archivo', '')
LA['Fecha archivo'] = pd.to_datetime(meta.get('actualizado', None), errors='coerce').tz_localize(None) if meta.get('actualizado') else None

gb = bf.groupby('Centro de coste')[['Val/Mon.so.CO', 'Flexible $']].sum().reset_index(); gb.columns = ['Categoría', 'Real', 'Flexible']
gb = gb[(gb['Categoría'] != '') & ((gb.Real.abs() > 0.5) | (gb.Flexible.abs() > 0.5))]
gb = gb.merge(cats[['CAT', 'Descripción categoría']].drop_duplicates('CAT').rename(columns={'CAT': 'Categoría', 'Descripción categoría': 'Descripción'}), how='left')
gb['Diferencia'] = gb.Real - gb.Flexible
est = lambda d: 'Sobregiro' if d > 0.5 else ('Ahorro' if d < -0.5 else '')
gb['Estado'] = gb.Diferencia.map(est); gb = gb.sort_values('Diferencia', ascending=False).reset_index(drop=True); gb['Orden'] = gb.index + 1
cw = dict(zip(com.Clave, com.Comentario))
GEN = gb.assign(Clave=lambda d: 'G|' + pertxt + '|' + coordtxt + '|' + d['Categoría'])
GEN['Comentario'] = GEN.Clave.map(cw).fillna(''); GEN['ComentarioWeb'] = GEN.Comentario
GEN = GEN[['Categoría', 'Descripción', 'Real', 'Flexible', 'Diferencia', 'Estado', 'Comentario', 'ComentarioWeb', 'Clave']]
pares = bf[['Centro de coste', 'Clase de coste']].drop_duplicates()
m = det[det['Período'].isin(per)].merge(pares)
m = m.groupby(['Centro de coste', 'Material', 'Descripción material'])[['Cantidad', 'Real', 'Flexible']].sum().reset_index()
m = m[((m.Material != '') | (m['Descripción material'] != ''))]
m = m[(m.Real.abs() > 0.5) | (m.Flexible.abs() > 0.5) | (m.Cantidad != 0)].merge(gb[['Categoría', 'Orden']].rename(columns={'Categoría': 'Centro de coste'}))
m['Diferencia'] = m.Real - m.Flexible
D1 = pd.DataFrame({'Categoría': m['Centro de coste'], 'Nivel': 'Material', 'Código SAP': m.Material, 'Descripción': m['Descripción material'], 'Cantidad': m.Cantidad.replace(0, np.nan),
                   'Real': m.Real, 'Flexible': m.Flexible, 'Diferencia': m.Diferencia, 'Estado': m.Diferencia.map(est),
                   'Clave': 'M|' + pertxt + '|' + m['Centro de coste'] + '|' + np.where(m.Material != '', m.Material, m['Descripción material']), '_o': m.Orden, '_n': 1})
D0 = pd.DataFrame({'Categoría': gb['Categoría'], 'Nivel': 'Categoría', 'Código SAP': None, 'Descripción': gb['Descripción'], 'Cantidad': np.nan, 'Real': gb.Real, 'Flexible': gb.Flexible,
                   'Diferencia': gb.Diferencia, 'Estado': gb.Estado, 'Clave': 'CAT|' + gb['Categoría'], '_o': gb.Orden, '_n': 0})
DET = pd.concat([D0, D1]).sort_values(['_o', '_n', 'Diferencia'], ascending=[True, True, False]).drop(columns=['_o', '_n'])
DET['Comentario'] = DET.Clave.map(cw).fillna(''); DET['ComentarioWeb'] = DET.Comentario
DET = DET[['Categoría', 'Nivel', 'Código SAP', 'Descripción', 'Cantidad', 'Real', 'Flexible', 'Diferencia', 'Estado', 'Comentario', 'ComentarioWeb', 'Clave']]
LP = pd.DataFrame({'Período': ['Con Real', 'Todos'] + todos})
LC = pd.DataFrame({'Coordinador/Jefe': ['(Todos)'] + sorted(x for x in base['Coordinador/Jefe'].unique() if x)})
LR = pd.DataFrame({'Rubro Libro Azul': ['(Todos)'] + sorted(x for x in base['Rubro Libro Azul'].unique() if x)})
LCa = pd.DataFrame({'Categoría': ['(Todas)'] + list(gb['Categoría'])})
MT = pd.DataFrame([{'Archivo': meta.get('archivo', ''), 'Corte': meta.get('corte', ''), 'Actualizado': meta.get('actualizado', ''), 'Filas': meta.get('filas', 0)}])
FE = pd.DataFrame([(c, str(v)) for c, vs in fil.items() for v in vs], columns=['Campo', 'Valor'])

# ---------- 3) libro ----------
wb = load_workbook(small, keep_vba=False)
QT = []
bold = Font(name='Lato', bold=True)
def volcar(ws, df, r0, c0, name, money=(), style='TableStyleMedium2', qname=None, widths=None, quitar=None):
    if quitar:
        for t in list(ws.tables):
            if t == quitar: del ws.tables[t]
    cols = list(df.columns)
    for j, c in enumerate(cols): ws.cell(r0, c0 + j, c)
    vals = df.astype(object).where(pd.notna(df), None).values.tolist()
    for i, row in enumerate(vals, 1):
        for j, v in enumerate(row):
            if isinstance(v, (np.floating, np.integer)): v = v.item()
            if v == '': v = None
            c = ws.cell(r0 + i, c0 + j, v)
            if cols[j] in money: c.number_format = MONEY
    n = max(len(vals), 1)
    ref = f'{L(c0)}{r0}:{L(c0 + len(cols) - 1)}{r0 + n}'
    t = Table(displayName=name, ref=ref); t.tableStyleInfo = TableStyleInfo(name=style, showRowStripes=True); ws.add_table(t)
    if widths is not None:
        for j, c in enumerate(cols): ws.column_dimensions[L(c0 + j)].width = widths.get(c, max(10, min(40, len(c) + 4)))
    QT.append((ws.title, name, ref, cols, qname or name))

# Base y Detalle (mismas tablas y nombres que el original)
ws = wb['Base']; del ws.tables['BaseLibroAzul']; ws.delete_rows(1, ws.max_row)
volcar(ws, base, 1, 1, 'BaseLibroAzul', [x for x in MED if not x.startswith('Cant')], 'TableStyleLight1')
ws = wb['Detalle']; del ws.tables['DetalleLibroAzul']; ws.delete_rows(1, ws.max_row)
volcar(ws, det, 1, 1, 'DetalleLibroAzul', ['Real', 'Flexible'], 'TableStyleLight1')
ws = wb['Categorias']; del ws.tables['CategoriasLA']; ws.delete_rows(1, ws.max_row)
volcar(ws, cats, 1, 1, 'CategoriasLA', style='TableStyleLight1')
# Datos (alimenta la hoja Libro Azul)
ws = wb['Datos']; ws.delete_rows(1, ws.max_row)
volcar(ws, LA, 1, 1, 'LibroAzulDatos', style='TableStyleLight1')
for r in range(2, len(LA) + 2): ws.cell(r, 15).number_format = 'dd/mm/yyyy hh:mm'
# Seguimiento nuevo (sin macros ni segmentaciones)
idx = wb.sheetnames.index('Seguimiento')
del wb['Seguimiento']; del wb['SegAux']
ws = wb.create_sheet('Seguimiento', idx); ws.sheet_view.showGridLines = False; ws.sheet_view.zoomScale = 85
ws['B2'] = '» SEGUIMIENTO'; ws['B2'].font = Font(name='Lato', bold=True, size=20, color=NAVY)
ws['B3'] = "=IFERROR(INDEX(LibroAzulDatos[Corte],1),\"\")"; ws['B3'].font = Font(name='Lato', bold=True, color=ORANGE)
ws['B5'] = 'FILTROS'; ws['B5'].font = bold
ws['E5'] = 'Cambia un filtro y presiona Datos > Actualizar todo.  Comentarios: escribe en la columna Comentario y luego Automatizar > Guardar comentarios.'
ws['E5'].font = Font(name='Lato', size=10, color='6B7682')
par = [('Campo', 'Valor'), ('Filtros del Excel', 'Sí'), ('Período', 'Con Real'), ('Coordinador/Jefe', '(Todos)'), ('Rubro Libro Azul', '(Todos)'), ('Categoría (Detalle)', '(Todas)')]
for i, (a, b) in enumerate(par):
    ws.cell(6 + i, 2, a).font = bold; ws.cell(6 + i, 3, b)
    if i: ws.cell(6 + i, 3).fill = PatternFill('solid', fgColor='FFF3EB')
tp = Table(displayName='Parametros', ref='B6:C11'); tp.tableStyleInfo = TableStyleInfo(name='TableStyleLight1'); ws.add_table(tp)
for row, lst in [(7, '"Sí,No"'), (8, '=lstPeriodo'), (9, '=lstCoordinador'), (10, '=lstRubro'), (11, '=lstCategoria')]:
    dv = DataValidation(type='list', formula1=lst, allow_blank=True, showErrorMessage=False); ws.add_data_validation(dv); dv.add(f'C{row}')
kp = [('Real', '=SUBTOTAL(109,SegGeneral[Real])'), ('Flexible', '=SUBTOTAL(109,SegGeneral[Flexible])'), ('Diferencia', '=SUBTOTAL(109,SegGeneral[Diferencia])'),
      ('Sobregiros', '=COUNTIF(SegGeneral[Diferencia],">0.5")&" categorías · "&COUNTIFS(SegDetalle[Nivel],"Material",SegDetalle[Diferencia],">0.5")&" materiales"')]
for j, (a, f) in enumerate(kp):
    ws.cell(6, 5 + j * 2, a).font = Font(name='Lato', size=10, color='6B7682', bold=True)
    c = ws.cell(7, 5 + j * 2, f); c.font = Font(name='Lato', size=16, bold=True, color=NAVY); c.number_format = MONEY
ws['B13'] = '» GENERAL'; ws['B13'].font = Font(name='Lato', bold=True, size=14, color=NAVY)
ws['D13'] = 'un comentario por Categoría'; ws['D13'].font = Font(name='Lato', size=10, color='6B7682')
volcar(ws, GEN, 14, 2, 'SegGeneral', ['Real', 'Flexible', 'Diferencia'])
r_det = 14 + len(GEN) + 4
ws.cell(r_det - 1, 2, '» DETALLE').font = Font(name='Lato', bold=True, size=14, color=NAVY)
ws.cell(r_det - 1, 4, 'Categoría y sus materiales · filtra la columna Categoría o Nivel · un comentario por Material').font = Font(name='Lato', size=10, color='6B7682')
volcar(ws, DET, r_det, 2, 'SegDetalle', ['Real', 'Flexible', 'Diferencia'], 'TableStyleLight1')
for col, w in zip('ABCDEFGHIJKLMN', [2, 16, 12, 16, 42, 13, 13, 13, 13, 12, 60, 20, 30, 30]): ws.column_dimensions[col].width = w
# General: B Categoría C Descripción D Real E Flexible F Diferencia G Estado H Comentario I ComentarioWeb J Clave
# Detalle: B Categoría C Nivel D Código E Descripción F Cantidad G Real H Flexible I Diferencia J Estado K Comentario L ComentarioWeb M Clave
ws.column_dimensions['C'].width = 36
for c in ['L', 'M']: ws.column_dimensions[c].hidden = True
def regla(rng, op, f, **kw): ws.conditional_formatting.add(rng, CellIsRule(operator=op, formula=[f], **kw))
for rng, kind in [(f'F15:F{r_det - 2}', 'd'), (f'G15:G{r_det - 2}', 'e'), (f'I{r_det + 1}:I200000', 'd'), (f'J{r_det + 1}:J200000', 'e')]:
    if kind == 'd':
        regla(rng, 'greaterThan', '0.5', font=Font(color=RED, bold=True)); regla(rng, 'lessThan', '-0.5', font=Font(color=GREEN, bold=True))
    else:
        regla(rng, 'equal', '"Sobregiro"', font=Font(color='FFFFFF', bold=True), fill=PatternFill('solid', fgColor=RED))
        regla(rng, 'equal', '"Ahorro"', font=Font(color='FFFFFF', bold=True), fill=PatternFill('solid', fgColor=GREEN))
ws.conditional_formatting.add(f'B{r_det + 1}:K200000', FormulaRule(formula=[f'$C{r_det + 1}="Categoría"'], font=Font(bold=True), fill=PatternFill('solid', fgColor='E8ECF0')))
ws.conditional_formatting.add(f'H15:H{r_det - 2}', FormulaRule(formula=['TRUE'], fill=PatternFill('solid', fgColor='FFF3EB')))
ws.conditional_formatting.add(f'K{r_det + 1}:K200000', FormulaRule(formula=[f'$C{r_det + 1}="Material"'], fill=PatternFill('solid', fgColor='FFF3EB')))
ws.freeze_panes = 'C15'
# Comentarios, listas y catálogos (toda la información)
ws = wb.create_sheet('Comentarios'); volcar(ws, com, 1, 1, 'Comentarios', style='TableStyleLight1', widths={})
for nombre, df in catalogos.items():
    ws = wb.create_sheet(nombre.replace('Cat', 'Cat. ', 1)[:31]); volcar(ws, df, 1, 1, nombre, style='TableStyleLight1', widths={})
ws = wb.create_sheet('Listas')
volcar(ws, LP, 1, 1, 'ListaPeriodos', widths={}); volcar(ws, LC, 1, 3, 'ListaCoordinadores', widths={}); volcar(ws, LR, 1, 5, 'ListaRubros', widths={})
volcar(ws, LCa, 1, 7, 'ListaCategorias', widths={}); volcar(ws, MT, 1, 9, 'Meta', widths={}); volcar(ws, FE, 1, 14, 'FiltrosExcel', widths={})
for nm, r in [('lstPeriodo', 'ListaPeriodos[Período]'), ('lstCoordinador', 'ListaCoordinadores[Coordinador/Jefe]'), ('lstRubro', 'ListaRubros[Rubro Libro Azul]'), ('lstCategoria', 'ListaCategorias[Categoría]')]:
    wb.defined_names[nm] = DefinedName(nm, attr_text=r)
for nm in list(wb.defined_names):
    if nm.startswith('Slicer_') or nm.startswith('N2313') or nm.startswith('ExternalData'): del wb.defined_names[nm]
for ws in wb.worksheets:
    for nm in list(ws.defined_names):
        if nm.startswith('ExternalData'): del ws.defined_names[nm]

# Configuración e instrucciones
ws = wb['Configuracion']
for r in range(3, 30):
    for c in range(1, 4): ws.cell(r, c).value = None
filas = [(3, 'Tu nombre (para comentarios)', wb['Configuracion']['B12'].value if False else 'Walter Abimael Xet Perez'),
         (4, 'Repositorio GitHub', 'maquinaria718/libro-azul-taller'), (5, 'Token GitHub (pégalo aquí; no envíes el archivo con el token)', None)]
for r, a, b in filas:
    ws.cell(r, 1, a).font = bold; ws.cell(r, 2, b).fill = PatternFill('solid', fgColor='FFF3EB')
ws.cell(7, 1, 'Sin macros: los datos llegan con Datos > Actualizar todo (Power Query desde GitHub, lo mismo que usa la página).').font = Font(name='Lato', size=10)
ws = wb['Instrucciones']
for r in range(1, 40):
    for c in range(1, 4): ws.cell(r, c).value = None
txt = [('Instrucciones', None),
       ('Para qué sirve', 'Es el Libro Azul sin macros. Toma los datos del Ejecución Ppto (los publica Claude en GitHub cada semana) y los comentarios de la página web.'),
       ('Actualizar', 'Datos > Actualizar todo. Trae Base, Detalle, Categorías, catálogos, la hoja Libro Azul, la Pivot Libro Azul y el Seguimiento.'),
       ('Primera vez en una computadora', 'Si Excel pide acceso a la web: Anónimo > Conectar. Si pide niveles de privacidad: marca "Ignorar los niveles de privacidad" > Guardar.'),
       ('Filtros del Seguimiento', 'En la hoja Seguimiento elige Filtros del Excel, Período, Coordinador/Jefe, Rubro o Categoría y presiona Actualizar todo.'),
       ('Comentarios desde el Excel', 'Escríbelos en la columna Comentario (Seguimiento) y presiona Automatizar > Guardar comentarios. Pide el script a quien te pasó el archivo; necesita tu token en Configuracion!B5.'),
       ('Comentarios desde la página', 'Llegan aquí con Actualizar todo.'),
       ('Cada semana', 'Reemplaza el Ejecución Ppto y pásaselo a Claude; él publica los datos. Aquí solo das Actualizar todo.'),
       ('R-O-F completo', 'Está en la carpeta Datos (un Excel por Origen Datos): no cabe en una sola hoja (5.7 millones de filas).')]
for i, (a, b) in enumerate(txt, 1):
    ws.cell(i if i == 1 else i + 1, 1, a).font = Font(name='Lato', bold=True, size=16 if i == 1 else 11)
    if b: ws.cell(i + 1, 2, b)
ws = wb['Pivot Libro Azul']
ws['A2'] = 'Para traer datos nuevos: Datos > Actualizar todo.'
tmp = out + '.tmp.xlsx'; wb.save(tmp); os.remove(small)

# ---------- 4) Power Query ----------
files = inyectar(tmp, out, QT, open(mfile, encoding='utf-8').read())
print('ok', out, os.path.getsize(out), len(QT), 'tablas', pertxt, coordtxt, len(LA), len(GEN), len(DET))
