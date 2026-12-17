# Arma "Libro Azul Taller.xlsx" (sin macros): Power Query a GitHub + tablas precargadas
import sys, os, json, re, io, zipfile, struct, base64, uuid, shutil, pandas as pd, numpy as np
from openpyxl import Workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.utils import get_column_letter as L

data, out, mfile = sys.argv[1], sys.argv[2], sys.argv[3]
NAVY, ORANGE, RED, GREEN = '1B2A38', 'F36F21', 'C62828', '2E7D32'
ORD = ['11', '12', '1', '2', '3', '4', '5', '6', '7', '8', '9', '10']

def rd(n, num=()):
    d = pd.read_csv(f'{data}/{n}', dtype=str, keep_default_na=False)
    for c in num:
        if c in d: d[c] = pd.to_numeric(d[c], errors='coerce')
    return d
NUMB = ['Val/Mon.so.CO', 'Flexible $', 'R - F', 'Plan Original USD', 'R - O', 'Real 21-22 USD', 'Real 22-23 USD', 'Real 23-24 USD', 'Real 24-25 USD', 'Real 25-26 USD']
base = rd('base.csv', NUMB)
mat = rd('detalle.csv', ['Real', 'Flexible', 'Cantidad'])
cats = rd('categorias.csv')
com = rd('comentarios.csv', ['Real', 'Flexible', 'R - F'])
for c in ['Material', 'Descripción material']:
    if c not in com: com[c] = ''
meta = json.load(open(f'{data}/meta.json', encoding='utf-8'))
fil = json.load(open(f'{data}/filtros.json', encoding='utf-8')).get('principal', {})
filtros_df = pd.DataFrame([(c, str(v)) for c, vs in fil.items() for v in vs], columns=['Campo', 'Valor'])

# ---- misma lógica que las consultas (valores por defecto) ----
g = base[base['Val/Mon.so.CO'].notna()].assign(a=lambda d: d['Val/Mon.so.CO'].abs()).groupby('Período')['a'].sum()
todos = [p for p in ORD if p in set(base['Período'])]
per = [p for p in ORD if g.get(p, 0) > 0.5]
pertxt = 'TODOS' if len(per) == len(todos) else '+'.join(per)
coordtxt = '+'.join(fil.get('Coordinador/Jefe', [])) or 'TODOS'
def filtrar():
    b = base[base['Período'].isin(per)]
    for c, vs in fil.items(): b = b[b[c].isin(vs)]
    return b
bf = filtrar()
MED = [('Real', 'Val/Mon.so.CO'), ('Flexible', 'Flexible $'), ('Original', 'Plan Original USD'), ('R 25-26', 'Real 25-26 USD'), ('R 24-25', 'Real 24-25 USD'), ('R 23-24', 'Real 23-24 USD'), ('R 22-23', 'Real 22-23 USD'), ('R 21-22', 'Real 21-22 USD')]
la = bf.groupby(['Clasificacion Costo', 'Rubro Libro Azul'], dropna=False)[[s for _, s in MED]].sum(min_count=0).reset_index()
la.columns = ['Clasificacion Costo', 'Rubro Libro Azul'] + [n for n, _ in MED]
rows = []
for cc, gg in la.groupby('Clasificacion Costo', sort=True):
    for _, r in gg.sort_values('Rubro Libro Azul').iterrows(): rows.append(r.to_dict())
    t = {'Clasificacion Costo': cc + ' Total', 'Rubro Libro Azul': None}; t.update({n: gg[n].sum() for n, _ in MED}); rows.append(t)
t = {'Clasificacion Costo': 'Grand Total', 'Rubro Libro Azul': None}; t.update({n: la[n].sum() for n, _ in MED}); rows.append(t)
LA = pd.DataFrame(rows); LA['R - F'] = LA['Real'] - LA['Flexible']; LA['R - O'] = LA['Real'] - LA['Original']
LA = LA[['Clasificacion Costo', 'Rubro Libro Azul', 'Real', 'Flexible', 'R - F', 'Original', 'R - O', 'R 25-26', 'R 24-25', 'R 23-24', 'R 22-23', 'R 21-22']]

gb = bf.groupby('Centro de coste')[['Val/Mon.so.CO', 'Flexible $']].sum().reset_index()
gb.columns = ['Categoría', 'Real', 'Flexible']
gb = gb[(gb['Categoría'] != '') & ((gb.Real.abs() > 0.5) | (gb.Flexible.abs() > 0.5))]
gb = gb.merge(cats[['CAT', 'Descripción categoría']].drop_duplicates('CAT').rename(columns={'CAT': 'Categoría', 'Descripción categoría': 'Descripción'}), how='left')
gb['Diferencia'] = gb.Real - gb.Flexible
est = lambda d: 'Sobregiro' if d > 0.5 else ('Ahorro' if d < -0.5 else '')
gb['Estado'] = gb.Diferencia.map(est)
gb = gb.sort_values('Diferencia', ascending=False).reset_index(drop=True); gb['Orden'] = gb.index + 1
cw = dict(zip(com.Clave, com.Comentario))
GEN = gb.assign(Clave=lambda d: 'G|' + pertxt + '|' + coordtxt + '|' + d['Categoría'])
GEN['Comentario'] = GEN.Clave.map(cw).fillna(''); GEN['ComentarioWeb'] = GEN['Comentario']
GEN = GEN[['Categoría', 'Descripción', 'Real', 'Flexible', 'Diferencia', 'Estado', 'Comentario', 'ComentarioWeb', 'Clave']]

pares = bf[['Centro de coste', 'Clase de coste']].drop_duplicates()
m = mat[mat['Período'].isin(per)].merge(pares)
m = m.groupby(['Centro de coste', 'Material', 'Descripción material'])[['Cantidad', 'Real', 'Flexible']].sum().reset_index()
m = m[(m.Real.abs() > 0.5) | (m.Flexible.abs() > 0.5) | (m.Cantidad != 0)].merge(gb[['Categoría', 'Orden']].rename(columns={'Categoría': 'Centro de coste'}))
m['Diferencia'] = m.Real - m.Flexible
D1 = pd.DataFrame({'Categoría': m['Centro de coste'], 'Nivel': 'Material', 'Código SAP': m.Material, 'Descripción': m['Descripción material'],
                   'Cantidad': m.Cantidad.replace(0, np.nan), 'Real': m.Real, 'Flexible': m.Flexible, 'Diferencia': m.Diferencia,
                   'Estado': m.Diferencia.map(est), 'Clave': 'M|' + pertxt + '|' + m['Centro de coste'] + '|' + np.where(m.Material != '', m.Material, m['Descripción material']), '_o': m.Orden, '_n': 1})
D0 = pd.DataFrame({'Categoría': gb['Categoría'], 'Nivel': 'Categoría', 'Código SAP': None, 'Descripción': gb['Descripción'], 'Cantidad': np.nan,
                   'Real': gb.Real, 'Flexible': gb.Flexible, 'Diferencia': gb.Diferencia, 'Estado': gb.Estado, 'Clave': 'CAT|' + gb['Categoría'], '_o': gb.Orden, '_n': 0})
DET = pd.concat([D0, D1]).sort_values(['_o', '_n', 'Diferencia'], ascending=[True, True, False]).drop(columns=['_o', '_n'])
DET['Comentario'] = DET.Clave.map(cw).fillna(''); DET['ComentarioWeb'] = DET['Comentario']
DET = DET[['Categoría', 'Nivel', 'Código SAP', 'Descripción', 'Cantidad', 'Real', 'Flexible', 'Diferencia', 'Estado', 'Comentario', 'ComentarioWeb', 'Clave']]

LP = pd.DataFrame({'Período': ['Con Real', 'Todos'] + todos})
LC = pd.DataFrame({'Coordinador/Jefe': ['(Todos)'] + sorted(x for x in base['Coordinador/Jefe'].unique() if x)})
LR = pd.DataFrame({'Rubro Libro Azul': ['(Todos)'] + sorted(x for x in base['Rubro Libro Azul'].unique() if x)})
LCa = pd.DataFrame({'Categoría': ['(Todas)'] + list(gb['Categoría'])})
MT = pd.DataFrame([{'Archivo': meta.get('archivo', ''), 'Corte': meta.get('corte', ''), 'Actualizado': meta.get('actualizado', ''), 'Filas': meta.get('filas', 0)}])
basex = base.copy(); matx = mat.copy()

# ---- libro ----
wb = Workbook()
bold = Font(name='Lato', bold=True); hdr = Font(name='Lato', bold=True, color='FFFFFF', size=11)
title = Font(name='Lato', bold=True, size=20, color=NAVY); sub = Font(name='Lato', size=10, color='6B7682')
MONEY = '$#,##0;-$#,##0;$0'
QT = []  # (sheet, tablename, ref, columns)

def tabla(ws, df, r0, c0, name, style='TableStyleLight1', money=(), widths=None, qname=None):
    cols = list(df.columns)
    for j, c in enumerate(cols): ws.cell(r0, c0 + j, c)
    vals = df.astype(object).where(pd.notna(df), None).values.tolist()
    for i, row in enumerate(vals, 1):
        for j, v in enumerate(row):
            if isinstance(v, (np.floating, np.integer)): v = v.item()
            if v == '': v = None
            cell = ws.cell(r0 + i, c0 + j, v)
            if cols[j] in money: cell.number_format = MONEY
    n = max(len(vals), 1)
    if not vals:
        for j in range(len(cols)): ws.cell(r0 + 1, c0 + j, None)
    ref = f'{L(c0)}{r0}:{L(c0 + len(cols) - 1)}{r0 + n}'
    t = Table(displayName=name, ref=ref); t.tableStyleInfo = TableStyleInfo(name=style, showRowStripes=True)
    ws.add_table(t)
    for j, c in enumerate(cols):
        ws.column_dimensions[L(c0 + j)].width = (widths or {}).get(c, max(10, min(40, len(c) + 4)))
    QT.append((ws.title, name, ref, cols, qname or name))
    return ref

def encabezado(ws, t, s):
    ws['A1'] = '» ' + t; ws['A1'].font = title
    ws['A2'] = s; ws['A2'].font = sub
    ws.sheet_view.showGridLines = False

# Inicio
ws = wb.active; ws.title = 'Inicio'
encabezado(ws, 'LIBRO AZUL TALLER', 'Datos > Actualizar todo trae lo último de GitHub (lo mismo que la página).')
ws['A3'] = '=IFERROR(INDEX(Meta[Corte],1),"")'; ws['A3'].font = Font(name='Lato', bold=True, color=ORANGE, size=12)
ws['A5'] = 'FILTROS'; ws['A5'].font = bold
par = pd.DataFrame({'Campo': ['Filtros del Excel', 'Período', 'Coordinador/Jefe', 'Rubro Libro Azul', 'Categoría (Detalle)'],
                    'Valor': ['Sí', 'Con Real', '(Todos)', '(Todos)', '(Todas)']})
for j, c in enumerate(par.columns): ws.cell(6, 1 + j, c)
for i, r in enumerate(par.values.tolist(), 7):
    ws.cell(i, 1, r[0]).font = bold; ws.cell(i, 2, r[1]).fill = PatternFill('solid', fgColor='FFF3EB')
tp = Table(displayName='Parametros', ref='A6:B11'); tp.tableStyleInfo = TableStyleInfo(name='TableStyleLight1'); ws.add_table(tp)
ws.column_dimensions['A'].width = 24; ws.column_dimensions['B'].width = 34; ws.column_dimensions['D'].width = 90
for row, lst in [(7, '"Sí,No"'), (8, '=lstPeriodo'), (9, '=lstCoordinador'), (10, '=lstRubro'), (11, '=lstCategoria')]:
    dv = DataValidation(type='list', formula1=lst, allow_blank=True, showErrorMessage=False); ws.add_data_validation(dv); dv.add(f'B{row}')
ayuda = ['CÓMO SE USA',
         '1. Cambia los filtros de la izquierda (lista desplegable) y presiona Datos > Actualizar todo.',
         '   • Filtros del Excel = Sí aplica los mismos filtros del Libro Azul del Excel pesado (Clase de coste, Categoria, Centro de coste, Coordinador/Jefe).',
         '   • Período: Con Real (los meses que ya tienen gasto), Todos, o uno o varios separados por coma (ej. 11,12).',
         '   • Categoría (Detalle): elige una para ver solo sus materiales en la hoja Detalle.',
         '2. Comentarios: escríbelos en la columna Comentario de las hojas General y Detalle.',
         '   Para subirlos a la página: Automatizar > Guardar comentarios (Office Script). Lo que escriban en la página llega aquí con Actualizar todo.',
         '3. Cada semana: Claude procesa el Excel pesado nuevo y publica los datos; aquí solo das Actualizar todo.',
         '4. Primera vez en una computadora: si Excel pregunta por el acceso a la web elige Anónimo > Conectar;',
         '   si pregunta por niveles de privacidad marca "Ignorar los niveles de privacidad" > Guardar.']
for i, t in enumerate(ayuda): ws.cell(5 + i, 4, t).font = bold if i == 0 else Font(name='Lato', size=10)
# KPIs
ws['A13'] = 'RESUMEN (Seguimiento)'; ws['A13'].font = bold
kp = [('Real', '=SUM(General[Real])'), ('Flexible', '=SUM(General[Flexible])'), ('Diferencia', '=SUM(General[Diferencia])'),
      ('Sobregiros (categorías)', '=COUNTIF(General[Diferencia],">0.5")'), ('Sobregiros (materiales)', '=COUNTIFS(Detalle[Nivel],"Material",Detalle[Diferencia],">0.5")')]
for i, (a, f) in enumerate(kp, 14):
    ws.cell(i, 1, a).font = bold; c = ws.cell(i, 2, f); c.number_format = MONEY if i < 17 else '0'; c.font = Font(name='Lato', size=12, bold=True)

# Libro Azul
ws = wb.create_sheet('Libro Azul'); encabezado(ws, 'LIBRO AZUL', 'Agrupado por Clasificación Costo y Rubro Libro Azul · filtros en la hoja Inicio')
ws['A3'] = '=IFERROR(INDEX(Meta[Corte],1),"")'; ws['A3'].font = Font(name='Lato', bold=True, color=ORANGE)
money_la = ['Real', 'Flexible', 'R - F', 'Original', 'R - O', 'R 25-26', 'R 24-25', 'R 23-24', 'R 22-23', 'R 21-22']
ref = tabla(ws, LA, 5, 1, 'LibroAzul', 'TableStyleMedium2', money_la, {'Clasificacion Costo': 26, 'Rubro Libro Azul': 32})
ws.freeze_panes = 'C6'
ws.conditional_formatting.add('A6:L400', FormulaRule(formula=['RIGHT($A6,5)="Total"'], font=Font(bold=True), fill=PatternFill('solid', fgColor='E8ECF0')))
for col in ['E', 'G']:
    ws.conditional_formatting.add(f'{col}6:{col}400', CellIsRule(operator='greaterThan', formula=['0.5'], font=Font(color=RED, bold=True)))
    ws.conditional_formatting.add(f'{col}6:{col}400', CellIsRule(operator='lessThan', formula=['-0.5'], font=Font(color=GREEN, bold=True)))

def estados(ws, c_dif, c_est, c_com, r0):
    ws.conditional_formatting.add(f'{c_dif}{r0}:{c_dif}100000', CellIsRule(operator='greaterThan', formula=['0.5'], font=Font(color=RED, bold=True)))
    ws.conditional_formatting.add(f'{c_dif}{r0}:{c_dif}100000', CellIsRule(operator='lessThan', formula=['-0.5'], font=Font(color=GREEN, bold=True)))
    ws.conditional_formatting.add(f'{c_est}{r0}:{c_est}100000', CellIsRule(operator='equal', formula=['"Sobregiro"'], font=Font(color='FFFFFF', bold=True), fill=PatternFill('solid', fgColor=RED)))
    ws.conditional_formatting.add(f'{c_est}{r0}:{c_est}100000', CellIsRule(operator='equal', formula=['"Ahorro"'], font=Font(color='FFFFFF', bold=True), fill=PatternFill('solid', fgColor=GREEN)))

# General
ws = wb.create_sheet('General'); encabezado(ws, 'GENERAL', 'Un comentario por Categoría (Centro de coste) · escribe en Comentario y guarda con Automatizar > Guardar comentarios')
ws['A3'] = 'Total'; ws['A3'].font = bold
for col, f in [('C', '=SUBTOTAL(109,General[Real])'), ('D', '=SUBTOTAL(109,General[Flexible])'), ('E', '=SUBTOTAL(109,General[Diferencia])')]:
    ws[f'{col}3'] = f; ws[f'{col}3'].number_format = MONEY; ws[f'{col}3'].font = bold
tabla(ws, GEN, 5, 1, 'General', 'TableStyleMedium2', ['Real', 'Flexible', 'Diferencia'], {'Categoría': 16, 'Descripción': 36, 'Estado': 12, 'Comentario': 70, 'ComentarioWeb': 20, 'Clave': 30})
ws.column_dimensions['H'].hidden = True; ws.column_dimensions['I'].hidden = True
ws.freeze_panes = 'B6'; estados(ws, 'E', 'F', 'G', 6)

# Detalle
ws = wb.create_sheet('Detalle'); encabezado(ws, 'DETALLE', 'Categoría y sus materiales (filtra la columna Categoría o Nivel) · un comentario por Material')
ws['A3'] = 'Total'; ws['A3'].font = bold
for col, cn in [('F', 'Real'), ('G', 'Flexible'), ('H', 'Diferencia')]:
    ws[f'{col}3'] = f'=SUMIFS(Detalle[{cn}],Detalle[Nivel],"Categoría")'; ws[f'{col}3'].number_format = MONEY; ws[f'{col}3'].font = bold
tabla(ws, DET, 5, 1, 'Detalle', 'TableStyleLight1', ['Real', 'Flexible', 'Diferencia'], {'Categoría': 14, 'Nivel': 11, 'Código SAP': 16, 'Descripción': 42, 'Cantidad': 11, 'Estado': 12, 'Comentario': 60, 'ComentarioWeb': 20, 'Clave': 30})
ws.column_dimensions['K'].hidden = True; ws.column_dimensions['L'].hidden = True
ws.freeze_panes = 'C6'; estados(ws, 'H', 'I', 'J', 6)
ws.conditional_formatting.add('A6:J100000', FormulaRule(formula=['$B6="Categoría"'], font=Font(bold=True), fill=PatternFill('solid', fgColor='E8ECF0')))
ws.conditional_formatting.add('J6:J100000', FormulaRule(formula=['$B6="Material"'], fill=PatternFill('solid', fgColor='FFF3EB')))

# Datos
ws = wb.create_sheet('Base'); tabla(ws, basex, 1, 1, 'Base', 'TableStyleLight1', NUMB)
ws = wb.create_sheet('Materiales'); tabla(ws, matx, 1, 1, 'Materiales', 'TableStyleLight1', ['Real', 'Flexible'])
ws = wb.create_sheet('Categorias'); tabla(ws, cats, 1, 1, 'Categorias')
ws = wb.create_sheet('Comentarios'); tabla(ws, com, 1, 1, 'Comentarios')
ws = wb.create_sheet('Listas')
tabla(ws, LP, 1, 1, 'ListaPeriodos'); tabla(ws, LC, 1, 3, 'ListaCoordinadores'); tabla(ws, LR, 1, 5, 'ListaRubros'); tabla(ws, LCa, 1, 7, 'ListaCategorias')
tabla(ws, MT, 1, 9, 'Meta'); tabla(ws, filtros_df, 1, 14, 'FiltrosExcel')
for nm, r in [('lstPeriodo', 'ListaPeriodos[Período]'), ('lstCoordinador', 'ListaCoordinadores[Coordinador/Jefe]'), ('lstRubro', 'ListaRubros[Rubro Libro Azul]'), ('lstCategoria', 'ListaCategorias[Categoría]')]:
    wb.defined_names[nm] = DefinedName(nm, attr_text=r)
ws = wb.create_sheet('Configuracion'); encabezado(ws, 'CONFIGURACIÓN', 'Solo para guardar comentarios desde el Excel (Office Script)')
ws['A4'] = 'Token de GitHub'; ws['A5'] = 'Tu nombre'; ws['A6'] = 'Repositorio'; ws['B6'] = 'maquinaria718/libro-azul-taller'
for c in ('A4', 'A5', 'A6'): ws[c].font = bold
ws['B4'].fill = ws['B5'].fill = PatternFill('solid', fgColor='FFF3EB')
ws['A8'] = 'No compartas este archivo con el token escrito en B4. Si lo vas a enviar, borra B4 antes.'; ws['A8'].font = Font(name='Lato', color=RED, bold=True)
ws.column_dimensions['A'].width = 22; ws.column_dimensions['B'].width = 60
tmp = out + '.tmp.xlsx'; wb.save(tmp)

# ---- Power Query: consultas, conexiones y tablas de consulta ----
M = open(mfile, encoding='utf-8').read()
cargadas = {q for _, _, _, _, q in QT}
todas = re.findall(r'shared\s+(#"[^"]+"|[A-Za-z_]\w*)\s*=', M)
todas = [x.strip('#"') if x.startswith('#') else x for x in todas]
def entries(name):
    if name in cargadas:
        return f'<Entry Type="IsPrivate" Value="l0" /><Entry Type="ResultType" Value="sTable" /><Entry Type="FillEnabled" Value="l1" /><Entry Type="FillToDataModelEnabled" Value="l0" /><Entry Type="FillObjectType" Value="sTable" /><Entry Type="FillTarget" Value="s{name}" /><Entry Type="FillStatus" Value="sComplete" /><Entry Type="NavigationStepName" Value="sNavigation" />'
    return '<Entry Type="IsPrivate" Value="l0" /><Entry Type="FillEnabled" Value="l0" /><Entry Type="FillToDataModelEnabled" Value="l0" /><Entry Type="FillObjectType" Value="sConnectionOnly" /><Entry Type="FillStatus" Value="sComplete" /><Entry Type="NavigationStepName" Value="sNavigation" />'
from urllib.parse import quote
items = '<Item><ItemLocation><ItemType>AllFormulas</ItemType><ItemPath /></ItemLocation><StableEntries /></Item>' + ''.join(
    f'<Item><ItemLocation><ItemType>Formula</ItemType><ItemPath>Section1/{quote(n)}</ItemPath></ItemLocation><StableEntries>{entries(n)}</StableEntries></Item>' for n in todas)
metaxml = ('\ufeff<?xml version="1.0" encoding="utf-8"?><LocalPackageMetadataFile xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><Items>' + items + '</Items></LocalPackageMetadataFile>').encode('utf-8')
bz = io.BytesIO()
with zipfile.ZipFile(bz, 'w', zipfile.ZIP_DEFLATED) as z:
    z.writestr('[Content_Types].xml', '\ufeff<?xml version="1.0" encoding="utf-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="text/xml" /><Default Extension="m" ContentType="text/plain" /></Types>')
    z.writestr('Config/Package.xml', '\ufeff<?xml version="1.0" encoding="utf-8"?><Package xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><Version>2.160.1228.0</Version><MinVersion>2.21.0.0</MinVersion><Culture>es-GT</Culture></Package>')
    z.writestr('Formulas/Section1.m', M)
pkg = bz.getvalue()
perm = '\ufeff<?xml version="1.0" encoding="utf-8"?><PermissionList xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><CanEvaluateFuturePackages>false</CanEvaluateFuturePackages><FirewallEnabled>true</FirewallEnabled></PermissionList>'.encode('utf-8')
empty_zip = b'PK\x05\x06' + b'\x00' * 18
metablk = struct.pack('<II', 0, len(metaxml)) + metaxml + struct.pack('<I', len(empty_zip)) + empty_zip
dm = struct.pack('<II', 0, len(pkg)) + pkg + struct.pack('<I', len(perm)) + perm + struct.pack('<I', len(metablk)) + metablk + struct.pack('<I', 0)
item = ('\ufeff<?xml version="1.0" encoding="utf-16"?><DataMashup xmlns="http://schemas.microsoft.com/DataMashup">' + base64.b64encode(dm).decode() + '</DataMashup>').encode('utf-16-le')

zin = zipfile.ZipFile(tmp); files = {n: zin.read(n) for n in zin.namelist()}
ct = files['[Content_Types].xml'].decode()
wbx = files['xl/workbook.xml'].decode(); wbr = files['xl/_rels/workbook.xml.rels'].decode()
sheets = re.findall(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wbx)
rid = dict(re.findall(r'Id="([^"]+)"[^>]*Target="([^"]+)"', wbr)); rid.update({b: a for a, b in re.findall(r'Target="([^"]+)"[^>]*Id="([^"]+)"', wbr)})
conns = []; dnames = []
esc = lambda s: s.replace('&', '&amp;').replace('"', '&quot;').replace('<', '&lt;')
for k, (sheet, tname, ref, cols, qname) in enumerate(QT, 1):
    # buscar el xml de la tabla
    tf = [n for n in files if n.startswith('xl/tables/') and f'displayName="{tname}"' in files[n].decode()][0]
    tx = files[tf].decode()
    tx = tx.replace('<table ', '<table tableType="queryTable" ', 1)
    def colfix(mm, c=[0]):
        c[0] += 1; i = c[0]
        return mm.group(0).replace('<tableColumn ', f'<tableColumn queryTableFieldId="{i}" ', 1)
    cnt = [0]
    tx = re.sub(r'<tableColumn [^>]*?/?>', lambda mm: (cnt.__setitem__(0, cnt[0] + 1) or mm.group(0).replace('<tableColumn ', f'<tableColumn uniqueName="{cnt[0]}" queryTableFieldId="{cnt[0]}" ', 1)), tx)
    files[tf] = tx.encode()
    qt = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<queryTable xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="ExternalData_{k}" connectionId="{k}" autoFormatId="16" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="0">'
          f'<queryTableRefresh nextId="{len(cols) + 1}"><queryTableFields count="{len(cols)}">' +
          ''.join(f'<queryTableField id="{i}" name="{esc(c)}" tableColumnId="{i}"/>' for i, c in enumerate(cols, 1)) + '</queryTableFields></queryTableRefresh></queryTable>')
    files[f'xl/queryTables/queryTable{k}.xml'] = qt.encode()
    rel = tf.replace('xl/tables/', 'xl/tables/_rels/') + '.rels'
    files[rel] = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/queryTable" Target="../queryTables/queryTable{k}.xml"/></Relationships>'.encode()
    ct = ct.replace('</Types>', f'<Override PartName="/xl/queryTables/queryTable{k}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml"/></Types>')
    loc = qname if re.fullmatch(r'\w+', qname) else f'&quot;{qname}&quot;'
    conns.append(f'<connection id="{k}" keepAlive="1" name="Query - {esc(qname)}" description="Connection to the \'{esc(qname)}\' query in the workbook." type="5" refreshedVersion="8" background="1" saveData="1"><dbPr connection="Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location={loc};Extended Properties=&quot;&quot;" command="SELECT * FROM [{esc(qname)}]"/></connection>')
    si = [i for i, (n, _) in enumerate(sheets) if n == sheet][0]
    a, b = ref.split(':')
    absr = lambda x: '$' + re.match(r'[A-Z]+', x).group(0) + '$' + re.search(r'\d+', x).group(0)
    dnames.append(f'<definedName name="ExternalData_{k}" localSheetId="{si}" hidden="1">\'{sheet}\'!{absr(a)}:{absr(b)}</definedName>')
files['xl/connections.xml'] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<connections xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' + ''.join(conns) + '</connections>').encode()
ct = ct.replace('</Types>', '<Override PartName="/xl/connections.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml"/><Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/></Types>')
wbr = wbr.replace('</Relationships>', '<Relationship Id="rIdCn1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/connections" Target="connections.xml"/><Relationship Id="rIdCx1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/></Relationships>')
if '<definedNames>' in wbx: wbx = wbx.replace('<definedNames>', '<definedNames>' + ''.join(dnames))
else: wbx = wbx.replace('</sheets>', '</sheets><definedNames>' + ''.join(dnames) + '</definedNames>')
files['xl/workbook.xml'] = wbx.encode(); files['xl/_rels/workbook.xml.rels'] = wbr.encode(); files['[Content_Types].xml'] = ct.encode()
gid = '{' + str(uuid.uuid4()).upper() + '}'
files['customXml/item1.xml'] = item
files['customXml/itemProps1.xml'] = f'<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n<ds:datastoreItem ds:itemID="{gid}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="http://schemas.microsoft.com/DataMashup"/></ds:schemaRefs></ds:datastoreItem>'.encode()
files['customXml/_rels/item1.xml.rels'] = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps1.xml"/></Relationships>'
with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
    for n in ['[Content_Types].xml'] + [n for n in files if n != '[Content_Types].xml']: z.writestr(n, files[n])
os.remove(tmp)
print('ok', out, os.path.getsize(out), 'consultas', len(todas), 'tablas', len(QT), 'LA', len(LA), 'GEN', len(GEN), 'DET', len(DET), pertxt, coordtxt)
