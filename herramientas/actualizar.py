# Actualiza los datos del Libro Azul Taller a partir del Excel pesado (Ejecución Ppto Maquinaria ...)
#   python3 actualizar.py "<archivo pesado.xlsx>" <carpeta datos parquet> <carpeta data del repo>
# Sin Excel ni macros: lee el Modelo de Datos directo del archivo.
import sys, os, re, json, zipfile, html, datetime, duckdb, pandas as pd
import pyarrow as pa, pyarrow.parquet as pq
from pbixray import PBIXRay

src, pq_dir, out = sys.argv[1], sys.argv[2], sys.argv[3]
os.makedirs(pq_dir, exist_ok=True); os.makedirs(out, exist_ok=True)

# 1) Modelo de Datos -> parquet
m = PBIXRay(src, on_disk=True)
ya = os.path.exists(f'{pq_dir}/R-O-F.parquet') and os.path.getmtime(f'{pq_dir}/R-O-F.parquet') > os.path.getmtime(src)
for n in ([] if ya else m.tables):
    if n == 'R-O-F':
        w = None
        for ch in m.iter_table(n, chunk_size=200000, strings_as_categorical=False):
            ch = ch.reset_index(drop=True)
            for c in ch.columns:
                if ch[c].dtype == object: ch[c] = ch[c].astype('string')
            tb = pa.Table.from_pandas(ch, preserve_index=False)
            if w is None: w = pq.ParquetWriter(f'{pq_dir}/{n}.parquet', tb.schema)
            else: tb = tb.cast(w.schema)
            w.write_table(tb)
        w.close()
    else:
        m.get_table(n).to_parquet(f'{pq_dir}/{n}.parquet')
    print('tabla', n, flush=True)

c = duckdb.connect()
c.execute(f"create view r as select * from '{pq_dir}/R-O-F.parquet'")
c.execute(f"create view k as select * from '{pq_dir}/Clasificacion.parquet'")

def csv(df, path):
    df.to_csv(path, index=False, float_format='%.2f', lineterminator='\n')

# 2) Base (igual que la macro: R-O-F + Clasificacion, solo filas con algún valor)
base = c.execute('''
select r."Período", k."Coordinador/Jefe", k."Clasificacion Costo", k."Rubro Libro Azul", k."Categoria", k."Actividad S4",
       r."Centro de coste", r."Clase de coste", r."Denom.clase de coste", r."Objeto",
       sum(r."Val/Mon.so.CO") "Val/Mon.so.CO", sum(r."Flexible $") "Flexible $",
       coalesce(sum(r."Val/Mon.so.CO"),0)-coalesce(sum(r."Flexible $"),0) "R - F",
       sum(r."Plan Original USD") "Plan Original USD",
       coalesce(sum(r."Val/Mon.so.CO"),0)-coalesce(sum(r."Plan Original USD"),0) "R - O",
       sum(r."Real 21-22 USD") "Real 21-22 USD", sum(r."Real 22-23 USD") "Real 22-23 USD", sum(r."Real 23-24 USD") "Real 23-24 USD",
       sum(r."Real 24-25 USD") "Real 24-25 USD", sum(r."Real 25-26 USD") "Real 25-26 USD"
from r left join k on r."CeCo-Cuenta" = k."CeCo-Cuenta"
group by all
having coalesce(sum(abs(r."Val/Mon.so.CO")),0)+coalesce(sum(abs(r."Flexible $")),0)+coalesce(sum(abs(r."Plan Original USD")),0)
     +coalesce(sum(abs(r."Real 21-22 USD")),0)+coalesce(sum(abs(r."Real 22-23 USD")),0)+coalesce(sum(abs(r."Real 23-24 USD")),0)
     +coalesce(sum(abs(r."Real 24-25 USD")),0)+coalesce(sum(abs(r."Real 25-26 USD")),0) > 0.004
order by 1,7,8''').fetchdf()
csv(base, f'{out}/base.csv'); print('base', len(base))

# 3) Detalle: solo materiales, con Real o Flexible de la temporada
det = c.execute('''
select "Período", "Centro de coste", "Clase de coste", "Material", "Descripción material",
       sum("Val/Mon.so.CO") "Real", sum("Flexible $") "Flexible", sum("Cantidad total reg.") "Cantidad"
from r
where (coalesce("Material",'')<>'' or coalesce("Descripción material",'')<>'')
  and ("Val/Mon.so.CO" is not null or "Flexible $" is not null)
group by all
having abs(coalesce(sum("Val/Mon.so.CO"),0))+abs(coalesce(sum("Flexible $"),0))+abs(coalesce(sum("Cantidad total reg."),0)) > 0.004
order by 1,2,3,4''').fetchdf()
csv(det, f'{out}/detalle.csv'); print('detalle', len(det))

# 4) Filtros del Libro Azul y texto de corte (de la hoja "Libro Azul" del pesado)
z = zipfile.ZipFile(src)
wb = z.read('xl/workbook.xml').decode(); rels = z.read('xl/_rels/workbook.xml.rels').decode()
rid = dict(re.findall(r'Id="([^"]+)"[^>]*Target="([^"]+)"', rels)); rid.update({b: a for a, b in re.findall(r'Target="([^"]+)"[^>]*Id="([^"]+)"', rels)})
sh = re.search(r'<sheet name="Libro Azul"[^>]*r:id="([^"]+)"', wb).group(1)
path = 'xl/' + rid[sh].replace('/xl/', '')
srel = z.read(path.replace('worksheets/', 'worksheets/_rels/') + '.rels').decode()
claves = {'PivotTable2': 'principal', 'PivotTable7': 'real_por_rubro', 'PivotTable3': 'servicios_internos'}
filtros = {}
for t in re.findall(r'Target="([^"]*pivotTable[^"]*)"', srel):
    x = z.read('xl/' + t.replace('../', '')).decode()
    name = re.search(r'<pivotTableDefinition[^>]*name="([^"]+)"', x).group(1)
    hiers = re.findall(r'<pivotHierarchy\b[^>]*?(?:/>|>.*?</pivotHierarchy>)', x, re.S)
    d = {}
    for pf in re.findall(r'<pageField [^>]*>', x):
        h = int(re.search(r'hier="(\d+)"', pf).group(1))
        mem = [html.unescape(v) for v in re.findall(r'<member name="([^"]+)"', hiers[h])]
        if not mem:
            nm = re.search(r'name="([^"]+)"', pf)
            mem = [html.unescape(nm.group(1))] if nm else []
        vals = [re.search(r'&\[(.*)\]$', v).group(1) for v in mem if re.search(r'&\[(.*)\]$', v)]
        campo = re.search(r'\]\.\[([^\]]+)\]\.&', mem[0]).group(1) if mem else None
        if campo and vals: d[campo] = vals
    filtros[claves.get(name, name)] = d
json.dump(filtros, open(f'{out}/filtros.json', 'w', encoding='utf-8'), ensure_ascii=False)
# corte: celda I2 de "Libro Azul"
ss = [html.unescape(re.sub(r'<[^>]+>', '', s)) for s in re.findall(r'<si>(.*?)</si>', z.read('xl/sharedStrings.xml').decode(), re.S)]
sx = z.read(path).decode()
cel = re.search(r'<c r="I2"([^>]*)>\s*(?:<f>[^<]*</f>)?\s*<v>([^<]*)</v>', sx)
corte = (ss[int(cel.group(2))] if cel and 't="s"' in cel.group(1) else (cel.group(2) if cel else '')).strip()
meta = {'archivo': os.environ.get('NOMBRE', os.path.basename(src)), 'corte': corte,
        'actualizado': datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=-6))).isoformat(timespec='seconds'),
        'autor': 'Claude', 'filas': len(base)}
json.dump(meta, open(f'{out}/meta.json', 'w', encoding='utf-8'), ensure_ascii=False)
print(json.dumps(meta, ensure_ascii=False)); print({k: {a: len(b) for a, b in v.items()} for k, v in filtros.items()})

# 5) Datos completos para el Excel (comprimidos): Base con todas las columnas, Detalle completo y catálogos
import gzip
ex = f'{out}/excel'; os.makedirs(ex, exist_ok=True); os.makedirs(f'{ex}/catalogos', exist_ok=True)
dimsR = ['Centro de coste', 'Clase de coste', 'Denom.clase de coste', 'Período', 'Origen Datos', 'CeCo-Cuenta', 'Objeto']
dimsK = ['Sociedad', 'CUENTA S4 HANA', 'Tipo Cat', 'Categoria', 'Actividad S4', 'Clasificacion Costo', 'Zcta', 'Rubro Libro Azul', 'Proceso/Departamento', 'Coordinador/Jefe', 'Supervisor', 'Familia Maq.', 'Denom. Cuenta contable', 'Column16', 'Maq.Fam']
med = ['Cantidad total reg.', 'Val/Mon.so.CO', 'Cantidad total reg. Original Plan', 'Plan Original USD', 'Cant. Flex', 'Flexible $', 'Estandar UN', 'Estandar USD', 'HK Real',
       'Cant. 21-22', 'Real 21-22 USD', 'Real 21-22 Q', 'Cant. 22-23', 'Real 22-23 USD', 'Real 22-23 Q', 'Cant. 23-24', 'Real 23-24 USD', 'Real 23-24 Q',
       'Cant. 24-25', 'Real 24-25 USD', 'Real 24-25 Q', 'Cant. 25-26', 'Real 25-26 USD', 'Real 25-26 Q']
q = lambda x: '"' + x + '"'
sel = ', '.join([f'r.{q(d)}' for d in dimsR] + [f'k.{q(d)}' for d in dimsK] + [f'sum(r.{q(m)}) {q(m)}' for m in med]
               + ['coalesce(sum(r."Val/Mon.so.CO"),0)-coalesce(sum(r."Flexible $"),0) "R - F"', 'coalesce(sum(r."Val/Mon.so.CO"),0)-coalesce(sum(r."Plan Original USD"),0) "R - O"'])
hav = '+'.join(f'coalesce(sum(abs(r.{q(m)})),0)' for m in med)
bc = c.execute(f'select {sel} from r left join k on r."CeCo-Cuenta" = k."CeCo-Cuenta" group by all having {hav} > 0.004 order by 1,2,4').fetchdf()
with gzip.open(f'{ex}/base_completa.csv.gz', 'wt', encoding='utf-8', newline='') as fh: bc.to_csv(fh, index=False, float_format='%.4f', lineterminator='\n')
print('base completa', len(bc))
dc = c.execute('''select "Período", "Centro de coste", "Clase de coste", "Material", "Descripción material", "Texto de pedido", "Denominación", "Texto cab.documento",
       sum("Val/Mon.so.CO") "Real", sum("Flexible $") "Flexible", sum("Cantidad total reg.") "Cantidad"
from r where "Val/Mon.so.CO" is not null or "Flexible $" is not null
group by all
having abs(coalesce(sum("Val/Mon.so.CO"),0))+abs(coalesce(sum("Flexible $"),0))+abs(coalesce(sum("Cantidad total reg."),0)) > 0.004
order by 1,2,3,4''').fetchdf()
with gzip.open(f'{ex}/detalle_completo.csv.gz', 'wt', encoding='utf-8', newline='') as fh: dc.to_csv(fh, index=False, float_format='%.4f', lineterminator='\n')
print('detalle completo', len(dc))
import glob as _g
for p in sorted(_g.glob(f'{pq_dir}/*.parquet')):
    n = os.path.basename(p)[:-8]
    if n == 'R-O-F': continue
    d = pd.read_parquet(p)
    for col in d.columns:
        if str(d[col].dtype).startswith('datetime'): d[col] = d[col].dt.strftime('%Y-%m-%d')
    qn = 'Cat' + ''.join(w.capitalize() for w in n.replace('ó', 'o').split())
    with gzip.open(f'{ex}/catalogos/{qn}.csv.gz', 'wt', encoding='utf-8', newline='') as fh: d.to_csv(fh, index=False, lineterminator='\n')
print('catalogos ok')
