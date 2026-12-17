# Exporta R-O-F completo (un archivo por Origen Datos) y los catálogos a Excel
import duckdb, xlsxwriter, math, sys, os, pandas as pd, glob
src, out = sys.argv[1], sys.argv[2]
os.makedirs(out, exist_ok=True)
c = duckdb.connect()
vac = [r[0] for r in c.execute(f"describe select * from '{src}/R-O-F.parquet'").fetchall()]
cnt = c.execute(f"select {','.join(f'count(\"{x}\")' for x in vac)} from '{src}/R-O-F.parquet'").fetchone()
cols = [x for x, n in zip(vac, cnt) if n > 0]
def escribir(df, path, hoja):
    wb = xlsxwriter.Workbook(path, {'constant_memory': True})
    fd = wb.add_format({'num_format': 'dd/mm/yyyy'}); fh = wb.add_format({'bold': True, 'font_color': 'white', 'bg_color': '#1B2A38'})
    ws = wb.add_worksheet(hoja[:31]); ws.write_row(0, 0, list(df.columns), fh); ws.freeze_panes(1, 0)
    ws.set_column(0, len(df.columns) - 1, 14)
    for i, row in enumerate(df.itertuples(index=False, name=None), 1):
        for j, v in enumerate(row):
            if v is None or v is pd.NaT or (isinstance(v, float) and math.isnan(v)): continue
            if isinstance(v, pd.Timestamp): ws.write_datetime(i, j, v.to_pydatetime(), fd)
            else: ws.write(i, j, v)
    ws.autofilter(0, 0, len(df), len(df.columns) - 1)
    wb.close()
for (o,) in c.execute(f"select distinct \"Origen Datos\" from '{src}/R-O-F.parquet' order by 1").fetchall():
    df = c.execute(f"select {','.join(f'\"{x}\"' for x in cols)} from '{src}/R-O-F.parquet' where \"Origen Datos\"=? order by \"Período\", \"Centro de coste\", \"Clase de coste\"", [o]).fetchdf()
    escribir(df, f"{out}/R-O-F {o}.xlsx", o); print(o, len(df), flush=True)
# catálogos en un solo libro
wb = xlsxwriter.Workbook(f"{out}/Catalogos.xlsx"); fh = wb.add_format({'bold': True, 'font_color': 'white', 'bg_color': '#1B2A38'})
for p in sorted(glob.glob(f"{src}/*.parquet")):
    n = os.path.basename(p)[:-8]
    if n == 'R-O-F': continue
    df = pd.read_parquet(p); ws = wb.add_worksheet(n[:31])
    ws.write_row(0, 0, list(df.columns), fh); ws.freeze_panes(1, 0); ws.set_column(0, len(df.columns) - 1, 16)
    for i, row in enumerate(df.itertuples(index=False, name=None), 1):
        for j, v in enumerate(row):
            if v is None or v is pd.NaT or (isinstance(v, float) and math.isnan(v)) or (not isinstance(v,(int,float,str)) and pd.isna(v)): continue
            ws.write(i, j, v if not isinstance(v, pd.Timestamp) else str(v.date()))
    ws.autofilter(0, 0, len(df), len(df.columns) - 1)
wb.close(); print('catalogos ok')
