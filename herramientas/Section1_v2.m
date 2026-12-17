section Section1;

shared fnWeb = (archivo as text) as binary =>
    Web.Contents("https://raw.githubusercontent.com/maquinaria718/libro-azul-taller/main/data/",
        [RelativePath = archivo, Query = [v = Text.From(Number.Round(Number.From(DateTime.LocalNow()) * 86400))]]);

shared fnCsv = (archivo as text) as table =>
    let
        t = Csv.Document(fnWeb(archivo), [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),
        h = Table.PromoteHeaders(t, [PromoteAllScalars = true])
    in
        h;

shared fnCsvGz = (archivo as text) as table =>
    let
        t = Csv.Document(Binary.Decompress(fnWeb(archivo), Compression.GZip), [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),
        h = Table.PromoteHeaders(t, [PromoteAllScalars = true])
    in
        h;

shared fnNum = (t as table, cols as list) as table =>
    Table.TransformColumnTypes(t, List.Transform(List.Intersect({cols, Table.ColumnNames(t)}), each {_, type number}), "en-US");

shared fnTxt = (x) as text => if x = null then "" else Text.Trim(Text.From(x));

shared OrdenPer = {"11", "12", "1", "2", "3", "4", "5", "6", "7", "8", "9", "10"};

shared BaseLibroAzul = let
        s = fnCsvGz("excel/base_completa.csv.gz"),
        n = fnNum(s, {"Cantidad total reg.", "Val/Mon.so.CO", "Cantidad total reg. Original Plan", "Plan Original USD", "Cant. Flex", "Flexible $", "Estandar UN", "Estandar USD", "HK Real",
                      "Cant. 21-22", "Real 21-22 USD", "Real 21-22 Q", "Cant. 22-23", "Real 22-23 USD", "Real 22-23 Q", "Cant. 23-24", "Real 23-24 USD", "Real 23-24 Q",
                      "Cant. 24-25", "Real 24-25 USD", "Real 24-25 Q", "Cant. 25-26", "Real 25-26 USD", "Real 25-26 Q", "R - F", "R - O"})
    in
        n;

shared DetalleLibroAzul = let
        s = fnCsvGz("excel/detalle_completo.csv.gz"),
        n = fnNum(s, {"Real", "Flexible", "Cantidad"})
    in
        n;

shared CategoriasLA = fnCsv("categorias.csv");

shared Comentarios = let
        s = fnCsv("comentarios.csv"),
        n = fnNum(s, {"Real", "Flexible", "R - F"})
    in
        n;

shared Meta = let
        j = Json.Document(fnWeb("meta.json")),
        t = Table.FromRecords({[Archivo = j[archivo], Corte = j[corte], Actualizado = j[actualizado], Filas = j[filas]]})
    in
        t;

shared FiltrosExcel = let
        j = Json.Document(fnWeb("filtros.json")),
        p = Record.FieldOrDefault(j, "principal", []),
        t = Table.FromRows(List.Combine(List.Transform(Record.FieldNames(p), (c) => List.Transform(Record.Field(p, c), (v) => {c, Text.From(v)}))), {"Campo", "Valor"})
    in
        t;

shared Param = let
        t = Excel.CurrentWorkbook(){[Name = "Parametros"]}[Content],
        r = Record.FromList(List.Transform(t[Valor], fnTxt), List.Transform(t[Campo], fnTxt))
    in
        r;

shared PerSel = let
        p = Record.FieldOrDefault(Param, "Período", ""),
        todos = List.Select(OrdenPer, (x) => List.Contains(List.Distinct(BaseLibroAzul[Período]), x)),
        g = Table.Group(Table.SelectRows(BaseLibroAzul, each [#"Val/Mon.so.CO"] <> null), {"Período"}, {{"s", each List.Sum(List.Transform([#"Val/Mon.so.CO"], Number.Abs)), type number}}),
        conReal = List.Select(OrdenPer, (x) => List.Contains(Table.SelectRows(g, each [s] > 0.5)[Período], x)),
        manual = List.Select(OrdenPer, (x) => List.Contains(List.Transform(Text.Split(p, ","), Text.Trim), x)),
        sel = if p = "" or p = "Con Real" then conReal else if p = "Todos" then todos else manual,
        txt = if List.Count(sel) = List.Count(todos) then "TODOS" else Text.Combine(sel, "+")
    in
        [Lista = List.Buffer(sel), Texto = txt];

shared fnFiltrar = (conRubro as logical) as table =>
    let
        usaExcel = Record.FieldOrDefault(Param, "Filtros del Excel", "Sí") <> "No",
        coord = Record.FieldOrDefault(Param, "Coordinador/Jefe", "(Todos)"),
        rub = Record.FieldOrDefault(Param, "Rubro Libro Azul", "(Todos)"),
        b1 = Table.SelectRows(BaseLibroAzul, each List.Contains(PerSel[Lista], [Período])),
        campos = if usaExcel then List.Distinct(FiltrosExcel[Campo]) else {},
        campos2 = if coord <> "(Todos)" and coord <> "" then List.RemoveItems(campos, {"Coordinador/Jefe"}) else campos,
        b2 = List.Accumulate(campos2, b1, (t, c) =>
                let vals = List.Buffer(Table.SelectRows(FiltrosExcel, each [Campo] = c)[Valor]) in
                Table.SelectRows(t, each List.Contains(vals, Record.Field(_, c)))),
        b3 = if coord <> "(Todos)" and coord <> "" then Table.SelectRows(b2, each [#"Coordinador/Jefe"] = coord) else b2,
        b4 = if conRubro and rub <> "(Todos)" and rub <> "" then Table.SelectRows(b3, each [Rubro Libro Azul] = rub) else b3
    in
        Table.Buffer(b4);

shared CoordTexto = let
        usaExcel = Record.FieldOrDefault(Param, "Filtros del Excel", "Sí") <> "No",
        coord = Record.FieldOrDefault(Param, "Coordinador/Jefe", "(Todos)"),
        fe = Table.SelectRows(FiltrosExcel, each [Campo] = "Coordinador/Jefe")[Valor],
        t = if coord <> "(Todos)" and coord <> "" then coord else if usaExcel and List.Count(fe) > 0 then Text.Combine(fe, "+") else "TODOS"
    in
        t;

shared fnPrev = (nombre as text) as table =>
    try Table.SelectColumns(Excel.CurrentWorkbook(){[Name = nombre]}[Content], {"Clave", "Comentario", "ComentarioWeb"}) otherwise #table({"Clave", "Comentario", "ComentarioWeb"}, {});

shared PrevGeneral = fnPrev("SegGeneral");

shared PrevDetalle = fnPrev("SegDetalle");

shared fnComentarios = (tabla as table, prev0 as table) as table =>
    let
        web = Table.Buffer(Table.Distinct(Table.SelectColumns(Comentarios, {"Clave", "Comentario"}), {"Clave"})),
        prev = Table.Buffer(Table.Distinct(Table.SelectRows(prev0, each [Clave] <> null and [Clave] <> ""), {"Clave"})),
        j1 = Table.ExpandTableColumn(Table.NestedJoin(tabla, {"Clave"}, web, {"Clave"}, "W", JoinKind.LeftOuter), "W", {"Comentario"}, {"_cw"}),
        j2 = Table.ExpandTableColumn(Table.NestedJoin(j1, {"Clave"}, prev, {"Clave"}, "P", JoinKind.LeftOuter), "P", {"Comentario", "ComentarioWeb"}, {"_pc", "_pw"}),
        c1 = Table.AddColumn(j2, "Comentario", each let pc = fnTxt([_pc]), pw = fnTxt([_pw]), cw = fnTxt([_cw]) in if pc <> pw then pc else cw, type text),
        c2 = Table.AddColumn(c1, "ComentarioWeb", each fnTxt([_cw]), type text),
        r = Table.RemoveColumns(c2, {"_cw", "_pc", "_pw"})
    in
        r;

shared fnEstado = (d) as text => if d = null then "" else if d > 0.5 then "Sobregiro" else if d < -0.5 then "Ahorro" else "";

shared GeneralBase = let
        b = fnFiltrar(true),
        g = Table.Group(b, {"Centro de coste"}, {
                {"Real", each List.Sum(List.RemoveNulls([#"Val/Mon.so.CO"])), type number},
                {"Flexible", each List.Sum(List.RemoveNulls([#"Flexible $"])), type number}}),
        z = Table.TransformColumns(g, {{"Real", each if _ = null then 0 else _, type number}, {"Flexible", each if _ = null then 0 else _, type number}}),
        v = Table.SelectRows(z, each [Centro de coste] <> "" and (Number.Abs([Real]) > 0.5 or Number.Abs([Flexible]) > 0.5)),
        cat = Table.Buffer(Table.Distinct(Table.SelectColumns(CategoriasLA, {"CAT", "Descripción categoría"}), {"CAT"})),
        j = Table.ExpandTableColumn(Table.NestedJoin(v, {"Centro de coste"}, cat, {"CAT"}, "C", JoinKind.LeftOuter), "C", {"Descripción categoría"}, {"Descripción"}),
        d = Table.AddColumn(j, "Diferencia", each [Real] - [Flexible], type number),
        e = Table.AddColumn(d, "Estado", each fnEstado([Diferencia]), type text),
        s = Table.Sort(e, {{"Diferencia", Order.Descending}}),
        i = Table.AddIndexColumn(s, "Orden", 1, 1, Int64.Type)
    in
        Table.Buffer(i);

shared LibroAzulDatos = let
        b = fnFiltrar(false),
        medidas = {{"Real", "Val/Mon.so.CO"}, {"Flexible", "Flexible $"}, {"Original", "Plan Original USD"}, {"R 25-26", "Real 25-26 USD"}, {"R 24-25", "Real 24-25 USD"}, {"R 23-24", "Real 23-24 USD"}, {"R 22-23", "Real 22-23 USD"}, {"R 21-22", "Real 21-22 USD"}},
        agg = List.Transform(medidas, (m) => {m{0}, each List.Sum(List.RemoveNulls(Table.Column(_, m{1}))) ?? 0, type number}),
        g = Table.Group(b, {"Clasificacion Costo", "Rubro Libro Azul"}, agg),
        sub = Table.Group(g, {"Clasificacion Costo"}, List.Transform(medidas, (m) => {m{0}, each List.Sum(Table.Column(_, m{0})), type number})),
        sub2 = Table.AddColumn(Table.TransformColumns(sub, {{"Clasificacion Costo", each _ & " Total", type text}}), "Rubro Libro Azul", each null, type text),
        gt = Table.FromRecords({Record.Combine({[Clasificacion Costo = "Grand Total", Rubro Libro Azul = null], Record.FromList(List.Transform(medidas, (m) => List.Sum(Table.Column(g, m{0}))), List.Transform(medidas, each _{0}))})}),
        k1 = Table.AddColumn(g, "_o", each fnTxt([Clasificacion Costo]) & "|0|" & fnTxt([Rubro Libro Azul])),
        k2 = Table.AddColumn(sub2, "_o", each Text.Replace(fnTxt([Clasificacion Costo]), " Total", "") & "|1|"),
        k3 = Table.AddColumn(gt, "_o", each "~"),
        u = Table.Sort(Table.Combine({k1, k2, k3}), {{"_o", Order.Ascending}}),
        rf = Table.AddColumn(u, "R - F", each [Real] - [Flexible], type number),
        ro = Table.AddColumn(rf, "R - O", each [Real] - [Original], type number),
        r = Table.SelectColumns(ro, {"Clasificacion Costo", "Rubro Libro Azul", "Real", "Flexible", "R - F", "Original", "R - O", "R 25-26", "R 24-25", "R 23-24", "R 22-23", "R 21-22"}),
        t = Table.TransformColumnTypes(r, {{"Clasificacion Costo", type text}, {"Rubro Libro Azul", type text}, {"Real", type number}, {"Flexible", type number}, {"Original", type number}, {"R 25-26", type number}, {"R 24-25", type number}, {"R 23-24", type number}, {"R 22-23", type number}, {"R 21-22", type number}}),
        m = Meta{0},
        c1 = Table.AddColumn(t, "Corte", each m[Corte], type text),
        c2 = Table.AddColumn(c1, "Archivo origen", each m[Archivo], type text),
        c3 = Table.AddColumn(c2, "Fecha archivo", each try DateTimeZone.RemoveZone(DateTimeZone.FromText(m[Actualizado])) otherwise null, type datetime)
    in
        c3;

shared SegGeneral = let
        g = GeneralBase,
        k = Table.AddColumn(g, "Clave", each Text.Combine({"G", PerSel[Texto], CoordTexto, [Centro de coste]}, "|"), type text),
        r = Table.RenameColumns(Table.SelectColumns(k, {"Centro de coste", "Descripción", "Real", "Flexible", "Diferencia", "Estado", "Clave"}), {{"Centro de coste", "Categoría"}}),
        c = fnComentarios(r, PrevGeneral)
    in
        Table.SelectColumns(c, {"Categoría", "Descripción", "Real", "Flexible", "Diferencia", "Estado", "Comentario", "ComentarioWeb", "Clave"});

shared SegDetalle = let
        catSel = Record.FieldOrDefault(Param, "Categoría (Detalle)", "(Todas)"),
        cats = if catSel = "" or catSel = "(Todas)" then GeneralBase else Table.SelectRows(GeneralBase, each [Centro de coste] = catSel),
        b = fnFiltrar(true),
        pares = Table.Buffer(Table.Distinct(Table.SelectColumns(b, {"Centro de coste", "Clase de coste"}))),
        m0 = Table.SelectRows(DetalleLibroAzul, each List.Contains(PerSel[Lista], [Período])),
        m1 = Table.Join(m0, {"Centro de coste", "Clase de coste"}, Table.RenameColumns(pares, {{"Centro de coste", "_ce"}, {"Clase de coste", "_cl"}}), {"_ce", "_cl"}, JoinKind.Inner),
        m2 = Table.Group(m1, {"Centro de coste", "Material", "Descripción material"}, {
                {"Cantidad", each List.Sum(List.RemoveNulls([Cantidad])) ?? 0, type number},
                {"Real", each List.Sum(List.RemoveNulls([Real])) ?? 0, type number},
                {"Flexible", each List.Sum(List.RemoveNulls([Flexible])) ?? 0, type number}}),
        m3 = Table.SelectRows(m2, each Number.Abs([Real]) > 0.5 or Number.Abs([Flexible]) > 0.5 or [Cantidad] <> 0),
        m4 = Table.Join(m3, {"Centro de coste"}, Table.RenameColumns(Table.SelectColumns(cats, {"Centro de coste", "Orden"}), {{"Centro de coste", "_c"}}), {"_c"}, JoinKind.Inner),
        m5 = Table.AddColumn(m4, "Diferencia", each [Real] - [Flexible], type number),
        mat = Table.FromRecords(Table.TransformRows(m5, (r) => [
                Categoría = r[Centro de coste], Nivel = "Material", #"Código SAP" = r[Material], Descripción = r[Descripción material],
                Cantidad = if r[Cantidad] = 0 then null else r[Cantidad], Real = r[Real], Flexible = r[Flexible], Diferencia = r[Diferencia],
                Estado = fnEstado(r[Diferencia]),
                Clave = Text.Combine({"M", PerSel[Texto], r[Centro de coste], if fnTxt(r[Material]) <> "" then r[Material] else r[Descripción material]}, "|"),
                _o = r[Orden], _n = 1])),
        cat = Table.FromRecords(Table.TransformRows(cats, (r) => [
                Categoría = r[Centro de coste], Nivel = "Categoría", #"Código SAP" = null, Descripción = r[Descripción],
                Cantidad = null, Real = r[Real], Flexible = r[Flexible], Diferencia = r[Diferencia], Estado = r[Estado],
                Clave = "CAT|" & r[Centro de coste], _o = r[Orden], _n = 0])),
        u = Table.Sort(Table.Combine({cat, mat}), {{"_o", Order.Ascending}, {"_n", Order.Ascending}, {"Diferencia", Order.Descending}}),
        t = Table.TransformColumnTypes(Table.RemoveColumns(u, {"_o", "_n"}), {{"Categoría", type text}, {"Nivel", type text}, {"Código SAP", type text}, {"Descripción", type text}, {"Cantidad", type number}, {"Real", type number}, {"Flexible", type number}, {"Diferencia", type number}, {"Estado", type text}, {"Clave", type text}}),
        c = fnComentarios(t, PrevDetalle)
    in
        Table.SelectColumns(c, {"Categoría", "Nivel", "Código SAP", "Descripción", "Cantidad", "Real", "Flexible", "Diferencia", "Estado", "Comentario", "ComentarioWeb", "Clave"});

shared ListaPeriodos = Table.FromColumns({{"Con Real", "Todos"} & List.Select(OrdenPer, (x) => List.Contains(List.Distinct(BaseLibroAzul[Período]), x))}, {"Período"});

shared ListaCoordinadores = Table.FromColumns({{"(Todos)"} & List.Sort(List.Select(List.Distinct(BaseLibroAzul[#"Coordinador/Jefe"]), each _ <> null and _ <> ""))}, {"Coordinador/Jefe"});

shared ListaRubros = Table.FromColumns({{"(Todos)"} & List.Sort(List.Select(List.Distinct(BaseLibroAzul[Rubro Libro Azul]), each _ <> null and _ <> ""))}, {"Rubro Libro Azul"});

shared ListaCategorias = Table.FromColumns({{"(Todas)"} & GeneralBase[Centro de coste]}, {"Categoría"});

shared CatClasificacion = fnCsvGz("excel/catalogos/CatClasificacion.csv.gz");

shared CatCentrosDeCoste = fnCsvGz("excel/catalogos/CatCentrosDeCoste.csv.gz");

shared CatClasesDeCoste = fnCsvGz("excel/catalogos/CatClasesDeCoste.csv.gz");

shared CatOrdenesPm = fnCsvGz("excel/catalogos/CatOrdenesPm.csv.gz");

shared CatGplan = fnCsvGz("excel/catalogos/CatGplan.csv.gz");

shared CatTipoorden = fnCsvGz("excel/catalogos/CatTipoorden.csv.gz");

shared CatCecosMaquinaria = fnCsvGz("excel/catalogos/CatCecosMaquinaria.csv.gz");

shared CatClasificacionMateriales = fnCsvGz("excel/catalogos/CatClasificacionMateriales.csv.gz");

shared CatListaEquipos = fnCsvGz("excel/catalogos/CatListaEquipos.csv.gz");
