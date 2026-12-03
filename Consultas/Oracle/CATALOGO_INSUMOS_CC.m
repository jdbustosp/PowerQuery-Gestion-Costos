// Catalogo de insumos por centro de costos para los libros ORACLE (2026-12-02, version del clasificador v2 de SINCO).
// Clasificador = el valor efectivo (uno solo).
// - Para fijar uno: elegir el Clasificador (lista desplegable) y escribir Estado = MANUAL. Se conserva al refrescar y
//   BD_BASE lo aplica primero en toda la BD. Para quitar una regla: cambiar Estado (borrar MANUAL).
// - 5 columnas: Centro de Costos, Codigo ins, Ins, Clasificador, Estado (la columna "Clasificador manual" del esquema
//   anterior y la tabla MaestroInsumos se leen solo para migrar sus reglas como MANUAL).
// - "MANUAL (heredado)": mismo insumo (nombre o codigo) que una fila MANUAL; cambia si cambia la fila origen.
// - Resto: Clasificador = el que dejo la BD (filas PPTO, PPTO V2, CONTRATO y COMPRAS con codigo de articulo);
//   Estado CLASIFICADO / PENDIENTE / REVISAR.
let
    Norm = (v as any) as text => let t = try Text.Upper(Text.Trim(F_Globales[FnRemoveAccentMarks](Text.From(v)))) otherwise null
        in if t = null then "" else Text.Combine(List.Select(Text.Split(t, " "), each _ <> ""), " "),
    // "870 - CERRAMIENTO" (nombre con codigo delante, como llega de aprobaciones) = "CERRAMIENTO"
    ClaveIns = (v as any) as text =>
        let n = Norm(v), a = Text.Trim(Text.BeforeDelimiter(n, "-"))
        in if Text.Contains(n, "-") and a <> "" and Text.Select(a, {"0".."9"}) = a then Text.Trim(Text.AfterDelimiter(n, "-")) else n,
    Txt0 = (v as any) as text => let t = try Text.Trim(Text.From(v)) otherwise "" in if t = null then "" else t,
    MapaUnico = (filas as list, claveFn as function) as record =>
        let
            t = Table.SelectRows(Table.FromRecords(List.Transform(filas, each [K = claveFn(_), V = [__M]]), type table [K = text, V = text]),
                each [K] <> null and [K] <> ""),
            g = Table.SelectRows(Table.Group(t, {"K"}, {{"L", each List.Distinct([V]), type list}}), each List.Count([L]) = 1)
        in Record.FromList(List.Transform(g[L], each _{0}), g[K]),

    // Tablas y listas que se leen varias veces o por fila: en memoria (sin esto Pamplona no termina: BD x reglas)
    BDGuardada = Table.Buffer(Table.SelectColumns(Excel.CurrentWorkbook(){[Name="BD"]}[Content], {"Tipo", "Centro de Costos", "Codigo ins", "Ins", "Clasificador"}, MissingField.UseNull)),
    // Oracle: no hay ITEMSINSUMOS por insumo; el catalogo sale de las filas de presupuesto y asegurado con codigo
    Fuente = Table.TransformColumns(
        Table.SelectRows(BDGuardada, each List.Contains({"PPTO", "PPTO V2", "CONTRATO", "COMPRAS"}, [Tipo]) and Norm([Codigo ins]) <> ""), {
        {"Centro de Costos", each if _ = null then "" else Text.Upper(Text.Trim(Text.From(_))), type text},
        {"Codigo ins", each if _ = null then null else Text.Trim(Text.From(_)), type text},
        {"Ins", each if _ = null then "" else Text.Upper(Text.Trim(F_Globales[FnRemoveAccentMarks](Text.From(_)))), type text}}),
    Reales = Table.SelectRows(Fuente, each Norm([Centro de Costos]) <> "" and Norm([Ins]) <> ""),
    FnClases = (l as list) as list => List.Sort(List.Distinct(List.Select(List.Transform(l, Txt0), each _ <> "" and Text.Upper(_) <> "ZOTROS"))),
    Catalogo = Table.Buffer(Table.Group(Reales, {"Centro de Costos", "Codigo ins", "Ins"}, {{"__ClasesBD", each FnClases([Clasificador]), type list}})),

    // Reglas manuales guardadas en este mismo catalogo (Estado = MANUAL; o columna "Clasificador manual" si aun existe)
    Guardado = try Excel.CurrentWorkbook(){[Name="CATALOGO_INSUMOS_CC"]}[Content] otherwise #table({"Centro de Costos", "Codigo ins", "Ins"}, {}),
    GuardadoM = List.Buffer(List.Select(List.Transform(Table.ToRecords(Guardado), each
        let est = Norm(Record.FieldOrDefault(_, "Estado", null)),
            viejo = Txt0(Record.FieldOrDefault(_, "Clasificador manual", null)),
            cla = Txt0(Record.FieldOrDefault(_, "Clasificador", null)),
            m = if est = "MANUAL" and cla <> "" then cla else if viejo <> "" then viejo else ""
        in [CC = Txt0(Record.FieldOrDefault(_, "Centro de Costos", null)), Cod = Record.FieldOrDefault(_, "Codigo ins", null),
            Ins = Txt0(Record.FieldOrDefault(_, "Ins", null)), __M = m]),
        each [__M] <> "" and ClaveIns([Ins]) <> "")),
    GDir = List.Buffer(List.Select(GuardadoM, each [CC] <> "" and not Text.Contains(Norm([CC]), "TODOS"))),
    GTodos = List.Buffer(List.Select(GuardadoM, each [CC] = "" or Text.Contains(Norm([CC]), "TODOS"))),
    ClaveFila = (cc as any, cod as any, ins as any) as text => Norm(cc) & "|" & Norm(cod) & "|" & ClaveIns(ins),
    PorFila = MapaUnico(GDir, each ClaveFila([CC], [Cod], [Ins])),
    // MaestroInsumos (Turpial, esquema viejo): se migra como MANUAL; despues de este refresco ya no hace falta.
    Maestro = List.Transform(
        Table.ToRecords(try Table.SelectColumns(Excel.CurrentWorkbook(){[Name="MaestroInsumos"]}[Content], {"Ins", "Clasificador"})
            otherwise #table({"Ins", "Clasificador"}, {})),
        each [Ins = Txt0([Ins]), __M = Txt0([Clasificador])]),
    MaestroV = List.Buffer(List.Select(Maestro, each [__M] <> "" and ClaveIns([Ins]) <> "")),
    MigraTodos = MapaUnico(GTodos, each ClaveIns([Ins])),
    MigraMaestro = MapaUnico(MaestroV, each ClaveIns([Ins])),
    HerIns = MapaUnico(GDir, each ClaveIns([Ins])),
    HerCod = MapaUnico(List.Select(GDir, each Norm([Cod]) <> ""), each Norm([Cod])),
    Busca = (rec as record, k as text) as nullable text => if k = "" then null else Record.FieldOrDefault(rec, k, null),

    // Clasificador dominante de cada insumo (>= 80 % de sus filas con un solo clasificador, minimo 3 filas)
    Dominante = let
            t = Table.SelectRows(Table.AddColumn(Catalogo, "__K", each ClaveIns([Ins]), type text), each List.Count([__ClasesBD]) = 1),
            g = Table.Group(t, {"__K"}, {{"__D", each
                    let l = List.Transform([__ClasesBD], (x) => x{0}), m = List.Mode(l), n = List.Count(List.Select(l, (x) => x = m))
                    in if List.Count(l) >= 3 and n / List.Count(l) >= 0.8 then m else null, type text}}),
            v = Table.SelectRows(g, each [__D] <> null)
        in Record.FromList(v[__D], v[__K]),

    FnFila = (r as record, clases as list) as record =>
        let ins = ClaveIns(r[Ins]), cod = Norm(r[Codigo ins]),
            f = Busca(PorFila, ClaveFila(r[Centro de Costos], r[Codigo ins], r[Ins])),
            g = if f <> null then f else Busca(MigraTodos, ins),
            h = if g <> null then g else Busca(MigraMaestro, ins),
            i = Busca(HerIns, ins),
            j = if i <> null then i else Busca(HerCod, cod),
            auto = Text.Combine(clases, " | "),
            dom = Busca(Dominante, ins)
        in if h <> null then [Clasificador = h, Estado = "MANUAL"]
           else if j <> null then [Clasificador = j, Estado = "MANUAL (heredado)"]
           else if List.IsEmpty(clases) then [Clasificador = "", Estado = "PENDIENTE DE CLASIFICAR"]
           else if List.Count(clases) > 1 then [Clasificador = auto, Estado = "REVISAR CLASIFICADORES"]
           else if dom <> null and dom <> auto then [Clasificador = auto, Estado = "REVISAR: distinto al resto (" & dom & ")"]
           else [Clasificador = auto, Estado = "CLASIFICADO"],
    ConFila = Table.AddColumn(Catalogo, "__F", each FnFila(_, [__ClasesBD]), type record),
    Base = Table.ExpandRecordColumn(ConFila, "__F", {"Clasificador", "Estado"}),

    // A+C: reglas cuyo insumo no esta en el presupuesto -> filas en los centros donde el insumo si existe en la BD.
    InsActuales = List.Buffer(List.Distinct(List.Transform(Catalogo[Ins], ClaveIns))),
    ReglasFueraL = List.Buffer(List.Select(List.Distinct(
            List.Transform(GDir, each ClaveIns([Ins])) & Record.FieldNames(MigraTodos) & Record.FieldNames(MigraMaestro)),
        each not List.Contains(InsActuales, _))),
    ReglasFuera = Record.FromList(List.Repeat({true}, List.Count(ReglasFueraL)), ReglasFueraL),  // conjunto: busqueda O(1) por fila
    ReglaDe = (ins as text) as nullable text =>
        let a = Busca(HerIns, ins), b = if a <> null then a else Busca(MigraTodos, ins)
        in if b <> null then b else Busca(MigraMaestro, ins),
    BDFuera = if List.IsEmpty(ReglasFueraL) then #table({"Centro de Costos", "Codigo ins", "Ins", "Clasificador", "__K"}, {})
        else Table.SelectRows(Table.AddColumn(
            Table.SelectColumns(BDGuardada, {"Centro de Costos", "Codigo ins", "Ins", "Clasificador"}),
            "__K", each ClaveIns([Ins]), type text),
        each Record.HasFields(ReglasFuera, [__K]) and Norm([Centro de Costos]) <> ""),
    ExtraG = Table.Group(BDFuera, {"Centro de Costos", "__K"}, {
        {"Codigo ins", each List.First(List.Select([Codigo ins], (x) => Txt0(x) <> ""), null), type any},
        {"Ins", each List.Mode([Ins]), type text}}),
    ExtraTabla = Table.SelectRows(Table.AddColumn(Table.AddColumn(ExtraG,
            "Clasificador", each ReglaDe([__K]), type text), "Estado", each "MANUAL", type text),
        each [Clasificador] <> null),
    ConExtra = Table.Combine({
        Table.SelectColumns(Base, {"Centro de Costos", "Codigo ins", "Ins", "Clasificador", "Estado"}),
        Table.SelectColumns(ExtraTabla, {"Centro de Costos", "Codigo ins", "Ins", "Clasificador", "Estado"})}),
    Final = Table.Sort(ConExtra,
        {{"Centro de Costos", Order.Ascending}, {"Ins", Order.Ascending}, {"Codigo ins", Order.Ascending}})
in
    Final
