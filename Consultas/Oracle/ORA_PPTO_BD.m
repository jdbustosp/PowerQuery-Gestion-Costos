// ORA_PPTO_BD: presupuesto Oracle por insumo (PRESUPUESTOS.xlsx), con el MISMO esquema que
// PPTO_BD de SINCO. Codigo act = CBS de la actividad, Subcapitulo = paquete de trabajo,
// Capitulo = primer nivel del CBS (los demas niveles los agrega ORA_BD).
// 2026-12-02 (regla del usuario): el presupuesto inicial de la BD es el V2 (hoja Actualizacion_ppto, ORA_PPTO_V2_BD).
// Se conservan las filas y nombres del presupuesto Oracle; cantidad y valor salen del V2 por Codigo act + Codigo ins.
// Filas del V2 que no esten en el presupuesto Oracle se agregan; una fila Oracle sin V2 queda en 0.
// Si el V2 no se puede leer, queda el presupuesto Oracle como antes.
// 2026-12-22: con varios centros el cruce con el V2 lleva el centro.
let
    Tipos = type table [#"Centro de Costos" = text, #"Codigo ins" = text, Ins = text, #"Codigo act" = text, Actividad = text,
        Capitulo = text, Subcapitulo = text, #"Cantidad Presupuesto" = number, #"VT Presupuesto" = number,
        #"V/U Presupuesto" = number, Tipo = text],
    FnVU = (cant as nullable number, vt as nullable number) as nullable number =>
        if cant <> null and cant <> 0 and vt <> null then vt / cant else null,
    FnFilas = (Arbol as record) as table =>
let
    CC = Arbol[CC],
    Agrupado = Table.Group(Arbol[Insumos], {"Paquete", "CBS", "Articulo"}, {
        {"Desc", each List.First(List.Select([Desc], (d) => d <> ""), null), type nullable text},
        {"UM", each List.First(List.Select([UM], (u) => u <> ""), null), type nullable text},
        {"Cantidad Presupuesto", each List.Sum([Cant]), type nullable number},
        {"VT Presupuesto", each List.Sum([Total]), type nullable number}}),
    Filas = Table.FromRecords(List.Transform(Table.ToRecords(Agrupado), (r) => [
        #"Centro de Costos" = CC,
        #"Codigo ins" = r[Articulo],
        Ins = Arbol[FnIns](r[Articulo], r[Desc], r[UM]),
        #"Codigo act" = Arbol[FnCodAct](r[CBS], r[Paquete]),
        Actividad = Arbol[FnActividad](r[CBS]),
        Capitulo = Arbol[FnNiveles](r[CBS])[Nivel 1],
        Subcapitulo = r[Paquete],
        #"Cantidad Presupuesto" = r[Cantidad Presupuesto],
        #"VT Presupuesto" = r[VT Presupuesto],
        #"V/U Presupuesto" = FnVU(r[Cantidad Presupuesto], r[VT Presupuesto]),
        Tipo = "PPTO"]), Tipos)
in
    Filas,
    Filas = Table.Buffer(Table.Combine(List.Transform(ORA_ARBOL[PorCC], FnFilas))),

    // ---- V2 como presupuesto inicial ----
    Clave = (cc as any, act as any, cod as any) as text =>
        Text.Upper(Text.From(cc ?? "")) & "|" & (if act = null then "" else Text.Upper(Text.Trim(Text.From(act)))) & "|" & (if cod = null then "" else Text.Upper(Text.Trim(Text.From(cod)))),
    V2 = try Table.Buffer(ORA_PPTO_V2_BD) otherwise null,
    V2G = if V2 = null then null else Table.Buffer(Table.Group(Table.AddColumn(V2, "__K", each Clave([Centro de Costos], [Codigo act], [Codigo ins]), type text), {"__K"}, {
        {"Cant", each List.Sum([Cantidad Presupuesto]), type nullable number},
        {"VT", each List.Sum([VT Presupuesto]), type nullable number},
        {"Fila", each Table.First(_), type record}})),
    MapaV2 = if V2G = null then [] else Record.FromList(Table.ToRecords(V2G), V2G[__K]),
    ClavesOracle = let l = List.Distinct(List.Transform(Table.ToRecords(Filas), each Clave([Centro de Costos], [Codigo act], [Codigo ins])))
        in Record.FromList(List.Repeat({true}, List.Count(l)), l),
    ConV2 = Table.FromRecords(List.Transform(Table.ToRecords(Filas), (r) =>
        let v = Record.FieldOrDefault(MapaV2, Clave(r[Centro de Costos], r[Codigo act], r[Codigo ins]), null),
            cant = if v = null then 0 else v[Cant], vt = if v = null then 0 else v[VT]
        in Record.TransformFields(r, {
            {"Cantidad Presupuesto", each cant}, {"VT Presupuesto", each vt}, {"V/U Presupuesto", each FnVU(cant, vt)}})), Tipos),
    SoloV2 = if V2G = null then #table(Tipos, {}) else
        Table.FromRecords(List.Transform(
            List.Select(Table.ToRecords(V2G), (g) => not Record.HasFields(ClavesOracle, g[__K])), (g) =>
            let f = g[Fila], Arbol = ORA_ARBOL[FnCC](f[Centro de Costos]), act = f[Actividad],
                cbs = if act <> null and Text.Contains(act, " - ") then Text.BeforeDelimiter(act, " - ") else act,
                cap = try Arbol[FnNiveles](cbs)[Nivel 1] otherwise null
            in [
                #"Centro de Costos" = f[Centro de Costos],
                #"Codigo ins" = f[Codigo ins],
                Ins = if f[Ins] = null then null else Text.Upper(f[Ins]),
                #"Codigo act" = f[Codigo act],
                Actividad = act,
                Capitulo = if cap = null then f[Capitulo] else cap,
                Subcapitulo = f[Subcapitulo],
                #"Cantidad Presupuesto" = g[Cant],
                #"VT Presupuesto" = g[VT],
                #"V/U Presupuesto" = FnVU(g[Cant], g[VT]),
                Tipo = "PPTO"]), Tipos),
    Resultado = if V2G = null then Filas else Table.Combine({ConV2, SoloV2})
in
    Table.Buffer(Resultado)
