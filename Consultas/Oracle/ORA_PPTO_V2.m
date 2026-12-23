// ORA_PPTO_V2: filas "PPTO V2" para la BD (columna VT Presupuesto v2), POR INSUMO, con el presupuesto
// ORIGINAL de Oracle (arbol de presupuesto, ORA_ARBOL). El vigente (hoja Actualizacion_ppto del archivo de
// descargas) va en "PPTO inicial" (VT Presupuesto, ORA_PPTO_BD). Decision del 2026-12-02: PPTO inicial =
// vigente, PPTO v2 = el que trae Oracle (p. ej. Versalles 71.966 / 63.666).
// 2026-12-22: una vez por centro de costos con informes (ORA_ARBOL[PorCC]) y se unen.
let
    FnCentro = (Arbol as record) as table =>
let
    CC = Arbol[CC],
    Agrupado = Table.Group(Arbol[Insumos], {"Paquete", "CBS", "Articulo"}, {
        {"Desc", each List.First(List.Select([Desc], (d) => d <> ""), null), type nullable text},
        {"UM", each List.First(List.Select([UM], (u) => u <> ""), null), type nullable text},
        {"VT", each List.Sum([Total]), type nullable number}}),
    Res = Table.FromRecords(List.Transform(Table.ToRecords(Agrupado), (r) => [
        #"Centro de Costos" = CC,
        #"Codigo act" = Arbol[FnCodAct](r[CBS], r[Paquete]),
        #"Codigo ins" = r[Articulo],
        Ins = Arbol[FnIns](r[Articulo], r[Desc], r[UM]),
        Actividad = Arbol[FnActividad](r[CBS]),
        Capitulo = Arbol[FnNiveles](r[CBS])[Nivel 1],
        Subcapitulo = r[Paquete],
        Tipo = "PPTO V2",
        #"VT Presupuesto v2" = r[VT]]),
        type table [#"Centro de Costos" = text, #"Codigo act" = text, #"Codigo ins" = nullable text, Ins = nullable text, Actividad = text,
            Capitulo = nullable text, Subcapitulo = nullable text, Tipo = text, #"VT Presupuesto v2" = nullable number])
in
    Res
in
    Table.Buffer(Table.Combine(List.Transform(ORA_ARBOL[PorCC], FnCentro)))
