// ORA_ITEMSINSUMOS: equivalente Oracle del "Seguimiento por items e insumos" de SINCO, desde el
// Cost Sheet (CONTROL.xlsx), con el MISMO esquema que ITEMSINSUMOS. El Cost Sheet es por
// actividad CBS (sin insumo ni paquete), asi que hay una fila por actividad:
//   VT Proyectado = Asegurado Actual + Por Asegurar (proyeccion del constructor)
//   VT Consumido  = Consumido
//   VT Presupuesto actualizado = Presupuesto Actualizado (con los traslados entre actividades); lo usa la proyeccion de
//     BD_BASE y no llega a la BD. Las actividades sin proyectado ni consumido las quita BD_BASE.
// Actividad = fila del Cost Sheet cuyo ultimo segmento del CBS no esta en ceros, o que termina en ceros y no
// tiene ningun CBS debajo (2026-12-22: 01-01-003-0-0-0). La suma da la fila Total del Cost Sheet.
// 2026-12-22: una vez por centro de costos con informes (ORA_ARBOL[PorCC]) y se unen.
let
    FnCentro = (Arbol as record) as table =>
let
    Fuentes = Arbol[Fuentes],
    FnNum = Fuentes[FnNum],
    Limpiar = Arbol[Limpiar],
    CC = Fuentes[CentroCostos],
    Control = Fuentes[CONTROL],
    Cols = Table.ColumnNames(Control),
    FnCol = (nombre as text) as list =>
        if Table.HasColumns(Control, nombre) then List.Transform(Table.Column(Control, nombre), FnNum)
        else error Error.Record("Columna no encontrada", "CONTROL.xlsx: falta la columna '" & nombre & "'", "Columnas: " & Text.Combine(Cols, " | ")),
    Base = Table.FromColumns({
        List.Transform(Table.Column(Control, Cols{0}), Limpiar),
        FnCol("Asegurado Actual"), FnCol("Por Asegurar"), FnCol("Consumido"), FnCol("Presupuesto Actualizado")},
        {"CBS", "Asegurado", "PorAsegurar", "Consumido", "PptoActualizado"}),
    EsCero = (s as text) as logical => Text.Select(s, {"0"}) = s,
    // segmentos del CBS sin los ceros del final (siempre queda el primero)
    SegsUtiles = (c as text) as list =>
        let s = Text.Split(c, "-") in {s{0}} & List.Reverse(List.Skip(List.Reverse(List.Skip(s, 1)), EsCero)),
    Codigos = List.Distinct(List.Select(Base[CBS], (c) => List.Count(Text.Split(c, "-")) >= 3)),
    Padres = List.Distinct(List.Combine(List.Transform(Codigos, (c) =>
        let s = SegsUtiles(c) in List.Transform(List.Numbers(1, List.Count(s) - 1), (k) => Text.Combine(List.FirstN(s, k), "-"))))),
    ConHijos = Record.FromList(List.Repeat({true}, List.Count(Padres)), Padres),
    EsActividad = (c as text) as logical =>
        let s = Text.Split(c, "-") in List.Count(s) >= 3 and
            (not EsCero(List.Last(s)) or not Record.HasFields(ConHijos, Text.Combine(SegsUtiles(c), "-"))),
    Hojas = Table.Group(Table.SelectRows(Base, each EsActividad([CBS])), {"CBS"}, {
        {"VT Proyectado", each List.Sum(List.Transform([Asegurado], (v) => v ?? 0)) + List.Sum(List.Transform([PorAsegurar], (v) => v ?? 0)), type number},
        {"VT Consumido", each List.Sum(List.Transform([Consumido], (v) => v ?? 0)), type number},
        {"VT Presupuesto actualizado", each List.Sum(List.Transform([PptoActualizado], (v) => v ?? 0)), type number}}),
    // Salen TODAS las actividades, tambien las de presupuesto actualizado 0 (trasladado): BD_BASE necesita ese 0
    ConValor = Hojas,
    Filas = Table.FromRecords(List.Transform(Table.ToRecords(ConValor), (r) => [
        #"Centro de Costos" = CC,
        #"Codigo ins" = null,
        Ins = "(COST SHEET ORACLE)",
        #"Codigo act" = r[CBS],
        Actividad = Arbol[FnActividad](r[CBS]),
        Capitulo = Arbol[FnNiveles](r[CBS])[Nivel 1],
        Subcapitulo = null,
        #"Cantidad Proyectado" = null,
        #"VT Proyectado" = r[VT Proyectado],
        #"Cantidad Consumido" = null,
        #"VT Consumido" = r[VT Consumido],
        #"VT Presupuesto actualizado" = r[VT Presupuesto actualizado]]),
        type table [#"Centro de Costos" = text, #"Codigo ins" = text, Ins = text, #"Codigo act" = text, Actividad = text,
            Capitulo = text, Subcapitulo = text, #"Cantidad Proyectado" = number, #"VT Proyectado" = number,
            #"Cantidad Consumido" = number, #"VT Consumido" = number, #"VT Presupuesto actualizado" = number])
in
    Filas
in
    Table.Buffer(Table.Combine(List.Transform(ORA_ARBOL[PorCC], FnCentro)))
