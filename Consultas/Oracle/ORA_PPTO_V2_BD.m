// ORA_PPTO_V2_BD: presupuesto V2 (vigente) por insumo, con el MISMO esquema que PPTO_BD, desde la hoja
// "Actualizacion_ppto" del archivo de descargas del proyecto (SharePoint, ORA_DESCARGAS_LIBRO).
// Esa hoja la mantiene el usuario (V2 = V1 + cambios aprobados); sobre ella se hacen las descargas.
// Columnas de la hoja: Proyecto, Centro de Costos, Subcapitulo, Capitulo, Actividad, Codigo ins, Ins,
// Cantidad ppto (CC), V/U ppto (CC), Valor Total ppto (CC). Codigo act = "CBS | PAQUETE" (como ORA_PPTO_BD).
// 2026-12-22: solo cuentan las filas cuyo Proyecto es el del libro (o esta vacio). Sin archivo de descargas o sin
// filas propias, el vigente es el presupuesto original de Oracle (ORA_ARBOL): nunca el de otro proyecto ni 0.
let
    Arbol = ORA_ARBOL,
    FnNum = ORA_FUENTES[FnNum],
    Hoja = "Actualizacion_ppto",
    Libro = ORA_DESCARGAS_LIBRO,
    Req = {"Subcapitulo", "Capitulo", "Actividad", "Codigo ins", "Ins", "Cantidad ppto (CC)", "V/U ppto (CC)", "Valor Total ppto (CC)"},
    Nav = Table.SelectRows(Libro, each [Item] = Hoja and [Kind] = "Sheet"),
    Crudo = if Table.IsEmpty(Libro) then #table(Req, {})
        else if Table.RowCount(Nav) = 0
        then error Error.Record("Falta presupuesto V2", "El archivo de descargas no tiene la hoja " & Hoja)
        else Table.PromoteHeaders(Nav{0}[Data], [PromoteAllScalars = true]),
    Faltan = List.Difference(Req, Table.ColumnNames(Crudo)),
    Validado = if List.IsEmpty(Faltan) then Crudo
        else error Error.Record("Columnas faltantes en " & Hoja, Text.Combine(Faltan, ", ")),
    Txt = (v as any) as nullable text => let t = if v = null then "" else Text.Trim(Text.From(v)) in if t = "" then null else t,
    Proyecto = Text.Upper(Text.Trim(Text.From(ProyectoActual))),
    TieneProyecto = Table.HasColumns(Validado, "Proyecto"),
    Filas = Table.Buffer(Table.SelectRows(Validado, (r) => Txt(r[Actividad]) <> null and Txt(r[Ins]) <> null and
        (not TieneProyecto or Text.Upper(Txt(r[Proyecto]) ?? Proyecto) = Proyecto))),
    FnCbs = (a as nullable text) as nullable text => if a = null or not Text.Contains(a, " - ") then a else Text.BeforeDelimiter(a, " - "),
    Tipos = type table [#"Centro de Costos" = text, #"Codigo ins" = text, Ins = text, #"Codigo act" = text, Actividad = text,
        Capitulo = text, Subcapitulo = text, #"Cantidad Presupuesto" = number, #"VT Presupuesto" = number,
        #"V/U Presupuesto" = number, Tipo = text],
    DeHoja = Table.FromRecords(List.Transform(Table.ToRecords(Filas), (r) =>
        let
            act = Txt(r[Actividad]), sub = Txt(r[Subcapitulo]),
            cant = FnNum(r[#"Cantidad ppto (CC)"]), vt = FnNum(r[#"Valor Total ppto (CC)"]), vu = FnNum(r[#"V/U ppto (CC)"])
        in [
            #"Centro de Costos" = ORA_FUENTES[CentroCostos],
            #"Codigo ins" = Txt(r[Codigo ins]),
            Ins = Txt(r[Ins]),
            #"Codigo act" = Arbol[FnCodAct](FnCbs(act), sub),
            Actividad = act,
            Capitulo = Txt(r[Capitulo]),
            Subcapitulo = sub,
            #"Cantidad Presupuesto" = cant,
            #"VT Presupuesto" = vt,
            #"V/U Presupuesto" = if vu <> null then vu else if cant <> null and cant <> 0 and vt <> null then vt / cant else null,
            Tipo = "PPTO V2"]), Tipos),

    // ---- sin hoja propia: presupuesto original de Oracle, agrupado como en ORA_PPTO_BD ----
    Agrupado = Table.Group(Arbol[Insumos], {"Paquete", "CBS", "Articulo"}, {
        {"Desc", each List.First(List.Select([Desc], (d) => d <> ""), null), type nullable text},
        {"UM", each List.First(List.Select([UM], (u) => u <> ""), null), type nullable text},
        {"Cant", each List.Sum([Cant]), type nullable number},
        {"VT", each List.Sum([Total]), type nullable number}}),
    DeOracle = Table.FromRecords(List.Transform(Table.ToRecords(Agrupado), (r) => [
        #"Centro de Costos" = ORA_FUENTES[CentroCostos],
        #"Codigo ins" = r[Articulo],
        Ins = Arbol[FnIns](r[Articulo], r[Desc], r[UM]),
        #"Codigo act" = Arbol[FnCodAct](r[CBS], r[Paquete]),
        Actividad = Arbol[FnActividad](r[CBS]),
        Capitulo = Arbol[FnNiveles](r[CBS])[Nivel 1],
        Subcapitulo = r[Paquete],
        #"Cantidad Presupuesto" = r[Cant],
        #"VT Presupuesto" = r[VT],
        #"V/U Presupuesto" = if r[Cant] <> null and r[Cant] <> 0 and r[VT] <> null then r[VT] / r[Cant] else null,
        Tipo = "PPTO V2"]), Tipos),
    Res = if Table.IsEmpty(Filas) then DeOracle else DeHoja
in
    Table.Buffer(Res)
