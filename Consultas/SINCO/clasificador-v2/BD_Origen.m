let
    Tol = 0.01,
    LimpiarTabla = F_Globales[FnLimpiarTabla],
    LimpiarTexto = F_Globales[FnTrimText],
    ActividadVisible = F_Globales[FnActividadVisible],
    FnRemoveAccentsSymbols = F_Globales[FnRemoveAccentsSymbols],
    FnCleanContratista = F_Globales[FnCleanContratista],
    FnRemoveAccentMarks = F_Globales[FnRemoveAccentMarks],
    ToNumber0 = (v as any) as number =>
        let n = try Number.From(v) otherwise null
        in if n = null then 0 else n,

    ColumnasOrden = {
        "Centro de Costos", "Codigo act", "Codigo ins", "Ins", "Actividad", "Capitulo", "Subcapitulo", "Tipo",
        "# OC / Contrato", "#ENTRADA", "#SALIDA", "Fecha OC / Entrada", "Nombre Contratista", "Descripcion contrato", "# CC - Comparativo", "Clasificador",
        "Cantidad Proyectado", "VT Proyectado", "Cantidad Consumido", "VT Consumido",
        "Cantidad Comprado", "V/U Comprado", "VT Comprado",
        "Cantidad Contratado", "V/U Contratado", "VT Contratado",
        "Cantidad Presupuesto", "V/U Presupuesto", "VT Presupuesto",
        "Cant. aprobacion", "V/U aprobacion", "VR total aprobacion",
        "Valor Total ppto (CC)", "Cantidad Cortes", "VT Cortes", "Cantidad Cons Cols", "VT Cons Cols", "Valor descuento",
        "Cantidad_Calc", "V/U ppto (CC)", "Cantidad CC Cons", "V/U CC cons", "VT CC cons",
        "VR_Bruto_con_desc", "Estado", "Fecha_de_pago", "# Prov._(descue", "No_Prov",
        "Centros_de_costos", "Clasificador_Actividad", "Capitulo_Costo directo", "Capitulo_Centro_Costos",
        "NIT", "No_Factura", "Fecha_Factura",
        "VR_antes_de_IVA", "VR_IVA", "VR_Bruto", "Anticipos", "Retegarantia", "Rte_Fte", "Rte_ICA", "Rte_IVA", "Rte_FIC", "Descuentos", "Valor_A_Girar", "Validacion"
    },
    NumCols = {
        "Cantidad Proyectado", "VT Proyectado", "Cantidad Consumido", "VT Consumido",
        "Cantidad Comprado", "V/U Comprado", "VT Comprado",
        "Cantidad Contratado", "V/U Contratado", "VT Contratado",
        "Cantidad Presupuesto", "V/U Presupuesto", "VT Presupuesto",
        "Cant. aprobacion", "V/U aprobacion", "VR total aprobacion",
        "Valor Total ppto (CC)", "Cantidad Cortes", "VT Cortes", "Cantidad Cons Cols", "VT Cons Cols", "Valor descuento",
        "Cantidad_Calc", "V/U ppto (CC)", "Cantidad CC Cons", "V/U CC cons", "VT CC cons",
        "VR_Bruto_con_desc"
    },
    ColsBanderas = {"Esc1", "Esc3", "Esc2", "Esc4", "Esc5"},

    T_Items_Raw = ITEMSINSUMOS,
    T_Items = if Table.HasColumns(T_Items_Raw, "Tipo") then T_Items_Raw else Table.AddColumn(T_Items_Raw, "Tipo", each "ITEMS", type text),

    T_Compras = COMPRAS,
    T_Contratos = CONTRATOS,
    T_Ppto = PPTO_BD,
    T_Comp = try COMPARATIVOS otherwise #table({"Tipo"}, {}),
    T_Aprob = Table.Buffer(try APROBACIONES_SP otherwise #table({"Tipo"}, {})),
    T_Prov = try PROVISIONES_SP otherwise #table({"Tipo"}, {}),
    T_Desc = try DESCUENTOS otherwise #table({"Tipo"}, {}),
    T_Disp = try DISPONIBLE otherwise #table({"Tipo"}, {}),

    Origen = Table.Combine({T_Items, T_Compras, T_Contratos, T_Ppto, T_Comp, T_Aprob, T_Prov, T_Desc, T_Disp}),

    OrigenLimpio = Table.ReplaceErrorValues(Origen,
        List.Transform(Table.ColumnNames(Origen), each {_, null})),

    ColumnasReordenadas = LimpiarTabla(Table.SelectColumns(OrigenLimpio, ColumnasOrden, MissingField.Ignore)),

    ColumnasReordenadas_Trim = Table.RemoveColumns(ColumnasReordenadas, {
        "V/U Comprado", "V/U Contratado", "V/U Presupuesto",
        "VT Cons Cols",
        "Clasificador_Actividad",
        "Capitulo_Costo directo"
    }, MissingField.Ignore),

    LlavesLimpias0 = Table.Buffer(Table.TransformColumns(ColumnasReordenadas_Trim, {
        {"Centro de Costos",     each try (if _ = null then "" else Text.Upper(Text.Trim(Text.From(_)))) otherwise "", type text},
        {"Codigo act",           each try (if _ = null then "" else Text.Upper(Text.Trim(Text.From(_)))) otherwise "", type text},
        {"Ins",                  each try (if _ = null then "" else Text.Upper(Text.Trim(FnRemoveAccentMarks(_)))) otherwise "", type text},
        {"Actividad",            each try (if _ = null then null else Text.Upper(ActividadVisible(FnRemoveAccentMarks(_)))) otherwise null, type text},
        {"Tipo",                 each try (if _ = null then "" else Text.Upper(Text.Trim(Text.From(_)))) otherwise "", type text},
        {"# OC / Contrato",      each try (if _ = null then null else Text.Trim(Text.From(_))) otherwise null, type text},
        {"Nombre Contratista",   each try FnCleanContratista(_) otherwise null, type text},
        {"Descripcion contrato", each try FnRemoveAccentsSymbols(if _ = null then null else Text.Trim(Text.From(_))) otherwise null, type text},

        {"# CC - Comparativo",   each Text.Upper(F_Globales[FnNormalizeComparativo](_)), type text}
    }, null, MissingField.Ignore)),
    // SINCO puede renombrar un centro de costos y las fuentes traer nombres distintos para el mismo codigo:
    // se unifica por codigo (antes del primer "-") al nombre de las filas PPTO (o al mas frecuente) para que crucen las claves.
    FnCodCC = (s as text) as text => Text.Trim(Text.BeforeDelimiter(s, "-")),
    NombreCCPorCodigo = let
            t = Table.SelectRows(Table.AddColumn(Table.SelectColumns(LlavesLimpias0, {"Centro de Costos", "Tipo"}), "__Cod",
                    each if Text.Contains([#"Centro de Costos"], "-") then FnCodCC([#"Centro de Costos"]) else "", type text), each [__Cod] <> ""),
            g = Table.Group(t, {"__Cod", "Centro de Costos"},
                {{"__N", each Table.RowCount(Table.SelectRows(_, each [Tipo] = "PPTO")) * 1000000 + Table.RowCount(_), Int64.Type}}),
            m = Table.Group(g, {"__Cod"}, {{"__C", each Table.Max(_, "__N")[#"Centro de Costos"], type text}})
        in Record.FromList(m[__C], m[__Cod]),
    FnCCCanon = (s as any) as any =>
        if s is text and Text.Contains(s, "-") and FnCodCC(s) <> "" then Record.FieldOrDefault(NombreCCPorCodigo, FnCodCC(s), s) else s,
    LlavesLimpias = Table.TransformColumns(LlavesLimpias0, {{"Centro de Costos", FnCCCanon, type text}}),

    FiltroTipoValido = Table.Buffer(Table.SelectRows(LlavesLimpias, each [Tipo] <> null and [Tipo] <> "")),

    FnClaveMaestro0 = (v as any) as text =>
        let t = LimpiarTexto(FnRemoveAccentMarks(v))
        in if t = null then "" else Text.Upper(t),
    // Memo: las claves se calculan una vez por texto distinto y se reutilizan (mismo resultado que sin memo)
    FnMemo = (valores as list, fn as function) as record =>
        let d = List.Distinct(List.Select(valores, each _ is text and _ <> ""))
        in Record.FromList(List.Transform(d, fn), d),
    MemoMaestro = FnMemo(FiltroTipoValido[Centro de Costos] & FiltroTipoValido[Ins], FnClaveMaestro0),
    FnClaveMaestro = (v as any) as text =>
        if v is text and Record.HasFields(MemoMaestro, v) then Record.Field(MemoMaestro, v) else FnClaveMaestro0(v),
    // Clasificador MANUAL (2026-11-30): unica fuente manual = filas del catalogo CATALOGO_INSUMOS_CC con Estado
    // "MANUAL" (directas; las "MANUAL (heredado)" no, para no leer valores viejos). Acepta el esquema anterior
    // (columna "Clasificador manual"). Manda sobre todo, comparativo incluido. Sin respaldo de MaestroInsumos.
    // "870 - CERRAMIENTO" (Ins de aprobaciones con codigo delante) se compara como "CERRAMIENTO".
    FnInsSinPref = (v as any) as any =>
        if v is text and Text.Contains(v, "-") then
            let a = Text.Trim(Text.BeforeDelimiter(v, "-"))
            in if a <> "" and Text.Select(a, {"0".."9"}) = a then Text.Trim(Text.AfterDelimiter(v, "-")) else v
        else v,
    FnCodIns = (v as any) as text => FnTextoODef(v),
    // Centro de costos por su codigo (antes del primer "-"), asi cruza aunque SINCO lo haya renombrado.
    FnCCK = (v as any) as text =>
        let c = FnClaveMaestro(v), p = Text.Trim(Text.BeforeDelimiter(c, "-"))
        in if Text.Contains(c, "-") and p <> "" then p else c,
    FnClaveCCCod = (r as record) as nullable text =>
        let cod = FnCodIns(Record.FieldOrDefault(r, "Codigo ins", null))
        in if cod = "" then null else FnCCK(r[Centro de Costos]) & "|" & cod,
    FnClaveCCIns = (r as record) as nullable text =>
        let i = FnClaveMaestro(FnInsSinPref(r[Ins])) in if i = "" then null else FnCCK(r[Centro de Costos]) & "|" & i,
    CatTabla = try Excel.CurrentWorkbook(){[Name = "CATALOGO_INSUMOS_CC"]}[Content] otherwise #table({"Ins"}, {}),
    CatManual0 = if not Table.HasColumns(CatTabla, {"Centro de Costos", "Ins"}) then #table({"Centro de Costos", "Codigo ins", "Ins", "__M"}, {})
        else Table.SelectRows(Table.AddColumn(CatTabla, "__M", each
            let est = Text.Upper(FnTextoODef(Record.FieldOrDefault(_, "Estado", null))),
                viejo = FnTextoODef(Record.FieldOrDefault(_, "Clasificador manual", null)),
                cla = FnTextoODef(Record.FieldOrDefault(_, "Clasificador", null))
            in if est = "MANUAL" and cla <> "" then cla else if viejo <> "" then viejo else null, type text),
            each [__M] <> null and FnClaveMaestro(FnInsSinPref([Ins])) <> ""),
    CatManual = Table.Buffer(Table.SelectColumns(CatManual0, {"Centro de Costos", "Codigo ins", "Ins", "__M"}, MissingField.UseNull)),
    // Filas "(TODOS)" del esquema anterior: valen solo por nombre.
    CatManualCC = Table.SelectRows(CatManual, each not Text.Contains(FnTextoODef([Centro de Costos]), "TODOS")),
    ManCCCod = FnMapaUnico(CatManualCC, FnClaveCCCod, "__M"),
    ManCCIns = FnMapaUnico(CatManualCC, FnClaveCCIns, "__M"),
    ManCod = FnMapaUnico(CatManualCC, each let c = FnCodIns([Codigo ins]) in if c = "" then null else c, "__M"),
    ManIns = FnMapaUnico(CatManual, each FnClaveMaestro(FnInsSinPref([Ins])), "__M"),
    ClasifMaestro = ManIns,  // TEORICO lo usa por nombre
    FnManual = (r as record) as nullable text =>
        let cck = FnCCK(r[Centro de Costos]),
            cod = FnCodIns(Record.FieldOrDefault(r, "Codigo ins", null)),
            ins = FnClaveMaestro(FnInsSinPref(r[Ins])),
            a = if cod = "" then null else FnBuscar(ManCCCod, cck & "|" & cod),
            b = if a <> null or ins = "" then a else FnBuscar(ManCCIns, cck & "|" & ins),
            c = if b <> null or cod = "" then b else FnBuscar(ManCod, cod)
        in if c <> null then c else FnBuscar(ManIns, ins),
    FnBuscar = (rec as record, key as nullable text) as any =>
        if key = null or key = "" then null else Record.FieldOrDefault(rec, key, null),
    FnTieneTexto = (v as any) as logical =>
        let t = try Text.Trim(Text.From(v)) otherwise null in t <> null and t <> "",
    FnOCKeyValida = (v as any) as nullable text =>
        let k = CleanOCKey(v)
        in if k = null or Text.Select(k, {"0".."9"}) = "" or Text.Remove(k, {"0"}) = "" then null else k,

    FnClaveIns = (r as record) as nullable text =>
        if r[Ins] = "" then null else r[Centro de Costos] & "|" & r[Codigo act] & "|" & r[Ins],
    FnCompReal = (v as any) as logical =>
        not List.Contains({"", "SIN CUADRO COMPARATIVO", "POR ADJUDICAR", "-", "0"}, Text.Upper(FnTextoODef(v))),
    // El identificador completo se interpreta dentro de su centro de costos.
    // "4659-27-X" y "4659-027-X" representan el mismo comparativo.
    SepMemo = "#(0001)",
    MemoComp =
        let
            pares = List.Select(List.Zip({FiltroTipoValido[Centro de Costos], FiltroTipoValido[#"# CC - Comparativo"]}), each _{0} is text and _{1} is text),
            k = List.Distinct(List.Transform(pares, each _{0} & SepMemo & _{1}))
        in Record.FromList(List.Transform(k, each let p = Text.Split(_, SepMemo) in FnClaveComp0([Centro de Costos = p{0}, #"# CC - Comparativo" = p{1}])), k),
    FnClaveComp = (r as record) as nullable text =>
        let a = r[Centro de Costos], b = r[#"# CC - Comparativo"],
            k = if a is text and b is text then a & SepMemo & b else null
        in if k <> null and Record.HasFields(MemoComp, k) then Record.Field(MemoComp, k) else FnClaveComp0(r),
    FnClaveComp0 = (r as record) as nullable text =>
        let
            cc = FnClaveMaestro(r[Centro de Costos]),
            prefijo = Text.BeforeDelimiter(cc, "-"),
            comp = Text.Upper(F_Globales[FnNormalizeComparativo](r[#"# CC - Comparativo"])),
            local = if comp <> null and prefijo <> "" and Text.StartsWith(comp, prefijo & "-")
                    then Text.AfterDelimiter(comp, "-") else comp,
            normal = FnClaveMaestro(F_Globales[FnNormalizeComparativo](local))
        in if cc = "" or not FnCompReal(local) then null else cc & "|" & normal,
    FnClaveCompIns = (r as record) as nullable text =>
        let c = FnClaveComp(r), i = FnClaveMaestro(FnInsSinPref(r[Ins]))
        in if c = null or i = "" then null else c & "|" & i,
    FiltroConClasif = if Table.HasColumns(FiltroTipoValido, "Clasificador") then FiltroTipoValido else Table.AddColumn(FiltroTipoValido, "Clasificador", each null),

    FnMapaUnico = (tbl as table, claveFn as function, valorCol as text) as record =>
        let
            conClave = Table.SelectRows(Table.AddColumn(tbl, "__K", each claveFn(_), type text), each [__K] <> null and [__K] <> ""),
            grupos = Table.Group(conClave, {"__K"}, {{"__V", each List.Distinct(List.RemoveNulls(Table.Column(_, valorCol))), type list}}),
            unicos = Table.SelectRows(grupos, each List.Count([__V]) = 1)
        in Record.FromList(List.Transform(unicos[__V], each _{0}), unicos[__K]),
    FnFilasClasif = (tipo as text) as table =>
        Table.TransformColumns(
            Table.SelectRows(FiltroConClasif, each [Tipo] = tipo and FnTieneTexto([Clasificador])),
            {{"Clasificador", each Text.Trim(Text.From(_)), type text}}),
    FnClaveOC = (r as record) as nullable text => FnOCKeyValida(r[#"# OC / Contrato"]),
    FnClaveOCIns = (r as record) as nullable text =>
        let k = FnOCKeyValida(r[#"# OC / Contrato"]) in if k = null or r[Ins] = "" then null else k & "|" & r[Ins],
    FilasClasifAprob = Table.Buffer(Table.SelectRows(FnFilasClasif("CC CONSOLIDADO"), each
        not List.Contains({"ZOTROS", "SIN CLASIFICADOR", "(SIN CLASIFICADOR)", "NO APLICA", "-"}, Text.Upper([Clasificador])))),
    ClasifAprobComp = FnMapaUnico(FilasClasifAprob, FnClaveComp, "Clasificador"),
    ClasifAprobIns = FnMapaUnico(FilasClasifAprob, FnClaveCompIns, "Clasificador"),
    // Comparativo registrado en un centro distinto al de su aprobacion (Det_CC o descarga en otra etapa): si no
    // cruza por centro, se busca el comparativo sin centro (quitando el prefijo de centro si lo trae) y solo se usa
    // si tiene un unico clasificador en todo el libro (2026-11-24).
    PrefijosCentro = List.Buffer(List.Select(List.Distinct(List.Transform(
        List.Select(List.Distinct(FiltroTipoValido[Centro de Costos]), each _ is text),
        each Text.BeforeDelimiter(FnClaveMaestro(_), "-"))), each _ <> "")),
    FnClaveCompSinCentro = (r as record) as nullable text =>
        let
            comp0 = F_Globales[FnNormalizeComparativo](r[#"# CC - Comparativo"]),
            comp = if comp0 is text then Text.Upper(comp0) else "",
            pre = Text.BeforeDelimiter(comp, "-"),
            local = if Text.Contains(comp, "-") and List.Contains(PrefijosCentro, pre) then Text.AfterDelimiter(comp, "-") else comp
        in if not FnCompReal(local) then null else FnClaveMaestro(F_Globales[FnNormalizeComparativo](local)),
    ClasifAprobSinCentro = FnMapaUnico(FilasClasifAprob, FnClaveCompSinCentro, "Clasificador"),
    FnClasifAprob = (r as record) as nullable text =>
        let i = FnBuscar(ClasifAprobIns, FnClaveCompIns(r)),
            c = if i <> null then i else FnBuscar(ClasifAprobComp, FnClaveComp(r))
        in if c <> null then c else FnBuscar(ClasifAprobSinCentro, FnClaveCompSinCentro(r)),
    FilasClasifCC = Table.Buffer(FnFilasClasif("CC")),  // tres consumidores
    ClasifDetComp   = FnMapaModa(FilasClasifCC, FnClaveComp, "Clasificador"),
    ClasifDetOCIns  = FnMapaModa(FilasClasifCC, FnClaveOCIns, "Clasificador"),
    ClasifDetOC     = FnMapaUnico(FilasClasifCC, FnClaveOC, "Clasificador"),

    FilasPuente = Table.SelectRows(FiltroTipoValido, each [Tipo] = "CC" and FnCompReal([#"# CC - Comparativo"])),
    CompPorOCIns = FnMapaModa(FilasPuente, FnClaveOCIns, "# CC - Comparativo"),
    CompPorOC    = FnMapaUnico(FilasPuente, FnClaveOC, "# CC - Comparativo"),
    FnEsAsegurado = (r as record) as logical =>
        r[Tipo] = "CONTRATO" or (r[Tipo] = "COMPRAS" and
            (ToNumber0(r[VT Comprado]) <> 0 or
                (ToNumber0(r[Cantidad Comprado]) <> 0 and not FnTieneTexto(r[#"#ENTRADA"]) and not FnTieneTexto(r[#"#SALIDA"])))),
    FnClaveAseg = (r as record, nivel as number) as nullable text =>
        let oc = FnOCKeyValida(r[#"# OC / Contrato"]),
            cc = FnClaveMaestro(r[Centro de Costos]),
            ins = FnClaveMaestro(r[Ins]),
            act = FnParseCodAct(r[Codigo act], r[Actividad])
        in if oc = null or cc = "" or (nivel > 0 and ins = "") or (nivel > 1 and act = "") then null
           else cc & "|" & oc & (if nivel > 0 then "|" & ins else "") & (if nivel > 1 then "|" & act else ""),
    // Rendimiento (2026-11-26): las tres claves (niveles 0/1/2 de FnClaveAseg) se calculan una vez por fila.
    FnClavesAseg = (r as record) as record =>
        let oc = FnOCKeyValida(r[#"# OC / Contrato"]),
            cc = FnClaveMaestro(r[Centro de Costos]),
            k0 = if oc = null or cc = "" then null else cc & "|" & oc,
            ins = FnClaveMaestro(r[Ins]),
            k1 = if k0 = null or ins = "" then null else k0 & "|" & ins,
            act = FnParseCodAct(r[Codigo act], r[Actividad]),
            k2 = if k1 = null or act = "" then null else k1 & "|" & act
        in [k0 = k0, k1 = k1, k2 = k2],
    PuenteAseg = Table.Buffer(Table.AddColumn(FilasPuente, "__KA", each FnClavesAseg(_), type record)),
    CompAsegExacto = FnMapaUnico(PuenteAseg, each [__KA][k2], "# CC - Comparativo"),
    CompAsegInsumo = FnMapaUnico(PuenteAseg, each [__KA][k1], "# CC - Comparativo"),
    CompAsegOC = FnMapaUnico(PuenteAseg, each [__KA][k0], "# CC - Comparativo"),
    // Una misma linea de OC puede venir en Det_CC bajo varios comparativos (p. ej. torres y urbanismo).
    // Si no hay uno unico, se toma el menor; FnCompPrincipal usa el mismo criterio para no contar doble.
    FnMapaPrimero = (tbl as table, claveFn as function, valorCol as text) as record =>
        let
            conClave = Table.SelectRows(Table.AddColumn(tbl, "__MK", each claveFn(_), type text), each [__MK] <> null and [__MK] <> ""),
            grupos = Table.Group(conClave, {"__MK"}, {{"__MV", each List.Min(List.Select(Table.Column(_, valorCol), each _ is text and _ <> "")), type text}}),
            conValor = Table.SelectRows(grupos, each [__MV] <> null)
        in Record.FromList(conValor[__MV], conValor[__MK]),
    CompAsegExactoP = FnMapaPrimero(PuenteAseg, each [__KA][k2], "# CC - Comparativo"),
    CompAsegInsumoP = FnMapaPrimero(PuenteAseg, each [__KA][k1], "# CC - Comparativo"),
    ConCruceAseg = Table.Buffer(Table.AddColumn(FiltroConClasif, "__AsegComparativo", each
        if not FnEsAsegurado(_) then null
        else
            let ks = FnClavesAseg(_),
                exacto = FnBuscar(CompAsegExacto, ks[k2]),
                insumo = if exacto <> null then exacto else FnBuscar(CompAsegInsumo, ks[k1]),
                oc = if insumo <> null then insumo else FnBuscar(CompAsegOC, ks[k0]),
                p2 = if oc <> null then oc else FnBuscar(CompAsegExactoP, ks[k2]),
                p1 = if p2 <> null then p2 else FnBuscar(CompAsegInsumoP, ks[k1])
            in if p1 = null then "SIN CUADRO COMPARATIVO" else p1, type text)),
    // Clasificador por etapas (reglas de Juan, 2026-11-30). En toda etapa manda primero el MANUAL del catalogo.
    // Etapa 1 fuentes: Aprobaciones (CC CONSOLIDADO) = la suya; Descargas (ADJUDICADO) y Asegurado clasificado (CC)
    //   = aprobacion de su # CC, si no la moda del Det_CC de ese comparativo.
    // Etapa 2 Asegurado ERP (CONTRATO/COMPRAS asegurado): por OC (comparativo hallado -> aprobacion; Det_CC por OC),
    //   luego por insumo (Descargas -> Det_CC -> regla global >= 80 %).
    // Etapa 3 resto: PPTO, Por adjudicar e ITEMS por insumo (Descargas -> Det_CC -> Asegurado ERP -> global);
    //   salidas = Asegurado ERP por insumo y luego por OC; entradas y provisiones por OC; sin dato -> zOtros.
    FnPropio = (r as record) as nullable text =>
        if FnTieneTexto(r[Clasificador]) then Text.Trim(Text.From(r[Clasificador])) else null,
    FnNoZ = (v as any) as logical => v is text and v <> "" and Text.Upper(v) <> "ZOTROS",
    FnMapaModaZ = (tbl as table, claveFn as function, valorCol as text) as record =>
        let
            conClave = Table.SelectRows(Table.AddColumn(Table.SelectRows(tbl, each FnNoZ(Record.Field(_, valorCol))),
                "__K", each claveFn(_), type text), each [__K] <> null and [__K] <> ""),
            grupos = Table.Group(conClave, {"__K"}, {{"__V", each List.Mode(Table.Column(_, valorCol)), type text}})
        in Record.FromList(grupos[__V], grupos[__K]),
    Etapa1__ = Table.AddColumn(ConCruceAseg, "__C1", each
        let t = [Tipo], m = if t = "ADICIONAL" then null else FnManual(_)
        in if m <> null then m
           else if t = "CC CONSOLIDADO" then (let p = FnPropio(_) in if p <> null then p else "zOtros")
           else if t = "CC" or t = "ADJUDICADO" then
               (let a = FnClasifAprob(_), d = if a <> null then a else FnBuscar(ClasifDetComp, FnClaveComp(_))
                in if d <> null then d else "zOtros")
           else null, type text),
    Etapa1 = Table.Buffer(Etapa1__),
    Fuente1 = Table.Buffer(Table.SelectRows(Etapa1, each [Tipo] = "CC" or [Tipo] = "ADJUDICADO")),
    Desc1 = Table.SelectRows(Fuente1, each [Tipo] = "ADJUDICADO"),
    MDescCod = FnMapaModaZ(Desc1, FnClaveCCCod, "__C1"),
    MDescIns = FnMapaModaZ(Desc1, FnClaveCCIns, "__C1"),
    MDetIns = FnMapaModaZ(Table.SelectRows(Fuente1, each [Tipo] = "CC"), FnClaveCCIns, "__C1"),
    // Puente codigo -> nombres (un codigo puede tener varios nombres si SINCO renombro el insumo).
    PuenteCod = let
            t = Table.SelectRows(Table.AddColumn(Table.AddColumn(
                    Table.SelectColumns(FiltroTipoValido, {"Centro de Costos", "Codigo ins", "Ins"}, MissingField.UseNull),
                    "__K", each FnClaveCCCod(_), type text), "__I", each FnClaveMaestro(FnInsSinPref([Ins])), type text),
                each [__K] <> null and [__I] <> ""),
            g = Table.Group(t, {"__K"}, {{"__L", each List.Distinct([__I]), type list}})
        in Record.FromList(g[__L], g[__K]),
    // Regla global: el insumo (por nombre) tiene un clasificador con >= 80 % de sus filas Descargas + Det_CC.
    G80 = let
            t = Table.SelectRows(Table.AddColumn(Table.SelectRows(Fuente1, each FnNoZ([__C1])),
                    "__K", each FnClaveMaestro(FnInsSinPref([Ins])), type text), each [__K] <> ""),
            g = Table.Group(t, {"__K"}, {{"__V", each
                    let l = [__C1], m = List.Mode(l), n = List.Count(List.Select(l, (x) => x = m))
                    in if n / List.Count(l) >= 0.8 then m else null, type text}}),
            v = Table.SelectRows(g, each [__V] <> null)
        in Record.FromList(v[__V], v[__K]),
    FnCadenaIns = (r as record, mCod as record, mIns as record) as nullable text =>
        let cck = FnCCK(r[Centro de Costos]),
            kc = FnClaveCCCod(r),
            ki = FnClaveCCIns(r),
            v1 = FnBuscar(MDescCod, kc),
            v2 = if v1 <> null then v1 else FnBuscar(MDescIns, ki),
            v3 = if v2 <> null then v2 else FnBuscar(MDetIns, ki),
            v4 = if v3 <> null or kc = null then v3
                 else List.First(List.RemoveNulls(List.Transform(Record.FieldOrDefault(PuenteCod, kc, {}),
                     each FnBuscar(MDetIns, cck & "|" & _))), null),
            v5 = if v4 <> null then v4 else FnBuscar(mCod, kc),
            v6 = if v5 <> null then v5 else FnBuscar(mIns, ki)
        in if v6 <> null then v6 else FnBuscar(G80, FnClaveMaestro(FnInsSinPref(r[Ins]))),
    FnCompOC = (r as record) as text =>
        let ocK = FnOCKeyValida(r[#"# OC / Contrato"]), ci = FnBuscar(CompPorOCIns, FnClaveOCIns(r))
        in FnTextoODef(if ci <> null then ci else FnBuscar(CompPorOC, ocK)),
    FnAprobDe = (r as record, comp as text) as nullable text =>
        if not FnCompReal(comp) then null
        else FnClasifAprob([Centro de Costos = r[Centro de Costos], Ins = r[Ins], #"# CC - Comparativo" = comp]),
    Etapa2__ = Table.AddColumn(Etapa1, "__C2", each
        if [__C1] <> null then [__C1]
        else if [__AsegComparativo] = null then null
        else
            let comp = [__AsegComparativo],
                rc = [Centro de Costos = [Centro de Costos], Ins = [Ins], #"# CC - Comparativo" = comp],
                a = FnAprobDe(_, comp),
                b = if a <> null or not FnCompReal(comp) then a else FnBuscar(ClasifDetComp, FnClaveComp(rc)),
                d = if b <> null then b else FnBuscar(ClasifDetOCIns, FnClaveOCIns(_)),
                e = if d <> null then d else FnBuscar(ClasifDetOC, FnOCKeyValida([#"# OC / Contrato"])),
                f = if e <> null then e else FnCadenaIns(_, [], [])
            in if f <> null then f else "zOtros", type text),
    Etapa2 = Table.Buffer(Etapa2__),
    Aseg2 = Table.Buffer(Table.SelectRows(Etapa2, each [__AsegComparativo] <> null)),
    MAsegCod = FnMapaModaZ(Aseg2, FnClaveCCCod, "__C2"),
    MAsegIns = FnMapaModaZ(Aseg2, FnClaveCCIns, "__C2"),
    MAsegOC = FnMapaModaZ(Aseg2, each FnOCKeyValida([#"# OC / Contrato"]), "__C2"),
    MAsegOCIns = FnMapaModaZ(Aseg2, FnClaveOCIns, "__C2"),
    FnClasifResto = (r as record) as text =>
        let t = r[Tipo],
            ocK = FnOCKeyValida(r[#"# OC / Contrato"]),
            // por OC: primero la misma OC + insumo (no mezclar lineas de una OC con varios clasificadores), luego la OC
            porOC = () => let i = FnBuscar(MAsegOCIns, FnClaveOCIns(r)), a = if i <> null then i else FnBuscar(MAsegOC, ocK)
                in if a <> null then a else FnAprobDe(r, FnCompOC(r)),
            cadena = () => FnCadenaIns(r, MAsegCod, MAsegIns),
            v = if t = "ADICIONAL" then "zOtros"
                else if t = "PPTO" or t = "POR ADJUDICAR" or t = "ITEMS" then cadena()
                else if t = "COMPRAS" and FnTieneTexto(r[#"#SALIDA"]) then
                    (let a = FnBuscar(MAsegCod, FnClaveCCCod(r)),
                         b = if a <> null then a else FnBuscar(MAsegIns, FnClaveCCIns(r)),
                         c = if b <> null then b else porOC()
                     in if c <> null then c else cadena())
                else if t = "COMPRAS" or t = "CONTRATO" then (let a = porOC() in if a <> null then a else cadena())
                else if t = "PROVISIONES" then (let a = porOC() in if a <> null then a else FnPropio(r))
                else (let a = porOC(),
                          b = if a <> null then a else FnClasifAprob(r),
                          c = if b <> null then b else FnPropio(r)
                      in if c <> null then c else cadena())
        in if v <> null then v else "zOtros",
    BaseClasificada0 = Table.AddColumn(Etapa2, "__C3", each if [__C2] <> null then [__C2] else FnClasifResto(_), type text),
    BaseClasificada = Table.RenameColumns(
        Table.RemoveColumns(BaseClasificada0, {"Clasificador", "__C1", "__C2"}), {{"__C3", "Clasificador"}}),

    SufijosSociales = {"SAS", "SA", "SCA", "LTDA", "LIMITADA", "CIA", "Y", "EU", "SENC", "ZOMAC", "BIC", "SUCURSAL"},
    MemoNombre = FnMemo(FiltroTipoValido[Nombre Contratista], FnClaveNombre0),
    FnClaveNombre = (v as any) as nullable text =>
        if v is text and Record.HasFields(MemoNombre, v) then Record.Field(MemoNombre, v) else FnClaveNombre0(v),
    FnClaveNombre0 = (v as any) as nullable text =>
        let
            t = FnTextoODef(v),
            t1 = Text.Replace(Text.Replace(Text.Upper(FnRemoveAccentMarks(t)), ".", ""), "&", "Y"),
            partes = List.Select(Text.SplitAny(t1, " ,;:-_/\()'""#" & "#(tab)"), each _ <> "" and not List.Contains(SufijosSociales, _)),
            k = Text.Select(Text.Combine(partes, ""), {"A".."Z", "0".."9"})
        in if k = "" then null else k,
    FilasSinco = Table.SelectRows(FiltroTipoValido, each ([Tipo] = "CONTRATO" or [Tipo] = "COMPRAS") and FnTieneTexto([Nombre Contratista])),
    FnMapaModa = (tbl as table, claveFn as function, valorCol as text) as record =>
        let
            conClave = Table.SelectRows(Table.AddColumn(tbl, "__K", each claveFn(_), type text), each [__K] <> null and [__K] <> ""),
            grupos = Table.Group(conClave, {"__K"}, {{"__V", each List.Mode(List.RemoveNulls(Table.Column(_, valorCol))), type text}})
        in Record.FromList(grupos[__V], grupos[__K]),
    NombrePorOC    = FnMapaModa(FilasSinco, each FnOCKeyValida([#"# OC / Contrato"]), "Nombre Contratista"),
    NombrePorClave = FnMapaModa(FilasSinco, each FnClaveNombre([Nombre Contratista]), "Nombre Contratista"),
    OCPorComp = FnMapaModa(
        Table.SelectRows(
            Table.AddColumn(Table.SelectRows(FiltroTipoValido, each [Tipo] = "CC"), "__OC", each FnOCKeyValida([#"# OC / Contrato"]), type text),
            each [__OC] <> null),
        each FnTextoODef([#"# CC - Comparativo"]), "__OC"),
    AliasTabla = try Excel.CurrentWorkbook(){[Name = "ALIAS_CONTRATISTAS"]}[Content] otherwise #table({"Nombre fuente", "Nombre unificado"}, {}),
    AliasFilas = Table.SelectRows(AliasTabla, each try FnTieneTexto([Nombre unificado]) otherwise false),
    AliasMapa = try FnMapaModa(AliasFilas, each try FnClaveNombre([Nombre fuente]) otherwise null, "Nombre unificado") otherwise [],
    BaseClasificadaFinal = Table.AddColumn(BaseClasificada, "__NombreFinal", each
            let
                propio = if FnTieneTexto([Nombre Contratista]) then [Nombre Contratista] else null,
                n1 = FnBuscar(NombrePorOC, FnOCKeyValida([#"# OC / Contrato"])),
                n2 = if n1 <> null then n1 else FnBuscar(NombrePorOC, FnBuscar(OCPorComp, FnTextoODef([#"# CC - Comparativo"]))),
                n3 = if n2 <> null then n2 else FnBuscar(NombrePorClave, FnClaveNombre(propio)),
                cand = if n3 <> null then n3 else propio,
                a1 = FnBuscar(AliasMapa, FnClaveNombre(cand)),
                a2 = if a1 <> null then a1 else FnBuscar(AliasMapa, FnClaveNombre(propio))
            in if a2 <> null then FnCleanContratista(a2) else cand, type text),
    BaseClasificadaFinal2 = Table.RenameColumns(
        Table.RemoveColumns(BaseClasificadaFinal, {"Nombre Contratista"}), {{"__NombreFinal", "Nombre Contratista"}}),

    NumerosSeguros = Table.TransformColumns(BaseClasificadaFinal2,List.Transform(NumCols, each {_, ToNumber0, type number}), null, MissingField.Ignore),

    AddCantAseg = Table.AddColumn(NumerosSeguros, "Cantidad asegurada",
        each ToNumber0([Cantidad Contratado]) + ToNumber0([Cantidad Comprado]), type number),
    AddVTAseg = Table.AddColumn(AddCantAseg, "VT Asegurada",
        each ToNumber0([VT Contratado]) + ToNumber0([VT Comprado]), type number),
    AddVUAseg = Table.Buffer(Table.AddColumn(AddVTAseg, "V/U asegurada",
        each let qa = ToNumber0([Cantidad asegurada]), vt = ToNumber0([VT Asegurada])
            in if qa <> 0 then vt / qa else 0, type number)),

    AddVUAsegN = Table.Buffer(Table.SelectColumns(AddVUAseg, {"Tipo", "Centro de Costos", "Codigo act", "Ins", "# OC / Contrato",
        "# CC - Comparativo", "VT Asegurada", "VT Proyectado", "VT Presupuesto", "Valor Total ppto (CC)", "VT CC cons"})),
    AgrupadoResumen = Table.Group(AddVUAseg, {"Centro de Costos", "Codigo act", "Ins"}, {
        {"vtProj", each List.Sum(List.Transform([VT Proyectado],       each ToNumber0(_))), type number},
        {"vtCons", each List.Sum(List.Transform([VT Consumido],        each ToNumber0(_))), type number},
        {"vtAseg", each List.Sum(List.Transform([VT Asegurada],        each ToNumber0(_))), type number},
        {"vtAprb", each List.Sum(List.Transform([VR total aprobacion], each ToNumber0(_))), type number}
    }),

    ResumenEscenarios = Table.AddColumn(AgrupadoResumen, "Motor", each let
        vAseg = [vtAseg],
        vAprb = [vtAprb],
        vProj = [vtProj],
        vCons = [vtCons],

        E1 = (vAseg > 0) and (vAprb > 0) and (Number.Abs(vAseg - vAprb) <= Tol),
        MaxA = if vAseg > vAprb then vAseg else vAprb,
        E3 = (vProj <> 0) and (Number.Abs(vProj - vCons) <= Tol) and (vProj < MaxA),
        E2 = (vAseg > 0),
        E4 = (vCons > vAseg),
        E5 = (vAseg > 0) and (vCons = 0)
    in [
        Esc1 = if E1 = null then false else E1,
        Esc3 = if E3 = null then false else E3,
        Esc2 = if E2 = null then false else E2,
        Esc4 = if E4 = null then false else E4,
        Esc5 = if E5 = null then false else E5
    ]),

    ExpandirBanderas = Table.ExpandRecordColumn(ResumenEscenarios, "Motor", ColsBanderas),
    BanderasBuffer = Table.Buffer(Table.SelectColumns(ExpandirBanderas, {"Centro de Costos", "Codigo act", "Ins"} & ColsBanderas)),

    CruceConBase = Table.NestedJoin(AddVUAseg, {"Centro de Costos", "Codigo act", "Ins"}, BanderasBuffer, {"Centro de Costos", "Codigo act", "Ins"}, "B", JoinKind.LeftOuter),
    BaseConBanderas = Table.ExpandTableColumn(CruceConBase, "B", ColsBanderas),
    BaseConBanderasSafe = Table.ReplaceValue(BaseConBanderas, null, false, Replacer.ReplaceValue, ColsBanderas),

    // Conjunto (registro) para buscar en O(1) en vez de recorrer la lista en cada fila (List.Contains).
    FnConjunto = (l as list) as record => let d = List.Distinct(List.Select(l, each _ is text)) in Record.FromList(List.Repeat({true}, List.Count(d)), d),
    FnEnConjunto = (s as record, v as any) as logical => v is text and Record.HasFields(s, v),
    FnOCKey = (v as any) as text => let k = CleanOCKey(v) in if k = null then "" else k,
    OCsAseguradas = List.Buffer(List.Distinct(List.Transform(
        Table.SelectRows(AddVUAsegN, each ([Tipo] = "CONTRATO" or [Tipo] = "COMPRAS") and ToNumber0([VT Asegurada]) <> 0)[#"# OC / Contrato"],
        FnOCKey))),
    ComparativosContratados = List.Buffer(List.Distinct(List.Transform(
        Table.SelectRows(AddVUAsegN, each [Tipo] = "CC" and (let k = FnOCKey([#"# OC / Contrato"]) in k <> "" and FnEnConjunto(SetOCsAseguradas, k)))[#"# CC - Comparativo"],
        FnTextoODef))),
    SetOCsAseguradas = FnConjunto(OCsAseguradas),
    SetComparativosContratados = FnConjunto(ComparativosContratados),
    // Aprobado sin contrato: el ADJUDICADO de un comparativo con CC CONSOLIDADO y sin OC asegurada en su familia
    // proyecta el valor aprobado (consolidado del comparativo + sus otrosies "-n" sin ADJUDICADO propio), repartido segun el ppto.
    FnCodigoComp = (s as any) as nullable text =>
        let p = if s is text then List.Transform(Text.Split(s, "-"), Text.Trim) else {},
            n = List.FirstN(p, each _ <> "" and Text.Select(_, {"0".."9"}) = _)
        in if List.IsEmpty(n) then null else Text.Combine(n, "-"),
    FnDeFamilia = (c as nullable text, base as text) as logical => c <> null and (c = base or Text.StartsWith(c, base & "-")),
    PptoAdjPorComp = Table.Buffer(Table.Group(
        Table.SelectRows(AddVUAsegN, each [Tipo] = "ADJUDICADO" and [#"# CC - Comparativo"] is text and [#"# CC - Comparativo"] <> ""),
        {"# CC - Comparativo"}, {{"__P", each List.Sum(List.Transform([#"Valor Total ppto (CC)"], ToNumber0)), type number}})),
    CodigosAdj = FnConjunto(List.Transform(PptoAdjPorComp[#"# CC - Comparativo"], FnCodigoComp)),
    ConsPorCodigo = let t = Table.SelectRows(Table.AddColumn(Table.SelectRows(AddVUAsegN, each [Tipo] = "CC CONSOLIDADO"),
                "__C", each FnCodigoComp([#"# CC - Comparativo"]), type text), each [__C] <> null)
        in Table.Buffer(Table.Group(t, {"__C"}, {{"__S", each List.Sum(List.Transform([VT CC cons], ToNumber0)), type number}})),
    CodigosContratados = List.Buffer(List.Select(List.Distinct(List.Transform(ComparativosContratados, FnCodigoComp)), each _ <> null)),
    FactorAprobado = let
            conF = Table.AddColumn(PptoAdjPorComp, "__F", each
                let base = FnCodigoComp([#"# CC - Comparativo"]),
                    fam = if base = null then {} else Table.SelectRows(ConsPorCodigo, (x) => x[__C] = base
                              or (FnDeFamilia(x[__C], base) and not FnEnConjunto(CodigosAdj, x[__C])))[__S],
                    contratado = base <> null and List.AnyTrue(List.Transform(CodigosContratados, (c) => FnDeFamilia(c, base)))
                in if base = null or contratado or List.IsEmpty(fam) or [__P] = 0 then null else List.Max({0, List.Sum(fam)}) / [__P], type number),
            ok = Table.SelectRows(conF, each [__F] <> null)
        in Record.FromList(ok[__F], ok[#"# CC - Comparativo"]),
    // Lo asegurado en la actividad con OC que no aparece en ningun CC puede ser ese mismo contrato sin cuadro: se descuenta.
    SetOCsEnCC = FnConjunto(List.Select(List.Transform(Table.SelectRows(AddVUAsegN, each [Tipo] = "CC")[#"# OC / Contrato"], FnOCKey), each _ <> "")),
    FnSumaActividad = (t as table, valFn as function) as record =>
        let c = Table.SelectRows(Table.AddColumn(t, "__K", each FnClaveAct(_), type text), each [__K] <> null),
            g = Table.Group(Table.AddColumn(c, "__X", valFn, type number), {"__K"}, {{"__S", each List.Sum([__X]), type number}})
        in Record.FromList(g[__S], g[__K]),
    AsegSueltoAct = FnSumaActividad(Table.SelectRows(AddVUAsegN, each ([Tipo] = "CONTRATO" or [Tipo] = "COMPRAS")
        and not FnEnConjunto(SetOCsEnCC, FnOCKey([#"# OC / Contrato"]))), each ToNumber0([VT Asegurada])),
    ProyAprobAct = FnSumaActividad(Table.SelectRows(AddVUAsegN, each [Tipo] = "ADJUDICADO" and FnBuscar(FactorAprobado, [#"# CC - Comparativo"]) <> null),
        each ToNumber0([#"Valor Total ppto (CC)"]) * FnBuscar(FactorAprobado, [#"# CC - Comparativo"])),
    FnProyAprobado = (r as record) as number =>
        let base = ToNumber0(r[#"Valor Total ppto (CC)"]) * FnBuscar(FactorAprobado, r[#"# CC - Comparativo"]),
            k = FnClaveAct(r), tot = if k = null then null else FnBuscar(ProyAprobAct, k),
            s = if k = null then 0 else ToNumber0(FnBuscar(AsegSueltoAct, k))
        in if tot = null or tot <= 0 then base else base * List.Max({0, 1 - s / tot}),

    FnSumaPor = (tipo as text, valorCol as text, claveFn as function) as record =>
        let
            filas = Table.SelectRows(AddVUAsegN, each [Tipo] = tipo),
            conClave = Table.SelectRows(Table.AddColumn(filas, "__K", each claveFn(_), type text), each [__K] <> null),
            grupos = Table.Group(conClave, {"__K"}, {{"__S", each List.Sum(List.Transform(Table.Column(_, valorCol), ToNumber0)), type number}})
        in Record.FromList(grupos[__S], grupos[__K]),
    FnClaveAct = (r as record) as nullable text =>
        if r[Codigo act] = "" then null else r[Centro de Costos] & "|" & r[Codigo act],
    ProjSincoIns = FnSumaPor("ITEMS", "VT Proyectado", FnClaveIns),
    ProjSincoAct = FnSumaPor("ITEMS", "VT Proyectado", FnClaveAct),
    PptoIns = FnSumaPor("PPTO", "VT Presupuesto", FnClaveIns),
    PptoAct = FnSumaPor("PPTO", "VT Presupuesto", FnClaveAct),
    FnSincoEnCero = (r as record) as logical =>
        let
            kI = FnClaveIns(r), kA = FnClaveAct(r),
            usarIns = kI <> null and Record.HasFields(ProjSincoIns, kI),
            ppto = if usarIns then FnBuscar(PptoIns, kI) else FnBuscar(PptoAct, kA),
            proj = if usarIns then FnBuscar(ProjSincoIns, kI) else FnBuscar(ProjSincoAct, kA)
        in proj <> null and ppto <> null and ppto > 0 and Number.Abs(proj) < 1,
    // POR CONTRATAR (2026-11-23): grupo de comparativos (familia + las que comparten OC). Cerrado -> el ADJUDICADO no
    // proyecta nada mas; Abierto y visible -> proyecta el saldo (aprobado - asegurado - suelto) segun el ppto.
    PC = F_Globales[FnPorContratar](AddVUAseg),
    PCFamilia = PC[Familia],
    PCPorFam = let x = Table.ExpandListColumn(Table.SelectColumns(PC[Grupos], {"__G", "Familias", "Aprobado", "PptoAdj", "Valor", "Contratado", "Estado", "Mostrar"}), "Familias")
        in Record.FromList(Table.ToRecords(x), x[Familias]),
    // El saldo de cada cuadro se calcula en todos los libros; la tabla POR_CONTRATAR solo aporta los Cerrados y POR CLASIFICAR (2026-12-22)
    PCActivo = (try Table.RowCount(Excel.CurrentWorkbook(){[Name = "POR_CONTRATAR"]}[Content]) otherwise null) <> null,
    FnPCDe = (r as record) as nullable record =>
        let f = PCFamilia(r[Centro de Costos], r[#"# CC - Comparativo"]) in if f = null then null else Record.FieldOrDefault(PCPorFam, f, null),
    // Peso para repartir el saldo de un cuadro: ppto de la fila por la parte de la actividad que SINCO aun proyecta
    // (SINCO - asegurado); asi el saldo no cae en actividades ya contratadas (2026-12-22)
    PptoAdjAct = FnSumaActividad(Table.SelectRows(AddVUAsegN, each [Tipo] = "ADJUDICADO"), each List.Max({0, ToNumber0([#"Valor Total ppto (CC)"])})),
    FnPesoSaldo = (r as record) as number =>
        let p = List.Max({0, ToNumber0(r[#"Valor Total ppto (CC)"])}), k = FnClaveAct(r),
            s0 = if k = null then null else FnBuscar(ProjSincoAct, k), s1 = if s0 = null then (if k = null then null else FnBuscar(PptoAct, k)) else s0,
            tot = if k = null then 0 else ToNumber0(FnBuscar(PptoAdjAct, k))
        in if s1 = null or tot <= 0 then p
           else p * List.Min({1, List.Max({0, s1 - ToNumber0(FnBuscar(AsegAct, k))}) / tot}),
    PptoAdjPorGrupo = let t = Table.SelectRows(Table.AddColumn(Table.SelectRows(AddVUAsegN, each [Tipo] = "ADJUDICADO"), "__G",
                each let g = FnPCDe(_) in if g = null then null else g[__G], type text), each [__G] <> null),
            g = Table.Group(t, {"__G"}, {{"__S", each List.Sum(List.Transform(Table.ToRecords(_), FnPesoSaldo)), type number}})
        in Record.FromList(g[__S], g[__G]),
    FnProyPorContratar = (r as record) as nullable number =>
        let g = FnPCDe(r) in
        if g = null then null
        else if g[Estado] = "Cerrado" then 0
        // La tabla manda: lo que se ve Abierto se proyecta completo (aunque SINCO tenga la actividad en 0); para no
        // proyectarlo, ponerlo Cerrado
        else if g[Mostrar] then
            (let tot = ToNumber0(Record.FieldOrDefault(PptoAdjPorGrupo, g[__G], 0))
             in if tot = 0 then 0 else g[Valor] * FnPesoSaldo(r) / tot)
        else null,
    // PROYECCION POR ACTIVIDAD (2026-12-22). Reemplaza la Regla A (por insumo) y el "con compras -> 0" de lo no contratado.
    // Proyeccion = asegurado + saldo de los cuadros aprobados + hueco, donde
    //   saldo = hasta lo que SINCO aun proyecta (SINCO - asegurado): si SINCO ya se ajusto a lo contratado no queda saldo
    //   hueco = min(SINCO - asegurado - saldo, abierto + exceso), minimo 0
    //   abierto = ppto POR ADJUDICAR + lo descargado sin aprobar (o aprobado por menos del 80 % y con saldo Abierto)
    //   exceso  = lo que SINCO proyecta por encima del ppto; no aplica si lo unico pendiente son cuadros en Cerrado
    // Un cuadro aprobado y contratado no reabre su ahorro. SINCO en 0 y sin saldo de cuadro -> 0.
    // El abierto queda en las filas POR ADJUDICAR/ADJUDICADO y el exceso en las ITEMS de la misma actividad.
    FnSaldoCuadro = (r as record) as number =>
        let pc = FnProyPorContratar(r) in
        if pc <> null then pc
        else if FnBuscar(FactorAprobado, r[#"# CC - Comparativo"]) = null or FnSincoEnCero(r) then 0
        else FnProyAprobado(r),
    FnGrupoPC = (r as record) as nullable record =>
        let f = PCFamilia(r[Centro de Costos], r[#"# CC - Comparativo"]) in if f = null then null else Record.FieldOrDefault(PCPorFam, f, null),
    FnCuadroCerrado = (r as record) as logical => let g = FnGrupoPC(r) in g <> null and g[Estado] = "Cerrado",
    FnAbierto = (r as record) as number =>
        let p = List.Max({0, ToNumber0(r[#"Valor Total ppto (CC)"])}) in
        if r[Tipo] = "POR ADJUDICAR" then p
        else
            let g = FnGrupoPC(r),
                abierto = g = null or (g[Estado] <> "Cerrado" and g[Aprobado] < 0.8 * ToNumber0(g[PptoAdj]))
            in if abierto then List.Max({0, p - r[__Sal]}) else 0,
    EsPorComprar = (t as any) as logical => t = "POR ADJUDICAR" or t = "ADJUDICADO",
    ConSaldo = Table.Buffer(Table.AddColumn(Table.AddColumn(AddVUAseg,
        "__Sal", each if [Tipo] = "ADJUDICADO" then FnSaldoCuadro(_) else if [Tipo] = "POR ADJUDICAR" then 0 else null, type number),
        "__Abi", each if EsPorComprar([Tipo]) then FnAbierto(_) else null, type number)),
    FilasPorComprar = Table.Buffer(Table.SelectRows(ConSaldo, each EsPorComprar([Tipo]))),
    SaldoAct = FnSumaActividad(FilasPorComprar, each [__Sal]),
    AbiertoAct = FnSumaActividad(FilasPorComprar, each [__Abi]),
    CerradoAct = FnConjunto(List.Transform(Table.ToRecords(Table.SelectRows(FilasPorComprar,
        each [Tipo] = "ADJUDICADO" and FnCuadroCerrado(_))), FnClaveAct)),
    AsegAct = FnSumaActividad(Table.SelectRows(AddVUAsegN, each [Tipo] = "CONTRATO" or [Tipo] = "COMPRAS"), each ToNumber0([VT Asegurada])),
    ItemsPosAct = FnSumaActividad(Table.SelectRows(AddVUAsegN, each [Tipo] = "ITEMS"), each List.Max({0, ToNumber0([VT Proyectado])})),
    // Por actividad: parte del saldo (FSal) y del abierto que se proyecta (FAbi) y exceso por peso de ITEMS (FExc)
    RepartoAct = let
            claves = List.Distinct(Record.FieldNames(ProjSincoAct) & Record.FieldNames(PptoAct) & Record.FieldNames(AbiertoAct)),
            calc = (k as text) as record =>
                let ppto = ToNumber0(FnBuscar(PptoAct, k)), s0 = FnBuscar(ProjSincoAct, k), sinco = if s0 = null then ppto else s0,
                    abi = ToNumber0(FnBuscar(AbiertoAct, k)), pos = ToNumber0(FnBuscar(ItemsPosAct, k)),
                    resta = List.Max({0, sinco - ToNumber0(FnBuscar(AsegAct, k))}), sal = ToNumber0(FnBuscar(SaldoAct, k)),
                    libre = resta - sal,
                    exceso = if abi <= 0 and FnEnConjunto(CerradoAct, k) then 0 else List.Max({0, sinco - ppto}),
                    hueco = if libre < 1 then 0 else List.Min({libre, abi + exceso}), enAbi = List.Min({hueco, abi})
                in [FSal = if sal <= 0 then 0 else List.Min({1, resta / sal}), FAbi = if abi <= 0 then 0 else enAbi / abi, FExc = if pos <= 0 then 0 else (hueco - enAbi) / pos]
        in Record.FromList(List.Transform(claves, calc), claves),
    FnFactorAct = (r as record, campo as text, siNulo as number) as number =>
        let k = FnClaveAct(r), x = if k = null then null else FnBuscar(RepartoAct, k)
        in if x = null then siNulo else Record.Field(x, campo),
    // Capitulo de urbanismo sin ppto ni proyeccion en SINCO = obra de otro proyecto cargada aqui: no suma a la proyeccion
    // (lo asegurado se sigue viendo en su columna).
    FnClaveCap = (r as record) as text => Text.From(r[Centro de Costos]) & "|" & (if r[Capitulo] = null then "" else Text.Upper(Text.Trim(Text.From(r[Capitulo])))),
    CapitulosAjenos = let
            t = Table.SelectRows(Table.AddColumn(Table.SelectRows(ConSaldo, each [Tipo] = "PPTO" or [Tipo] = "ITEMS"),
                "__K", each FnClaveCap(_), type text), each Text.Contains(Text.AfterDelimiter([__K], "|"), "URBANISMO")),
            g = Table.Group(t, {"__K"}, {{"__S", each List.Sum(List.Transform([VT Presupuesto], (x) => Number.Abs(ToNumber0(x))))
                + List.Sum(List.Transform([VT Proyectado], (x) => Number.Abs(ToNumber0(x)))), type number}})
        in FnConjunto(Table.SelectRows(g, each [__S] < 1000)[__K]),

    AplicarProyeccion = Table.AddColumn(ConSaldo, "VT Proyectado Colsubsidio", (r) =>
        let t = r[Tipo] in
        if EsPorComprar(t) then r[__Sal] * FnFactorAct(r, "FSal", 1) + r[__Abi] * FnFactorAct(r, "FAbi", 1)
        else if t = "ITEMS" then
            let v = List.Max({0, ToNumber0(r[VT Proyectado])}) * FnFactorAct(r, "FExc", 0) in if v = 0 then null else v
        else if t = "CONTRATO" or t = "COMPRAS" then
            (if r[#"VT Asegurada"] <> 0 and not FnEnConjunto(CapitulosAjenos, FnClaveCap(r)) then r[#"VT Asegurada"] else null)
        else null,
    type number),

    FinalClean = Table.RemoveColumns(AplicarProyeccion, ColsBanderas & {"__Sal", "__Abi"}, MissingField.Ignore),
    FinalSinErrores = Table.ReplaceErrorValues(FinalClean, List.Transform(Table.ColumnNames(FinalClean), each {_, null})),

    CleanKeyText = (v as any) as nullable text =>
        let t = try Text.Upper(Text.Trim(Text.From(v))) otherwise null
        in if t = null or t = "" then null else t,
    CleanOCKey = (v as any) as nullable text =>
        let
            t = CleanKeyText(v),
            digits = if t = null then null else Text.Select(t, {"0".."9"})
        in
            if digits <> null and digits <> "" then digits else t,

    RelKeys1 = Table.AddColumn(FinalSinErrores, "__OC_Key", each CleanOCKey([#"# OC / Contrato"]), type text),

    RelKeys = Table.Buffer(Table.AddColumn(RelKeys1, "__NoProv_Key", each CleanKeyText([No_Prov]), type text)),

    ProvisionesPorOC = Table.Buffer(Table.Group(
        Table.SelectRows(Table.SelectColumns(RelKeys, {"__OC_Key", "__NoProv_Key"}), each [__OC_Key] <> null and [__NoProv_Key] <> null),
        {"__OC_Key"},
        {{"No_Prov OC", each
            let nums = List.Sort(List.Distinct(List.RemoveNulls([__NoProv_Key])))
            in if List.IsEmpty(nums) then null else nums{0},
            type text
        }}
    )),

    CruceNoProvOC = Table.NestedJoin(RelKeys, {"__OC_Key"}, ProvisionesPorOC, {"__OC_Key"}, "NPOC", JoinKind.LeftOuter),
    ExpandNoProvOC = Table.ExpandTableColumn(CruceNoProvOC, "NPOC", {"No_Prov OC"}, {"No_Prov OC"}),
    AddNoProvFiltro = Table.AddColumn(ExpandNoProvOC, "No_Prov Filtro", each
        if [__NoProv_Key] <> null and [__NoProv_Key] <> "" then [__NoProv_Key] else [No_Prov OC],
        type text
    ),
    FinalConNoProvFiltro = Table.RemoveColumns(AddNoProvFiltro, {"__OC_Key", "__NoProv_Key", "No_Prov OC"}, MissingField.Ignore),
    FinalOCLimpia = Table.TransformColumns(FinalConNoProvFiltro, {
        {"# OC / Contrato", each
            let oc = try Text.Trim(Text.From(_)) otherwise ""
            in if oc = "" then "SIN OC / CONTRATO" else oc,
            type text
        }
    }, null, MissingField.Ignore),

    ColumnasFinalesArboleda = {
        "Centro de Costos", "Ins", "Actividad", "Capitulo", "Subcapitulo", "Tipo",
        "# OC / Contrato", "#ENTRADA", "#SALIDA", "Descripcion contrato", "# CC - Comparativo",
        "Cantidad Proyectado", "VT Proyectado", "Cantidad Consumido", "VT Consumido",
        "Cantidad Presupuesto", "VT Presupuesto",
        "Cant. aprobacion", "V/U aprobacion", "VR total aprobacion",
        "Valor Total ppto (CC)", "VT Cortes", "Valor descuento",
        "Cantidad CC Cons", "V/U CC cons", "VT CC cons",
        "VR_Bruto_con_desc", "No_Prov", "Nombre Contratista",
        "VT Asegurada", "VT Proyectado Colsubsidio",

        "Cantidad asegurada", "V/U asegurada",

        "Cantidad ppto (CC)", "V/U ppto (CC)",

        "Clasificador"
    },

    EsSubcapVacio = (v as any) as logical =>
        let t = try Text.Trim(Text.From(v)) otherwise "" in t = null or t = "",
    FnTextoODef = (v as any) as text =>
        let t = try Text.Trim(Text.From(v)) otherwise "" in if t = null then "" else t,
    FnParseCodAct = (cod as any, act as any) as text =>
        let c = FnTextoODef(cod)
        in if c <> "" then c
           else
             let a = FnTextoODef(act),
                 pre = if a = "" then "" else FnTextoODef(Text.BeforeDelimiter(a, "-")),
                 esCodigo = pre <> "" and Text.Remove(pre, {"0".."9", "."}) = ""
             in if esCodigo then pre else "",
    FnNormSubcap = (v as any) as text =>
        let t = try Text.Upper(FnRemoveAccentsSymbols(Text.From(v))) otherwise "" in if t = null then "" else t,

    BaseRelleno = Table.Buffer(Table.AddColumn(FinalOCLimpia, "__CodKey",
        each FnParseCodAct([Codigo act], [Actividad]), type text)),

    MapaSubcapAct = Table.Buffer(Table.Group(
        Table.SelectRows(BaseRelleno, each (not EsSubcapVacio([Subcapitulo])) and [__CodKey] <> ""),
        {"Centro de Costos", "__CodKey"},
        {{"subcapAct", each List.First(List.RemoveNulls([Subcapitulo])), type text}})),

    SubcapConocidos = Table.Buffer(Table.Group(
        Table.SelectRows(BaseRelleno, each not EsSubcapVacio([Subcapitulo])),
        {"Centro de Costos"},
        {{"__ListaSubcaps", each
            let vs = List.Distinct(List.Transform(List.RemoveNulls([Subcapitulo]), each Text.Trim(Text.From(_))))
            in List.Sort(
                List.Transform(vs, (v) => [Orig = v, Norm = FnNormSubcap(v)]),
                each - Text.Length([Norm])), type list}})),

    RellenoJoin1 = Table.ExpandTableColumn(
        Table.NestedJoin(BaseRelleno, {"Centro de Costos", "__CodKey"}, MapaSubcapAct, {"Centro de Costos", "__CodKey"}, "__SP", JoinKind.LeftOuter),
        "__SP", {"subcapAct"}),
    // Rendimiento (2026-11-25): la lista de subcapitulos por CC se busca en un registro y el candidato se calcula
    // una vez por (CC, actividad) distinta (antes se recorria la lista en cada fila).
    FnKCC = (cc as any) as text => if cc = null then "" else Text.From(cc),
    MapaSubcapsCC = Record.FromList(SubcapConocidos[__ListaSubcaps], List.Transform(SubcapConocidos[Centro de Costos], FnKCC)),
    FnCandSubcap = (cc as any, actTxt as text) as nullable text =>
        let
            sinUM = if Text.EndsWith(actTxt, ")") and Text.Contains(actTxt, "(")
                    then Text.Trim(Text.BeforeDelimiter(actTxt, "(", {0, RelativePosition.FromEnd}))
                    else actTxt,
            sinUMN = FnNormSubcap(sinUM),
            l0 = Record.FieldOrDefault(MapaSubcapsCC, FnKCC(cc), null),
            lista = if l0 = null then {} else l0,
            cand = List.First(List.Select(lista, each [Norm] <> "" and Text.EndsWith(sinUMN, [Norm])), null)
        in if cand <> null then cand[Orig] else null,
    SepSub = "#(0001)",
    MemoCandSubcap = let
            k = List.Distinct(List.Transform(Table.ToRecords(Table.SelectColumns(Table.SelectRows(RellenoJoin1, each EsSubcapVacio([Subcapitulo])),
                    {"Centro de Costos", "Actividad"})), each FnKCC([Centro de Costos]) & SepSub & FnTextoODef([Actividad])))
        in Record.FromList(List.Transform(k, each let p = Text.Split(_, SepSub) in FnCandSubcap(if p{0} = "" then null else p{0}, p{1})), k),
    RellenoJoin2 = RellenoJoin1,

    RellenoCalc = Table.AddColumn(RellenoJoin2, "__SubcapFill", each
        if not EsSubcapVacio([Subcapitulo]) then [Subcapitulo]
        else
          let
            capN = FnNormSubcap([Capitulo]),
            actTxt = FnTextoODef([Actividad]),
            actN = FnNormSubcap(actTxt)
          in
            if Text.Contains(capN, "SAN AGUSTIN") or Text.Contains(actN, "SAN AGUSTIN") then "URBANISMO SAN AGUSTIN"
            else if not EsSubcapVacio([subcapAct]) then [subcapAct]
            else
              let
                kc = FnKCC([Centro de Costos]) & SepSub & actTxt
              in if Record.HasFields(MemoCandSubcap, kc) then Record.Field(MemoCandSubcap, kc) else FnCandSubcap([Centro de Costos], actTxt),
        type text),

    RellenoFinal = Table.RenameColumns(
        Table.RemoveColumns(RellenoCalc, {"Subcapitulo", "subcapAct", "__CodKey", "__ListaSubcaps"}, MissingField.Ignore),
        {{"__SubcapFill", "Subcapitulo"}}),

    FnCodDeNombre = (act as any, cod as any) as text =>
        let
            a = FnTextoODef(act),
            pre = if a = "" then "" else FnTextoODef(Text.BeforeDelimiter(a, "-")),
            esCodigo = pre <> "" and Text.Remove(pre, {"0".."9", "."}) = ""
        in if esCodigo then pre else FnTextoODef(cod),
    BaseNombres = Table.Buffer(Table.AddColumn(RellenoFinal, "__CodNom",
        each FnCodDeNombre([Actividad], [Codigo act]), type text)),
    NombresOficiales = Table.Buffer(Table.SelectRows(Table.Group(
        Table.SelectRows(BaseNombres, each ([Tipo] = "PPTO" or [Tipo] = "ITEMS")
            and [__CodNom] <> "" and FnTextoODef([Actividad]) <> ""),
        {"Centro de Costos", "__CodNom"},
        {{"__Nombres", each List.Distinct(List.RemoveNulls([Actividad])), type list}}),
        each List.Count([__Nombres]) = 1)),
    UnirNombres = Table.ExpandTableColumn(
        Table.NestedJoin(BaseNombres, {"Centro de Costos", "__CodNom"}, NombresOficiales, {"Centro de Costos", "__CodNom"}, "__NO", JoinKind.LeftOuter),
        "__NO", {"__Nombres"}),
    ActUnificada0 = Table.AddColumn(UnirNombres, "__ActFinal",
        each if [__Nombres] <> null then [__Nombres]{0} else [Actividad], type text),
    ActUnificada = Table.RenameColumns(
        Table.RemoveColumns(ActUnificada0, {"Actividad", "__CodNom", "__Nombres"}),
        {{"__ActFinal", "Actividad"}}),

    RellenoConPpto = Table.RenameColumns(ActUnificada, {{"Cantidad_Calc", "Cantidad ppto (CC)"}}, MissingField.Ignore),

    FnOCDig = (v as any) as text => Text.Select(FnTextoODef(v), {"0".."9"}),
    BaseAjustes = Table.Buffer(Table.AddColumn(RellenoConPpto, "__OCd", each FnOCDig([#"# OC / Contrato"]), type text)),
    ModaClasifOC = Table.SelectRows(Table.Group(Table.SelectRows(BaseAjustes, each [__OCd] <> "" and [Tipo] <> "PROVISIONES"), {"__OCd"},
        {{"Value", each let x = List.Select(List.Transform([Clasificador], FnTextoODef), each _ <> "")
            in if List.IsEmpty(x) then null else List.Mode(x), type nullable text}}), each [Value] <> null),
    MapaClasifOC = Record.FromTable(Table.RenameColumns(ModaClasifOC, {{"__OCd", "Name"}})),
    ClasifCompleto0 = Table.AddColumn(BaseAjustes, "__Clasif3", each
        if FnTextoODef([Clasificador]) <> "" then [Clasificador]
        else Record.FieldOrDefault(MapaClasifOC, [__OCd], "zOtros"), type text),
    ClasifCompleto__ = Table.TransformColumns(
        Table.RenameColumns(Table.RemoveColumns(ClasifCompleto0, {"Clasificador", "__OCd"}), {{"__Clasif3", "Clasificador"}}),
        {{"# CC - Comparativo", each if FnTextoODef(_) = "" then "SIN CUADRO COMPARATIVO" else _, type text}},
        null, MissingField.Ignore),
    ClasifCompleto = Table.Buffer(ClasifCompleto__),  // varios consumidores: se calcula una sola vez
    AdicTabla = try Excel.CurrentWorkbook(){[Name = "ADICIONALES"]}[Content] otherwise #table({"Centro de Costos"}, {}),
    AdicValidas = Table.SelectRows(Table.AddColumn(Table.AddColumn(AdicTabla, "__Cod", each
            FnTextoODef(Text.BeforeDelimiter(FnTextoODef(Record.FieldOrDefault(_, "Centro de Costos", null)), "-")), type text),
            "__Valor", each try Number.From(Record.FieldOrDefault(_, "Valor", null)) otherwise null, type nullable number),
        each [__Cod] <> "" and [__Valor] <> null and [__Valor] <> 0),

    CCsBD = Table.Buffer(Table.Group(Table.AddColumn(ClasifCompleto, "__Cod", each
            FnTextoODef(Text.BeforeDelimiter(FnTextoODef([Centro de Costos]), "-")), type text), {"__Cod"}, {
        {"__CC", each List.First(List.Select([Centro de Costos], each FnTextoODef(_) <> ""), null), type text},
        {"__MaxCap", each List.Max(List.Transform([Capitulo], each
            try Number.From(Text.BeforeDelimiter(FnTextoODef(_), "-")) otherwise null), 0), type number}})),
    AdicConCC0 = Table.ExpandTableColumn(Table.NestedJoin(AdicValidas, {"__Cod"}, CCsBD, {"__Cod"}, "__B", JoinKind.LeftOuter),
        "__B", {"__CC", "__MaxCap"}),
    AdicSinRegistro = Table.SelectColumns(
        Table.NestedJoin(CCsBD, {"__Cod"}, AdicConCC0, {"__Cod"}, "__Existe", JoinKind.LeftAnti),
        {"__Cod", "__CC", "__MaxCap"}),
    AdicConCC = Table.Combine({AdicConCC0, Table.AddColumn(AdicSinRegistro, "__Valor", each 0, type number)}),
    AdicFilas = Table.FromRecords(List.Transform(Table.ToRecords(AdicConCC), (r) => [
        #"Centro de Costos" = if r[__CC] <> null then r[__CC] else FnTextoODef(r[#"Centro de Costos"]),
        // 2026-11-24: en la dinamica el nivel Actividad queda "ADICIONALES" (antes salia en blanco) y la descripcion baja a Ins
        Ins = let d = FnTextoODef(Record.FieldOrDefault(r, "Descripci#(00F3)n", null)) in if d = "" then "ADICIONAL" else d,
        Actividad = "ADICIONALES",
        Capitulo = Text.From((if r[__MaxCap] = null then 0 else r[__MaxCap]) + 1) & "-ADICIONALES",
        Subcapitulo = "ADICIONALES",
        Tipo = "ADICIONAL",
        #"# CC - Comparativo" = "SIN CUADRO COMPARATIVO",
        Clasificador = "zOtros",
        #"VT Proyectado Colsubsidio" = r[__Valor],
        #"VT Adicionales" = r[__Valor]]),
        type table [#"Centro de Costos" = text, Ins = text, Actividad = text, Capitulo = text, Subcapitulo = text,
            Tipo = text, #"# CC - Comparativo" = text, Clasificador = text,
            #"VT Proyectado Colsubsidio" = nullable number, #"VT Adicionales" = nullable number]),
    // POR CLASIFICAR (2026-11-24): saldo de los comparativos aprobados de POR_CONTRATAR que no tienen filas ADJUDICADO
    // (no se proyectan en ningun capitulo). Los que si tienen ADJUDICADO ya proyectan su saldo alli (FnProyPorContratar).
    PCNum = (v as any) as number => if v = null then 0 else try Number.From(v) otherwise 0,
    PorClasif0 = if not PCActivo then #table({"__Cod", "Comparativo", "__Valor"}, {}) else
        Table.SelectColumns(Table.AddColumn(Table.SelectRows(PC[Grupos], each not [Mostrar] and [Estado] <> "Cerrado"
                and PCNum(Record.FieldOrDefault(_, "PptoAdj", 0)) = 0 and [Valor] >= 1000000 and [Valor] >= 0.02 * PCNum([Aprobado])),
            "__Cod", each FnTextoODef(Text.BeforeDelimiter(FnTextoODef([Centro de Costos]), "-")), type text),
            {"__Cod", "Comparativo", "Valor"}),
    PorClasif = Table.ExpandTableColumn(Table.NestedJoin(Table.RenameColumns(PorClasif0, {{"Valor", "__Valor"}}, MissingField.Ignore),
        {"__Cod"}, CCsBD, {"__Cod"}, "__B", JoinKind.Inner), "__B", {"__CC", "__MaxCap"}),
    PorClasifFilas = Table.FromRecords(List.Transform(Table.ToRecords(PorClasif), (r) => [
        #"Centro de Costos" = r[__CC],
        Ins = FnTextoODef(r[Comparativo]),
        Actividad = "POR CLASIFICAR",
        Capitulo = Text.From((if r[__MaxCap] = null then 0 else r[__MaxCap]) + 1) & "-ADICIONALES",
        Subcapitulo = "ADICIONALES",
        Tipo = "POR CLASIFICAR",
        #"# CC - Comparativo" = FnTextoODef(r[Comparativo]),
        // Saldo de un comparativo aprobado: el clasificador de su aprobacion (2026-11-30).
        Clasificador = let a = FnClasifAprob([#"Centro de Costos" = r[__CC], Ins = "", #"# CC - Comparativo" = FnTextoODef(r[Comparativo])])
            in if a = null then "zOtros" else a,
        #"VT Proyectado Colsubsidio" = r[__Valor],
        #"VT Adicionales" = null]),
        type table [#"Centro de Costos" = text, Ins = text, Actividad = text, Capitulo = text, Subcapitulo = text,
            Tipo = text, #"# CC - Comparativo" = text, Clasificador = text,
            #"VT Proyectado Colsubsidio" = nullable number, #"VT Adicionales" = nullable number]),
    ConAdicionales = Table.Combine({ClasifCompleto, AdicFilas, PorClasifFilas}),

    FnNumONull = (v as any) as nullable number => try Number.From(v) otherwise null,
    ConAlmacen = Table.AddColumn(Table.AddColumn(ConAdicionales, "Cant. entradas", each
            if [Tipo] = "COMPRAS" and FnTieneTexto([#"#ENTRADA"]) then FnNumONull([Cantidad Cortes]) else null, type nullable number),
        "Cant. salidas", each
            if [Tipo] = "COMPRAS" and FnTieneTexto([#"#SALIDA"]) then FnNumONull([Cantidad Cons Cols]) else null, type nullable number),
    TeoVacio = #table({"Material", "Tipologia", "Centro de Costos", "TipoElemento", "Piso", "Ins", "CantTotal"}, {}),
    TeoConcreto = try Table.Buffer(TEORICO_TODO) otherwise TeoVacio,
    TeoMamposteria = try Table.Buffer(TEORICO_MAMPOSTERIA) otherwise TeoVacio,

    TeoRepartido = Table.Combine({TeoConcreto, TeoMamposteria}),
    // MEMORIAS es manual y puede venir copiada de otro proyecto: su CC debe ser uno del presupuesto (filas PPTO).
    // Igual por nombre o por codigo -> CC del presupuesto; vacio con un solo CC -> ese CC; si no, queda marcado
    // para que se vea en las dinamicas y no se sume al teorico del proyecto.
    CCsPpto = List.Buffer(List.Distinct(List.Select(Table.SelectRows(LlavesLimpias, each [Tipo] = "PPTO")[Centro de Costos],
        each _ is text and Text.Trim(_) <> ""))),
    FnCCTeo = (cc as text) as text =>
        if List.IsEmpty(CCsPpto) or List.Contains(CCsPpto, cc) then cc
        else if cc = "" then (if List.Count(CCsPpto) = 1 then CCsPpto{0} else cc)
        else let cod = if Text.Contains(cc, "-") then FnCodCC(cc) else "",
                 m = if cod = "" then {} else List.Select(CCsPpto, each Text.Contains(_, "-") and FnCodCC(_) = cod)
             in if List.Count(m) = 1 then m{0} else "CC NO ES DEL PROYECTO: " & cc,
    TeoConNombre = if Value.Is(FX_INSUMO_CC, type function) then Table.AddColumn(TeoRepartido, "__InsCC", each FX_INSUMO_CC([Centro de Costos], [Ins]), type text)
                   else error "No se pudo validar el mapa de equivalencias por centro de costos.",
    TeoResuelto = Table.RenameColumns(Table.RemoveColumns(TeoConNombre, {"Ins"}), {{"__InsCC", "Ins"}}),
    TeoNormal = Table.SelectRows(Table.TransformColumns(TeoResuelto, {
        {"Material", FnTextoODef, type text}, {"Tipologia", FnTextoODef, type text},
        {"Centro de Costos", each FnCCTeo(FnCCCanon(Text.Upper(FnTextoODef(_)))), type text},
        {"TipoElemento", FnTextoODef, type text}, {"Piso", FnTextoODef, type text},
        {"Ins", each try Text.Upper(FnTextoODef(FnRemoveAccentMarks(_))) otherwise "", type text}}), each [Ins] <> ""),
    ClasifSalidas = FnMapaModa(
        Table.SelectRows(ClasifCompleto, each FnTieneTexto([#"#SALIDA"]) and FnTieneTexto([Clasificador]) and [Clasificador] <> "zOtros"),
        each FnClaveMaestro([Ins]), "Clasificador"),
    TeoFilas = Table.RenameColumns(Table.AddColumn(Table.AddColumn(Table.AddColumn(TeoNormal,
        "Tipo", each "TEORICO", type text),
        "# CC - Comparativo", each "SIN CUADRO COMPARATIVO", type text),
        "Clasificador", each
            let k = FnClaveMaestro([Ins]), m = FnBuscar(ClasifMaestro, k), s = FnBuscar(ClasifSalidas, k)
            in if m <> null then m
               else if [Material] <> "MAMPOSTERIA" then Text.Proper([Material])
               else if s <> null then s else "Mamposteria", type text),
        {{"CantTotal", "Cant. teorica"}}),
    ConTeorico__ = Table.Combine({ConAlmacen, TeoFilas}),
    ConTeorico = Table.Buffer(ConTeorico__),  // varios consumidores: se calcula una sola vez

    FnOCDin = (v as any) as text => Text.Select(FnTextoODef(v), {"0".."9"}),
    FnModaTxt = (l as list) as nullable text =>
        let x = List.Select(List.Transform(l, FnTextoODef), each _ <> "") in if List.IsEmpty(x) then null else List.Mode(x),
    FnNITDin = (v as any) as text => let d = FnOCDin(v) in if Text.Length(d) = 10 and List.Contains({"8", "9"}, Text.Start(d, 1)) then Text.Start(d, 9) else d,
    FnFacturaDin = (v as any) as text => Text.TrimStart(Text.Select(Text.Upper(FnTextoODef(v)), {"A".."Z", "0".."9"}), "0"),
    FnSumaDin = (l as list) as number => List.Sum(List.Transform(l, each let n = FnNumONull(_) in if n = null then 0 else n)),
    ConOCd = Table.Buffer(Table.AddColumn(ConTeorico, "__OC", each FnOCDin([#"# OC / Contrato"]), type text)),
    FilasOC = Table.SelectRows(ConOCd, each [__OC] <> ""),
    DimOC = Table.Group(Table.SelectRows(FilasOC, each [Tipo] = "CONTRATO" or [Tipo] = "COMPRAS"), {"__OC"}, {
        {"Tipo OC", each if List.Contains([Tipo], "CONTRATO") then "Contrato" else "Orden de compra", type text},
        {"CC OC", each FnModaTxt([Centro de Costos]), type text},
        {"Contratista OC", each let c = FnModaTxt([Nombre Contratista]) in if c = null then "(sin contratista)" else c, type text}}),
    ClasifDin = Table.Group(Table.SelectRows(FilasOC, each [Tipo] <> "PROVISIONES"), {"__OC"}, {
        {"Clasificador OC", each
            let c = List.Distinct(Table.SelectRows(_, each [__AsegComparativo] <> null)[Clasificador])
            in if List.Count(c) = 1 then c{0}
               else if List.Count(c) > 1 then "Varios clasificadores"
               else FnModaTxt([Clasificador]), type text}}),
    DimOCCompleta = Table.Buffer(Table.TransformColumns(
        Table.ExpandTableColumn(Table.NestedJoin(DimOC, {"__OC"}, ClasifDin, {"__OC"}, "C", JoinKind.LeftOuter), "C", {"Clasificador OC"}),
        {{"Clasificador OC", each if _ = null then "(sin clasificador)" else _, type text}})),
    OCsValidas = List.Buffer(DimOCCompleta[__OC]),
    SetOCsValidas = FnConjunto(OCsValidas),

    CCProyecto = FnModaTxt(ConAlmacen[Centro de Costos]),  // sin el teorico (MEMORIAS es manual)
    MapaCCOC = Record.FromList(DimOCCompleta[CC OC], DimOCCompleta[__OC]),
    FnCCOC = (oc as nullable text) as nullable text => let c = if oc = null then null else Record.FieldOrDefault(MapaCCOC, oc, null) in if c = null then CCProyecto else c,

    FactVacia = #table(type table [OC = text, NIT = text, Factura = text, Valor = number, FacturaClave = text], {}),
    FactTodas = Table.Buffer(try SINCO_FACTURAS otherwise FactVacia),
    FactSinco = Table.SelectRows(FactTodas, each [OC] <> "" and FnEnConjunto(SetOCsValidas, [OC])),
    MapaFactOC = let
            t = Table.SelectRows(Table.AddColumn(FactTodas, "__K", each FnNITDin([NIT]) & "|" & [FacturaClave], type text), each [FacturaClave] <> ""),
            g = Table.Group(t, {"__K"}, {{"OC", each List.Mode([OC]), type text}})
        in Record.FromList(g[OC], g[__K]),
    PorFactura = Table.Group(FactSinco, {"OC", "FacturaClave"}, {
        {"Factura", each List.First(List.Select([Factura], each _ <> "" and _ <> null), "(sin factura)"), type text},
        {"Invertido factura", each List.Sum([Valor]), type number}}),
    TextoFactura = Record.FromList(PorFactura[Factura], List.Transform(Table.ToRecords(PorFactura), each [OC] & "|" & [FacturaClave])),

    InvertidoOC = Table.Group(FilasOC, {"__OC"}, {{"__Inv", each FnSumaDin([VT Cortes]), type number}}),
    FacturadoOC = Table.Group(PorFactura, {"OC"}, {{"__Fact", each List.Sum([Invertido factura]), type number}}),
    SaldoDin = Table.SelectRows(Table.AddColumn(
        Table.ExpandTableColumn(Table.NestedJoin(
            Table.SelectRows(InvertidoOC, each FnEnConjunto(SetOCsValidas, [__OC])), {"__OC"}, FacturadoOC, {"OC"}, "F", JoinKind.LeftOuter), "F", {"__Fact"}),
        "__Dif", each [__Inv] - (if [__Fact] = null then 0 else [__Fact]), type number), each Number.Abs([__Dif]) >= 1),
    FilasFacturaBase = Table.Combine({
        Table.SelectColumns(Table.SelectRows(PorFactura, each [FacturaClave] <> ""), {"OC", "Factura", "Invertido factura"}),
        Table.Group(Table.Combine({
            Table.SelectColumns(Table.TransformColumns(Table.SelectRows(PorFactura, each [FacturaClave] = ""), {{"Factura", each "(sin factura)", type text}}), {"OC", "Factura", "Invertido factura"}),
            Table.FromRecords(List.Transform(Table.ToRecords(SaldoDin), (r) => [OC = r[__OC], Factura = "(sin factura)", #"Invertido factura" = r[__Dif]]),
                type table [OC = text, Factura = text, #"Invertido factura" = number])}),
            {"OC", "Factura"}, {{"Invertido factura", each List.Sum([Invertido factura]), type number}})}),
    FilasFactura = Table.AddColumn(Table.AddColumn(Table.AddColumn(Table.AddColumn(FilasFacturaBase,
        "Tipo", each "FACTURA", type text),
        "# OC / Contrato", each [OC], type text),
        "Centro de Costos", each FnCCOC([OC]), type text),
        "# CC - Comparativo", each "SIN CUADRO COMPARATIVO", type text),
    ConFacturas = Table.Combine({ConOCd, Table.AddColumn(FilasFactura, "__OC", each [OC], type text)}),

    ConUbicacion = Table.AddColumn(ConFacturas, "__U", each
        if [Tipo] = "FACTURA" then [O = [OC], F = [Factura]]
        else if [Tipo] = "PROVISIONES" then
            let
                clave = FnFacturaDin([No_Factura]),
                ocS = if clave = "" then null else Record.FieldOrDefault(MapaFactOC, FnNITDin([NIT]) & "|" & clave, null),
                oc = if FnEnConjunto(SetOCsValidas, [__OC]) then [__OC] else if ocS <> null and FnEnConjunto(SetOCsValidas, ocS) then ocS else null
            in [O = oc, F = if clave = "" then "(sin factura)"
                    else Record.FieldOrDefault(TextoFactura, (if oc = null then "" else oc) & "|" & clave, FnTextoODef([No_Factura]))]
        else [O = if FnEnConjunto(SetOCsValidas, [__OC]) then [__OC] else null, F = "(sin factura)"]),
    Ubicadas = Table.Buffer(Table.AddColumn(Table.AddColumn(
        Table.RemoveColumns(ConUbicacion, {"OC", "Factura"}, MissingField.Ignore),
        "OC", each [__U][O], type text), "Factura", each if [__U][O] = null then null else [__U][F], type text)),
    NoProvPorOC = Table.Group(Table.SelectRows(Ubicadas, each [OC] <> null and FnTieneTexto([No_Prov])), {"OC"}, {
        {"No_Prov OC", each Text.Combine(List.Sort(List.Distinct(List.Transform([No_Prov], each Text.From(try Int64.From(Number.From(_)) otherwise _))), each try Number.From(_) otherwise 0), " | "), type text}}),
    ConDimOC = Table.ExpandTableColumn(Table.NestedJoin(Ubicadas, {"OC"}, DimOCCompleta, {"__OC"}, "D", JoinKind.LeftOuter),
        "D", {"Tipo OC", "CC OC", "Contratista OC", "Clasificador OC"}),
    ConNoProv = Table.ExpandTableColumn(Table.NestedJoin(ConDimOC, {"OC"}, NoProvPorOC, {"OC"}, "N", JoinKind.LeftOuter), "N", {"No_Prov OC"}),

    InsSinDesperdicio = {"T_TRANSPORTE CONCRETO (M3)"},
    ConSal = Table.AddColumn(ConNoProv, "__Sal", each [Tipo] = "COMPRAS" and FnTieneTexto([#"#SALIDA"]), type logical),
    ConDesp = Table.AddColumn(Table.AddColumn(ConSal,
        "Clasif desperdicio", each if ([Tipo] = "TEORICO" or [__Sal]) and not List.Contains(InsSinDesperdicio, FnTextoODef([Ins])) then [Clasificador] else "(no aplica)", type text),
        "Contratista almacen", each if [Tipo] = "TEORICO" then "(TEORICO)" else if [__Sal] then [Nombre Contratista] else "(no aplica)", type text),
    ConSinProv = Table.TransformColumns(ConDesp, {{"Tipo OC", each if _ = null then "(no aplica)" else _, type text}}),
    ConProvTxt = Table.AddColumn(Table.RenameColumns(ConSinProv, {{"No_Prov OC", "__NP"}}), "No_Prov OC", each
        if [OC] = null then null else if [__NP] = null then "(sin provision)" else [__NP], type text),

    ConSeg__ = Table.AddColumn(Table.AddColumn(ConProvTxt,
        "No_Prov seg", each if [Tipo] = "PROVISIONES" and [OC] <> null and FnTieneTexto([No_Prov]) then Text.From(try Int64.From(Number.From([No_Prov])) otherwise [No_Prov])
            else if [No_Prov OC] = "(sin provision)" then "(sin provision)" else "(otros registros)", type text),
        "Fila real", each if [Tipo] = "PROVISIONES" and [OC] <> null and FnTieneTexto([No_Prov]) then null else 1, Int64.Type),
    ConSeg = Table.Buffer(ConSeg__),  // varios consumidores: se calcula una sola vez
    ValoresOC__ = Table.Group(Table.SelectRows(ConSeg, each [OC] <> null), {"OC"}, {
        {"Aseg prov", each List.Sum([VT Asegurada]), type number},
        {"Comp prov", each List.Sum([VR total aprobacion]), type number},
        {"Inv prov", each List.Sum([Invertido factura]), type number},
        {"Desc prov", each List.Sum([Valor descuento]), type number}}),
    ValoresOC = Table.Buffer(ValoresOC__),  // varios consumidores: se calcula una sola vez
    ParesOCProv__ = Table.Distinct(Table.SelectColumns(Table.SelectRows(ConSeg, each [Fila real] = null),
        {"OC", "No_Prov seg", "Tipo OC", "CC OC", "Contratista OC", "Clasificador OC"})),
    ParesOCProv = Table.Buffer(ParesOCProv__),  // varios consumidores: se calcula una sola vez
    FilasProvOC = Table.ExpandTableColumn(Table.NestedJoin(ParesOCProv, {"OC"}, ValoresOC, {"OC"}, "V", JoinKind.LeftOuter), "V", {"Aseg prov", "Comp prov", "Inv prov", "Desc prov"}),

    InvPorFactura__ = Table.Group(Table.SelectRows(ConSeg, each [Tipo] = "FACTURA" and [Factura] <> "(sin factura)"), {"OC", "Factura"}, {{"Inv prov", each List.Sum([Invertido factura]), type number}}),
    InvPorFactura = Table.Buffer(InvPorFactura__),  // varios consumidores: se calcula una sola vez

    SumaFactOC = Table.Buffer(Table.Group(InvPorFactura, {"OC"}, {{"__S", each List.Sum([Inv prov]), type number}})),
    ValoresOCB = Table.Buffer(ValoresOC),
    MapaSumaFact = Record.FromList(SumaFactOC[__S], SumaFactOC[OC]),
    MapaAseg = Record.FromList(ValoresOCB[Aseg prov], ValoresOCB[OC]),
    MapaComp = Record.FromList(ValoresOCB[Comp prov], ValoresOCB[OC]),
    FnFactorOC = (mapa as record, oc as text) as number =>
        let v = Record.FieldOrDefault(mapa, oc, null), s = Record.FieldOrDefault(MapaSumaFact, oc, null)
        in if v = null or s = null or v <= 0 or s <= 0 then 0 else List.Min({1, v / s}),
    FnNz = (n as nullable number) as number => if n = null then 0 else n,
    FilasProvFact0 = Table.ExpandTableColumn(Table.NestedJoin(ParesOCProv, {"OC"}, InvPorFactura, {"OC"}, "V", JoinKind.Inner), "V", {"Factura", "Inv prov"}),
    FilasProvFact__ = Table.AddColumn(Table.AddColumn(FilasProvFact0,
        "Aseg prov", each FnNz([Inv prov]) * FnFactorOC(MapaAseg, [OC]), type number),
        "Comp prov", each FnNz([Inv prov]) * FnFactorOC(MapaComp, [OC]), type number),
    FilasProvFact = Table.Buffer(FilasProvFact__),  // varios consumidores: se calcula una sola vez
    RepartidoProv = Table.Group(FilasProvFact, {"OC", "No_Prov seg"}, {
        {"__Rep", each List.Sum([Inv prov]), type number}, {"__RepA", each List.Sum([Aseg prov]), type number}, {"__RepC", each List.Sum([Comp prov]), type number}}),
    FnResta = (tabla as table, col as text, rep as text) as table =>
        Table.ReplaceValue(tabla, each Record.Field(_, col), each FnNz(Record.Field(_, col)) - FnNz(Record.Field(_, rep)), Replacer.ReplaceValue, {col}),
    FilasProvResto__ = Table.RemoveColumns(FnResta(FnResta(FnResta(
        Table.ExpandTableColumn(Table.NestedJoin(FilasProvOC, {"OC", "No_Prov seg"}, RepartidoProv, {"OC", "No_Prov seg"}, "R", JoinKind.LeftOuter), "R", {"__Rep", "__RepA", "__RepC"}),
        "Inv prov", "__Rep"), "Aseg prov", "__RepA"), "Comp prov", "__RepC"), {"__Rep", "__RepA", "__RepC"}),
    FilasProvResto = Table.Buffer(FilasProvResto__),  // varios consumidores: se calcula una sola vez

    FnClavePar = (oc as text, prov as text) as text => oc & "|" & prov,
    PrimeraParT = Table.Buffer(Table.Group(FilasProvFact, {"OC", "No_Prov seg"}, {{"__F", each List.Min([Factura]), type text}})),
    MapaPrimeraPar = Record.FromList(PrimeraParT[__F], List.Transform(Table.ToRecords(PrimeraParT), each FnClavePar([OC], [#"No_Prov seg"]))),
    FnRestoCero = (r as record) as logical => Number.Abs(FnNz(r[Aseg prov])) < 1 and Number.Abs(FnNz(r[Comp prov])) < 1 and Number.Abs(FnNz(r[Inv prov])) < 1 and Number.Abs(FnNz(r[Desc prov])) < 1,
    FilasProvRestoV = Table.SelectRows(FilasProvResto, each not (FnRestoCero(_) and Record.HasFields(MapaPrimeraPar, FnClavePar([OC], [#"No_Prov seg"])))),
    FilasProvBase = Table.Combine({Table.AddColumn(FilasProvRestoV, "Factura", each "(sin factura)", type text), FilasProvFact}),

    TeoClaves = Table.Group(Table.SelectRows(ConSeg, each [Tipo] = "TEORICO" and [Clasif desperdicio] <> "(no aplica)"),
        {"Centro de Costos", "Clasif desperdicio", "Ins", "Tipologia", "TipoElemento"}, {{"Teorico fijo", each List.Sum([Cant. teorica]), type number}}),
    ContratistasSal = List.Buffer(List.RemoveNulls(List.Distinct(Table.SelectRows(ConSeg, each [__Sal] = true and [Clasif desperdicio] <> "(no aplica)")[Contratista almacen]))),
    FilasTeoBase = Table.AddColumn(Table.ExpandListColumn(Table.AddColumn(TeoClaves, "Contratista almacen", each ContratistasSal), "Contratista almacen"),
        "Clasificador", each [Clasif desperdicio], type text),
    FnApoyo = (tabla as table, valores as record) as table =>
        List.Accumulate(Record.FieldNames(valores), tabla, (st, c) => Table.AddColumn(st, c, each Record.Field(valores, c))),
    FilasProv = Table.AddColumn(FnApoyo(Table.AddColumn(FilasProvBase, "Centro de Costos", each FnCCOC([OC]), type text), [Tipo = "FACTURA", #"# CC - Comparativo" = "SIN CUADRO COMPARATIVO",
        #"Clasif desperdicio" = "(no aplica)", #"Contratista almacen" = "(no aplica)"]), "# OC / Contrato", each [OC], type text),
    FilasTeo = FnApoyo(FilasTeoBase, [Tipo = "FACTURA", #"# CC - Comparativo" = "SIN CUADRO COMPARATIVO", #"Tipo OC" = "(no aplica)", #"No_Prov seg" = "(otros registros)", #"Fila real" = 1]),

    FnEsFactura = (r as record) as logical => r[Tipo] = "FACTURA" and r[OC] <> null and r[Factura] <> "(sin factura)",
    FnReparte = (tabla as table, col as text, mapa as record) as table =>
        Table.ReplaceValue(tabla, each Record.Field(_, col), each if FnEsFactura(_) then FnNz([Invertido factura]) * FnFactorOC(mapa, [OC]) else Record.Field(_, col), Replacer.ReplaceValue, {col}),
    ConSegRep = FnReparte(FnReparte(ConSeg, "VT Asegurada", MapaAseg), "VR total aprobacion", MapaComp),
    RestoBase = Table.Distinct(Table.RemoveColumns(Table.SelectRows(ConSeg, FnEsFactura), {"VT Asegurada", "VR total aprobacion", "Invertido factura", "Factura"}), {"OC"}),
    FnMontoResto = (oc as text, mapa as record) as number => - FnNz(Record.FieldOrDefault(MapaSumaFact, oc, null)) * FnFactorOC(mapa, oc),
    FilasResto = Table.SelectRows(Table.AddColumn(Table.AddColumn(Table.AddColumn(RestoBase,
        "Factura", each "(sin factura)", type text),
        "VT Asegurada", each FnMontoResto([OC], MapaAseg), type number),
        "VR total aprobacion", each FnMontoResto([OC], MapaComp), type number),
        each [VT Asegurada] <> 0 or [VR total aprobacion] <> 0),

    ConRealBase = Table.Buffer(Table.Combine({ConSegRep, FilasResto})),
    SinFactBase = Table.Buffer(Table.SelectRows(ConRealBase, each [OC] <> null and [Factura] = "(sin factura)")),
    FnCeroLista = (l as list) as logical => Number.Abs(FnSumaDin(l)) < 1,
    CeroOC = Table.SelectRows(Table.Group(SinFactBase, {"OC"}, {{"__Cero", each FnCeroLista([VT Asegurada]) and FnCeroLista([VR total aprobacion]) and FnCeroLista([Invertido factura]) and FnCeroLista([VR_Bruto_con_desc]) and FnCeroLista([Valor descuento]), type logical}}), each [__Cero]),
    PrimeraOCT = Table.Buffer(Table.Group(InvPorFactura, {"OC"}, {{"__F", each List.Min([Factura]), type text}})),
    MapaPrimeraOC = Record.FromList(PrimeraOCT[__F], PrimeraOCT[OC]),
    MapaCeroOC = Record.FromList(List.Repeat({true}, Table.RowCount(CeroOC)), CeroOC[OC]),

    BrutoPar = Table.Group(Table.SelectRows(SinFactBase, each [Fila real] = null), {"OC", "No_Prov seg"}, {{"__B", each FnSumaDin([VR_Bruto_con_desc]), type number}}),
    MapaBrutoPar = Record.FromList(BrutoPar[__B], List.Transform(Table.ToRecords(BrutoPar), each FnClavePar([OC], [#"No_Prov seg"]))),
    RestosCero = Table.SelectRows(FilasProvResto, each FnRestoCero(_) and Number.Abs(Record.FieldOrDefault(MapaBrutoPar, FnClavePar([OC], [#"No_Prov seg"]), 0)) < 1),
    MapaParCero = Record.FromList(List.Repeat({true}, Table.RowCount(RestosCero)), List.Transform(Table.ToRecords(RestosCero), each FnClavePar([OC], [#"No_Prov seg"]))),
    FnFacturaFinal = (oc as any, fac as any, filaReal as any, prov as any) as nullable text =>
        if oc = null or fac <> "(sin factura)" then fac
        else let
            ocCero = Record.HasFields(MapaCeroOC, oc) and Record.HasFields(MapaPrimeraOC, oc),
            esProv = filaReal = null,
            par = if esProv then FnClavePar(oc, prov) else "",
            enPar = if esProv then Record.FieldOrDefault(MapaPrimeraPar, par, null) else null
        in if esProv and enPar <> null and (ocCero or Record.HasFields(MapaParCero, par)) then enPar
            else if ocCero then Record.Field(MapaPrimeraOC, oc) else fac,
    ConFacturaFinal = Table.AddColumn(Table.RenameColumns(ConRealBase, {{"Factura", "__FacturaBase"}}), "Factura", each FnFacturaFinal([OC], [__FacturaBase], [Fila real], [#"No_Prov seg"]), type text),
    ConApoyo = Table.Buffer(Table.Combine({ConFacturaFinal, FilasProv, FilasTeo})),

    // Asegurado clasificado = lo aprobado en el CC para la linea de OC, contado una sola vez y sin pasar
    // del total asegurado en SINCO para esa OC (tope por OC: los nombres de insumo del CC y de la OC no siempre coinciden).
    FnEsCCClasif = (r as record) as logical => r[Tipo] = "CC" and List.Contains({"Contrato", "Orden de compra"}, r[Tipo OC]),
    FnKOC = (r as record) as nullable text =>
        let oc = FnOCKeyValida(r[#"# OC / Contrato"]), cc = FnClaveMaestro(r[Centro de Costos])
        in if oc = null or cc = "" then null else cc & "|" & oc,
    FnKOCIns = (r as record) as nullable text =>
        let k = FnKOC(r), i = FnClaveMaestro(r[Ins]) in if k = null then null else k & "|" & i,
    FilasCCClasif = Table.Buffer(Table.SelectRows(Table.AddColumn(Table.SelectRows(ConApoyo, FnEsCCClasif), "__K", FnKOCIns, type text), each [__K] <> null)),
    CCPorComp = Table.Group(FilasCCClasif, {"__K", "# CC - Comparativo"}, {
        {"__Q", each List.Sum(List.Transform([#"Cant. aprobacion"], ToNumber0)), type number},
        {"__V", each List.Sum(List.Transform([#"VR total aprobacion"], ToNumber0)), type number}}),
    CCConFirma = Table.AddColumn(CCPorComp, "__F", each [__K] & "|" & Number.ToText(Number.Round([__Q], 4)) & "|" & Number.ToText(Number.Round([__V], 0)), type text),
    PrincipalPorFirma = FnMapaPrimero(CCConFirma, each [__F], "# CC - Comparativo"),
    CCPrincipal = Table.SelectRows(CCConFirma, each Record.FieldOrDefault(PrincipalPorFirma, [__F], null) = [#"# CC - Comparativo"]),
    SetCCPrincipal = FnConjunto(List.Transform(Table.ToRecords(CCPrincipal), each [__K] & "|" & FnTextoODef([#"# CC - Comparativo"]))),
    FnSumaMapa = (t as table, claveCol as text, valCol as text) as record =>
        let g = Table.Group(t, {claveCol}, {{"__S", each List.Sum(List.Transform(Table.Column(_, valCol), ToNumber0)), type number}})
        in Record.FromList(g[__S], Table.Column(g, claveCol)),
    AprobOC = FnSumaMapa(Table.AddColumn(CCPrincipal, "__KO", each Text.BeforeDelimiter([__K], "|", 1), type text), "__KO", "__V"),
    FilasAsegClasif = Table.SelectRows(Table.AddColumn(Table.SelectRows(ConApoyo, each [Tipo] = "CONTRATO" or [Tipo] = "COMPRAS"),
        "__K", FnKOCIns, type text), each [__K] <> null),
    AsegOC = FnSumaMapa(Table.AddColumn(FilasAsegClasif, "__KO", each Text.BeforeDelimiter([__K], "|", 1), type text), "__KO", "VT Asegurada"),
    FnTope = (aseg as nullable number, aprob as nullable number) as number =>
        if aseg = null or aprob = null or aprob <= 0 then 1 else List.Max({0, List.Min({1, aseg / aprob})}),
    FnFactorClasif = (r as record) as number =>
        let k = FnKOCIns(r), ko = FnKOC(r)
        in if k = null or not FnEnConjunto(SetCCPrincipal, k & "|" & FnTextoODef(r[#"# CC - Comparativo"]))
           then (if k = null then 1 else 0)
           else if Record.HasFields(AsegOC, ko) then FnTope(Record.Field(AsegOC, ko), Record.FieldOrDefault(AprobOC, ko, null))
           else 1,
    ConFactorClasif = Table.AddColumn(ConApoyo, "__FactorClasif", each if FnEsCCClasif(_) then FnFactorClasif(_) else 0, type number),
    ConCantidadClasificada = Table.AddColumn(ConFactorClasif, "Cantidad SINCO clasificado", each
        ToNumber0([#"Cant. aprobacion"]) * [__FactorClasif], type number),
    ConValorClasificado = Table.RemoveColumns(Table.AddColumn(ConCantidadClasificada, "VT SINCO clasificado", each
        ToNumber0([#"VR total aprobacion"]) * [__FactorClasif], type number), {"__FactorClasif"}),
    ConComparativoAseg0 = Table.AddColumn(ConValorClasificado, "__ComparativoAseg", each
        if [__AsegComparativo] <> null then [__AsegComparativo] else [#"# CC - Comparativo"], type text),
    ConComparativoAseg = Table.Buffer(Table.RenameColumns(
        Table.RemoveColumns(ConComparativoAseg0, {"# CC - Comparativo"}), {{"__ComparativoAseg", "# CC - Comparativo"}})),

    // Un mismo numero de comparativo (CC de la fila + numero, con sufijo de otrosi) debe mostrar
    // un solo nombre. Maestro = el nombre unico que trae SINCO en filas CC (Det_CC); si no hay,
    // el unico de CC CONSOLIDADO. Aprobaciones (ADJUDICADO) nunca manda. Solo se reemplaza si la
    // primera palabra coincide, para no unir comparativos distintos que comparten numero.
    FnEsNumTxt = (t as nullable text) as logical => t <> null and t <> "" and Text.Remove(t, {"0".."9"}) = "",
    FnPartesComp = (s as text) as nullable record =>
        let
            p = Text.Split(s, "-"),
            ok = List.Count(p) >= 3 and FnEsNumTxt(p{0}) and FnEsNumTxt(p{1}),
            resto = if ok then Text.AfterDelimiter(s, "-", 1) else null,
            t = if ok then Text.BeforeDelimiter(resto, "-") else null,
            suf = if not ok then null
                  else if FnEsNumTxt(t) then t
                  else if t <> "" and FnEsNumTxt(Text.Start(t, 1)) and Text.Contains(resto, ")-")
                       and Text.Contains(Text.BeforeDelimiter(resto, ")-"), "(") then Text.BeforeDelimiter(resto, ")-") & ")"
                  else null,
            nombre = if not ok then null else if suf = null then resto else Text.Middle(resto, Text.Length(suf) + 1)
        in if not ok then null else
            [Num = p{0} & "-" & Text.From(Number.From(p{1})) & (if suf = null then "" else "-" & suf),
             Palabra = Text.Upper(Text.BeforeDelimiter(Text.Trim(nombre) & " ", " "))],
    MemoPartesComp =
        let k = List.Select(List.Distinct(ConComparativoAseg[#"# CC - Comparativo"]), each _ is text and _ <> "")
        in Record.FromList(List.Transform(k, FnPartesComp), k),
    FnParteComp = (s as any, campo as text) as nullable text =>
        let r = if s is text and Record.HasFields(MemoPartesComp, s) then Record.Field(MemoPartesComp, s) else null
        in if r = null then null else Record.Field(r, campo),
    ParesNum = Table.Buffer(Table.AddColumn(
        Table.Distinct(Table.SelectColumns(ConComparativoAseg, {"Tipo", "Centro de Costos", "# CC - Comparativo"})), "__NumComp", each
        let n = FnParteComp([#"# CC - Comparativo"], "Num")
        in if n = null then null else FnClaveMaestro([Centro de Costos]) & "|" & n, type text)),
    FilasNumCC    = Table.SelectRows(ParesNum, each [Tipo] = "CC" and [__NumComp] <> null),
    ClavesCompCC  = let k = List.Distinct(FilasNumCC[__NumComp]) in Record.FromList(k, k),
    NombreCompCC  = FnMapaUnico(FilasNumCC, each [__NumComp], "# CC - Comparativo"),
    NombreCompCon = FnMapaUnico(Table.SelectRows(ParesNum, each [Tipo] = "CC CONSOLIDADO"), each [__NumComp], "# CC - Comparativo"),
    // Si SINCO (filas CC) tiene la clave con varios nombres, no se unifica (no se usa CC CONSOLIDADO).
    FnCompUnificado = (k as nullable text, actual as any) as any =>
        let m = if k = null then null
                else if Record.HasFields(ClavesCompCC, k) then Record.FieldOrDefault(NombreCompCC, k, null)
                else Record.FieldOrDefault(NombreCompCon, k, null)
        in if m = null or m = actual then actual
           else if FnParteComp(m, "Palabra") = FnParteComp(actual, "Palabra") then m else actual,
    // Rendimiento (v4): se resuelve una vez por par (CC, comparativo) y solo se guardan los que cambian.
    MapaCompUnificado = let
            p = Table.Distinct(Table.SelectColumns(Table.SelectRows(ParesNum, each [#"# CC - Comparativo"] is text),
                {"Centro de Costos", "# CC - Comparativo", "__NumComp"}), {"Centro de Costos", "# CC - Comparativo"}),
            u = Table.AddColumn(p, "__U", each FnCompUnificado([__NumComp], [#"# CC - Comparativo"])),
            c = Table.Distinct(Table.AddColumn(Table.SelectRows(u, each [__U] <> [#"# CC - Comparativo"]), "__R",
                each FnTextoODef([Centro de Costos]) & "||" & [#"# CC - Comparativo"], type text), {"__R"})
        in Record.FromList(c[__U], c[__R]),
    ConCompUnificado = Table.ReplaceValue(ConComparativoAseg, each [#"# CC - Comparativo"],
        each let a = [#"# CC - Comparativo"] in if a is text then Record.FieldOrDefault(MapaCompUnificado, FnTextoODef([Centro de Costos]) & "||" & a, a) else a,
        Replacer.ReplaceValue, {"# CC - Comparativo"}),
    ConCantidadAsegSINCO = Table.AddColumn(ConCompUnificado, "Cantidad asegurada SINCO", each
        if [Tipo] = "CONTRATO" or [Tipo] = "COMPRAS" then ToNumber0([Cantidad asegurada]) else 0, type number),
    ConValorAsegSINCO = Table.AddColumn(ConCantidadAsegSINCO, "VT asegurado SINCO", each
        if [Tipo] = "CONTRATO" or [Tipo] = "COMPRAS" then ToNumber0([VT Asegurada]) else 0, type number),
    // Clasificador en filas FACTURA (2026-11-22): el de la OC si es unico; si la OC tiene varios, el de las
    // entradas de almacen de esa factura (documento "EA <n>" del informe) con mayor valor facturado.
    ClasifEntrada = let t = Table.SelectRows(ConOCd, each [Tipo] = "COMPRAS" and FnTieneTexto([#"#ENTRADA"]) and FnTieneTexto([Clasificador])),
            k = Table.AddColumn(t, "__E", each FnOCDin(Text.From(try Int64.From(Number.From([#"#ENTRADA"])) otherwise [#"#ENTRADA"])), type text),
            g = Table.Group(k, {"__E"}, {{"__C", each FnModaTxt([Clasificador]), type text}})
        in Record.FromList(g[__C], g[__E]),
    ClasifFactT = let
            t = Table.SelectRows(Table.AddColumn(FactSinco, "__C", each
                    let d = try Text.Upper([Documento]) otherwise "" in
                    if Text.StartsWith(d, "EA ") then Record.FieldOrDefault(ClasifEntrada, FnOCDin(d), null) else null, type text),
                each [__C] <> null),
            g = Table.Group(t, {"OC", "FacturaClave", "__C"}, {{"__V", each List.Sum([Valor]), type number}}),
            m = Table.Group(g, {"OC", "FacturaClave"}, {{"__C", each Table.Max(_, "__V")[__C], type text}})
        in Record.FromList(m[__C], List.Transform(Table.ToRecords(m), each [OC] & "|" & [FacturaClave])),
    FnClasifFactura = (r as record) as any =>
        if r[Tipo] <> "FACTURA" or FnTieneTexto(r[Clasificador]) then r[Clasificador]
        else let co = r[Clasificador OC],
                 porFact = if r[OC] = null then null else Record.FieldOrDefault(ClasifFactT, r[OC] & "|" & FnFacturaDin(r[Factura]), null)
             in if co <> null and co <> "Varios clasificadores" and co <> "(sin clasificador)" then co
                else if porFact <> null then porFact else co,
    ConClasifFactura = Table.Buffer(Table.RenameColumns(Table.RemoveColumns(Table.AddColumn(ConValorAsegSINCO, "__ClasifF", FnClasifFactura, type text),
        {"Clasificador"}), {{"__ClasifF", "Clasificador"}})),
    // Fecha de aprobacion del comparativo (APROBACIONES_SP), por CC + numero de comparativo: la ultima.
    FnKeyFechaComp = (cc as any, comp as any) as nullable text =>
        let p = if comp is text and comp <> "" then FnPartesComp(comp) else null
        in if p = null then null else FnClaveMaestro(cc) & "|" & p[Num],
    FechaComp = let
            t = Table.SelectRows(Table.AddColumn(Table.SelectRows(T_Aprob, each Record.FieldOrDefault(_, "Fecha aprobacion", null) <> null),
                "__K", each FnKeyFechaComp([Centro de Costos], [#"# CC - Comparativo"]), type text), each [__K] <> null),
            g = Table.Group(t, {"__K"}, {{"__F", each List.Max([Fecha aprobacion]), type date}})
        in Record.FromList(g[__F], g[__K]),
    FnKeyFila = (r as record) as text => FnTextoODef(r[Centro de Costos]) & "||" & FnTextoODef(r[#"# CC - Comparativo"]),
    MemoFechaComp = let
            p = Table.Distinct(Table.AddColumn(Table.Distinct(Table.SelectColumns(ConClasifFactura, {"Centro de Costos", "# CC - Comparativo"})), "__R", FnKeyFila, type text), {"__R"}),
            f = Table.SelectRows(Table.AddColumn(p, "__F", each
                    let k = FnKeyFechaComp([Centro de Costos], [#"# CC - Comparativo"]) in if k = null then null else Record.FieldOrDefault(FechaComp, k, null)),
                each [__F] <> null)
        in Record.FromList(f[__F], f[__R]),
    ConFechaAprob = Table.AddColumn(ConClasifFactura, "Fecha aprobacion", each
        Record.FieldOrDefault(MemoFechaComp, FnKeyFila(_), null), type nullable date),
    // No_Prov seg es la columna de provision (mas completa); en PROVISIONES sin enlace toma el No_Prov propio.
    ConProvSeg = Table.ReplaceValue(ConFechaAprob, each [#"No_Prov seg"], each
        if [Tipo] = "PROVISIONES" and ([#"No_Prov seg"] = null or [#"No_Prov seg"] = "(otros registros)") and [No_Prov] <> null
        then Text.From([No_Prov]) else [#"No_Prov seg"], Replacer.ReplaceValue, {"No_Prov seg"}),
    // Columnas de apoyo que no se publican en BD (Juan, 2026-11-26).
    // Columnas internas que no se publican en la hoja BD (ninguna dinamica, formula ni consulta las usa).
    // OJO: "Fila real", "Aseg prov", "Comp prov", "Inv prov", "Desc prov" las usan campos calculados de las dinamicas
    // ("Asegurado seg", "Entradas seg"...) y "V/U asegurada" la lee SINCO.m desde la hoja BD: NO quitarlas.
    ColsNoPublicar = {"#SALIDA", "V/U aprobacion", "V/U CC cons", "No_Prov", "V/U ppto (CC)", "CC OC",
        "Contratista OC", "Clasificador OC", "Contratista almacen"},
    FinalRecortada = Table.SelectColumns(ConProvSeg, List.RemoveItems(ColumnasFinalesArboleda & {"OC", "Tipo OC", "CC OC", "Contratista OC", "Clasificador OC", "Factura", "Invertido factura", "No_Prov seg", "Fila real", "Aseg prov", "Comp prov", "Inv prov", "Desc prov", "Teorico fijo", "Clasif desperdicio", "Contratista almacen", "VT Adicionales",
        "Cant. entradas", "Cant. salidas", "Cant. teorica", "Material", "Tipologia", "TipoElemento", "Piso", "Codigo ins", "Cantidad SINCO clasificado", "VT SINCO clasificado", "Cantidad asegurada SINCO", "VT asegurado SINCO", "Fecha aprobacion", "Fecha OC / Entrada",
        "Estado", "Fecha_de_pago", "Fecha_Factura", "VR_antes_de_IVA", "VR_IVA", "VR_Bruto", "Anticipos", "Retegarantia", "Rte_Fte", "Rte_ICA", "Rte_IVA", "Rte_FIC", "Descuentos", "Valor_A_Girar", "Validacion"}, ColsNoPublicar), MissingField.UseNull),

    // Fechas (2026-11-30): factura (provisiones) y OC / entrada (compras); texto dd/mm/aaaa -> fecha
    FnFecha = (v as any) as nullable date => if v = null then null else try Date.From(v, "es-CO") otherwise null,
    ConFechas = Table.TransformColumns(FinalRecortada, {{"Fecha_Factura", FnFecha, type nullable date}, {"Fecha OC / Entrada", FnFecha, type nullable date}}),
    TablaMaestraFinal = Table.Buffer(LimpiarTabla(ConFechas))
in
    TablaMaestraFinal
