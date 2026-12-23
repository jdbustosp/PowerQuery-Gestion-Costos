// ORA_DISPONIBLE: DISPONIBLE central (con el arreglo de proyecto sin descargas) con el ppto V2 como base.
let
    // ============================================================
    // 1. FUNCIONES DE LIMPIEZA (Centralizadas desde F_Globales)
    // ============================================================
    FnCleanText = F_Globales[FnCleanText],
    FnNormalizeSpaces = F_Globales[FnNormalizeSpaces],
    FnRemoveAccentsSymbols = F_Globales[FnRemoveAccentsSymbols],

    // ============================================================
    // 2. LECTURA DE BASES (Conexión Directa en Memoria)
    // ============================================================
    // Oracle (2026-10-13, pedido del usuario): las descargas se hacen sobre el presupuesto V2 (hoja
    // Actualizacion_ppto del archivo de descargas en SharePoint), no sobre PRESUPUESTOS.xlsx (V1).
    FuentePPTO  = ORA_PPTO_V2_BD,
    FuenteDetCC = DESCARGAS,

    // ============================================================
    // 3. PROCESAMIENTO PPTO (Con escudo anti-errores de texto)
    // ============================================================
    PPTO_Slim = Table.SelectColumns(FuentePPTO, {"Centro de Costos", "Codigo act", "Capitulo", "Actividad", "Subcapitulo", "Ins", "VT Presupuesto", "V/U Presupuesto"}, MissingField.Ignore),
    PPTO_Typed = Table.TransformColumns(PPTO_Slim, {
        {"Centro de Costos", each FnCleanText(_), type text},
        {"Codigo act", each FnCleanText(_), type text},
        {"Capitulo", each FnCleanText(_), type text},
        {"Actividad", each FnCleanText(_), type text},
        {"Subcapitulo", each FnCleanText(_), type text},
        {"Ins", each FnCleanText(_), type text},
        {"VT Presupuesto", each try Number.From(_) otherwise 0, type number},
        {"V/U Presupuesto", each try Number.From(_) otherwise 0, type number}
    }, null, MissingField.Ignore),

    PPTO_WithStdIns = Table.AddColumn(PPTO_Typed, "InsNorm", each FnRemoveAccentsSymbols([Ins]), type text),
    // Claves normalizadas (sin tildes) para el cruce con descargas: el seguimiento
    // trae "SALON SOCIAL" con tilde y las descargas sin ella (o viceversa).
    // Desde 2026-09-21 el nombre de la actividad del ppto CONSERVA el subcapitulo
    // ("5.02-LADRILLO DE FACHADA - TORRES (UN)"). La clave del cruce se arma con el
    // nombre SIN subcapitulo (igual que ActClave del lado descargas), y solo se recorta
    // cuando la cola del nombre ES el subcapitulo de esa fila: en proyectos cuyo nombre
    // no lo trae, la clave queda como siempre.
    FnSepararSubcapPP = F_Globales[FnSepararSubcapDeNombre],
    FnActClavePPTO = (act as nullable text, sub as nullable text) as nullable text =>
        let
            sep = if act = null then null else FnSepararSubcapPP(act),
            subNorm = FnRemoveAccentsSymbols(if sub = null then "" else sub),
            sepNorm = if sep = null or sep[Subcap] = null then null else FnRemoveAccentsSymbols(sep[Subcap])
        in if sepNorm <> null and subNorm <> "" and sepNorm = subNorm then sep[Nombre] else act,
    PPTO_WithNorm = Table.AddColumn(Table.AddColumn(PPTO_WithStdIns,
        "ActNorm", each FnRemoveAccentsSymbols(FnActClavePPTO([Actividad], [Subcapitulo])), type text),
        "SubcapNorm", each FnRemoveAccentsSymbols(if [Subcapitulo] = null then "" else [Subcapitulo]), type text),
    PPTO_Grouped_Buffer = Table.Buffer(Table.Group(PPTO_WithNorm, {"Centro de Costos", "Codigo act", "Capitulo", "Actividad", "Subcapitulo", "InsNorm"}, {{"Ins_Oficial", each List.First(List.RemoveNulls([Ins])), type text}, {"ValorTotal_PPTO_Bloque", each List.Sum([VT Presupuesto]), type number}, {"Unitario_PPTO_Bloque", each List.First(List.RemoveNulls([#"V/U Presupuesto"])), type number}, {"ActNorm", each List.First(List.RemoveNulls([ActNorm])), type text}, {"SubcapNorm", each List.First([SubcapNorm]), type text}})),

    // ============================================================
    // 4. PROCESAMIENTO ADJUDICADOS (COMPARATIVOS)
    // ============================================================
    DetCC_Selected = Table.SelectColumns(FuenteDetCC, {"Centro de Costos", "Capitulo", "Actividad", "Subcapitulo", "Ins", "# CC - Comparativo", "Valor Total ppto (CC)", "V/U ppto (CC)"}, MissingField.Ignore),
    DetCC_Typed = Table.TransformColumns(DetCC_Selected, {
        {"Centro de Costos", each FnCleanText(_), type text},
        {"Capitulo", each FnCleanText(_), type text},
        {"Actividad", each FnCleanText(_), type text},
        {"Subcapitulo", each FnCleanText(_), type text},
        {"Ins", each FnCleanText(_), type text},
        {"# CC - Comparativo", each FnCleanText(F_Globales[FnNormalizeComparativo](_)), type text},
        {"Valor Total ppto (CC)", each try Number.From(_) otherwise null, type number},
        {"V/U ppto (CC)", each try Number.From(_) otherwise null, type number}
    }, null, MissingField.Ignore),

    DetCC_WithStdIns = Table.AddColumn(DetCC_Typed, "InsNorm", each FnRemoveAccentsSymbols([Ins]), type text),
    DetCC_Valid = Table.SelectRows(DetCC_WithStdIns, each [#"# CC - Comparativo"] <> null),

    // Las descargas traen el subcapitulo PEGADO al nombre de la actividad
    // ("3.03-LOSA INFERIOR 0.10M - TORRES (M2)") y la columna Subcapitulo vacia,
    // mientras que el ppto (seguimiento) ya viene con nombre limpio + Subcapitulo
    // lleno. Se deriva aqui igual (helper compartido) para que las claves crucen.
    FnSepararSubcapDD = F_Globales[FnSepararSubcapDeNombre],
    DetCC_Sep = Table.AddColumn(DetCC_Valid, "__Sep", each
        let s = if [Subcapitulo] = null then "" else Text.Trim(Text.From([Subcapitulo]))
        in if s <> "" then null else FnSepararSubcapDD([Actividad])),
    // El override tambien aplica a subcapitulos que YA vienen llenos en el archivo
    // de descargas (traen truncaduras propias: "GEN", "SALON SOCIA", "URBANISMO").
    FnOverrideSubcapDD = F_Globales[FnAplicarOverrideSubcap],
    DetCC_Derivado = Table.AddColumn(Table.AddColumn(DetCC_Sep,
        "ActClave", each if [__Sep] <> null and [__Sep][Subcap] <> null then [__Sep][Nombre] else [Actividad], type text),
        "SubcapClave", each
            let s = if [Subcapitulo] = null then "" else Text.Trim(Text.From([Subcapitulo]))
            in if s <> "" then FnOverrideSubcapDD([Subcapitulo]) else (if [__Sep] <> null then [__Sep][Subcap] else null), type text),
    DetCC_ConNorm = Table.AddColumn(Table.AddColumn(DetCC_Derivado,
        // con el Subcapitulo lleno, la clave quita la cola del nombre igual que en el ppto (2026-12-23): si el nombre termina
        // en su propio subcapitulo ("... - IMPREVISTOS"), no cruzaba y quedaba adjudicado y ademas por adjudicar completo
        "ActNorm", each FnRemoveAccentsSymbols(FnActClavePPTO([ActClave], [Subcapitulo])), type text),
        "SubcapNorm", each FnRemoveAccentsSymbols(if [SubcapClave] = null then "" else [SubcapClave]), type text),

    // ============================================================
    // 5. CRUCE 1: Alinear la base Adjudicada contra la estructura oficial
    // (por claves normalizadas: sin tildes, con subcapitulo derivado)
    // ============================================================
    DetCC_JoinPPTOBlock = Table.NestedJoin(DetCC_ConNorm, {"Centro de Costos", "Capitulo", "ActNorm", "SubcapNorm", "InsNorm"}, PPTO_Grouped_Buffer, {"Centro de Costos", "Capitulo", "ActNorm", "SubcapNorm", "InsNorm"}, "PPTOBlock", JoinKind.LeftOuter),
    DetCC_Expanded = Table.ExpandTableColumn(DetCC_JoinPPTOBlock, "PPTOBlock", {"Codigo act", "Actividad", "Subcapitulo", "Ins_Oficial", "ValorTotal_PPTO_Bloque", "Unitario_PPTO_Bloque"}, {"Codigo act", "Act_Oficial", "Subcap_Oficial", "Ins_Oficial", "ValorTotal_PPTO_Bloque", "Unitario_PPTO_Bloque"}),
    // Respaldo por CODIGO de actividad (2026-09-21): si el nombre no cruzo (subcapitulo
    // truncado en el reporte, texto distinto), se busca por CC + codigo + insumo; y si el
    // insumo tambien difiere (SINCO lo renombro), por CC + codigo cuando esa actividad
    // tiene UN solo renglon en el ppto. Sin esto la descarga no descuenta del ppto y el
    // valor queda doble (adjudicado + por adjudicar completo).
    FnCodNom = (a as any) as text =>
        let
            t0 = try Text.Trim(Text.From(a)) otherwise "",
            t = if t0 = null then "" else t0,
            pre = if t = "" then "" else Text.Trim(Text.BeforeDelimiter(t, "-"))
        in if pre <> "" and Text.Remove(pre, {"0".."9", "."}) = "" then pre else "",
    PPTO_ConCod = Table.AddColumn(PPTO_Grouped_Buffer, "CodNom", each FnCodNom([Actividad]), type text),
    IdxCodIns = Table.Buffer(Table.SelectRows(Table.Group(PPTO_ConCod, {"Centro de Costos", "CodNom", "InsNorm"},
        {{"__N", each Table.RowCount(_), Int64.Type}, {"__Blk", each _{0}, type record}}), each [CodNom] <> "" and [__N] = 1)),
    IdxCod = Table.Buffer(Table.SelectRows(Table.Group(PPTO_ConCod, {"Centro de Costos", "CodNom"},
        {{"__N", each Table.RowCount(_), Int64.Type}, {"__Blk", each _{0}, type record}}), each [CodNom] <> "" and [__N] = 1)),
    // Nivel 4: SINCO a veces le AGREGA texto al insumo ("MDO VIGA CIMENTACION ... CONCRETO (M3)"
    // pasa a "... CONCRETO (NO INCLUYE FORMALETA) (M3)"). Si el insumo de la descarga, sin la
    // unidad final, es el comienzo del de UN SOLO renglon de esa actividad, se cruza con ese.
    FnInsBase = (t as any) as text =>
        let
            s0 = try Text.Upper(Text.Trim(Text.From(t))) otherwise "",
            s = if s0 = null then "" else s0,
            sinUM = if Text.EndsWith(s, ")") and Text.Contains(s, " (")
                    then Text.Trim(Text.BeforeDelimiter(s, " (", {0, RelativePosition.FromEnd})) else s
        in sinUM,
    IdxCodTodos = Table.Buffer(Table.Group(Table.SelectRows(PPTO_ConCod, each [CodNom] <> ""), {"Centro de Costos", "CodNom"},
        {{"__Blks", each Table.ToRecords(Table.AddColumn(_, "__InsBase", (x) => FnInsBase(x[InsNorm]))), type list}})),
    DetCC_ConCod = Table.AddColumn(DetCC_Expanded, "CodNom", each FnCodNom([Actividad]), type text),
    DetCC_J2 = Table.NestedJoin(DetCC_ConCod, {"Centro de Costos", "CodNom", "InsNorm"}, IdxCodIns, {"Centro de Costos", "CodNom", "InsNorm"}, "__R2", JoinKind.LeftOuter),
    DetCC_J3 = Table.NestedJoin(DetCC_J2, {"Centro de Costos", "CodNom"}, IdxCod, {"Centro de Costos", "CodNom"}, "__R3", JoinKind.LeftOuter),
    DetCC_J4 = Table.NestedJoin(DetCC_J3, {"Centro de Costos", "CodNom"}, IdxCodTodos, {"Centro de Costos", "CodNom"}, "__R4", JoinKind.LeftOuter),
    // Sin descargas (proyecto sin archivo en "0. Descargas pptos"), Table.FromRecords de una lista
    // vacia devuelve una tabla SIN columnas y el Group de abajo fallaba: BD descartaba todo
    // DISPONIBLE (sin POR ADJUDICAR). Con la tabla vacia se conservan las columnas.
    DetCC_Resuelto = if Table.IsEmpty(DetCC_J4) then Table.RemoveColumns(DetCC_J4, {"__R2", "__R3", "__R4", "CodNom"}) else Table.FromRecords(Table.TransformRows(DetCC_J4, (r) =>
        let
            base = Record.RemoveFields(r, {"__R2", "__R3", "__R4", "CodNom"}),
            insBase = FnInsBase(r[InsNorm]),
            candPref = if Table.IsEmpty(r[__R4]) or Text.Length(insBase) < 10 then {}
                       else List.Select(r[__R4]{0}[__Blks], each Text.StartsWith(_[__InsBase], insBase) or Text.StartsWith(insBase, _[__InsBase])),
            blk = if r[Act_Oficial] <> null then null
                  else if not Table.IsEmpty(r[__R2]) then r[__R2]{0}[__Blk]
                  else if not Table.IsEmpty(r[__R3]) then r[__R3]{0}[__Blk]
                  else if List.Count(candPref) = 1 then candPref{0}
                  else null
        in
            if blk = null then base
            else base & [
                #"Codigo act" = blk[#"Codigo act"], Act_Oficial = blk[Actividad], Subcap_Oficial = blk[Subcapitulo],
                Ins_Oficial = blk[Ins_Oficial], ValorTotal_PPTO_Bloque = blk[ValorTotal_PPTO_Bloque],
                Unitario_PPTO_Bloque = blk[Unitario_PPTO_Bloque]])),

    // Adoptar los nombres OFICIALES del ppto cuando hubo match, para que el
    // Cruce 2 (que une por texto) siempre coincida.
    DetCC_WithFinalIns0 = Table.AddColumn(DetCC_Resuelto, "Ins_Final", each if [Ins_Oficial] <> null then [Ins_Oficial] else [Ins], type text),
    DetCC_WithFinalIns1 = Table.AddColumn(DetCC_WithFinalIns0, "Act_Final", each if [Act_Oficial] <> null then [Act_Oficial] else [ActClave], type text),
    DetCC_WithFinalIns = Table.AddColumn(DetCC_WithFinalIns1, "Subcap_Final", each if [Act_Oficial] <> null then [Subcap_Oficial] else [SubcapClave], type text),

    DetCC_WithCantidad = Table.AddColumn(DetCC_WithFinalIns, "Cantidad_Calc", each let total = [#"Valor Total ppto (CC)"], unit = [#"V/U ppto (CC)"] in if unit <> null and unit <> 0 then total / unit else null, type number),
    // El Ins ORIGINAL de descargas se conserva para MOSTRAR (el usuario quiere ver el
    // nombre tal como lo descargo, con el subcapitulo embebido); el Ins oficial adoptado
    // (Ins_Cruce) se usa SOLO como clave interna del Cruce 2 y no sale en el resultado.
    DetCC_ReportShape0 = Table.SelectColumns(DetCC_WithCantidad, {"Centro de Costos", "Codigo act", "Capitulo", "Act_Final", "Subcap_Final", "Ins", "Ins_Final", "# CC - Comparativo", "Valor Total ppto (CC)", "V/U ppto (CC)", "Cantidad_Calc"}, MissingField.Ignore),
    DetCC_FinalAdjudicados_Renamed = Table.RenameColumns(DetCC_ReportShape0, {{"Ins_Final", "Ins_Cruce"}, {"Act_Final", "Actividad"}, {"Subcap_Final", "Subcapitulo"}}),
    DetCC_FinalAdjudicados_ConCruce = Table.AddColumn(DetCC_FinalAdjudicados_Renamed, "Tipo", each "Adjudicado", type text),
    DetCC_FinalAdjudicados = Table.RemoveColumns(DetCC_FinalAdjudicados_ConCruce, {"Ins_Cruce"}),

    // ============================================================
    // 6. CRUCE 2: Restar lo adjudicado al PPTO para hallar Saldo
    // (agrupa por Ins_Cruce, el nombre oficial del ppto, para que la resta coincida)
    // ============================================================
    Adj_Grouped_Buffer = Table.Buffer(Table.Group(DetCC_FinalAdjudicados_ConCruce, {"Centro de Costos", "Codigo act", "Capitulo", "Actividad", "Subcapitulo", "Ins_Cruce"}, {{"ValorAdjudicado_Bloque", each List.Sum([#"Valor Total ppto (CC)"]), type number}, {"CantAdjudicada_Bloque", each List.Sum([Cantidad_Calc]), type number}})),

    Bloques_Merge = Table.NestedJoin(PPTO_Grouped_Buffer, {"Centro de Costos", "Codigo act", "Capitulo", "Actividad", "Subcapitulo", "Ins_Oficial"}, Adj_Grouped_Buffer, {"Centro de Costos", "Codigo act", "Capitulo", "Actividad", "Subcapitulo", "Ins_Cruce"}, "AdjTot", JoinKind.LeftOuter),
    Bloques_ExpandedAdj = Table.ExpandTableColumn(Bloques_Merge, "AdjTot", {"ValorAdjudicado_Bloque", "CantAdjudicada_Bloque"}, {"ValorAdjudicado_Bloque", "CantAdjudicada_Bloque"}),
    Bloques_Filled = Table.TransformColumns(Bloques_ExpandedAdj, {{"ValorTotal_PPTO_Bloque", each if _ = null then 0 else _, type number}, {"Unitario_PPTO_Bloque", each if _ = null then 0 else _, type number}, {"ValorAdjudicado_Bloque", each if _ = null then 0 else _, type number}, {"CantAdjudicada_Bloque", each if _ = null then 0 else _, type number}}),

    // Hallamos el valor pendiente real
    Bloques_WithSaldoValor = Table.AddColumn(Bloques_Filled, "Pendiente_Valor", each [ValorTotal_PPTO_Bloque] - [ValorAdjudicado_Bloque], type number),
    Bloques_WithSaldoCant = Table.AddColumn(Bloques_WithSaldoValor, "Pendiente_Cantidad", each let vTot = [ValorTotal_PPTO_Bloque], u = [Unitario_PPTO_Bloque], cObj = if u <> null and u <> 0 then vTot / u else null, cAdj = [CantAdjudicada_Bloque] in if cObj <> null and cAdj <> null then cObj - cAdj else null, type number),

    // ============================================================
    // 7. ARMAR LA TABLA FINAL DE SALDOS Y UNIR
    // ============================================================
    PorAdj_BaseRows = Table.SelectColumns(Bloques_WithSaldoCant, {"Centro de Costos", "Codigo act", "Capitulo", "Actividad", "Subcapitulo", "Ins_Oficial", "Pendiente_Valor", "Unitario_PPTO_Bloque", "Pendiente_Cantidad"}, MissingField.Ignore),
    PorAdj_WithColsRenamed = Table.RenameColumns(PorAdj_BaseRows, {{"Ins_Oficial", "Ins"}, {"Pendiente_Valor", "Valor Total ppto (CC)"}, {"Unitario_PPTO_Bloque", "V/U ppto (CC)"}, {"Pendiente_Cantidad", "Cantidad_Calc"}}, MissingField.Ignore),
    PorAdj_AddComparativo = Table.AddColumn(PorAdj_WithColsRenamed, "# CC - Comparativo", each "Por adjudicar", type text),
    PorAdj_AddTipo = Table.AddColumn(PorAdj_AddComparativo, "Tipo", each "Por adjudicar", type text),

    UnionFullRaw = Table.Combine({DetCC_FinalAdjudicados, PorAdj_AddTipo}),

    // 🔥 LA BARREDORA VITAL: Si el saldo pendiente queda en 0 (con tolerancia de centavos), lo elimina para no estorbar.
    UnionFiltered = Table.SelectRows(UnionFullRaw, each
        ([Tipo] = "Por adjudicar" and (Number.Round([#"Valor Total ppto (CC)"], 2) <> 0)) or
        ([Tipo] = "Adjudicado" and [#"Valor Total ppto (CC)"] <> null)
    ),

    // Subcapitulo embebido en el nombre (proyectos tipo TURPIAL): las filas que
    // llegan sin Subcapitulo pero con el patron "ACTIVIDAD - SUBCAP (UM)" en el
    // nombre lo derivan con el helper compartido.
    FnSepararSubcap = F_Globales[FnSepararSubcapDeNombre],
    ConSubcapDerivado0 = Table.AddColumn(UnionFiltered, "__Sep", each
        let s = if [Subcapitulo] = null then "" else Text.Trim(Text.From([Subcapitulo]))
        in if s <> "" then null else FnSepararSubcap([Actividad])),
    ConSubcapDerivado1 = Table.AddColumn(ConSubcapDerivado0, "SubcapFinal", each
        let s = if [Subcapitulo] = null then "" else Text.Trim(Text.From([Subcapitulo]))
        in if s <> "" then FnOverrideSubcapDD([Subcapitulo])
           else if [__Sep] <> null then [__Sep][Subcap] else null, type text),
    // El nombre se deja tal cual (con su subcapitulo); solo se deriva la columna.
    ConSubcapDerivado2 = Table.AddColumn(ConSubcapDerivado1, "ActividadFinal", each [Actividad], type text),
    ConSubcapDerivado = Table.RenameColumns(
        Table.RemoveColumns(ConSubcapDerivado2, {"Subcapitulo", "Actividad", "__Sep"}),
        {{"SubcapFinal", "Subcapitulo"}, {"ActividadFinal", "Actividad"}}),

    Final_Ordered = Table.ReorderColumns(ConSubcapDerivado, {"Centro de Costos", "Codigo act", "Capitulo", "Actividad", "Subcapitulo", "Ins", "# CC - Comparativo", "Tipo", "Cantidad_Calc", "V/U ppto (CC)", "Valor Total ppto (CC)"}, MissingField.Ignore),

    TablaFinal = Final_Ordered
in
    TablaFinal
