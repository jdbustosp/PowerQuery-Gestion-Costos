let
    // ============================================================
    // FUNCIONES GLOBALES
    // ============================================================
    FxToNumberFlex = F_Globales[FxToNumberFlex],
    FnRemoveAccentsSymbols = F_Globales[FnRemoveAccentsSymbols],
    FnMatchFolder = F_Globales[FnMatchFolder],
    FnReadSPExcel = F_Globales[FnReadSPExcel],
    FnBuildFolderPrefixMap = F_Globales[FnBuildFolderPrefixMap],
    FnTrimText = F_Globales[FnTrimText],

    ParamProyecto = Text.Trim(ProyectoActual),

    // ============================================================
    // CARPETAS DE PROYECTO ACTUAL (sin filtro de archivos)
    // ============================================================
    ListaCarpetas = try List.Distinct(SP_CarpetasCC[Centro de Costos]) otherwise {},
    PrefixMap = FnBuildFolderPrefixMap(ListaCarpetas),
    // (2026-12-01) Centro de costos EXACTO por el numero que trae la fuente, sin parecidos de nombre
    // (aprobaciones: "Tipo:" = "343-BOSQUE DE TURPIAL ET1"; provisiones: "Centro_de_costos" = "BOSQUE DE TURPIAL ET1 (343)").
    // Las filas se siguen eligiendo por el nombre del proyecto. Si la fila trae codigo: va a la carpeta de ese codigo
    // y, si el codigo no es carpeta del proyecto (indirectos, otro proyecto), se excluye. Sin codigo: como antes.
    FnCodFuente = (t as any) as nullable record =>
        let
            s = if t = null then "" else Text.Trim(Text.From(t)),
            Digitos = {"0".."9"},
            par = Text.BetweenDelimiters(s, "(", ")", {0, RelativePosition.FromEnd}, 0),
            pre = if Text.Contains(s, "-") then Text.Trim(Text.BeforeDelimiter(s, "-")) else "",
            esCod = (c as text) as logical => c <> "" and Text.Select(c, Digitos) = c
        in
            if Text.EndsWith(s, ")") and esCod(Text.Trim(par)) then
                [Cod = Text.Trim(par), Nombre = Text.Trim(Text.BeforeDelimiter(s, "(", {0, RelativePosition.FromEnd}))]
            else if esCod(pre) then [Cod = pre, Nombre = Text.Trim(Text.AfterDelimiter(s, "-"))]
            else null,
    FnCarpetaExacta = (proy as any, ccFuente as any) as any =>
        let
            f = FnCodFuente(ccFuente),
            porCod = if f = null then null else Record.FieldOrDefault(PrefixMap, f[Cod], null)
        in
            if porCod <> null then porCod else FnMatchFolder(if proy = null then "" else Text.From(proy), ListaCarpetas),
    // Codigo de la fuente que no es carpeta del proyecto -> fuera (si no cargaron las carpetas, no se filtra).
    FnCodDelProyecto = (ccFuente as any) as logical =>
        let f = FnCodFuente(ccFuente)
        in List.IsEmpty(ListaCarpetas) or f = null or Record.HasFields(PrefixMap, f[Cod]),

    // ============================================================
    // CONEXION AL ARCHIVO EN SHAREPOINT
    // ============================================================
    SiteUrl = "https://colsubsidio365.sharepoint.com/sites/MiGerenciaViv",
    FilePath = "/sites/MiGerenciaViv/Departamento Tecnico/COORDINACION DE PRESUPUESTOS/0. Provisiones - Control costos interno/0. CONSOLIDADOR PROVISIONES SP.xlsx",

    Origen = let t = FnReadSPExcel(SiteUrl, FilePath) in if t = null then #table({"PROYECTO"}, {}) else t,

    // ============================================================
    // FILTRO Y MAPEO
    // ============================================================
    // 1. Filtrar por el proyecto actual y por Tipo = DIRECTOS (Oracle: tambien REEMBOLSABLES)
    FiltroProyecto = Table.SelectRows(Origen, each
        try [PROYECTO] <> null and (
            Text.StartsWith(Text.Upper([PROYECTO]), Text.Upper(ParamProyecto)) or
            Text.Contains(FnRemoveAccentsSymbols(Text.Upper([PROYECTO])), FnRemoveAccentsSymbols(Text.Upper(ParamProyecto)))
        ) otherwise false
    ),

    // 2026-12-10 (Juan): los libros Oracle (tienen la consulta ORA_CONFIG) traen tambien REEMBOLSABLES; SINCO solo DIRECTOS.
    EsOracle = Record.HasFields(#shared, "ORA_CONFIG"),
    TiposProv = if EsOracle then {"DIRECTOS", "REEMBOLSABLES"} else {"DIRECTOS"},
    FiltroDirectos = Table.SelectRows(FiltroProyecto, each
        try [Tipo] <> null and List.Contains(TiposProv, Text.Upper(Text.Trim([Tipo]))) otherwise false
    ),

    // 1b. (2026-12-04) El consolidador une los archivos distinguiendo mayusculas: un proyecto que trae
    // "No_Orden_Contrato" queda en "No_Orden_Contrato2", "3"... (Excel no repite encabezados). Se unen en
    // No_Orden_contrato: la primera de esas columnas que traiga dato.
    FnVacio = (v as any) as logical => v = null or (try Text.Trim(Text.From(v)) = "" otherwise false),
    ColsOC = List.Select(Table.ColumnNames(FiltroDirectos), each Text.StartsWith(_, "No_Orden_Contrato", Comparer.OrdinalIgnoreCase)),
    ColsOCOrden = List.Sort(ColsOC, (a, b) => Value.Compare(if a = "No_Orden_contrato" then "" else a, if b = "No_Orden_contrato" then "" else b)),
    OCUnida = if List.Count(ColsOC) <= 1 and List.Contains(ColsOC, "No_Orden_contrato") then FiltroDirectos
        else Table.RenameColumns(Table.RemoveColumns(
            Table.AddColumn(FiltroDirectos, "__OCU", (r) => List.First(List.Select(List.Transform(ColsOCOrden, (c) => Record.Field(r, c)), each not FnVacio(_)), null)),
            ColsOC), {{"__OCU", "No_Orden_contrato"}}),

    // 2. Renombrar columnas clave hacia BD.m
    ColumnasRenombradas = Table.RenameColumns(OCUnida, {
        {"Nombre_prov", "Nombre Contratista"},
        {"No_Orden_contrato", "# OC / Contrato"},
        // Solo filas DIRECTOS: su Clasificador_Actividad usa el catalogo de clasificadores del libro
        {"Clasificador_Actividad", "Clasificador"}
    }, MissingField.Ignore),

    ColsPago = {"VR_antes_de_IVA", "VR_IVA", "VR_Bruto", "Anticipos", "Retegarantia", "Rte_Fte", "Rte_ICA", "Rte_IVA",
        "Rte_FIC", "Descuentos", "Valor_A_Girar", "Validacion"},

    // 3. Estandarizacion de tipos de datos
    TextosLimpios = Table.TransformColumns(ColumnasRenombradas, {
        {"PROYECTO", each FnTrimText(_), type text},
        {"Nombre Contratista", each FnTrimText(_), type text},
        {"# OC / Contrato", each FnTrimText(_), type text},
        {"Clasificador", each FnTrimText(_), type text},
        {"VR_Bruto_con_desc", each FxToNumberFlex(_), type number},
        // Detalle del pago (2026-11-22, pedido de Juan): pasa a BD en las filas PROVISIONES
        {"Estado", each FnTrimText(_), type text},
        {"Fecha_de_pago", each if _ is date then _ else if _ is datetime then Date.From(_) else null, type nullable date}
    } & List.Transform(ColsPago, each {_, FxToNumberFlex, type number}), null, MissingField.Ignore),

    // 4. Agregar la etiqueta Tipo y Centro de Costos
    SinTipoOriginal = Table.RemoveColumns(TextosLimpios, {"Tipo"}, MissingField.Ignore),
    AgregadoTipo = Table.AddColumn(SinTipoOriginal, "Tipo", each "PROVISIONES", type text),
    AgregadoCC = Table.AddColumn(AgregadoTipo, "Centro de Costos", each
        if Text.StartsWith(Text.Upper(ParamProyecto), "PAMPLONA 1") and [#"# OC / Contrato"] <> null then
            let
                ccPrefix = Text.Start([#"# OC / Contrato"], 4),
                fromMap = try Record.Field(PrefixMap, ccPrefix) otherwise null
            in
                if fromMap <> null then fromMap else FnCarpetaExacta([PROYECTO], Record.FieldOrDefault(_, "Centro_de_costos", null))
        else
            FnCarpetaExacta([PROYECTO], Record.FieldOrDefault(_, "Centro_de_costos", null))
    , type text),
    SoloCCProyecto = Table.SelectRows(AgregadoCC, each FnCodDelProyecto(Record.FieldOrDefault(_, "Centro_de_costos", null)))
in
    SoloCCProyecto
