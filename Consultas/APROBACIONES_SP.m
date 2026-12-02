let
    // ============================================================
    // FUNCIONES GLOBALES
    // ============================================================
    FxToNumberFlex = F_Globales[FxToNumberFlex],
    FnMatchFolder = F_Globales[FnMatchFolder],
    FnReadSPExcel = F_Globales[FnReadSPExcel],
    FnBuildFolderPrefixMap = F_Globales[FnBuildFolderPrefixMap],
    FnTrimText = F_Globales[FnTrimText],
    FnNormalizeSpaces = F_Globales[FnNormalizeSpaces],
    FnRemoveAccentsSymbols = F_Globales[FnRemoveAccentsSymbols],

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
    FilePath = "/sites/MiGerenciaViv/Departamento Tecnico/COORDINACION DE PRESUPUESTOS/0. CC approvals (solo aprobado) - Control costos interno/0. CONSOLIDADOR APROBACIONES CC SP.xlsx",

    Origen = let t = FnReadSPExcel(SiteUrl, FilePath) in if t = null then #table({"Proyecto:"}, {}) else t,

    // ============================================================
    // FILTRO Y MAPEO
    // ============================================================
    ParamProyectoClean = FnRemoveAccentsSymbols(Text.Upper(ParamProyecto)),
    FiltroProyecto = Table.SelectRows(Origen, each
        try
            let
                proyectoRaw = [#"Proyecto:"],
                proyectoClean = FnRemoveAccentsSymbols(Text.Upper(Text.Trim(Text.From(proyectoRaw))))
            in
                if ParamProyectoClean = "PAYANDE" then
                    Text.StartsWith(proyectoClean, "PAYANDE") and
                    (Text.Contains(proyectoClean, "URB INTERNO") or Text.Contains(proyectoClean, "TORRES"))
                else
                    Text.StartsWith(proyectoClean, ParamProyectoClean) or Text.Contains(proyectoClean, ParamProyectoClean)
        otherwise false
    ),

    ColumnasRenombradas = Table.RenameColumns(FiltroProyecto, {
        {"Desc. - UM", "Ins"},
        {"Nombre del proveedor: ", "Nombre Contratista"},
        {"# CC", "# CC - Comparativo"},
        {"Cant. Total", "Cantidad CC Cons"},
        {"V/U TOTAL", "V/U CC cons"},
        {"VR TOTAL", "VT CC cons"},
        {"Clasificador:", "Clasificador"}
    }, MissingField.Ignore),

    TextosLimpios = Table.TransformColumns(ColumnasRenombradas, {
        {"Ins", each FnTrimText(_), type text},
        {"Nombre Contratista", each FnTrimText(_), type text},
        {"Clasificador", each FnTrimText(_), type text},
        // Clave de cruce contra Det_CC/COMPARATIVOS: normalizar espacios dobles/duros que
        // vienen del consolidador de SharePoint, no solo Trim de extremos
        {"# CC - Comparativo", each F_Globales[FnNormalizeComparativo](_), type text},
        {"Cantidad CC Cons", each FxToNumberFlex(_), type number},
        {"V/U CC cons", each FxToNumberFlex(_), type number},
        {"VT CC cons", each FxToNumberFlex(_), type number}
    }, null, MissingField.Ignore),

    // SOLO COSTOS DIRECTOS (2026-10-27, pedido de Juan en Turpial): fuera las aprobaciones de
    // indirectos; su comparativo lo dice, ej. "019 (INDIRECTOS)-CERTIFICACION RETIE, RETILAP Y RITEL".
    SoloDirectos = Table.SelectRows(TextosLimpios, each
        let c = FnRemoveAccentsSymbols(Text.Upper(Text.From([#"# CC - Comparativo"])))
        in c = null or not Text.Contains(c, "INDIRECTO")),

    // Fecha de aprobacion (2026-11-22): la del nombre del archivo aprobado ("... - AAAAMMDD.xlsx").
    // Las filas del historial cargado en bloque no la traen: quedan vacias (su "Archivo fecha" es la de carga).
    FnFechaNombre = (n as any) as nullable date =>
        let t = try Text.BeforeDelimiter(Text.From(n), ".", {0, RelativePosition.FromEnd}) otherwise "",
            d = Text.End(t, 8)
        in if Text.Length(t) >= 8 and Text.Remove(d, {"0".."9"}) = "" and Text.End(Text.Start(t, Text.Length(t) - 8), 1) = " "
           then (try #date(Number.From(Text.Start(d, 4)), Number.From(Text.Middle(d, 4, 2)), Number.From(Text.End(d, 2))) otherwise null)
           else null,
    ConFecha = Table.AddColumn(SoloDirectos, "Fecha aprobacion", each FnFechaNombre(Record.FieldOrDefault(_, "Archivo origen", null)), type nullable date),
    AgregadoTipo = Table.AddColumn(ConFecha, "Tipo", each "CC Consolidado", type text),
    AgregadoCC = Table.AddColumn(AgregadoTipo, "Centro de Costos", each
        if Text.StartsWith(Text.Upper(ParamProyecto), "PAMPLONA 1") and [#"# CC - Comparativo"] <> null then
            let
                ccPrefix = Text.Trim(Text.BeforeDelimiter([#"# CC - Comparativo"], "-")),
                fromMap = try Record.Field(PrefixMap, ccPrefix) otherwise null
            in
                if fromMap <> null then fromMap else FnCarpetaExacta([#"Proyecto:"], Record.FieldOrDefault(_, "Tipo:", null))
        else
            FnCarpetaExacta([#"Proyecto:"], Record.FieldOrDefault(_, "Tipo:", null))
    , type text),

    // ============================================================
    // EXTRACCION DE COLUMNAS PARA BD
    // ============================================================
    SoloCCProyecto = Table.SelectRows(AgregadoCC, each FnCodDelProyecto(Record.FieldOrDefault(_, "Tipo:", null))),
    TablaFinal = Table.SelectColumns(SoloCCProyecto,
        {
            "Centro de Costos",
            "Tipo",
            "Ins",
            "Nombre Contratista",
            "# CC - Comparativo",
            "Cantidad CC Cons",
            "V/U CC cons",
            "VT CC cons",
            "Clasificador",
            "Fecha aprobacion"
        },
        MissingField.Ignore
    )
in
    TablaFinal
