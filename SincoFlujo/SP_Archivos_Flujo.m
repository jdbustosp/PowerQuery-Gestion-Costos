// SP_Archivos_Flujo
// Indice de los reportes de la carpeta Actual del centro de costos del libro
// (CentroCostoActual = CONFIG FLUJO K5) dentro del proyecto (ProyectoActual =
// CONFIG B5) en "0. Reportes EDT - Control costos interno". Lo usan las consultas
// de las hojas del flujo; es independiente de SP_Archivos_Proyecto (control interno).
let
    ParamProyecto = Text.Trim(ProyectoActual),
    ParamCC = try Text.Trim(Text.From(CentroCostoActual)) otherwise "",
    SiteUrl = "https://colsubsidio365.sharepoint.com/sites/MiGerenciaViv",
    BasePath = "/sites/MiGerenciaViv/Departamento Tecnico/COORDINACION DE PRESUPUESTOS/0. Reportes EDT - Control costos interno/" & ParamProyecto,
    Headers = [Accept="application/json;odata=nometadata"],
    FnEncode = F_Globales[FnEncode],

    // Indice liviano: solo lista carpetas y metadatos. Los binarios se descargan
    // despues de filtrar en cada consulta consumidora.
    FolderResponse = try Json.Document(Web.Contents(SiteUrl, [
        RelativePath = "/_api/web/GetFolderByServerRelativeUrl('" & FnEncode(BasePath) & "')/Folders",
        Query = [#"$select" = "Name"],
        Headers = Headers,
        Timeout = #duration(0, 0, 5, 0)
    ])) otherwise null,

    CCFolders =
        if FolderResponse = null or not Record.HasFields(FolderResponse, "value")
        then #table({"Name"}, {})
        else Table.FromRecords(FolderResponse[value]),

    CCFoldersFiltradas =
        if ParamCC = "" then CCFolders
        else
            let
                Exacto = Table.SelectRows(CCFolders, each Text.Upper(Text.Trim([Name])) = Text.Upper(ParamCC)),
                // Si el nombre no coincide exacto (p. ej. "343-BOSQUES DE X" vs "343-BOSQUE DE X"),
                // se acepta la unica carpeta con el mismo codigo numerico antes del primer guion.
                Codigo = (t as text) as text => Text.Trim(Text.BeforeDelimiter(Text.Trim(t), "-")),
                CodCC = Codigo(ParamCC),
                PorCodigo = if CodCC = "" or Text.Select(CodCC, {"0".."9"}) <> CodCC then #table({"Name"}, {})
                    else Table.SelectRows(CCFolders, each Codigo([Name]) = CodCC),
                Match = if Table.RowCount(Exacto) > 0 then Exacto
                    else if Table.RowCount(PorCodigo) = 1 then PorCodigo
                    else Exacto
            in
                if Table.RowCount(Match) = 0 then
                    error Error.Record(
                        "SP_Archivos_Flujo",
                        "El centro de costos '" & ParamCC & "' no existe dentro del proyecto '" & ParamProyecto & "'. Centros disponibles: " & Text.Combine(Table.Column(CCFolders, "Name"), ", "),
                        [ProyectoActual = ParamProyecto, CentroCostoActual = ParamCC]
                    )
                else
                    Match,

    WithFiles = Table.AddColumn(CCFoldersFiltradas, "Archivos", each
        let
            ccActualPath = BasePath & "/" & [Name] & "/Actual",
            result = try Json.Document(Web.Contents(SiteUrl, [
                RelativePath = "/_api/web/GetFolderByServerRelativeUrl('" & FnEncode(ccActualPath) & "')/Files",
                Query = [#"$select" = "Name,ServerRelativeUrl,TimeLastModified,Length"],
                Headers = Headers,
                Timeout = #duration(0, 0, 5, 0)
            ])) otherwise null
        in
            if result <> null and Record.HasFields(result, "value") then Table.FromRecords(result[value]) else null
    ),

    ValidCCs = Table.SelectRows(WithFiles, each [Archivos] <> null),
    Expanded = Table.ExpandTableColumn(
        ValidCCs,
        "Archivos",
        {"Name", "ServerRelativeUrl", "TimeLastModified", "Length"},
        {"FileName", "ServerRelativeUrl", "TimeLastModified", "Length"}
    ),

    Relevant = Table.SelectRows(Expanded, each
        not Text.StartsWith([FileName], "~$") and (
            Text.Contains([FileName], "SEGUIMIENTO POR ITEMS",         Comparer.OrdinalIgnoreCase) or
            Text.Contains([FileName], "ANALISIS DE PRECIOS UNITARIOS", Comparer.OrdinalIgnoreCase) or
            Text.Contains([FileName], "INFORMEORDEN",                  Comparer.OrdinalIgnoreCase) or
            Text.Contains([FileName], "ESTADO DE ORDENES",             Comparer.OrdinalIgnoreCase) or
            Text.Contains([FileName], "INFORME ENTRADAS DE ALMACEN",   Comparer.OrdinalIgnoreCase) or
            Text.Contains([FileName], "INFORME ENTRADAS DE ALMACÉN",   Comparer.OrdinalIgnoreCase) or
            Text.Contains([FileName], "MASIVO SALIDAS",                Comparer.OrdinalIgnoreCase) or
            Text.Contains([FileName], "ESTADO DE CONTRATOS",           Comparer.OrdinalIgnoreCase) or
            Text.Contains([FileName], "DESCUENTOS",                    Comparer.OrdinalIgnoreCase) or
            // NIT del proveedor/contratista (CONTRATOS_SINCO y ORDENES_COMPRA)
            Text.Contains([FileName], "RELACION DE PAGOS",             Comparer.OrdinalIgnoreCase) or
            Text.Contains([FileName], "FACTURACI",                     Comparer.OrdinalIgnoreCase) or
            // reportes de proyectos con origen ORACLE (VERSALLES, MONGUI, ...)
            Text.Contains([FileName], "ASEGURADO",                     Comparer.OrdinalIgnoreCase) or
            Text.Contains([FileName], "CONTROL",                       Comparer.OrdinalIgnoreCase) or
            Text.Contains([FileName], "COMPRAS",                       Comparer.OrdinalIgnoreCase) or
            Text.Contains([FileName], "CONTRATOS.",                    Comparer.OrdinalIgnoreCase) or
            Text.Contains([FileName], "ENTRADAS Y SALIDAS",            Comparer.OrdinalIgnoreCase) or
            // informes del traspaso de entradas y actas
            Text.Contains([FileName], "MASIVO DE ENTRADAS",            Comparer.OrdinalIgnoreCase) or
            Text.Contains([FileName], "DETALLADO ACTAS",               Comparer.OrdinalIgnoreCase)
        )
    ),

    Typed = Table.TransformColumnTypes(Relevant, {{"TimeLastModified", type datetimezone}, {"Length", Int64.Type}}, "en-US"),
    Sorted = Table.Sort(Typed, {{"Name", Order.Ascending}, {"FileName", Order.Ascending}, {"TimeLastModified", Order.Descending}}),
    Final = Table.Buffer(Table.RenameColumns(
        Table.SelectColumns(Sorted, {"Name", "FileName", "ServerRelativeUrl", "TimeLastModified", "Length"}),
        {{"Name", "Centro de Costos"}, {"FileName", "Name"}}
    ))
in
    Final
