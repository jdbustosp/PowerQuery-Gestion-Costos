let
    Funciones = [
        EspaciosOcultos = "#(tab)#(cr)#(lf)#(00A0)#(2007)#(202F)#(2028)#(2029)",
        ListaEspaciosOcultos = List.Buffer(Text.ToList(EspaciosOcultos)),
        Invisibles = List.Buffer({"#(00AD)", "#(200B)", "#(200E)", "#(200F)", "#(2060)", "#(FEFF)"}),
        EntidadesEspacio = List.Buffer({"&nbsp;", "&NBSP;", "&#160;", "&#xA0;", "&#xa0;", "&#XA0;", "&#Xa0;"}),
        FnLimpiarTexto = (v as nullable text) as nullable text =>
            if v = null then null
            else
                let
                    // Saltos de linea que Excel guarda escapados ("_x000D_") en textos traidos de xlsx (2026-11-30).
                    sinEscapes = if Text.Contains(v, "_x00") then
                        Text.Replace(Text.Replace(Text.Replace(v, "_x000D_", " "), "_x000A_", " "), "_x0009_", " ")
                        else v,
                    sinEntidades = if Text.Contains(sinEscapes, "&") then
                        List.Accumulate(EntidadesEspacio, sinEscapes, (estado, entidad) => Text.Replace(estado, entidad, " "))
                        else sinEscapes,
                    sinInvisibles = if Text.PositionOfAny(sinEntidades, Invisibles) < 0 then sinEntidades
                                    else Text.Remove(sinEntidades, Invisibles),
                    conEspacios = if Text.PositionOfAny(sinInvisibles, ListaEspaciosOcultos) < 0 then sinInvisibles
                                  else Text.Combine(Text.SplitAny(sinInvisibles, EspaciosOcultos), " "),
                    limpio = Text.Trim(Text.Clean(conEspacios))
                in if Text.Contains(limpio, "  ") then
                       Text.Combine(List.Select(Text.Split(limpio, " "), each _ <> ""), " ")
                   else limpio,
        FnLimpiarTabla = (t as table) as table =>
            Table.TransformColumns(t, List.Transform(Table.ColumnNames(t), (c) =>
                {c, each if _ is text then FnLimpiarTexto(_) else _})),
        FnActividadVisible = (v as nullable text) as nullable text =>
            let t = FnLimpiarTexto(v)
            in if t <> null and Text.EndsWith(t, " -") then Text.TrimEnd(Text.Start(t, Text.Length(t) - 1)) else t,
        FnCodigoInsumo = (v as any) as nullable number =>
            let
                t = if v is text then FnLimpiarTexto(v) else null,
                partes = if t = null then {} else Text.Split(Text.Replace(t, ",", "."), "."),
                entero = List.First(partes, ""),
                esEntero = entero <> "" and Text.Select(entero, {"0".."9"}) = entero and
                    (List.Count(partes) = 1 or (List.Count(partes) = 2 and partes{1} <> "" and Text.Remove(partes{1}, "0") = "")),
                n = if v is number then v else if esEntero then try Number.FromText(entero, "en-US") otherwise null else null
            in if n <> null and n > 0 and Number.RoundDown(n) = n then try Int64.From(n) otherwise null else null,
        FnFormatCodigoAct = (raw as any) as nullable text =>
            let
                // El #(00A0) (espacio no separable) llega invisible desde los reportes de
                // SharePoint; si no se limpia aqui, "2.041" y "2.041 " (con NBSP) quedan
                // como codigos distintos y rompen el fill-down/join por codigo de actividad.
                txtRaw  = if raw = null then null else FnLimpiarTexto(Text.From(raw)),
                result =
                    if txtRaw = null or txtRaw = "" then null
                    else
                        let
                            txtNorm = Text.Replace(Text.Replace(txtRaw, ",", "."), " ", ""),
                            hasDot  = Text.Contains(txtNorm, ".")
                        in
                            if hasDot then txtNorm
                            else
                                let
                                    digits = Text.Select(txtNorm, {"0".."9"}),
                                    len    = Text.Length(digits)
                                in
                                    if len <= 3 then null
                                    else Text.Range(digits, 0, len - 3) & "." & Text.Range(digits, len - 3, 3)
            in result,

        FxToNumberFlex = (value as any) as nullable number =>
            let
                v              = value,
                isNum          = Value.Is(v, type number),
                numeroDirecto  = if isNum then Number.From(v) else null,
                t0             = if v = null then "" else Text.From(v),
                t              = Text.Trim(Text.Replace(Text.Replace(t0, "#(00A0)", ""), " ", "")),
                tryUS          = try Number.FromText(t, "en-US"),
                valUS          = if tryUS[HasError] then null else tryUS[Value],
                tryES          = try Number.FromText(t, "es-ES"),
                valES          = if tryES[HasError] then null else tryES[Value],
                result         = if numeroDirecto <> null then numeroDirecto
                                 else if t = "" then null
                                 else if valUS <> null then valUS
                                 else valES
            in result,

        FnRemoveAccentsSymbols = (t as any) as nullable text =>
            let
                initial = try (if t = null then null else Text.From(t)) otherwise null,
                replacements = {
                    {"#(00E1)","a"},{"#(00C1)","A"},
                    {"#(00E9)","e"},{"#(00C9)","E"},
                    {"#(00ED)","i"},{"#(00CD)","I"},
                    {"#(00F3)","o"},{"#(00D3)","O"},
                    {"#(00FA)","u"},{"#(00DA)","U"},
                    {"#(00F1)","n"},{"#(00D1)","N"},
                    {"#(00BA)",""},{"#(00B0)",""},{"#(00A8)",""},
                    {"#(lf)", " "}, {"#(cr)", " "}
                },
                result = if initial = null then null
                         else List.Accumulate(replacements, initial, (state, current) => Text.Replace(state, current{0}, current{1}))
            in result,

        FnRemoveAccentMarks = (t as any) as nullable text =>
            let
                initial = try (if t = null then null else Text.From(t)) otherwise null,
                replacements = {
                    {"#(00E1)","a"},{"#(00C1)","A"},
                    {"#(00E9)","e"},{"#(00C9)","E"},
                    {"#(00ED)","i"},{"#(00CD)","I"},
                    {"#(00F3)","o"},{"#(00D3)","O"},
                    {"#(00FA)","u"},{"#(00DA)","U"},
                    {"#(00DC)","U"},{"#(00FC)","u"},
                    {"#(00BA)",""},{"#(00B0)",""},{"#(00A8)",""},
                    {"#(lf)", " "}, {"#(cr)", " "}
                },
                result = if initial = null then null
                         else List.Accumulate(replacements, initial, (state, current) => Text.Replace(state, current{0}, current{1}))
            in result,
        FnClaveLimpia = (t as nullable text) as nullable text =>
            let
                sinUnidad = if t = null then null
                            else if Text.Contains(t, "(") then Text.BeforeDelimiter(t, "(")
                            else t,
                t1 = if sinUnidad = null then null else Text.Upper(Text.Trim(sinUnidad)),
                repl = {
                    {"#(00C1)","A"},{"#(00C9)","E"},{"#(00CD)","I"},
                    {"#(00D3)","O"},{"#(00DA)","U"},{"#(00D1)","N"},{"#(00DC)","U"}
                },
                t2 = if t1 = null then null
                     else List.Accumulate(repl, t1, (state, current) => Text.Replace(state, current{0}, current{1})),
                t3 = if t2 = null then null else Text.Select(t2, {"A".."Z", "0".."9"}),
                result = if t3 = null or t3 = "" then null else t3
            in result,

        FnCleanText = (t as any) as nullable text =>
            try (if t = null then null else let txt = FnLimpiarTexto(Text.From(t)) in if txt = "" then null else Text.Upper(txt)) otherwise null,

        FnTrimText = (t as any) as nullable text =>
            try (if t = null then null else FnLimpiarTexto(Text.From(t))) otherwise null,

        // Normaliza claves de texto para cruces entre fuentes (ej. "# CC - Comparativo"):
        // 1) espacios duros (nbsp) -> normales, 2) colapsa espacios repetidos internos,
        // 3) quita espacios alrededor de guiones ("002 - NOMBRE" -> "002-NOMBRE", forma
        //    compacta que usa la tabla manual Det_CC), 4) recorta extremos.
        // Debe aplicarse EN AMBOS LADOS de un join con la misma funcion.
        FnNormalizeSpaces = (t as any) as nullable text =>
            try (
                if t = null then null
                else
                    let
                        unido = FnLimpiarTexto(Text.From(t)),
                        sinEspGuion = Text.Replace(Text.Replace(unido, " -", "-"), "- ", "-")
                    in if sinEspGuion = "" then null else sinEspGuion
            ) otherwise null,

        // Clave canonica de "# CC - Comparativo": FnNormalizeSpaces + numero inicial a 3
        // digitos ("31-MANO DE OBRA" -> "031-MANO DE OBRA", "5-X" -> "005-X"). Los usuarios
        // escriben el mismo comparativo con y sin ceros a la izquierda en Det_CC,
        // aprobaciones y descargas, y las dinamicas agrupan por el texto exacto.
        FnNormalizeComparativo = (t as any) as nullable text =>
            let
                s = FnNormalizeSpaces(t),
                pre = if s = null or not Text.Contains(s, "-") then null else Text.BeforeDelimiter(s, "-"),
                esNum = pre <> null and pre <> "" and Text.Remove(pre, {"0".."9"}) = ""
            in
                if esNum and Text.Length(pre) < 3
                then Text.PadStart(pre, 3, "0") & "-" & Text.AfterDelimiter(s, "-")
                else s,

        // Decodifica un binario HTML/texto de los reportes SINCO detectando la codificacion:
        // intenta UTF-8 y, si el resultado trae el caracter de reemplazo U+FFFD (tipico de
        // decodificar Latin-1/Windows-1252 como UTF-8: la enie y tildes se vuelven "?"),
        // re-decodifica como ISO-8859-1. Los reportes de SINCO/Oracle vienen mezclados en
        // ambas codificaciones segun el modulo que los exporta — NUNCA usar un codepage
        // fijo en Text.FromBinary para estos archivos, usar siempre esta funcion.
        FnDecodeHtml = (bin as binary) as text =>
            let
                buf = Binary.Buffer(bin),
                utf8 = try Text.FromBinary(buf, TextEncoding.Utf8) otherwise null,
                usarLatin1 = utf8 = null or Text.Contains(utf8, "#(FFFD)"),
                result = if usarLatin1 then Text.FromBinary(buf, 28591) else utf8
            in
                result,

        // ============================================================
        // Subcapitulo embebido en el nombre (proyectos tipo TURPIAL)
        // ============================================================
        // Sufijos de "frente"/especialidad que el reporte agrega DESPUES del
        // subcapitulo real ("... - CUARTO DE BASURAS - ELECTRICO"): NO son
        // subcapitulos. Se reconocen tambien sus truncaduras (ELE, ELEC...).
        SubcapSufijosIgnorados = {"ELECTRICO"},
        // Truncaduras irrecuperables (texto cortado en el reporte de origen sin
        // forma de reconstruirlo alli mismo), confirmadas por el usuario.
        // Clave: valor derivado NORMALIZADO (mayusculas, sin tildes).
        // Valor: subcapitulo real (con tildes via escape #(00D3) para mantener
        // este archivo en ASCII puro y a salvo de problemas de decodificacion).
        SubcapOverrides = [
            #"APTOS (U"   = "TORRES",
            GEN           = "GENERALES",
            #"SALON SOCIA"= "SAL#(00D3)N SOCIAL",
            URBANISMO     = "URBANISMO INTERIOR"
        ],

        FnEsSufijoSubcapIgnorado = (t as text) as logical =>
            let sinUM = if Text.EndsWith(t, ")") and Text.Contains(t, " (")
                        then Text.BeforeDelimiter(t, " (", {0, RelativePosition.FromEnd}) else t,
                norm = Text.Upper(FnRemoveAccentsSymbols(sinUM))
            in List.AnyTrue(List.Transform(SubcapSufijosIgnorados, (s) =>
                norm = s or (Text.Length(norm) >= 3 and Text.StartsWith(s, norm)))),

        FnAplicarOverrideSubcap = (v as nullable text) as nullable text =>
            if v = null then null
            else let norm = Text.Upper(FnRemoveAccentsSymbols(v)),
                     o = try Record.Field(SubcapOverrides, norm) otherwise null
                 in if o <> null then o else v,

        // Quita guiones sueltos colgando al final de un texto (recursivo).
        FnQuitarGuionFinal = (t as text) as text =>
            let r = Text.Trim(t)
            in if Text.EndsWith(r, "-") then @FnQuitarGuionFinal(Text.Range(r, 0, Text.Length(r) - 1)) else r,

        // Extrae la cola tras el ultimo " - " (con limpieza de guion colgante),
        // saltando sufijos ignorados de forma recursiva. null si no hay cola valida.
        FnExtraerSubcapDeTexto = (txt as text) as nullable text =>
            let
                pos    = Text.PositionOf(txt, " - ", Occurrence.Last),
                cola   = if pos < 0 then "" else FnQuitarGuionFinal(Text.Trim(Text.Range(txt, pos + 3))),
                cabeza = if pos < 0 then "" else Text.Trim(Text.Range(txt, 0, pos)),
                valida = cola <> "" and cabeza <> "" and Text.Length(cola) <= 60
            in
                if not valida then null
                else if FnEsSufijoSubcapIgnorado(cola) then @FnExtraerSubcapDeTexto(cabeza)
                else cola,

        // Quita del final de un nombre los sufijos ignorados (" - ELECTRICO").
        FnQuitarSufijosSubcapIgnorados = (txt as text) as text =>
            let
                pos    = Text.PositionOf(txt, " - ", Occurrence.Last),
                cola   = if pos < 0 then "" else FnQuitarGuionFinal(Text.Trim(Text.Range(txt, pos + 3))),
                cabeza = if pos < 0 then "" else Text.Trim(Text.Range(txt, 0, pos))
            in if pos >= 0 and cola <> "" and FnEsSufijoSubcapIgnorado(cola) then @FnQuitarSufijosSubcapIgnorados(cabeza) else txt,

        // Separa "NOMBRE - SUBCAP (UM)" en [Nombre, Subcap]: desprende la unidad final
        // "(UM)" si existe, quita sufijos ignorados, extrae el subcapitulo (con overrides)
        // y devuelve el nombre sin el subcapitulo, re-anexando la unidad si no quedo ya.
        // Para nombres cuyo subcapitulo viene DESPUES de la unidad ("X (M3) - TANQUE")
        // o antes ("X - TANQUE (M3)") funciona en ambos ordenes.
        FnSepararSubcapDeNombre = (nombreRaw as nullable text) as record =>
            let
                txt    = if nombreRaw = null then "" else FnActividadVisible(nombreRaw),
                // desprender "(UM)" final si existe
                tieneUM = Text.EndsWith(txt, ")") and Text.PositionOf(txt, "(", Occurrence.Last) >= 0,
                posPar  = if tieneUM then Text.PositionOf(txt, "(", Occurrence.Last) else -1,
                um      = if tieneUM then Text.Range(txt, posPar) else "",
                cuerpo0 = if tieneUM then Text.Trim(Text.Range(txt, 0, posPar)) else txt,
                visible = FnActividadVisible(cuerpo0),
                paraSubcap = FnQuitarSufijosSubcapIgnorados(visible),
                subcapX = FnExtraerSubcapDeTexto(paraSubcap),
                subcap  = FnAplicarOverrideSubcap(subcapX),
                posTail = if subcapX = null then -1 else Text.PositionOf(paraSubcap, " - ", Occurrence.Last),
                nombreF0 = if posTail < 0 then visible
                           else Text.Trim(Text.RemoveRange(visible, posTail, Text.Length(paraSubcap) - posTail)),
                nombreF  = if um = "" or Text.EndsWith(nombreF0, um) then nombreF0 else nombreF0 & " " & um
            in
                [Nombre = nombreF, Subcap = subcap],

        FnPrepareTableWithHeader = (tbl as table) as table =>
            let
                firstColName   = Table.ColumnNames(tbl){0},
                firstColValues = Table.Column(tbl, firstColName),
                headerFlags    = List.Transform(firstColValues, (x) =>
                    let
                        txt     = Text.Upper(if x = null then "" else Text.From(x)),
                        txtNorm = Text.Replace(txt, "#(00D3)", "O")
                    in Text.Contains(txtNorm, "COD")),
                hasHeader = List.Contains(headerFlags, true),
                promoted  = if hasHeader then
                    let
                        headerIndex = List.PositionOf(headerFlags, true),
                        skipped     = Table.Skip(tbl, headerIndex)
                    in Table.PromoteHeaders(skipped, [PromoteAllScalars = true])
                    else tbl
            in promoted,

        FnEncode = (path as nullable text) as nullable text =>
            if path = null then null
            else Text.Combine(List.Transform(Text.Split(path, "/"), each Uri.EscapeDataString(_)), "/"),

        FnBuildColumnas = (n as number) as list =>
            List.Transform({1..n}, each {"Columna " & Text.From(_), "td:nth-child(" & Text.From(_) & "), th:nth-child(" & Text.From(_) & ")"}),

        FnCleanContratista = (t as any) as nullable text =>
            let
                safe       = try (if t = null then null else Text.From(t)) otherwise null,
                t2         = if safe = null then null else Text.Replace(safe, Character.FromNumber(65533), Character.FromNumber(78)),
                t3         = if t2 = null then null else Text.Trim(Text.Upper(t2)),
                repl       = {
                    {Character.FromNumber(193),"A"},{Character.FromNumber(201),"E"},
                    {Character.FromNumber(205),"I"},{Character.FromNumber(211),"O"},
                    {Character.FromNumber(218),"U"},{Character.FromNumber(209),"N"}
                },
                t3_clean   = if t3 = null then null
                             else List.Accumulate(repl, t3, (state, current) => Text.Replace(state, current{0}, current{1})),
                suffixes   = {" S.A.S.", " S.A.S", " SAS.", " SAS", " S.A.", " S.A", " SA.", " SA", " LTDA.", " LTDA", " S EN C", " S. EN C."},
                t4         = if t3_clean = null then null
                             else List.Accumulate(suffixes, t3_clean, (state, suffix) =>
                                 if Text.EndsWith(state, suffix)
                                 then Text.Trim(Text.Range(state, 0, Text.Length(state) - Text.Length(suffix)))
                                 else state),
                result     = if t4 = null or t4 = "" then null else t4
            in result,

        FnMapColumn = (rec as record, cols as list, keywords as list) =>
            let
                norm = (x as any) as text =>
                    let
                        txt = try Text.From(x) otherwise "",
                        clean = FnRemoveAccentsSymbols(txt)
                    in Text.Upper(if clean = null then "" else clean),
                match = List.First(
                    List.Select(cols, (c) =>
                        List.AnyTrue(List.Transform(keywords, (k) => Text.Contains(norm(c), norm(k))))
                    ),
                    null
                )
            in if match = null then null else Record.Field(rec, match),

        FnBuildFolderPrefixMap = (carpetas as list) as record =>
            let
                pares = List.Transform(carpetas, (x) =>
                    let
                        nombre = try Text.From(x) otherwise "",
                        prefix = if Text.Contains(nombre, "-") then Text.Trim(Text.BeforeDelimiter(nombre, "-")) else Text.Trim(nombre)
                    in {prefix, nombre}),
                validos = List.Select(pares, each _{0} <> null and _{0} <> ""),
                tabla = Table.Distinct(Table.FromRows(validos, {"Clave", "Valor"}), {"Clave"})
            in Record.FromList(tabla[Valor], tabla[Clave]),

        FnMatchFolder = (proyectoExcel as text, listaCarpetas as list) as text =>
            let
                count = List.Count(listaCarpetas)
            in
                if count = 0 then proyectoExcel
                else if count = 1 then listaCarpetas{0}
                else
                    let
                        proyClean = FnRemoveAccentsSymbols(Text.Upper(proyectoExcel)),
                        matches   = List.Select(listaCarpetas, each
                            let
                                baseName       = if Text.Contains(_, "-") then Text.Trim(Text.AfterDelimiter(_, "-")) else Text.Trim(_),
                                baseClean      = FnRemoveAccentsSymbols(Text.Upper(baseName)),
                                lastWordFolder = List.Last(Text.Split(baseClean, " ")),
                                lastWordProy   = List.Last(Text.Split(proyClean, " "))
                            in
                                Text.Contains(proyClean, lastWordFolder) or
                                Text.Contains(baseClean, lastWordProy) or
                                Text.Replace(baseClean, " ", "") = Text.Replace(proyClean, " ", "")
                        )
                    in if List.Count(matches) = 1 then matches{0} else proyectoExcel,

        FnReadSPBinary = (siteUrl as text, filePath as text) as nullable binary =>
            let
                raw = try Web.Contents(siteUrl, [
                    RelativePath = "/_api/web/GetFileByServerRelativeUrl('" & FnEncode(filePath) & "')/$value",
                    Headers = [Accept = "*/*"],
                    Timeout = #duration(0, 0, 2, 0),
                    ManualStatusHandling = {404, 429, 500, 502, 503, 504}
                ]) otherwise null,
                status = if raw = null then null else try Value.Metadata(raw)[Response.Status] otherwise 200,
                result = if raw = null or status >= 400 then null else Binary.Buffer(raw)
            in
                result,

        FnReadSPExcel = (siteUrl as text, filePath as text) as nullable table =>
            let
                binario = FnReadSPBinary(siteUrl, filePath),
                libro = if binario = null then null else try Excel.Workbook(binario, null, true) otherwise null,
                data = if libro = null or Table.RowCount(libro) = 0 then null else try libro{0}[Data] otherwise null,
                result = if data = null then null else try Table.PromoteHeaders(data, [PromoteAllScalars=true]) otherwise null
            in
                result,

        FxProcesarCentroCosto = (BinarioSeguimiento as binary, BinarioPresupuesto as binary) as table =>
            let
                Columnas_HTML = FnBuildColumnas(25),
                Columnas_APU  = FnBuildColumnas(3),

                OrigenItems   = try Excel.Workbook(BinarioSeguimiento, null, true){0}[Data]
                                otherwise Html.Table(FnDecodeHtml(BinarioSeguimiento), Columnas_HTML, [RowSelector="tr"]),
                ItemsPrepared = Table.Buffer(FnLimpiarTabla(FnPrepareTableWithHeader(OrigenItems))),

                ItemsColNames     = Table.ColumnNames(ItemsPrepared),
                ItemsCodColName   = ItemsColNames{0},
                ItemsDescColName  = ItemsColNames{1},
                ItemsTipoColName  = ItemsColNames{2},
                ItemsUMColName    = ItemsColNames{3},

                ItemsWithTipoFila = Table.AddColumn(ItemsPrepared, "TipoFila", (r as record) =>
                    let
                        codValue  = Record.Field(r, ItemsCodColName),
                        descValue = Record.Field(r, ItemsDescColName),
                        tipoValue = Record.Field(r, ItemsTipoColName),
                        umValue   = Record.Field(r, ItemsUMColName),
                        codText   = if codValue  = null then "" else Text.Trim(Text.Replace(Text.From(codValue), "#(00A0)", " ")),
                        descText  = if descValue = null then "" else Text.Trim(Text.From(descValue)),
                        tipoText  = if tipoValue = null then "" else Text.Trim(Text.From(tipoValue)),
                        umText    = if umValue   = null then "" else Text.Trim(Text.From(umValue)),
                        codUpper  = Text.Upper(codText),
                        descUpper = Text.Upper(descText),
                        // Sin este replace, un codigo de Actividad con NBSP pegado hace fallar
                        // Number.FromText -> la fila cae en "Otro" -> el fill-down de abajo
                        // arrastra el codigo de la actividad ANTERIOR sobre un bloque de insumos
                        // que en realidad pertenece a otra actividad (insumos "ajenos").
                        codTextNum = Text.Replace(codText, " ", ""),
                        tryNum    = try Number.FromText(codTextNum),
                        isNumeric = not tryNum[HasError],
                        numValue  = if isNumeric then tryNum[Value] else 0,
                        tipoFila  =
                            if codText = "" then "Otro"
                            else if Text.StartsWith(codUpper, "SUBCAP") or Text.StartsWith(descUpper, "SUBCAP") then "SubCapitulo"
                            else if Text.Contains(codUpper, "CAPITULO") or Text.Contains(descUpper, "CAPITULO") then "Capitulo"
                            else if isNumeric and tipoText = "" and umText = "" and (Text.Length(codText) <= 2 or (numValue >= 1000 and Number.Mod(numValue, 1000) = 0)) then "Capitulo"
                            else if isNumeric and tipoText = "" and umText = "" then "Actividad"
                            else if isNumeric then "Insumo"
                            else "Otro"
                    in tipoFila, type text),

                ItemsWithCapitulo = Table.AddColumn(ItemsWithTipoFila, "Capitulo", (r as record) =>
                    let
                        tipo   = Record.Field(r, "TipoFila"),
                        codRaw = Record.Field(r, ItemsCodColName),
                        descRaw= Record.Field(r, ItemsDescColName),
                        codTxt = if codRaw  = null then "" else Text.Trim(Text.From(codRaw)),
                        descTxt= if descRaw = null then "" else Text.Trim(Text.From(descRaw)),
                        tryN   = try Number.FromText(codTxt),
                        codCap = if codTxt = "00" then codTxt
                                 else if not tryN[HasError] and tryN[Value] >= 1000 and Number.Mod(tryN[Value], 1000) = 0
                                 then Text.From(tryN[Value] / 1000)
                                 else codTxt,
                        capTxt = if descTxt = "" then codCap else codCap & "-" & descTxt
                    in if tipo = "Capitulo" then capTxt else null, type text),

                ItemsCapituloFillDown   = Table.FillDown(ItemsWithCapitulo, {"Capitulo"}),

                ItemsWithSubcapitulo = Table.AddColumn(ItemsCapituloFillDown, "Subcapitulo", (r as record) =>
                    let
                        tipo      = Record.Field(r, "TipoFila"),
                        codRaw    = Record.Field(r, ItemsCodColName),
                        descRaw   = Record.Field(r, ItemsDescColName),
                        codTxt    = if codRaw  = null then "" else Text.From(codRaw),
                        descTxt   = if descRaw = null then "" else Text.From(descRaw),
                        fuenteRaw = if Text.Contains(Text.Upper(codTxt), "SUBCAP") then codTxt
                                    else if Text.Contains(Text.Upper(descTxt), "SUBCAP") then descTxt
                                    else "",
                        subTxt    = if tipo <> "SubCapitulo" or fuenteRaw = "" then null
                                    else let baseTxt = if Text.Contains(fuenteRaw, ":") then Text.AfterDelimiter(fuenteRaw, ":") else fuenteRaw
                                         in Text.Trim(baseTxt)
                    in subTxt, type text),

                ItemsSubcapituloFillDown  = Table.FillDown(ItemsWithSubcapitulo, {"Subcapitulo"}),

                // true si el SEGUIMIENTO trae al menos una fila explicita "SUBCAPITULO:".
                // Proyectos como TURPIAL no las traen: alli el subcapitulo viene pegado
                // como sufijo del nombre de la actividad ("... - GENERALES") y se deriva
                // mas abajo (SubcapDerivado). El gate evita aplicar esa heuristica en
                // proyectos que si declaran subcapitulos (alli un " - X" final puede ser
                // parte legitima del nombre y no un subcapitulo).
                TieneSubcapExplicito = List.Contains(List.Buffer(Table.Column(ItemsWithTipoFila, "TipoFila")), "SubCapitulo"),
                ItemsWithCodActRaw        = Table.AddColumn(ItemsSubcapituloFillDown, "CodigoActRaw", (r as record) =>
                    let tipo = Record.Field(r, "TipoFila") in if tipo = "Actividad" then Text.From(Record.Field(r, ItemsCodColName)) else null, type text),
                // Descripcion real de la fila-Actividad en SEGUIMIENTO POR ITEMS, capturada y
                // arrastrada junto con el codigo. El codigo de APU es una numeracion
                // independiente que puede coincidir con el de SEGUIMIENTO por pura casualidad
                // sin ser la misma actividad; esta descripcion (que SI viene del mismo
                // reporte que trae los insumos) es la fuente confiable del nombre.
                ItemsWithDescActRaw       = Table.AddColumn(ItemsWithCodActRaw, "DescActRaw", (r as record) =>
                    let tipo = Record.Field(r, "TipoFila") in if tipo = "Actividad" then Record.Field(r, ItemsDescColName) else null, type text),
                ItemsCodActRawFillDown    = Table.FillDown(ItemsWithDescActRaw, {"CodigoActRaw", "DescActRaw"}),
                ItemsWithCodigoAct        = Table.AddColumn(ItemsCodActRawFillDown, "Codigo act", each FnFormatCodigoAct([CodigoActRaw]), type text),
                ItemsSoloInsumos          = Table.SelectRows(ItemsWithCodigoAct, each [TipoFila] = "Insumo"),
                ItemsColsInsumos          = Table.ColumnNames(ItemsSoloInsumos),

                CantPresCol = if List.Count(ItemsColsInsumos) > 4  then ItemsColsInsumos{4}  else null,
                VTPresCol   = if List.Count(ItemsColsInsumos) > 6  then ItemsColsInsumos{6}  else null,
                CantProyCol = if List.Count(ItemsColsInsumos) > 7  then ItemsColsInsumos{7}  else null,
                VTProyCol   = if List.Count(ItemsColsInsumos) > 9  then ItemsColsInsumos{9}  else null,
                CantConsCol = if List.Count(ItemsColsInsumos) > 19 then ItemsColsInsumos{19} else null,
                VTConsCol   = if List.Count(ItemsColsInsumos) > 21 then ItemsColsInsumos{21} else null,

                A1 = Table.AddColumn(ItemsSoloInsumos, "Cantidad Presupuesto", (r) => if CantPresCol = null then null else Record.Field(r, CantPresCol)),
                A2 = Table.AddColumn(A1, "VT Presupuesto",    (r) => if VTPresCol   = null then null else Record.Field(r, VTPresCol)),
                A3 = Table.AddColumn(A2, "Cantidad Proyectado",(r) => if CantProyCol = null then null else Record.Field(r, CantProyCol)),
                A4 = Table.AddColumn(A3, "VT Proyectado",     (r) => if VTProyCol   = null then null else Record.Field(r, VTProyCol)),
                A5 = Table.AddColumn(A4, "Cantidad Consumido", (r) => if CantConsCol = null then null else Record.Field(r, CantConsCol)),
                A6 = Table.AddColumn(A5, "VT Consumido",      (r) => if VTConsCol   = null then null else Record.Field(r, VTConsCol)),

                ItemsWithCodigoIns = Table.AddColumn(A6, "Codigo ins", each Text.From(Record.Field(_, ItemsCodColName)), type text),
                ItemsWithIns = Table.AddColumn(ItemsWithCodigoIns, "Ins", (r as record) =>
                    let
                        descIns = Record.Field(r, ItemsDescColName),
                        umIns   = Record.Field(r, ItemsUMColName),
                        dTxt0   = if descIns = null then "" else Text.Trim(Text.From(descIns)),
                        umTxt   = if umIns   = null then "" else Text.Trim(Text.From(umIns)),
                        baseTxt = if umTxt = "" then dTxt0 else dTxt0 & " (" & umTxt & ")"
                    in baseTxt, type text),

                OrigenAPU_Raw = try Excel.Workbook(BinarioPresupuesto, null, true){0}[Data]
                                otherwise Html.Table(FnDecodeHtml(BinarioPresupuesto), Columnas_APU, [RowSelector="tr"]),
                OrigenAPU_Cols = Table.SelectColumns(OrigenAPU_Raw, List.FirstN(Table.ColumnNames(OrigenAPU_Raw), 3)),
                OrigenAPU = Table.RenameColumns(OrigenAPU_Cols, List.Zip({Table.ColumnNames(OrigenAPU_Cols), {"Columna 1", "Columna 2", "Columna 3"}})),

                APU_Paso1 = Table.AddColumn(OrigenAPU, "Cod_Temp", each
                    let
                        c1Value = if [#"Columna 1"] = null then "" else [#"Columna 1"],
                        c1      = Text.Trim(Text.From(c1Value)),
                        hasDash = Text.Contains(c1, "-"),
                        preDash = if hasDash then Text.Trim(Text.BeforeDelimiter(c1, "-")) else "",
                        // El archivo APU mezcla, en la misma columna, filas de Actividad
                        // (codigo YA con punto, ej. "10.002") con filas de detalle de
                        // material/insumo del catalogo (codigo entero SIN punto, ej. "11016",
                        // "6400"). FnFormatCodigoAct le inserta un punto a los enteros sueltos
                        // ("11016" -> "11.016"), lo que hace que un codigo de MATERIAL choque
                        // por pura casualidad numerica con un codigo de ACTIVIDAD distinto.
                        // Por eso solo se acepta como codigo de actividad si YA trae el punto
                        // en el texto original: descarta los codigos de material del catalogo.
                        tienePunto = Text.Contains(preDash, "."),
                        esNum   = try Number.FromText(preDash) otherwise null
                    in if hasDash and esNum <> null and tienePunto then FnFormatCodigoAct(preDash) else null),

                APU_Paso2 = Table.SelectRows(APU_Paso1, each [Cod_Temp] <> null),

                APU_Diccionario = Table.AddColumn(APU_Paso2, "NombreActAPU", each
                    let
                        c1Value  = if [#"Columna 1"] = null then "" else [#"Columna 1"],
                        rawName  = Text.AfterDelimiter(Text.From(c1Value), "-"),
                        cleanName= Text.Trim(Text.Replace(Text.Replace(Text.Replace(rawName, "#(lf)", " "), "#(cr)", " "), "#(00A0)", " "))
                    in cleanName, type text),

                APU_DiccionarioLimpio = Table.SelectColumns(APU_Diccionario, {"Cod_Temp", "NombreActAPU", "Columna 3"}, MissingField.Ignore),
                APU_DiccionarioRenombrado = Table.RenameColumns(APU_DiccionarioLimpio,
                    List.Select({{"Cod_Temp", "CodigoActAPU"}, {"Columna 3", "UM_Actividad"}}, each Table.HasColumns(APU_DiccionarioLimpio, _{0}))),
                // Un mismo codigo puede tener MAS DE UNA actividad real distinta en el APU
                // (ej. "2.041" = "Esmaltado Parqueadero" (m2) en un bloque y "Cinta PVC" (ml)
                // en otro). No se reduce a un solo candidato por codigo (Table.Distinct no
                // garantiza cual "gana" de forma confiable ni estable entre refrescos); se
                // agrupan TODOS los candidatos por codigo y, para cada insumo, se elige el
                // candidato cuyo nombre realmente coincide con la descripcion propia de
                // SEGUIMIENTO en esa fila (misma fuente que el insumo, asi que es la senal
                // mas confiable para saber cual de las actividades es).
                DiccionarioAPU_Candidatos = Table.Buffer(Table.Group(APU_DiccionarioRenombrado, {"CodigoActAPU"}, {
                    {"CandidatosAPU", each Table.SelectColumns(_, {"NombreActAPU", "UM_Actividad"}), type table}
                })),

                ItemsJoinAPU       = Table.NestedJoin(ItemsWithIns, {"Codigo act"}, DiccionarioAPU_Candidatos, {"CodigoActAPU"}, "APU", JoinKind.LeftOuter),
                ItemsExpandedAPU0  = Table.ExpandTableColumn(ItemsJoinAPU, "APU", {"CandidatosAPU"}, {"CandidatosAPU"}),
                // Normaliza para comparar: SEGUIMIENTO trae el separador con guion normal
                // ("Cinta PVC - PARQUEADERO BLOQUE A") mientras que APU lo trae con NBSP y
                // sin guion ("Cinta PVC[NBSP]PARQUEADERO BLOQUE A"). Sin normalizar esa
                // diferencia, ninguno de los 2 textos "contiene" al otro y la coincidencia
                // nunca se detecta.
                FnNormalizarParaComparar = (t as any) as text =>
                    let
                        base      = Text.Upper(Text.Trim(Text.From(if t = null then "" else t))),
                        sinNBSP   = Text.Replace(base, "#(00A0)", " "),
                        sinGuion  = Text.Replace(sinNBSP, " - ", " "),
                        colapsado = Text.Combine(List.Select(Text.Split(sinGuion, " "), each _ <> ""), " ")
                    in colapsado,

                // Algunos nombres de actividad vienen del reporte con un guion final
                // colgando y nada detras (p.ej. "Remate muros - Aptos -"), sin que exista
                // Subcapitulo alguno que explique ese guion (viene asi de crudo en
                // DescActRaw/NombreActAPU). Se quita cualquier guion suelto al final del
                // nombre, de forma recursiva por si quedara mas de uno.
                FnQuitarGuionColgante = (t as text) as text =>
                    let
                        recortado = Text.Trim(t),
                        limpio    = if Text.EndsWith(recortado, "-")
                                    then @FnQuitarGuionColgante(Text.Range(recortado, 0, Text.Length(recortado) - 1))
                                    else recortado
                    in limpio,

                // Mismo problema que el guion final, pero al INICIO del nombre
                // (p.ej. "-SC - TOPELLANTAS (Un) - URBANISMO INTERIOR -" trae un
                // guion colgando antes de "SC" sin nada delante que lo explique).
                FnQuitarGuionInicial = (t as text) as text =>
                    let
                        recortado = Text.Trim(t),
                        limpio    = if Text.StartsWith(recortado, "-")
                                    then @FnQuitarGuionInicial(Text.Range(recortado, 1))
                                    else recortado
                    in limpio,

                // Algunos nombres traen la unidad ya incrustada en el texto libre
                // (ej. "TOPELLANTAS (Un) - URBANISMO INTERIOR"), redundante con la
                // unidad que esta misma consulta agrega al final entre parentesis.
                // Si el parentesis embebido coincide (sin distinguir mayusculas) con
                // la unidad final, se quita para no duplicarla; si no coincide (ej.
                // "(bloque fachada)" cuando la unidad final es "M2") se deja intacto
                // porque es contenido real del nombre, no una unidad repetida.
                FnQuitarUnidadEmbebida = (t as text, um as text) as text =>
                    let
                        patron    = "(" & um & ")",
                        tUpper    = Text.Upper(t),
                        pos       = if um = "" then -1 else Text.PositionOf(tUpper, Text.Upper(patron)),
                        sinUnidad = if pos < 0 then t else Text.RemoveRange(t, pos, Text.Length(patron)),
                        colapsado = Text.Combine(List.Select(Text.Split(sinUnidad, " "), each _ <> ""), " ")
                    in colapsado,

                ItemsConAPUElegido = Table.AddColumn(ItemsExpandedAPU0, "APUElegido", each
                    let
                        candidatos      = [CandidatosAPU],
                        hayCandidatos   = candidatos <> null and Table.RowCount(candidatos) > 0,
                        descPropia      = FnNormalizarParaComparar(if [DescActRaw] = null then "" else [DescActRaw]),
                        conCoincidencia = if not hayCandidatos or descPropia = "" then null
                            else Table.SelectRows(candidatos, each
                                let nombreNorm = FnNormalizarParaComparar([NombreActAPU])
                                in Text.Contains(descPropia, nombreNorm) or Text.Contains(nombreNorm, descPropia)),
                        tieneCoincidencia = conCoincidencia <> null and Table.RowCount(conCoincidencia) > 0
                    in
                        if not hayCandidatos then [NombreActAPU = null, UM_Actividad = null]
                        else if tieneCoincidencia then conCoincidencia{0}
                        else candidatos{0}),
                ItemsExpandedAPU   = Table.ExpandRecordColumn(ItemsConAPUElegido, "APUElegido", {"NombreActAPU", "UM_Actividad"}, {"NombreActAPU", "UM_Actividad"}),

                // Subcapitulo DERIVADO del nombre de la actividad, solo cuando el proyecto
                // no declara subcapitulos en el SEGUIMIENTO (ej. TURPIAL): el reporte de
                // "Analisis De Precios Unitarios Items Presupuesto Detallado" agrega el
                // subcapitulo como sufijo tras el ultimo " - " ("1.01 - COMISION ... - GENERALES").
                // Se toma la cola despues del ULTIMO " - " como subcapitulo; el recorte del
                // nombre lo hace la logica ya existente en ItemsWithActividad (patron conGuion).
                // Helpers de subcapitulo embebido: definidos a nivel de F_Globales
                // (los usa tambien DISPONIBLE para los POR ADJUDICAR); aqui solo un alias.
                FnQuitarSufijosIgnorados = FnQuitarSufijosSubcapIgnorados,

                ItemsConSubcapDerivado = Table.AddColumn(ItemsExpandedAPU, "SubcapDerivado", each
                    let
                        subcapSeg = if [Subcapitulo] = null then "" else Text.Trim(Text.From([Subcapitulo])),
                        aplica    = (TieneSubcapExplicito = false) and subcapSeg = "",
                        descRaw   = Text.Trim(Text.Replace(Text.From(if [DescActRaw] = null then "" else [DescActRaw]), "#(00A0)", " ")),
                        descTxt   = Text.Combine(List.Select(Text.Split(descRaw, " "), each _ <> ""), " "),
                        apuRaw    = Text.Trim(Text.Replace(Text.From(if [NombreActAPU] = null then "" else [NombreActAPU]), "#(00A0)", " ")),
                        apuTxt    = Text.Combine(List.Select(Text.Split(apuRaw, " "), each _ <> ""), " "),
                        desdeDesc = if (not aplica) or descTxt = "" then null else FnExtraerSubcapDeTexto(descTxt),
                        // Un "(" sin ")" en la cola delata texto TRUNCADO por el reporte
                        // ("APTOS (U" en vez de "...APTOS (Un) - TORRES"): en ese caso se
                        // intenta con el nombre del APU (otro reporte, normalmente completo).
                        truncado  = desdeDesc <> null and Text.Contains(desdeDesc, "(") and not Text.Contains(desdeDesc, ")"),
                        desdeApu  = if (not aplica) or apuTxt = "" then null else FnExtraerSubcapDeTexto(apuTxt),
                        elegido   = if not aplica then null
                                    else if desdeDesc = null or truncado then (if desdeApu <> null then desdeApu else desdeDesc)
                                    else desdeDesc
                    in FnAplicarOverrideSubcap(elegido), type text),

                // Cola CRUDA de la descripcion (antes de overrides/canonicos: "GEN",
                // "SALON SOCIA", "APTOS (U", "URBANISMO"): es el texto que realmente
                // esta en el nombre y el que hay que quitar antes de anexar el canonico,
                // si no el nombre queda "X - GEN - GENERALES".
                ItemsConSubcapCrudo = Table.AddColumn(ItemsConSubcapDerivado, "SubcapCrudo", each
                    let
                        subcapSeg = if [Subcapitulo] = null then "" else Text.Trim(Text.From([Subcapitulo])),
                        descRaw   = Text.Trim(Text.Replace(Text.From(if [DescActRaw] = null then "" else [DescActRaw]), "#(00A0)", " ")),
                        descTxt   = Text.Combine(List.Select(Text.Split(descRaw, " "), each _ <> ""), " ")
                    in if TieneSubcapExplicito or subcapSeg <> "" or descTxt = "" or [SubcapDerivado] = null then null
                       else FnExtraerSubcapDeTexto(descTxt), type text),

                // Canonicaliza subcapitulos derivados TRUNCADOS por el reporte (SINCO corta
                // el texto en algunas filas: "ELE", "ELEC", "ELECTRIC" en vez de "ELECTRICO";
                // "SALON SOCIA" en vez de "SALON SOCIAL"). Regla: si un valor derivado es
                // PREFIJO (sin tildes, sin mayusculas) de otro valor derivado MAS LARGO y
                // MAS FRECUENTE del mismo archivo, se reemplaza por el completo. Un subcapitulo
                // real corto no se toca salvo que exista uno mas largo que empiece igual y
                // tenga mas filas (las truncaduras son artefactos de pocas filas).
                SubcapDerivadosLista = List.Buffer(
                    let
                        vals = List.RemoveNulls(Table.Column(ItemsConSubcapDerivado, "SubcapDerivado")),
                        dist = List.Distinct(vals)
                    in List.Transform(dist, (d) => [V = d, N = List.Count(List.Select(vals, (x) => x = d)), Norm = Text.Upper(FnRemoveAccentsSymbols(d))])),

                FnCanonSubcap = (v as nullable text) as nullable text =>
                    if v = null then null else
                    let
                        normV  = Text.Upper(FnRemoveAccentsSymbols(v)),
                        propio = List.First(List.Select(SubcapDerivadosLista, each [Norm] = normV), [N = 0]),
                        cands  = List.Select(SubcapDerivadosLista, each [Norm] <> normV and Text.StartsWith([Norm], normV) and [N] > propio[N]),
                        mejor  = if List.Count(cands) = 0 then null
                                 else List.Accumulate(cands, null, (s, c) => if s = null or Text.Length(c[Norm]) > Text.Length(s[Norm]) then c else s)
                    in if mejor = null then v else mejor[V],

                ItemsWithActividad = Table.AddColumn(ItemsConSubcapCrudo, "Actividad", each
                    let
                        codTxt        = if [Codigo act]  = null then "" else [Codigo act],
                        // Prioridad: primero la descripcion real de SEGUIMIENTO (misma fuente
                        // que el insumo, siempre correcta para ese codigo); si viene vacia,
                        // el nombre de APU; si tampoco hay, un texto generico.
                        // Se limpia el NBSP y se colapsan espacios aqui mismo (no solo en el
                        // codigo) para que el patron " - Subcapitulo" se detecte de forma
                        // fiable mas abajo, sin importar espacios/caracteres invisibles sueltos
                        // pegados en el texto libre del reporte.
                        descSegRaw    = Text.Trim(Text.Replace(Text.From(if [DescActRaw] = null then "" else [DescActRaw]), "#(00A0)", " ")),
                        descSegTxt    = Text.Combine(List.Select(Text.Split(descSegRaw, " "), each _ <> ""), " "),
                        nombreExtraido= Text.Trim(Text.From(if [NombreActAPU] = null then "" else [NombreActAPU])),
                        nombreReal0   = if descSegTxt <> "" then descSegTxt
                                        else if nombreExtraido <> "" then nombreExtraido
                                        else "Actividad " & codTxt,
                        // ELECTRICO puede excluirse al inferir el subcapitulo y seguir
                        // formando parte de la descripcion visible.
                        nombreReal    = FnActividadVisible(nombreReal0),
                        conservaSufijo = nombreReal <> FnQuitarSufijosIgnorados(nombreReal),
                        // Subcapitulo normalizado igual que la descripcion (NBSP->espacio,
                        // espacios colapsados) para que la busqueda de mas abajo no falle por
                        // una diferencia de espacios/caracteres invisibles entre los 2 campos
                        // (vienen de columnas distintas del mismo reporte, no siempre coinciden
                        // caracter por caracter aunque se vean iguales).
                        subcapFuenteSeg = if [Subcapitulo] = null then "" else Text.Trim(Text.From([Subcapitulo])),
                        subcapFuente  = if subcapFuenteSeg <> "" then subcapFuenteSeg
                                        else if [SubcapCrudo] <> null then [SubcapCrudo]
                                        else Text.From(if [SubcapDerivado] = null then "" else [SubcapDerivado]),
                        subcapRaw     = Text.Trim(Text.Replace(subcapFuente, "#(00A0)", " ")),
                        subcapTxt     = Text.Combine(List.Select(Text.Split(subcapRaw, " "), each _ <> ""), " "),
                        // Si el Subcapitulo viene pegado con un guion separador ("Texto - SUBCAP"),
                        // se quita el bloque completo (guion incluido) para no dejar un guion
                        // huerfano colgando antes de la unidad. Si no aparece con ese patron
                        // exacto, se cae al comportamiento anterior (quitar solo el texto).
                        // La busqueda es insensible a mayusculas (Subcapitulo y la descripcion
                        // no siempre coinciden en mayusculas/minusculas), pero el recorte se
                        // hace sobre el texto ORIGINAL para no alterar su capitalizacion real.
                        conGuion      = if subcapTxt = "" then "" else " - " & subcapTxt,
                        nombreRealUpper = Text.Upper(nombreReal),
                        posConGuion   = if conGuion = "" then -1 else Text.PositionOf(nombreRealUpper, Text.Upper(conGuion), Occurrence.Last),
                        posSubcap     = if subcapTxt = "" then -1 else Text.PositionOf(nombreRealUpper, Text.Upper(subcapTxt)),
                        nombreSinSub  = if subcapTxt = "" then nombreReal
                                        else if posConGuion >= 0 then Text.RemoveRange(nombreReal, posConGuion, Text.Length(conGuion))
                                        else if posSubcap >= 0 then Text.RemoveRange(nombreReal, posSubcap, Text.Length(subcapTxt))
                                        else nombreReal,
                        umTxt         = Text.Trim(Text.From(if [UM_Actividad] = null then "" else [UM_Actividad])),
                        nombreColapsado = Text.Combine(List.Select(Text.Split(nombreSinSub, " "), each _ <> ""), " "),
                        // Limpieza en 2 pasadas del texto crudo de la actividad (nada de
                        // esto tiene relacion con Subcapitulo, ya se quito arriba si aplicaba):
                        // 1) quitar la unidad si ya viene incrustada en el nombre, redundante
                        //    con la que se agrega mas abajo entre parentesis;
                        // 2) quitar guiones sueltos al inicio y/o al final que a veces
                        //    vienen asi de crudo en el reporte (ver funciones mas arriba).
                        nombreSinUnidad  = FnQuitarUnidadEmbebida(nombreColapsado, umTxt),
                        nombreLimpio  = FnQuitarGuionInicial(FnQuitarGuionColgante(nombreSinUnidad)),
                        // Subcapitulo DERIVADO del nombre (proyectos sin filas SUBCAPITULO,
                        // tipo Turpial): el nombre de la actividad lo conserva tal como viene
                        // en el reporte ("5.02-LADRILLO DE FACHADA - TORRES (UN)"), con el
                        // valor canonico. Asi coincide con Det_CC, descargas y aprobaciones, y
                        // la actividad no aparece duplicada con y sin subcapitulo.
                        subcapEnNombre = if subcapFuenteSeg = "" and [SubcapDerivado] <> null
                                         then FnCanonSubcap([SubcapDerivado]) else null,
                        cuerpo        = if conservaSufijo then FnQuitarGuionInicial(nombreReal)
                                        else if subcapEnNombre = null then nombreLimpio
                                        else nombreLimpio & " - " & subcapEnNombre,
                        actTxt        = if umTxt = "" or (conservaSufijo and Text.Contains(cuerpo, "(" & umTxt & ")", Comparer.OrdinalIgnoreCase))
                                        then codTxt & "-" & cuerpo
                                        else codTxt & "-" & cuerpo & " (" & umTxt & ")"
                    in actTxt, type text),

                // Unifica el Subcapitulo: el explicito del SEGUIMIENTO gana; si no hay,
                // usa el derivado del sufijo del nombre (proyectos tipo TURPIAL).
                SubcapUnificado0 = Table.AddColumn(ItemsWithActividad, "SubcapituloFinal", each
                    let s = if [Subcapitulo] = null then "" else Text.Trim(Text.From([Subcapitulo]))
                    in if s <> "" then s else FnCanonSubcap([SubcapDerivado]), type text),
                SubcapUnificado = Table.RenameColumns(
                    Table.RemoveColumns(SubcapUnificado0, {"Subcapitulo", "SubcapDerivado"}),
                    {{"SubcapituloFinal", "Subcapitulo"}}),

                NumsTyped = Table.TransformColumns(SubcapUnificado, {
                    {"Cantidad Presupuesto", each FxToNumberFlex(_), type number},
                    {"VT Presupuesto",       each FxToNumberFlex(_), Currency.Type},
                    {"Cantidad Proyectado",  each FxToNumberFlex(_), type number},
                    {"VT Proyectado",        each FxToNumberFlex(_), Currency.Type},
                    {"Cantidad Consumido",   each FxToNumberFlex(_), type number},
                    {"VT Consumido",         each FxToNumberFlex(_), Currency.Type}
                }),

                Final = Table.SelectColumns(NumsTyped, {
                    "Codigo ins", "Ins", "Codigo act", "Actividad", "Capitulo", "Subcapitulo",
                    "Cantidad Presupuesto", "VT Presupuesto",
                    "Cantidad Proyectado",  "VT Proyectado",
                    "Cantidad Consumido",   "VT Consumido"
                })
            in FnLimpiarTabla(Final),

        // Procesa "Masivo salidas DESCRIPTIVAS" (formato plano nuevo: una fila completa
        // por insumo, sin bloques repetidos meta/subheader/total, no necesita fill-down).
        // ColumnasBase debe venir del llamador (mismo shape que usa FxProcesarSalidas).
        FxProcesarSalidasDescriptivas = (BinSalidas as binary, ColumnasBase as list) as table =>
            let
                FnText = (v as any) as text => try Text.Trim(Text.From(if v = null then "" else v)) otherwise "",
                FnCleanDisplay = (v as any) as nullable text =>
                    let t = FnText(v), clean = if t = "" then null else Text.Upper(Text.Trim(FnRemoveAccentMarks(t)))
                    in clean,
                FnBuildInsUM = (desc as any, um as any) as nullable text =>
                    let d = FnCleanDisplay(desc), u = FnCleanDisplay(um)
                    in if d = null then null else if u = null or u = "" then d else d & " (" & u & ")",
                FnCleanContratistaFromDash = (v as any) as nullable text =>
                    let t = FnText(v), afterDash = if Text.Contains(t, "-") then Text.Trim(Text.AfterDelimiter(t, "-")) else t, clean = FnCleanDisplay(afterDash)
                    in clean,
                Columnas = FnBuildColumnas(13),
                Raw = Table.Buffer(Html.Table(FnDecodeHtml(BinSalidas), Columnas, [RowSelector="tr"])),
                AddStd = Table.AddColumn(Raw, "Std", each
                    let
                        salidaNo = FnText(Record.Field(_, "Columna 2")),
                        contratista = Record.Field(_, "Columna 4"),
                        codigoIns = FnText(Record.Field(_, "Columna 7")),
                        descripcion = Record.Field(_, "Columna 8"),
                        item = Record.Field(_, "Columna 9"),
                        um = Record.Field(_, "Columna 10"),
                        cant = Record.Field(_, "Columna 11"),
                        vrTotal = Record.Field(_, "Columna 13"),
                        insFinal = FnBuildInsUM(descripcion, um),
                        codAct = FnFormatCodigoAct(item)
                    in [
                        #"Codigo ins" = codigoIns,
                        Ins = insFinal,
                        Actividad = null,
                        #"Codigo act" = codAct,
                        InsClave = FnClaveLimpia(insFinal),
                        #"# OC / Contrato" = null,
                        #"Cantidad Comprado" = null,
                        #"VT Comprado" = null,
                        VU_Crudo = null,
                        IVA_Crudo = null,
                        #"Nombre Contratista" = FnCleanContratistaFromDash(contratista),
                        #"#ENTRADA" = null,
                        #"Cantidad Cortes" = null,
                        #"VT Cortes" = null,
                        #"#SALIDA" = salidaNo,
                        #"Cantidad Cons Cols" = FxToNumberFlex(cant),
                        #"VT Cons Cols" = FxToNumberFlex(vrTotal)
                    ]),
                Expanded = Table.ExpandRecordColumn(AddStd, "Std", ColumnasBase, ColumnasBase),
                Filtrado = Table.SelectRows(Expanded, each try (Number.FromText([#"Codigo ins"]) <> null) otherwise false),
                Selected = Table.SelectColumns(Filtrado, ColumnasBase, MissingField.UseNull)
            in Selected,

        // Procesa "Informe entradas por insumo" (formato plano nuevo: una fila completa
        // por entrada, sin bloques repetidos meta/item que hay que reconstruir con
        // FillDown como en FxProcesarEntradas). Mismo patron que FxProcesarSalidasDescriptivas.
        // Columnas reales del reporte: 1 Sucursal, 2 Cod, 3 Descripcion, 4 Agrupacion, 5 UM,
        // 6 No. OC, 7 No. EA, 8 Fecha, 9 Cantidad, 10 Vr. Unitario, 11 IVA, 12 Valor Total,
        // 13 Proveedor, 14 Obs. La fecha (8) sale como "Fecha OC / Entrada" si ColumnasBase la pide.
        FxProcesarEntradasPorInsumo = (BinEntradas as binary, ColumnasBase as list) as table =>
            let
                FnText = (v as any) as text => try Text.Trim(Text.From(if v = null then "" else v)) otherwise "",
                FnCleanDisplay = (v as any) as nullable text =>
                    let t = FnText(v), clean = if t = "" then null else Text.Upper(Text.Trim(FnRemoveAccentMarks(t)))
                    in clean,
                FnBuildInsUM = (desc as any, um as any) as nullable text =>
                    let d = FnCleanDisplay(desc), u = FnCleanDisplay(um)
                    in if d = null then null else if u = null or u = "" then d else d & " (" & u & ")",
                FnCleanContratistaFromDash = (v as any) as nullable text =>
                    let t = FnText(v), afterDash = if Text.Contains(t, "-") then Text.Trim(Text.AfterDelimiter(t, "-")) else t, clean = FnCleanDisplay(afterDash)
                    in clean,
                Columnas = FnBuildColumnas(14),
                Raw = Table.Buffer(Html.Table(FnDecodeHtml(BinEntradas), Columnas, [RowSelector="tr"])),
                AddStd = Table.AddColumn(Raw, "Std", each
                    let
                        codigoIns = FnText(Record.Field(_, "Columna 2")),
                        descripcion = Record.Field(_, "Columna 3"),
                        um = Record.Field(_, "Columna 5"),
                        ocNo = FnText(Record.Field(_, "Columna 6")),
                        eaNo = FnText(Record.Field(_, "Columna 7")),
                        fecha = Record.Field(_, "Columna 8"),
                        cantidad = Record.Field(_, "Columna 9"),
                        valorTotal = Record.Field(_, "Columna 12"),
                        proveedor = Record.Field(_, "Columna 13"),
                        insFinal = FnBuildInsUM(descripcion, um)
                    in [
                        #"Codigo ins" = codigoIns,
                        Ins = insFinal,
                        Actividad = null,
                        #"Codigo act" = null,
                        InsClave = FnClaveLimpia(insFinal),
                        #"# OC / Contrato" = ocNo,
                        #"Cantidad Comprado" = null,
                        #"VT Comprado" = null,
                        VU_Crudo = null,
                        IVA_Crudo = null,
                        #"Nombre Contratista" = FnCleanContratistaFromDash(proveedor),
                        #"#ENTRADA" = eaNo,
                        #"Fecha OC / Entrada" = fecha,
                        #"Cantidad Cortes" = FxToNumberFlex(cantidad),
                        #"VT Cortes" = FxToNumberFlex(valorTotal),
                        #"#SALIDA" = null,
                        #"Cantidad Cons Cols" = null,
                        #"VT Cons Cols" = null
                    ]),
                Expanded = Table.ExpandRecordColumn(AddStd, "Std", ColumnasBase, ColumnasBase),
                Filtrado = Table.SelectRows(Expanded, each try (Number.FromText([#"Codigo ins"]) <> null) otherwise false),
                Selected = Table.SelectColumns(Filtrado, ColumnasBase, MissingField.UseNull)
            in Selected,

        // POR CONTRATAR (2026-11-23): por familia de comparativo (codigo + otrosies "-n") compara lo aprobado
        // (CC CONSOLIDADO) con lo asegurado en SINCO de las OC ligadas a sus CC. Las familias que comparten una OC
        // se agrupan (un contrato que cubre dos comparativos). Estado lo pone el usuario en la tabla POR_CONTRATAR
        // (Abierto/Cerrado) y se conserva al refrescar. Devuelve [Grupos = tabla, Familia = (cc, comp) => clave].
        FnPorContratar = (t as table) as record =>
            let
                Umbral = 1000000, UmbralPct = 0.02,
                Num = (v as any) as number => let n = try Number.From(v) otherwise null in if n = null then 0 else n,
                Txt = (v as any) as text => if v = null then "" else Text.Trim(Text.From(v)),
                Cod = (s as any) as nullable text =>
                    let p = if s is text then List.Transform(Text.Split(s, "-"), Text.Trim) else {},
                        n = List.FirstN(p, each _ <> "" and Text.Select(_, {"0".."9"}) = _)
                    in if List.IsEmpty(n) then null else Text.Combine(n, "-"),
                OCKey = (v as any) as text => let x = Text.Upper(Txt(v)), d = Text.Select(x, {"0".."9"}) in if d <> "" then d else x,
                CCCod = (v as any) as text => Text.Trim(Text.BeforeDelimiter(Text.Upper(Txt(v)), "-")),
                Filas = Table.Buffer(Table.SelectColumns(t, {"Tipo", "Centro de Costos", "# CC - Comparativo", "VT CC cons",
                    "# OC / Contrato", "VT Asegurada", "Codigo act", "Valor Total ppto (CC)", "Actividad", "Ins", "Nombre Contratista"}, MissingField.UseNull)),
                // Segmentos de la familia = los mas comunes en los codigos descargados (ej. "4723-17530" o "037")
                CodsAdj = List.Select(List.Transform(Table.SelectRows(Filas, each [Tipo] = "ADJUDICADO")[#"# CC - Comparativo"], Cod), each _ <> null),
                K = if List.IsEmpty(CodsAdj) then 1 else List.Mode(List.Transform(CodsAdj, each List.Count(Text.Split(_, "-")))),
                Familia = (cc as any, comp as any) as nullable text =>
                    let c = Cod(comp) in if c = null then null else CCCod(cc) & "|" & Text.Combine(List.FirstN(Text.Split(c, "-"), K), "-"),
                AsegOC = Table.SelectRows(Table.Group(Table.AddColumn(Table.SelectRows(Filas, each [Tipo] = "CONTRATO" or [Tipo] = "COMPRAS"),
                    "__O", each OCKey([#"# OC / Contrato"]), type text), {"__O"},
                    {{"__A", each List.Sum(List.Transform([VT Asegurada], Num)), type number}}), each [__O] <> "" and [__A] <> 0),
                SetOC = Record.FromList(List.Repeat({true}, Table.RowCount(AsegOC)), AsegOC[__O]),
                Enlaces = Table.Buffer(Table.Distinct(Table.SelectColumns(Table.SelectRows(Table.AddColumn(Table.AddColumn(
                    Table.SelectRows(Filas, each [Tipo] = "CC"), "__O", each OCKey([#"# OC / Contrato"]), type text),
                    "__F", each Familia([Centro de Costos], [#"# CC - Comparativo"]), type text),
                    each [__F] <> null and Record.HasFields(SetOC, [__O])), {"__O", "__F"}))),
                Aprob = Table.Buffer(Table.Group(Table.SelectRows(Table.AddColumn(Table.SelectRows(Filas, each [Tipo] = "CC CONSOLIDADO"),
                    "__F", each Familia([Centro de Costos], [#"# CC - Comparativo"]), type text), each [__F] <> null), {"__F"}, {
                    {"__Ap", each List.Sum(List.Transform([VT CC cons], Num)), type number},
                    {"__CC", each List.First(List.Select([Centro de Costos], each Txt(_) <> ""), null), type text},
                    {"__Nom", each let base = Text.AfterDelimiter([__F]{0}, "|"),
                            l = List.Select([#"# CC - Comparativo"], each Cod(_) = base)
                        in List.First(if List.IsEmpty(l) then List.RemoveNulls([#"# CC - Comparativo"]) else l, null), type text}})),
                // Union de familias que comparten OC
                PorOC = Table.Group(Enlaces, {"__O"}, {{"__Fs", each List.Distinct([__F]), type list}}),
                Uniones = List.Accumulate(List.Select(PorOC[__Fs], each List.Count(_) > 1), {}, (g, fs) =>
                    let toca = List.Select(g, each not List.IsEmpty(List.Intersect({_, fs})))
                    in List.Select(g, each List.IsEmpty(List.Intersect({_, fs}))) & {List.Distinct(List.Combine(toca) & fs)}),
                MapaUnion = Record.Combine({[]} & List.Transform(Uniones, (u) =>
                    Record.FromList(List.Repeat({Text.Combine(List.Sort(u), "+")}, List.Count(u)), u))),
                Grupo = (f as text) as text => Record.FieldOrDefault(MapaUnion, f, f),
                AsegFam = Table.Group(Table.AddColumn(Table.Distinct(Table.AddColumn(Enlaces, "__G", each Grupo([__F]), type text), {"__O", "__G"}),
                    "__A", each Record.Field(SetAsegOC, [__O]), type number), {"__G"}, {{"__As", each List.Sum([__A]), type number}}),
                SetAsegOC = Record.FromList(AsegOC[__A], AsegOC[__O]),
                AprobG = Table.AddColumn(Aprob, "__G", each Grupo([__F]), type text),
                // Asegurado suelto: OC asegurada que no aparece en ningun CC (contrato sin cuadro) en una actividad del grupo.
                // Se descuenta solo si es del mismo proveedor aprobado, o un CONTRATO del mismo insumo (las compras
                // sueltas de material no cuentan). Si toca varios grupos se reparte segun su ppto en esa actividad.
                // Claves solo con columnas que existen en la BD cargada y en BD_Origen: CC | codigo de la actividad.
                ActK = (r as record) as nullable text =>
                    let pre = Text.Trim(Text.BeforeDelimiter(Text.Upper(Txt(r[Actividad])), "-")),
                        cod = if pre <> "" and Text.Remove(pre, {"0".."9", "."}) = "" then pre else Txt(r[Codigo act])
                    in if cod = "" then null else CCCod(r[Centro de Costos]) & "|" & cod,
                InsK = (r as record) as nullable text =>
                    let k = ActK(r), i = Text.Upper(Txt(r[Ins])) in if k = null or i = "" then null else k & "|" & i,
                NomK = (v as any) as text =>
                    let x = Text.Select(Text.Upper(Txt(FnRemoveAccentsSymbols(Txt(v)))), {"A".."Z", "0".."9"}),
                        suf = List.First(List.Select({"SAS", "LTDA", "SA", "EU"}, each Text.EndsWith(x, _) and Text.Length(x) > Text.Length(_) + 3), null)
                    in if suf = null then x else Text.Start(x, Text.Length(x) - Text.Length(suf)),
                SetOCenCC = let l = List.Distinct(List.Select(List.Transform(Table.SelectRows(Filas, each [Tipo] = "CC")[#"# OC / Contrato"], OCKey), each _ <> ""))
                    in Record.FromList(List.Repeat({true}, List.Count(l)), l),
                GrupoDe = (r as record) as nullable text =>
                    let f = Familia(r[Centro de Costos], r[#"# CC - Comparativo"]) in if f = null then null else Grupo(f),
                AdjG = Table.Buffer(Table.SelectRows(Table.AddColumn(Table.AddColumn(Table.AddColumn(Table.SelectRows(Filas, each [Tipo] = "ADJUDICADO"),
                    "__G", each GrupoDe(_), type text), "__K", each ActK(_), type text), "__KI", each InsK(_), type text), each [__G] <> null)),
                PptoAdjG = Table.Group(AdjG, {"__G"}, {{"PptoAdj", each List.Sum(List.Transform([#"Valor Total ppto (CC)"], Num)), type number}}),
                AdjConK = Table.SelectRows(AdjG, each [__K] <> null),
                PptoGA = let g = Table.Group(AdjConK, {"__K", "__G"}, {{"__P", each List.Sum(List.Transform([#"Valor Total ppto (CC)"], Num)), type number}})
                    in Record.FromList(g[__P], List.Transform(Table.ToRecords(g), each [__K] & "#" & [__G])),
                GruposPorAct = let g = Table.Group(AdjConK, {"__K"}, {{"__Gs", each List.Distinct([__G]), type list}}) in Record.FromList(g[__Gs], g[__K]),
                InsSet = let l = List.Distinct(List.Transform(Table.ToRecords(Table.SelectRows(AdjConK, each [__KI] <> null)), each [__G] & "#" & [__KI]))
                    in Record.FromList(List.Repeat({true}, List.Count(l)), l),
                ProvG = let x = Table.SelectRows(Table.AddColumn(Table.AddColumn(Table.SelectRows(Filas, each [Tipo] = "CC CONSOLIDADO"),
                            "__G", each GrupoDe(_), type text), "__N", each NomK([Nombre Contratista]), type text), each [__G] <> null and Text.Length([__N]) >= 4),
                        g = Table.Group(x, {"__G"}, {{"__Ns", each List.Distinct([__N]), type list}})
                    in Record.FromList(g[__Ns], g[__G]),
                Sueltas = Table.SelectRows(Table.AddColumn(Table.SelectRows(Filas, each ([Tipo] = "CONTRATO" or [Tipo] = "COMPRAS")
                        and Num([VT Asegurada]) <> 0 and not Record.HasFields(SetOCenCC, OCKey([#"# OC / Contrato"]))),
                    "__K", each ActK(_), type text), each [__K] <> null and Record.HasFields(GruposPorAct, [__K])),
                Reparto = Table.AddColumn(Sueltas, "__Rep", each
                    let k = [__K], n = NomK([Nombre Contratista]), ki = InsK(_), contrato = [Tipo] = "CONTRATO",
                        gs = List.Select(Record.Field(GruposPorAct, k), (g) =>
                            (Text.Length(n) >= 4 and List.AnyTrue(List.Transform(Record.FieldOrDefault(ProvG, g, {}), (p) => Text.Contains(p, n) or Text.Contains(n, p))))
                            or (contrato and ki <> null and Record.HasFields(InsSet, g & "#" & ki))),
                        ps = List.Transform(gs, (g) => Num(Record.FieldOrDefault(PptoGA, k & "#" & g, 0))), tot = List.Sum(ps), a = Num([VT Asegurada])
                    in List.Transform(List.Positions(gs), (i) => [__G = gs{i}, __X = if tot = 0 then a / List.Count(gs) else a * ps{i} / tot])),
                SueltoG = Table.Group(Table.SelectRows(Table.ExpandRecordColumn(Table.ExpandListColumn(Table.SelectColumns(Reparto, {"__Rep"}), "__Rep"),
                    "__Rep", {"__G", "__X"}), each [__G] <> null), {"__G"}, {{"Suelto", each List.Sum([__X]), type number}}),
                Estados = let e = try Excel.CurrentWorkbook(){[Name = "POR_CONTRATAR"]}[Content] otherwise #table({"Centro de Costos", "Comparativo", "Estado"}, {}),
                        c = Table.SelectRows(e, each Text.Upper(Txt(Record.FieldOrDefault(_, "Estado", null))) = "CERRADO")
                    in List.Buffer(List.RemoveNulls(List.Combine(List.Transform(Table.ToRecords(c), (r) =>
                        List.Transform(Text.Split(Txt(r[Comparativo]), " / "), each Familia(r[Centro de Costos], _)))))),
                Grupos = Table.Group(AprobG, {"__G"}, {
                    {"Familias", each [__F], type list},
                    {"Centro de Costos", each Table.Sort(_, {{"__Ap", Order.Descending}}){0}[__CC], type text},
                    {"Comparativo", each Text.Combine(List.RemoveNulls(Table.Sort(_, {{"__F", Order.Ascending}})[__Nom]), " / "), type text},
                    {"Aprobado", each List.Sum([__Ap]), type number}}),
                ConAseg0 = Table.ExpandTableColumn(Table.NestedJoin(Grupos, {"__G"}, AsegFam, {"__G"}, "__X", JoinKind.LeftOuter), "__X", {"__As"}),
                ConAseg1 = Table.ExpandTableColumn(Table.NestedJoin(ConAseg0, {"__G"}, SueltoG, {"__G"}, "__Y", JoinKind.LeftOuter), "__Y", {"Suelto"}),
                ConAseg = Table.ExpandTableColumn(Table.NestedJoin(ConAseg1, {"__G"}, PptoAdjG, {"__G"}, "__Z", JoinKind.LeftOuter), "__Z", {"PptoAdj"}),
                Final = Table.AddColumn(ConAseg, "__R", each
                    let a = if [__As] = null then 0 else [__As], su = if [Suelto] = null then 0 else [Suelto],
                        pa = if [PptoAdj] = null then 0 else [PptoAdj], p = [Aprobado] - a - su,
                        cerrado = not List.IsEmpty(List.Intersect({[Familias], Estados}))
                    // Sin filas ADJUDICADO (aprobado sin descargar) no hay actividad donde proyectar: sale en COMPARATIVOS POR SUBIR
                    in [Asegurado = a, Valor = p, Contratado = a <> 0, Estado = if cerrado then "Cerrado" else "Abierto",
                        Mostrar = cerrado or (pa > 0 and p >= Umbral and p >= UmbralPct * [Aprobado])]),
                Tabla = Table.ExpandRecordColumn(Final, "__R", {"Asegurado", "Valor", "Contratado", "Estado", "Mostrar"})
            in [Grupos = Table.Buffer(Tabla), Familia = Familia]
    ]
in
    Funciones
