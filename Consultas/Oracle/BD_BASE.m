// Motor de costos Oracle basado en el esquema común de control.
let
    Tol = 0.01,
    // ORACLE: llave de OC/contrato = texto en mayusculas sin espacios ("OC-56020"); sin digitos = sin OC.
    FnOCOra = (v as any) as text =>
        let
            s = if v = null then "" else (try Text.Trim(Text.From(v)) otherwise ""),
            t = Text.Select(Text.Upper(if s = null then "" else s), {"A".."Z", "0".."9", "-"})
        in if t = null or Text.Select(t, {"0".."9"}) = "" then "" else t,
    FnRemoveAccentsSymbols = F_Globales[FnRemoveAccentsSymbols],
    FnCleanContratista = F_Globales[FnCleanContratista],
    FnRemoveAccentMarks = F_Globales[FnRemoveAccentMarks],
    ToNumber0 = (v as any) as number =>
        let n = try Number.From(v) otherwise null
        in if n = null then 0 else n,

    // ============================================================
    // CONSTANTES DE COLUMNAS
    // ============================================================
    ColumnasOrden = {
        "Centro de Costos", "Codigo act", "Codigo ins", "Ins", "Actividad", "Capitulo", "Subcapitulo", "Tipo",
        "# OC / Contrato", "#ENTRADA", "#SALIDA", "Nombre Contratista", "Descripcion contrato", "# CC - Comparativo", "Clasificador",
        "Cantidad Proyectado", "VT Proyectado", "Cantidad Consumido", "VT Consumido",
        "Cantidad Comprado", "V/U Comprado", "VT Comprado",
        "Cantidad Contratado", "V/U Contratado", "VT Contratado",
        "Cantidad Presupuesto", "V/U Presupuesto", "VT Presupuesto",
        "Cant. aprobacion", "V/U aprobacion", "VR total aprobacion",
        "Valor Total ppto (CC)", "Cantidad Cortes", "VT Cortes", "Cantidad Cons Cols", "VT Cons Cols", "Valor descuento",
        "Cantidad_Calc", "V/U ppto (CC)", "Cantidad CC Cons", "V/U CC cons", "VT CC cons",
        "VR_Bruto_con_desc", "Estado", "Fecha_de_pago", "# Prov._(descue", "No_Prov",
        "Centros_de_costos", "Clasificador_Actividad", "Capitulo_Costo directo", "Capitulo_Centro_Costos",
        "NIT", "No_Factura", "Fecha_Factura"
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

    // 🔥 MODO CASCADA: Conexion directa a las consultas en memoria.
    T_Items_Raw = ITEMSINSUMOS,
    T_Items = if Table.HasColumns(T_Items_Raw, "Tipo") then T_Items_Raw else Table.AddColumn(T_Items_Raw, "Tipo", each "ITEMS", type text),

    T_Compras = COMPRAS,
    T_Contratos = CONTRATOS,
    T_Ppto = PPTO_BD,
    T_Comp = try COMPARATIVOS otherwise #table({"Tipo"}, {}),
    T_Aprob = try APROBACIONES_SP otherwise #table({"Tipo"}, {}),
    T_Prov = try PROVISIONES_SP otherwise #table({"Tipo"}, {}),
    T_Desc = try DESCUENTOS otherwise #table({"Tipo"}, {}),
    T_Disp = try DISPONIBLE otherwise #table({"Tipo"}, {}),

    Origen = Table.Combine({T_Items, T_Compras, T_Contratos, T_Ppto, T_Comp, T_Aprob, T_Prov, T_Desc, T_Disp}),

    // RED DE SEGURIDAD CRITICA: cualquier valor Error que venga de las fuentes (COMPRAS, CONTRATOS,
    // DESCUENTOS, COMPARATIVOS, etc) lo convertimos a null antes de procesar. Esto neutraliza
    // los miles de errores que Power Query rastrea (cada uno es costoso) y permite que el
    // resto del pipeline use sus rutas null-safe normales.
    OrigenLimpio = Table.ReplaceErrorValues(Origen,
        List.Transform(Table.ColumnNames(Origen), each {_, null})),

    ColumnasReordenadas = Table.SelectColumns(OrigenLimpio, ColumnasOrden, MissingField.Ignore),

    // Recorte TEMPRANO (solo La Arboleda): estas 14 columnas no se usan en NINGUN calculo
    // intermedio de todo el pipeline (verificado: 0 referencias [Campo] en BD.m), asi que
    // se quitan aqui mismo en vez de esperar al final. Esto reduce el ancho de tabla que
    // procesan TODOS los pasos siguientes (TransformColumns, ReplaceErrorValues, Table.Group,
    // NestedJoin), no solo la escritura final a la hoja.
    ColumnasReordenadas_Trim = Table.RemoveColumns(ColumnasReordenadas, {
        "V/U Comprado", "V/U Contratado", "V/U Presupuesto",
        "VT Cons Cols",
        "Estado", "Fecha_de_pago", "Clasificador_Actividad",
        "Capitulo_Costo directo", "Fecha_Factura"
    }, MissingField.Ignore),

    // try/otherwise en cada transformacion: si Text.From recibe algo raro (record, list, etc) no rompe
    LlavesLimpias = Table.TransformColumns(ColumnasReordenadas_Trim, {
        {"Centro de Costos",     each try (if _ = null then "" else Text.Upper(Text.Trim(Text.From(_)))) otherwise "", type text},
        {"Codigo act",           each try (if _ = null then "" else Text.Upper(Text.Trim(Text.From(_)))) otherwise "", type text},
        {"Ins",                  each try (if _ = null then "" else Text.Upper(Text.Trim(FnRemoveAccentMarks(_)))) otherwise "", type text},
        {"Actividad",            each try (if _ = null then null else Text.Upper(Text.Trim(FnRemoveAccentMarks(_)))) otherwise null, type text},
        {"Tipo",                 each try (if _ = null then "" else Text.Upper(Text.Trim(Text.From(_)))) otherwise "", type text},
        {"# OC / Contrato",      each try (if _ = null then null else Text.Trim(Text.From(_))) otherwise null, type text},
        {"Nombre Contratista",   each try FnCleanContratista(_) otherwise null, type text},
        {"Descripcion contrato", each try FnRemoveAccentsSymbols(if _ = null then null else Text.Trim(Text.From(_))) otherwise null, type text},
        // Comparativo en mayusculas (2026-11-03, regla del usuario): el mismo comparativo llegaba
        // con distinta capitalizacion desde descargas, aprobaciones y Det_CC y salia en dos renglones.
        {"# CC - Comparativo",   each try (if _ = null then null else Text.Upper(Text.Trim(Text.From(_)))) otherwise null, type text}
    }, null, MissingField.Ignore),

    // Buffer: FiltroTipoValido se usa 2 veces (ClasificadorRows y BaseClasificada) — sin buffer,
    // cada referencia puede forzar recalcular toda la cadena previa (Origen: Combine de 9 fuentes
    // + ReplaceErrorValues sobre 53 columnas, el paso mas caro conocido de BD).
    FiltroTipoValido = Table.Buffer(Table.SelectRows(LlavesLimpias, each [Tipo] <> null and [Tipo] <> "")),

    // 🚀 Lookup por Record para Clasificadores (O(1) por fila en vez de JOIN O(N))
    // Primero se filtran las filas CON clasificador y despues se deja una por llave:
    // al reves, Table.Distinct se quedaba con la primera fila de cada llave (casi
    // siempre ITEMS/PPTO, sin clasificador) y el de Det_CC se perdia.
    // CLASIFICADOR (2026-10-05, regla del usuario: "siempre manda aprobaciones").
    // Cada fila toma el primero que exista:
    //   1. APROBACIONES (filas CC CONSOLIDADO) por su comparativo (nombre completo
    //      normalizado: el numero solo se repite, ej. 002 topografia / 002 ensayos), o por el
    //      comparativo de su OC/contrato segun el puente comparativo<->OC de Det_CC.
    //   2. La fila de provision conserva el suyo, pero NO se le pasa a nadie (2026-11-03).
    //   3. Det_CC (respaldo; la columna Clasificador de Det_CC se retira de los libros).
    //   4. ASEGURADO DE SINCO (contratos y OC, sin entradas ni salidas; regla del usuario 2026-11-03):
    //      solo lo que venga de comparativos. Sin clasificador en su fila toma el mas frecuente
    //      de las filas de asegurado de su misma OC; si no hay, "zOtros". Nada de provisiones.
    //   5. Las demas filas: propagacion por CC|codigo act|insumo desde las filas ya clasificadas
    //      en 1-3, sin contar provisiones (ITEMS, PPTO, POR ADJUDICAR, entradas y salidas).
    //   6. En blanco.
    // 0. MAESTRO DE INSUMOS (2026-10-27, pedido del usuario): si el insumo esta en la tabla
    //    MaestroInsumos (hoja Comparativos) con clasificador, ese manda sobre 1-6 en TODAS las
    //    filas con ese insumo (SINCO, ppto, aprobaciones, Det_CC). Sin tabla: regla anterior.
    FnClaveMaestro = (v as any) as text =>
        let t = try Text.Upper(Text.Trim(FnRemoveAccentMarks(Text.From(v)))) otherwise null
        in if t = null then "" else Text.Combine(List.Select(Text.Split(t, " "), each _ <> ""), " "),
    // 2026-12-02 (clasificador v2): si CATALOGO_INSUMOS_CC tiene Estado y ya no tiene "Clasificador manual", las reglas
    // son sus filas MANUAL / MANUAL (heredado) (el catalogo ya migro las de MaestroInsumos). Si no, MaestroInsumos.
    CatalogoV2 = try Excel.CurrentWorkbook(){[Name = "CATALOGO_INSUMOS_CC"]}[Content] otherwise null,
    EsCatalogoV2 = CatalogoV2 <> null and Table.HasColumns(CatalogoV2, {"Ins", "Clasificador", "Estado"})
        and not Table.HasColumns(CatalogoV2, "Clasificador manual"),
    MaestroFilas = if EsCatalogoV2 then
            Table.SelectRows(Table.SelectColumns(CatalogoV2, {"Ins", "Clasificador", "Estado"}),
                each Text.StartsWith(FnClaveMaestro([Estado]), "MANUAL") and FnTieneTexto([Clasificador]) and FnClaveMaestro([Ins]) <> "")
        else try Table.SelectRows(
            Table.SelectColumns(Excel.CurrentWorkbook(){[Name = "MaestroInsumos"]}[Content], {"Ins", "Clasificador"}),
            each FnTieneTexto([Clasificador]) and FnClaveMaestro([Ins]) <> "")
        otherwise #table({"Ins", "Clasificador"}, {}),
    // 2026-11-18: BD muestra el Ins sin el codigo del articulo ("Z410300-0076 - ACERO (KG)" -> "ACERO (KG)") y el
    // maestro se llena desde ese nombre. La llave quita el codigo en los dos lados (sirve con o sin codigo) y,
    // si no aparece, se prueba sin la unidad final (el Ins de BD_BASE aun no trae la UM en todos los casos).
    FnSinCodigoArt = (v as any) as text =>
        let
            t = FnTextoODef(v),
            p = if Text.Contains(t, " - ") then Text.BeforeDelimiter(t, " - ") else "",
            s = Text.Split(p, "-"),
            esArt = List.Count(s) = 2 and Text.Length(s{0}) > 0 and Text.Length(s{1}) > 0
                and Text.Select(s{1}, {"0".."9"}) = s{1} and not Text.Contains(s{0}, " ")
        in if esArt then Text.AfterDelimiter(t, " - ") else t,
    FnSinUM = (t as text) as text =>
        if Text.EndsWith(t, ")") and Text.Contains(t, " (") then Text.Trim(Text.BeforeDelimiter(t, " (", {0, RelativePosition.FromEnd})) else t,
    MaestroLimpio = Table.TransformColumns(MaestroFilas, {{"Clasificador", each Text.Trim(Text.From(_)), type text}}),
    ClasifMaestroIns = FnMapaModa(MaestroLimpio, each FnClaveMaestro(FnSinCodigoArt([Ins])), "Clasificador"),
    ClasifMaestroSinUM = FnMapaModa(MaestroLimpio, each FnClaveMaestro(FnSinUM(FnSinCodigoArt([Ins]))), "Clasificador"),
    FnMaestro = (ins as any) as nullable text =>
        let n = FnSinCodigoArt(ins), m = FnBuscar(ClasifMaestroIns, FnClaveMaestro(n))
        in if m <> null then m else FnBuscar(ClasifMaestroSinUM, FnClaveMaestro(FnSinUM(n))),
    FnBuscar = (rec as record, key as nullable text) as any =>
        if key = null or key = "" then null else Record.FieldOrDefault(rec, key, null),
    FnTieneTexto = (v as any) as logical =>
        let t = try Text.Trim(Text.From(v)) otherwise null in t <> null and t <> "",
    FnOCKeyValida = (v as any) as nullable text =>
        let k = CleanOCKey(v)
        in if k = null or Text.Select(k, {"0".."9"}) = "" or Text.Remove(k, {"0"}) = "" then null else k,
    // Sin insumo no hay llave (provisiones y compras sueltas): evita que "CC||" clasifique filas ajenas
    FnClaveIns = (r as record) as nullable text =>
        if r[Ins] = "" then null else r[Centro de Costos] & "|" & r[Codigo act] & "|" & r[Ins],
    FnClaveComp = (r as record) as text => FnTextoODef(r[#"# CC - Comparativo"]),
    FiltroConClasif = if Table.HasColumns(FiltroTipoValido, "Clasificador") then FiltroTipoValido else Table.AddColumn(FiltroTipoValido, "Clasificador", each null),
    // Mapa clave -> valor solo para las claves con UN unico valor distinto: una OC puede
    // incluir varios comparativos (o clasificadores) y no se debe repartir uno de ellos a todo.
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
    ClasifAprobComp = FnMapaModa(FnFilasClasif("CC CONSOLIDADO"), FnClaveComp, "Clasificador"),
    ClasifDetComp   = FnMapaModa(FnFilasClasif("CC"), FnClaveComp, "Clasificador"),
    ClasifDetOCIns  = FnMapaModa(FnFilasClasif("CC"), FnClaveOCIns, "Clasificador"),
    ClasifDetOC     = FnMapaUnico(FnFilasClasif("CC"), FnClaveOC, "Clasificador"),
    // Puente Det_CC: OC + insumo -> comparativo (exacto); OC sola solo si tiene un unico comparativo
    FilasPuente = Table.SelectRows(FiltroTipoValido, each [Tipo] = "CC" and FnTextoODef([#"# CC - Comparativo"]) <> ""),
    CompPorOCIns = FnMapaModa(FilasPuente, FnClaveOCIns, "# CC - Comparativo"),
    CompPorOC    = FnMapaUnico(FilasPuente, FnClaveOC, "# CC - Comparativo"),
    Etapa0 = Table.AddColumn(FiltroConClasif, "__ClasifComp", each
        let
            comp = FnClaveComp(_),
            ocK = FnOCKeyValida([#"# OC / Contrato"]),
            ocIns = FnClaveOCIns(_),
            compOCIns = FnBuscar(CompPorOCIns, ocIns),
            compOC = FnTextoODef(if compOCIns <> null then compOCIns else FnBuscar(CompPorOC, ocK)),
            propio = if FnTieneTexto([Clasificador]) then Text.Trim(Text.From([Clasificador])) else null,
            // Las filas de aprobaciones conservan el de su linea (17 de 1.070 comparativos
            // tienen lineas con clasificadores distintos); las demas toman el mayoritario
            a0 = if [Tipo] = "CC CONSOLIDADO" then propio else null,
            a1 = if a0 <> null then a0 else FnBuscar(ClasifAprobComp, comp),
            a2 = if a1 <> null then a1 else FnBuscar(ClasifAprobComp, compOC),
            p1 = if a2 <> null then a2 else if [Tipo] = "PROVISIONES" then propio else null,
            d1 = if p1 <> null then p1 else FnBuscar(ClasifDetComp, comp),
            d2 = if d1 <> null then d1 else FnBuscar(ClasifDetOCIns, ocIns),
            d3 = if d2 <> null then d2 else FnBuscar(ClasifDetOC, ocK)
        in d3, type text),
    Etapa1 = Table.AddColumn(Etapa0, "__ClasifFinal", each
        let m0 = FnMaestro([Ins])
        in if List.Contains({"CC CONSOLIDADO", "PROVISIONES"}, [Tipo]) then (if FnTieneTexto([Clasificador]) then Text.Trim(Text.From([Clasificador])) else "zOtros")
           else if List.Contains({"CC", "ADJUDICADO"}, [Tipo]) then
               (let a = FnBuscar(ClasifAprobComp, FnClaveComp(_)) in if a <> null then a else "zOtros")
           else if m0 <> null then m0 else [__ClasifComp], type text),
    FnEsAsegurado = (r as record) as logical =>
        r[Tipo] = "CONTRATO" or (r[Tipo] = "COMPRAS" and not FnTieneTexto(r[#"#ENTRADA"]) and not FnTieneTexto(r[#"#SALIDA"])),
    // La OC hereda solo de comparativos (__ClasifComp): un insumo del maestro no clasifica el resto de la OC
    ClasifAsegOC = FnMapaModa(Table.SelectRows(Etapa1, each [__ClasifComp] <> null and FnEsAsegurado(_)), FnClaveOC, "__ClasifComp"),
    ClasifPorIns = FnMapaModa(Table.SelectRows(Etapa1, each [__ClasifFinal] <> null and [Tipo] <> "PROVISIONES"), FnClaveIns, "__ClasifFinal"),
    BaseClasificada0 = Table.AddColumn(Etapa1, "__Clasif2", each
        if [__ClasifFinal] <> null then [__ClasifFinal]
        else if FnEsAsegurado(_) then
            (let oc = FnBuscar(ClasifAsegOC, FnClaveOC(_)) in if oc <> null then oc else "zOtros")
        else FnBuscar(ClasifPorIns, FnClaveIns(_)), type text),
    BaseClasificada = Table.RenameColumns(
        Table.RemoveColumns(BaseClasificada0, {"Clasificador", "__ClasifComp", "__ClasifFinal"}), {{"__Clasif2", "Clasificador"}}),

    // CONTRATISTAS (2026-10-05): el nombre maestro es el de SINCO (filas CONTRATO/COMPRAS).
    // Cada fila toma, en cascada: (1) el nombre SINCO de su OC/contrato, (2) el de la OC
    // de su comparativo en Det_CC, (3) el nombre SINCO con la misma clave normalizada
    // (sin tildes, puntuacion, espacios ni SAS/SA/LTDA/SCA/CIA/Y), (4) su propio nombre.
    // Al final se aplica la tabla manual ALIAS_CONTRATISTAS (Nombre fuente -> Nombre
    // unificado) si existe en el libro. Antes se unificaba por insumo y se pisaban
    // proveedores distintos del mismo insumo.
    SufijosSociales = {"SAS", "SA", "SCA", "LTDA", "LIMITADA", "CIA", "Y", "EU", "SENC", "ZOMAC", "BIC", "SUCURSAL"},
    FnClaveNombre = (v as any) as nullable text =>
        let
            t = FnTextoODef(v),
            t1 = Text.Replace(Text.Replace(Text.Upper(FnRemoveAccentMarks(t)), ".", ""), "&", "Y"),
            partes = List.Select(Text.SplitAny(t1, " ,;:-_/\()'""#" & "#(tab)"), each _ <> "" and not List.Contains(SufijosSociales, _)),
            k = Text.Select(Text.Combine(partes, ""), {"A".."Z", "0".."9"})
        in if k = "" then null else k,
    // Oracle (2026-12-04): las salidas de almacen llevan "(sin contratista Oracle)" porque Oracle no dice quien recibe.
    // Esa etiqueta no cuenta para el nombre de la OC (antes ganaba la moda y pisaba al proveedor, p. ej. HOLCIM)
    // y las filas que la traen la conservan (Contratista almacen de las salidas).
    FnEsSinContratista = (v as any) as logical => Text.StartsWith(Text.Upper(FnTextoODef(v)), "(SIN CONTRATISTA"),
    FilasSinco = Table.SelectRows(FiltroTipoValido, each ([Tipo] = "CONTRATO" or [Tipo] = "COMPRAS") and FnTieneTexto([Nombre Contratista])
        and not FnEsSinContratista([Nombre Contratista])),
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
                n1 = if FnEsSinContratista(propio) then propio else FnBuscar(NombrePorOC, FnOCKeyValida([#"# OC / Contrato"])),
                n2 = if n1 <> null then n1 else FnBuscar(NombrePorOC, FnBuscar(OCPorComp, FnTextoODef([#"# CC - Comparativo"]))),
                n3 = if n2 <> null then n2 else FnBuscar(NombrePorClave, FnClaveNombre(propio)),
                cand = if n3 <> null then n3 else propio,
                a1 = FnBuscar(AliasMapa, FnClaveNombre(cand)),
                a2 = if a1 <> null then a1 else FnBuscar(AliasMapa, FnClaveNombre(propio))
            in if a2 <> null then FnCleanContratista(a2) else cand, type text),
    BaseClasificadaFinal2 = Table.RenameColumns(
        Table.RemoveColumns(BaseClasificadaFinal, {"Nombre Contratista"}), {{"__NombreFinal", "Nombre Contratista"}}),

    // El "otherwise 0" del try ya cubre el caso null; no necesitamos doble guarda
    NumerosSeguros = Table.TransformColumns(BaseClasificadaFinal2,List.Transform(NumCols, each {_, ToNumber0, type number}), null, MissingField.Ignore),

    // try/otherwise 0 aqui porque NumerosSeguros puede dejar errores de conversion si la celda
    // fuente traia un valor no numerico que Number.From no pudo convertir
    AddCantAseg = Table.AddColumn(NumerosSeguros, "Cantidad asegurada",
        each ToNumber0([Cantidad Contratado]) + ToNumber0([Cantidad Comprado]), type number),
    AddVTAseg = Table.AddColumn(AddCantAseg, "VT Asegurada",
        each ToNumber0([VT Contratado]) + ToNumber0([VT Comprado]), type number),
    AddVUAseg = Table.Buffer(Table.AddColumn(AddVTAseg, "V/U asegurada",
        each let qa = ToNumber0([Cantidad asegurada]), vt = ToNumber0([VT Asegurada])
            in if qa <> 0 then vt / qa else 0, type number)),

    // List.Transform con try protege List.Sum de valores Error en celdas individuales
    AgrupadoResumen = Table.Group(AddVUAseg, {"Centro de Costos", "Codigo act", "Ins"}, {
        {"vtProj", each List.Sum(List.Transform([VT Proyectado],       each ToNumber0(_))), type number},
        {"vtCons", each List.Sum(List.Transform([VT Consumido],        each ToNumber0(_))), type number},
        {"vtAseg", each List.Sum(List.Transform([VT Asegurada],        each ToNumber0(_))), type number},
        {"vtAprb", each List.Sum(List.Transform([VR total aprobacion], each ToNumber0(_))), type number}
    }),

    // 🔥 EL MOTOR DE ESCENARIOS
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

    // 🛡️ LeftOuter + coalesce de banderas a false: defensivo si AgrupadoResumen perdiera alguna llave
    CruceConBase = Table.NestedJoin(AddVUAseg, {"Centro de Costos", "Codigo act", "Ins"}, BanderasBuffer, {"Centro de Costos", "Codigo act", "Ins"}, "B", JoinKind.LeftOuter),
    BaseConBanderas = Table.ExpandTableColumn(CruceConBase, "B", ColsBanderas),
    BaseConBanderasSafe = Table.ReplaceValue(BaseConBanderas, null, false, Replacer.ReplaceValue, ColsBanderas),

    // REGLA SIMPLE (2026-09-02, definida por el usuario): la Proyeccion Colsubsidio es
    // lo asegurado (contratos + ordenes de compra) mas el presupuesto de lo que FALTA
    // por adjudicar. "Falta" = la actividad NO tiene nada asegurado todavia: si la
    // actividad ya tiene contratos/OC (asegurado > 0), su fila POR ADJUDICAR proyecta 0
    // (evita el doble conteo ppto + asegurado en items ya adjudicados). Sin escenarios:
    // el "motor" de banderas quedo sin uso (M es perezoso, no se evalua) y puede
    // retirarse en una limpieza futura.
    AsegPorActividad = Table.Buffer(Table.Group(
        Table.SelectRows(AddVUAseg, each [Tipo] = "CONTRATO" or [Tipo] = "COMPRAS"),
        {"Centro de Costos", "Codigo act"},
        {{"vtAsegAct", each List.Sum(List.Transform([VT Asegurada], each ToNumber0(_))), type number}})),
    ConAsegActividad = Table.ExpandTableColumn(
        Table.NestedJoin(AddVUAseg, {"Centro de Costos", "Codigo act"}, AsegPorActividad, {"Centro de Costos", "Codigo act"}, "__AA", JoinKind.LeftOuter),
        "__AA", {"vtAsegAct"}),
    // Comparativos YA contratados: su # OC / Contrato (tabla Det_CC, filas Tipo CC)
    // tiene valor asegurado en SINCO (filas CONTRATO/COMPRAS con esa OC).
    FnOCKey = (v as any) as text => let k = CleanOCKey(v) in if k = null then "" else k,
    OCsAseguradas = List.Buffer(List.Distinct(List.Transform(
        Table.SelectRows(AddVUAseg, each ([Tipo] = "CONTRATO" or [Tipo] = "COMPRAS") and ToNumber0([VT Asegurada]) <> 0)[#"# OC / Contrato"],
        FnOCKey))),
    ComparativosContratados = List.Buffer(List.Distinct(List.Transform(
        Table.SelectRows(AddVUAseg, each [Tipo] = "CC" and List.Contains(OCsAseguradas, FnOCKey([#"# OC / Contrato"])) and FnOCKey([#"# OC / Contrato"]) <> "")[#"# CC - Comparativo"],
        FnTextoODef))),
    // PROYECTADO SINCO EN 0 (2026-10-05, regla del usuario): si el insumo tiene ppto > 0
    // pero su proyectado en el seguimiento de SINCO (filas ITEMS, VT Proyectado) es 0,
    // POR ADJUDICAR y ADJUDICADO proyectan 0. Llave CC|codigo act|insumo; si el insumo no
    // esta en el seguimiento (ADJUDICADO con el nombre del archivo de descargas), se mira
    // la actividad completa (CC|codigo act). Sin fila ITEMS no se aplica.
    FnSumaPor = (tipo as text, valorCol as text, claveFn as function) as record =>
        let
            filas = Table.SelectRows(AddVUAseg, each [Tipo] = tipo),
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
    // ORACLE: regla del usuario para Oracle = TODO el asegurado + saldo real POR ADJUDICAR (DISPONIBLE ya
    // descuenta lo descargado; un contrato parcial no elimina el saldo).
    // 2026-11-18 (regla del usuario): se descargan etapas completas antes de contratarlas, asi que
    //  - ADJUDICADO proyecta el saldo de su comparativo = max(0, descargado - asegurado de las OC/contratos
    //    del comparativo), repartido entre sus filas en proporcion a su valor.
    //  - En una actividad SIN descargas, POR ADJUDICAR proyecta max(0, por adjudicar - asegurado de la
    //    actividad), repartido igual (evita sumar dos veces lo contratado sin comparativo).
    // Se aplica aqui (no al final) para que los adicionales y las columnas que salen despues la usen.
    FnClaveCompP = (r as record) as text => FnTextoODef(r[#"# CC - Comparativo"]),
    FilasAdj = Table.SelectRows(AddVUAseg, each [Tipo] = "ADJUDICADO"),
    DescPorComp = Table.Group(Table.AddColumn(FilasAdj, "__C", FnClaveCompP, type text), {"__C"},
        {{"__D", each List.Sum(List.Transform([#"Valor Total ppto (CC)"], ToNumber0)), type number}}),
    AsegPorOC = Table.Group(Table.AddColumn(Table.SelectRows(AddVUAseg, each [Tipo] = "CONTRATO" or [Tipo] = "COMPRAS"),
            "__O", each FnOCKey([#"# OC / Contrato"]), type text), {"__O"},
        {{"__A", each List.Sum(List.Transform([VT Asegurada], ToNumber0)), type number}}),
    MapaAsegOC = Record.FromList(AsegPorOC[__A], AsegPorOC[__O]),
    OCsDeComp = Table.Group(Table.Distinct(Table.SelectColumns(Table.AddColumn(Table.AddColumn(
            Table.SelectRows(AddVUAseg, each [Tipo] = "CC"), "__C", FnClaveCompP, type text),
            "__O", each FnOCKey([#"# OC / Contrato"]), type text), {"__C", "__O"})), {"__C"},
        {{"__A", each List.Sum(List.Transform(List.Select([__O], each _ <> ""), (o) => ToNumber0(Record.FieldOrDefault(MapaAsegOC, o, 0)))), type number}}),
    MapaAsegComp = Record.FromList(OCsDeComp[__A], OCsDeComp[__C]),
    MapaFactorComp = Record.FromList(
        List.Transform(Table.ToRecords(DescPorComp), (r) =>
            if r[__D] <= 0 then 0 else List.Max({0, r[__D] - ToNumber0(Record.FieldOrDefault(MapaAsegComp, r[__C], 0))}) / r[__D]),
        DescPorComp[__C]),
    ActConDescarga = List.Buffer(List.Distinct(List.RemoveNulls(List.Transform(Table.ToRecords(FilasAdj), FnClaveAct)))),
    // REGLA A (2026-12-02, decision del usuario: igual a SINCO, reemplaza la del 18/11 para estos insumos): insumo con
    // asegurado propio (contrato/OC) que no tiene filas CC ni ADJUDICADO (nunca paso por comparativo ni descarga)
    // proyecta max(ppto, asegurado): sus filas POR ADJUDICAR llevan max(0, ppto - asegurado del insumo), repartido
    // en proporcion a su valor. ppto = filas PPTO (presupuesto inicial = V2 desde 2026-12-02).
    // Llave del insumo: CC|codigo act|nombre sin codigo de articulo ni unidad (el Ins de BD_BASE trae o no el codigo).
    FnClaveInsA = (r as record) as nullable text =>
        let n = FnClaveMaestro(FnSinUM(FnSinCodigoArt(r[Ins])))
        in if n = "" or r[Codigo act] = null or r[Codigo act] = "" then null else r[Centro de Costos] & "|" & r[Codigo act] & "|" & n,
    InsConCompA = let l = List.Distinct(List.RemoveNulls(List.Transform(
            Table.ToRecords(Table.SelectRows(AddVUAseg, each [Tipo] = "CC" or [Tipo] = "ADJUDICADO")), FnClaveInsA)))
        in Record.FromList(List.Repeat({true}, List.Count(l)), l),
    AsegInsA = FnSumaPor("CONTRATO", "VT Asegurada", FnClaveInsA),
    AsegInsA2 = FnSumaPor("COMPRAS", "VT Asegurada", FnClaveInsA),
    FnAsegInsA = (k as nullable text) as number => ToNumber0(FnBuscar(AsegInsA, k)) + ToNumber0(FnBuscar(AsegInsA2, k)),
    PptoInsA = FnSumaPor("PPTO", "VT Presupuesto", FnClaveInsA),
    PorAdjInsA = FnSumaPor("POR ADJUDICAR", "Valor Total ppto (CC)", FnClaveInsA),
    FnEsReglaA = (k as nullable text) as logical =>
        k <> null and FnAsegInsA(k) > 0 and not Record.HasFields(InsConCompA, k) and ToNumber0(FnBuscar(PorAdjInsA, k)) > 0,
    // Lo que la regla A ya cubre no cuenta en la regla del 18/11 de su actividad (ni su por adjudicar ni su asegurado)
    ClavesReglaA = List.Buffer(List.Select(Record.FieldNames(PorAdjInsA), FnEsReglaA)),
    FnActDeClave = (k as text) as text => Text.BeforeDelimiter(k, "|", {0, RelativePosition.FromEnd}),
    ReglaAPorAct = let t = Table.FromRecords(List.Transform(ClavesReglaA, (k) =>
                [A = FnActDeClave(k), PA = ToNumber0(FnBuscar(PorAdjInsA, k)), AS = FnAsegInsA(k)]), type table [A = text, PA = number, AS = number]),
            g = Table.Group(t, {"A"}, {{"R", each [PA = List.Sum([PA]), AS = List.Sum([AS])], type record}})
        in Record.FromList(g[R], g[A]),
    FnProyReglaA = (r as record) as nullable number =>
        let k = FnClaveInsA(r)
        in if not FnEsReglaA(k) then null
           else let p = ToNumber0(FnBuscar(PptoInsA, k)), a = FnAsegInsA(k), tot = ToNumber0(FnBuscar(PorAdjInsA, k))
                in if tot = 0 then 0 else List.Max({0, p - a}) * ToNumber0(r[#"Valor Total ppto (CC)"]) / tot,
    PorAdjAct = FnSumaPor("POR ADJUDICAR", "Valor Total ppto (CC)", FnClaveAct),
    FnFactorPorAdj = (r as record) as number =>
        let
            k = FnClaveAct(r),
            ra = if k = null then null else FnBuscar(ReglaAPorAct, k),
            pa = if k = null then null else ToNumber0(FnBuscar(PorAdjAct, k)) - (if ra = null then 0 else ra[PA]),
            aseg = ToNumber0(r[vtAsegAct]) - (if ra = null then 0 else ra[AS])
        in if k = null or List.Contains(ActConDescarga, k) or pa = null or pa <= 0 then 1
           else List.Max({0, pa - aseg}) / pa,
    AplicarProyeccion = Table.AddColumn(ConAsegActividad, "VT Proyectado Colsubsidio", each
        if [Tipo] = "CONTRATO" or [Tipo] = "COMPRAS" then (if ToNumber0([VT Asegurada]) <> 0 then [VT Asegurada] else null)
        else if [Tipo] = "POR ADJUDICAR" then
            (let ra = FnProyReglaA(_) in if ra <> null then ra else ToNumber0([#"Valor Total ppto (CC)"]) * FnFactorPorAdj(_))
        else if [Tipo] = "ADJUDICADO" then
            ToNumber0([#"Valor Total ppto (CC)"]) * ToNumber0(Record.FieldOrDefault(MapaFactorComp, FnClaveCompP(_), 0))
        else null,
    type number),
    AplicarProyeccionTurpial = Table.AddColumn(ConAsegActividad, "VT Proyectado Colsubsidio", each
        if [Tipo] = "POR ADJUDICAR" then (if ToNumber0([vtAsegAct]) > 0 or FnSincoEnCero(_) then 0 else [#"Valor Total ppto (CC)"])
        // ADJUDICADO = descargado. Proyecta su valor SOLO mientras el comparativo no
        // tenga contrato/OC en SINCO (ej. pintura: comparativo aprobado, contrato sin
        // montar). Si el comparativo ya esta contratado, lo que no quedo en el contrato
        // no se va a gastar: proyecta 0 (regla del usuario: asegurado + por adjudicar).
        // Tambien 0 si la actividad ya tiene asegurado por otro contrato.
        else if [Tipo] = "ADJUDICADO" then
            (if List.Contains(ComparativosContratados, FnTextoODef([#"# CC - Comparativo"])) then 0
             else if ToNumber0([vtAsegAct]) > 0 then 0
             else if FnSincoEnCero(_) then 0
             else [#"Valor Total ppto (CC)"])
        else if [Tipo] = "CONTRATO" or [Tipo] = "COMPRAS" then (if [VT Asegurada] <> 0 then [VT Asegurada] else null)
        else null,
    type number),

    FinalClean = Table.RemoveColumns(AplicarProyeccion, ColsBanderas & {"vtAsegAct"}, MissingField.Ignore),
    FinalSinErrores = Table.ReplaceErrorValues(FinalClean, List.Transform(Table.ColumnNames(FinalClean), each {_, null})),

    // Campo para tablas dinamicas: relaciona No_Prov solo por OC normalizada.
    // No replica por centro de costos porque eso infla las sumas.
    CleanKeyText = (v as any) as nullable text =>
        let t = try Text.Upper(Text.Trim(Text.From(v))) otherwise null
        in if t = null or t = "" then null else t,
    CleanOCKey = (v as any) as nullable text =>
        let
            t = CleanKeyText(v),
            k = FnOCOra(v) // ORACLE (original: solo digitos)
        in
            if k <> "" then k else t,

    RelKeys1 = Table.AddColumn(FinalSinErrores, "__OC_Key", each CleanOCKey([#"# OC / Contrato"]), type text),
    // Buffer: RelKeys se usa 2 veces (ProvisionesPorOC y CruceNoProvOC) — mismo patron que
    // FiltroTipoValido arriba.
    RelKeys = Table.Buffer(Table.AddColumn(RelKeys1, "__NoProv_Key", each CleanKeyText([No_Prov]), type text)),

    ProvisionesPorOC = Table.Buffer(Table.Group(
        Table.SelectRows(RelKeys, each [__OC_Key] <> null and [__NoProv_Key] <> null),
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

    // ============================================================
    // RECORTE DE COLUMNAS (SOLO LA ARBOLEDA): las 5 tablas dinamicas de
    // este libro especificamente solo usan 31 de las 55 columnas de BD.
    // Escribir menos columnas a la hoja reduce proporcionalmente el costo
    // de escritura de celdas + reconstruccion de pivotCache (el cuello de
    // botella dominante para este proyecto, el mas grande de todos).
    // Lista confirmada y ajustada por el usuario el 2026-08-06.
    // OJO: este recorte es especifico de La Arboleda - NO aplicar el mismo
    // archivo a otros proyectos sin revisar que sus dinamicas usen las
    // mismas columnas.
    // ============================================================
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
        // Agregadas 2026-08-27: las calcula AddCantAseg/AddVUAseg mas arriba pero se
        // perdian aqui en el recorte final. Las necesita SINCO.m (Bosque de Turpial)
        // para armar Cantidad/V.U. asegurada = Cantidad y VT Contratado + Comprado.
        "Cantidad asegurada", "V/U asegurada",
        // Agregadas 2026-09-21: presupuesto descargado por comparativo (filas
        // ADJUDICADO/POR ADJUDICAR de DISPONIBLE), para comparar ppto vs aprobado
        // en la dinamica de comparativos.
        "Cantidad ppto (CC)", "V/U ppto (CC)",
        // Vuelve 2026-09-21 a pedido del usuario (se calcula en BaseClasificada desde Det_CC).
        "Clasificador"
    },
    // ============================================================
    // RELLENO DE SUBCAPITULO (2026-09-04): muchas filas (COMPRAS, CONTRATO, CC,
    // CC CONSOLIDADO) llegan sin Subcapitulo aunque su actividad SI lo tiene en
    // el ppto/seguimiento. Reglas, en orden:
    //   1. Si ya tiene Subcapitulo, se respeta.
    //   2. Capitulo o Actividad con "SAN AGUSTIN" -> URBANISMO SAN AGUSTIN
    //      (regla del usuario: el capitulo 31 es urbanismo san agustin).
    //   3. Propagacion por (Centro de Costos + codigo de actividad): el codigo
    //      sale de la columna "Codigo act" o, si viene vacia (filas CC de
    //      aprobaciones), se parsea del prefijo numerico del nombre ("1.01-...").
    //   4. El nombre de la actividad termina con un subcapitulo ya conocido del
    //      proyecto ("2.21-BASE GRANULAR URBANISMO INTERIOR (M3)").
    // Filas sin actividad (COMPRAS sueltas, CC CONSOLIDADO, PROVISIONES) no se
    // pueden clasificar y quedan en blanco.
    // ============================================================
    // OJO: Text.From(null) devuelve null (NO error), asi que el try no lo captura
    // y null = "" es false en M — hay que chequear null explicitamente.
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

    // Subcapitulos conocidos del proyecto (por CC), con su forma normalizada,
    // ordenados del mas largo al mas corto para que gane la coincidencia mayor.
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
    RellenoJoin2 = Table.ExpandTableColumn(
        Table.NestedJoin(RellenoJoin1, {"Centro de Costos"}, SubcapConocidos, {"Centro de Costos"}, "__SC", JoinKind.LeftOuter),
        "__SC", {"__ListaSubcaps"}),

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
                sinUM = if Text.EndsWith(actTxt, ")") and Text.Contains(actTxt, "(")
                        then Text.Trim(Text.BeforeDelimiter(actTxt, "(", {0, RelativePosition.FromEnd}))
                        else actTxt,
                sinUMN = FnNormSubcap(sinUM),
                lista = if [__ListaSubcaps] = null then {} else [__ListaSubcaps],
                cand = List.First(List.Select(lista, each [Norm] <> "" and Text.EndsWith(sinUMN, [Norm])), null)
              in if cand <> null then cand[Orig] else null,
        type text),

    RellenoFinal = Table.RenameColumns(
        Table.RemoveColumns(RellenoCalc, {"Subcapitulo", "subcapAct", "__CodKey", "__ListaSubcaps"}, MissingField.Ignore),
        {{"__SubcapFill", "Subcapitulo"}}),

    // ============================================================
    // NOMBRE UNICO POR ACTIVIDAD (2026-09-21): la misma actividad llegaba con
    // textos distintos segun la fuente (Det_CC con " - TORRES", ppto sin el, etc.)
    // y salia duplicada en las dinamicas. Cada fila toma el nombre OFICIAL del
    // presupuesto (filas PPTO/ITEMS) de su Centro de Costos + codigo de actividad.
    // Solo se aplica cuando ese codigo tiene UN unico nombre en el ppto; si tiene
    // varios (el mismo codigo en distintos subcapitulos), se deja cada fila como viene.
    // ============================================================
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
    // ============================================================
    // AJUSTES TURPIAL (2026-10-27, pedido de Juan):
    // 1. Clasificador vacio -> el mas frecuente de su OC/contrato (mismo calculo que TD3_OC:
    //    las filas con esa OC sin provisiones ni vacios) y si la OC no tiene, "zOtros".
    // 2. Comparativo vacio -> "SIN CUADRO COMPARATIVO".
    // 3. ADICIONALES (tabla de la hoja Comparativos): una fila por adicional, Tipo "ADICIONAL",
    //    capitulo "<ultimo capitulo del CC + 1>-ADICIONALES"; su valor va SOLO a
    //    VT Proyectado Colsubsidio y a la columna nueva "VT Adicionales".
    // ============================================================
    FnOCDig = FnOCOra, // ORACLE (original: solo digitos)
    BaseAjustes = Table.Buffer(Table.AddColumn(RellenoConPpto, "__OCd", each FnOCDig([#"# OC / Contrato"]), type text)),
    ModaClasifOC = Table.SelectRows(Table.Group(Table.SelectRows(BaseAjustes, each [__OCd] <> "" and [Tipo] <> "PROVISIONES"), {"__OCd"},
        {{"Value", each let x = List.Select(List.Transform([Clasificador], FnTextoODef), each _ <> "")
            in if List.IsEmpty(x) then null else List.Mode(x), type nullable text}}), each [Value] <> null),
    MapaClasifOC = Record.FromTable(Table.RenameColumns(ModaClasifOC, {{"__OCd", "Name"}})),
    ClasifCompleto0 = Table.AddColumn(BaseAjustes, "__Clasif3", each
        if FnTextoODef([Clasificador]) <> "" then [Clasificador]
        else Record.FieldOrDefault(MapaClasifOC, [__OCd], "zOtros"), type text),
    ClasifCompleto = Table.TransformColumns(
        Table.RenameColumns(Table.RemoveColumns(ClasifCompleto0, {"Clasificador", "__OCd"}), {{"__Clasif3", "Clasificador"}}),
        {{"# CC - Comparativo", each if FnTextoODef(_) = "" then "SIN CUADRO COMPARATIVO" else _, type text}},
        null, MissingField.Ignore),
    AdicTabla = try Excel.CurrentWorkbook(){[Name = "ADICIONALES"]}[Content] otherwise #table({"Centro de Costos"}, {}),
    AdicValidas = Table.SelectRows(Table.AddColumn(Table.AddColumn(AdicTabla, "__Cod", each
            FnTextoODef(Text.BeforeDelimiter(FnTextoODef(Record.FieldOrDefault(_, "Centro de Costos", null)), "-")), type text),
            "__Valor", each try Number.From(Record.FieldOrDefault(_, "Valor", null)) otherwise null, type nullable number),
        each [__Cod] <> "" and [__Valor] <> null and [__Valor] <> 0),
    // Centro de costos tal como viene en BD y ultimo capitulo numerado de cada uno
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
        Ins = "ADICIONAL",
        Actividad = FnTextoODef(Record.FieldOrDefault(r, "Descripci#(00F3)n", null)),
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
    ConAdicionales = Table.Combine({ClasifCompleto, AdicFilas}),

    // ============================================================
    // DESPERDICIOS EN LA BD (2026-11-02, pedido del usuario): TD_DESPERDICIOS se alimenta de aqui.
    //   - Cant. entradas / Cant. salidas: cantidades de almacen de las filas COMPRAS.
    //   - Filas Tipo TEORICO: memorias de concreto, acero y mamposteria, con el Ins normalizado igual que
    //     LlavesLimpias para que caigan en el mismo renglon que las salidas. Solo llenan columnas nuevas:
    //     Cantidad Proyectado y VT Asegurada quedan vacias (cuadre de Comparativos y consulta SINCO no las ven).
    //     En los segmentadores Tipo de las dinamicas sobre esta tabla, TEORICO va desmarcado (como ADICIONAL).
    //   Clasificador del teorico: MaestroInsumos; si no, mamposteria = el del mismo Ins en salidas; concreto
    //   y acero = el material. Si falla una memoria la BD sigue y el teorico sale vacio (se nota en la dinamica).
    // ============================================================
    FnNumONull = (v as any) as nullable number => try Number.From(v) otherwise null,
    ConAlmacen = Table.AddColumn(Table.AddColumn(ConAdicionales, "Cant. entradas", each
            if [Tipo] = "COMPRAS" and FnTieneTexto([#"#ENTRADA"]) then FnNumONull([Cantidad Cortes]) else null, type nullable number),
        "Cant. salidas", each
            if [Tipo] = "COMPRAS" and FnTieneTexto([#"#SALIDA"]) then FnNumONull([Cantidad Cons Cols]) else null, type nullable number),
    TeoVacio = #table({"Material", "Tipologia", "Centro de Costos", "TipoElemento", "Piso", "Ins", "CantTotal"}, {}),
    TeoConcreto = try Table.Buffer(TEORICO_TODO) otherwise TeoVacio,
    TeoMamposteria = try Table.Buffer(TEORICO_MAMPOSTERIA) otherwise TeoVacio,
    TeoRepartido = Table.Combine({TeoConcreto, TeoMamposteria}),
    TeoConNombre = if Value.Is(FX_INSUMO_CC, type function) then
        Table.AddColumn(TeoRepartido, "__InsCC", each FX_INSUMO_CC([Centro de Costos], [Ins]), type text)
        else error "No se pudieron validar las equivalencias de insumos Oracle.",
    TeoResuelto = Table.RenameColumns(Table.RemoveColumns(TeoConNombre, {"Ins"}), {{"__InsCC", "Ins"}}),
    TeoNormal = Table.SelectRows(Table.TransformColumns(TeoResuelto, {
        {"Material", FnTextoODef, type text}, {"Tipologia", FnTextoODef, type text},
        {"Centro de Costos", each Text.Upper(FnTextoODef(_)), type text},
        {"TipoElemento", FnTextoODef, type text}, {"Piso", FnTextoODef, type text},
        {"Ins", each try Text.Upper(FnTextoODef(FnRemoveAccentMarks(_))) otherwise "", type text}}), each [Ins] <> ""),
    ClasifSalidas = FnMapaModa(
        Table.SelectRows(ClasifCompleto, each FnTieneTexto([#"#SALIDA"]) and FnTieneTexto([Clasificador]) and [Clasificador] <> "zOtros"),
        each FnClaveMaestro([Ins]), "Clasificador"),
    TeoFilas = Table.RenameColumns(Table.AddColumn(Table.AddColumn(Table.AddColumn(TeoNormal,
        "Tipo", each "TEORICO", type text),
        "# CC - Comparativo", each "SIN CUADRO COMPARATIVO", type text),
        "Clasificador", each
            let k = FnClaveMaestro([Ins]), m = FnMaestro([Ins]), s = FnBuscar(ClasifSalidas, k)
            in if m <> null then m
               else if [Material] <> "MAMPOSTERIA" then Text.Proper([Material])
               else if s <> null then s else "Mamposteria", type text),
        {{"CantTotal", "Cant. teorica"}}),
    ConTeorico = Table.Combine({ConAlmacen, TeoFilas}),

    // ============================================================
    // DINAMICAS SIN MODELO DE DATOS (2026-11-04, pedido del usuario: todo sale de BD).
    // Lo que antes hacian las tablas TD3_* del modelo queda en columnas de esta tabla:
    //   OC, Tipo OC, CC OC, Contratista OC, Clasificador OC: uno por OC, en todas las filas de la OC.
    //   Factura, Invertido factura: filas nuevas Tipo FACTURA (una por OC + factura, con saldo "(sin factura)").
    //   No_Prov OC: todas las provisiones de la OC en un texto; filtrar por el no quita asegurado a la OC.
    //   Clasif desperdicio, Contratista almacen: para la dinamica de desperdicios; el teorico lleva "(TEORICO)".
    // Las filas FACTURA llenan Invertido factura y el reparto de asegurado y comparativos por factura (suma 0 por OC).
    // En los segmentadores Tipo de las otras dinamicas van desmarcadas.
    // ============================================================
    FnOCDin = FnOCOra, // ORACLE (original: solo digitos)
    FnModaTxt = (l as list) as nullable text =>
        let x = List.Select(List.Transform(l, FnTextoODef), each _ <> "") in if List.IsEmpty(x) then null else List.Mode(x),
    // Para el NIT se conservan solo los dígitos.
    FnNITDin = (v as any) as text => let d = Text.Select(FnTextoODef(v), {"0".."9"}) in if Text.Length(d) = 10 and List.Contains({"8", "9"}, Text.Start(d, 1)) then Text.Start(d, 9) else d,
    FnFacturaDin = (v as any) as text => Text.TrimStart(Text.Select(Text.Upper(FnTextoODef(v)), {"A".."Z", "0".."9"}), "0"),
    FnSumaDin = (l as list) as number => List.Sum(List.Transform(l, each let n = FnNumONull(_) in if n = null then 0 else n)),
    ConOCd = Table.Buffer(Table.AddColumn(ConTeorico, "__OC", each FnOCDin([#"# OC / Contrato"]), type text)),
    FilasOC = Table.SelectRows(ConOCd, each [__OC] <> ""),
    DimOC = Table.Group(Table.SelectRows(FilasOC, each [Tipo] = "CONTRATO" or [Tipo] = "COMPRAS"), {"__OC"}, {
        {"Tipo OC", each if List.Contains([Tipo], "CONTRATO") then "Contrato" else "Orden de compra", type text},
        {"CC OC", each FnModaTxt([Centro de Costos]), type text},
        {"Contratista OC", each let c = FnModaTxt(List.Select([Nombre Contratista], (n) => not FnEsSinContratista(n)))
            in if c = null then "(sin contratista)" else c, type text}}),
    ClasifDin = Table.Group(Table.SelectRows(FilasOC, each [Tipo] <> "PROVISIONES"), {"__OC"}, {{"Clasificador OC", each FnModaTxt([Clasificador]), type text}}),
    DimOCCompleta = Table.Buffer(Table.TransformColumns(
        Table.ExpandTableColumn(Table.NestedJoin(DimOC, {"__OC"}, ClasifDin, {"__OC"}, "C", JoinKind.LeftOuter), "C", {"Clasificador OC"}),
        {{"Clasificador OC", each if _ = null then "(sin clasificador)" else _, type text}})),
    OCsValidas = List.Buffer(DimOCCompleta[__OC]),
    // Centro de costos real de cada OC; las filas de apoyo nunca llevan uno inventado.
    CCProyecto = FnModaTxt(ConTeorico[Centro de Costos]),
    MapaCCOC = Record.FromList(DimOCCompleta[CC OC], DimOCCompleta[__OC]),
    FnCCOC = (oc as nullable text) as nullable text => let c = if oc = null then null else Record.FieldOrDefault(MapaCCOC, oc, null) in if c = null then CCProyecto else c,
    // Facturas de SINCO por OC + factura
    FactVacia = #table(type table [OC = text, NIT = text, Factura = text, Valor = number, FacturaClave = text], {}),
    FactTodas = Table.Buffer(try SINCO_FACTURAS otherwise FactVacia),
    FactSinco = Table.SelectRows(FactTodas, each [OC] <> "" and List.Contains(OCsValidas, [OC])),
    MapaFactOC = let
            t = Table.SelectRows(Table.AddColumn(FactTodas, "__K", each FnNITDin([NIT]) & "|" & [FacturaClave], type text), each [FacturaClave] <> ""),
            g = Table.Group(t, {"__K"}, {{"OC", each List.Mode([OC]), type text}})
        in Record.FromList(g[OC], g[__K]),
    PorFactura = Table.Group(FactSinco, {"OC", "FacturaClave"}, {
        {"Factura", each List.First(List.Select([Factura], each _ <> "" and _ <> null), "(sin factura)"), type text},
        {"Invertido factura", each List.Sum([Valor]), type number}}),
    TextoFactura = Record.FromList(PorFactura[Factura], List.Transform(Table.ToRecords(PorFactura), each [OC] & "|" & [FacturaClave])),
    // Saldo: invertido de la OC (VT Cortes) que ninguna factura explica, para que las facturas sumen el invertido
    InvertidoOC = Table.Group(FilasOC, {"__OC"}, {{"__Inv", each FnSumaDin([VT Cortes]), type number}}),
    FacturadoOC = Table.Group(PorFactura, {"OC"}, {{"__Fact", each List.Sum([Invertido factura]), type number}}),
    SaldoDin = Table.SelectRows(Table.AddColumn(
        Table.ExpandTableColumn(Table.NestedJoin(
            Table.SelectRows(InvertidoOC, each List.Contains(OCsValidas, [__OC])), {"__OC"}, FacturadoOC, {"OC"}, "F", JoinKind.LeftOuter), "F", {"__Fact"}),
        "__Dif", each [__Inv] - (if [__Fact] = null then 0 else [__Fact]), type number), each Number.Abs([__Dif]) >= 1),
    // Entradas sin factura en Oracle (2026-12-10): el saldo (sin factura) de la OC se asigna a las facturas de sus
    // provisiones que Oracle no tiene, en orden de numero de factura (Fecha_Factura se recorta antes), hasta el bruto
    // de cada una. Solo saldo y bruto positivos y provisiones ubicadas sin marca de revisar ni posible duplicado.
    // Lo que sobra sigue en (sin factura). La cascada de OC (SetOCFact, MapaFactOC...) sigue solo con Oracle.
    ProvSinFactOra = let
            p = Table.SelectRows(ConOCd, each [Tipo] = "PROVISIONES" and FnFacturaDin([No_Factura]) <> ""),
            u = List.Transform(Table.ToRecords(p), (r) =>
                let x = FnUbicarProv(r[__OC], FnNITDin(r[NIT]), FnFacturaDin(r[No_Factura]), FnTextoODef(r[No_Factura]))
                in [OC = x[O], Clave = x[C], V = x[V], Texto = FnTextoODef(r[No_Factura]),
                    Bruto = r[VR_Bruto_con_desc]]),
            ok = List.Select(u, each [OC] <> null and [Clave] <> "" and not Text.StartsWith([V] ?? "", "Revisar")
                and [V] <> "Posible duplicado" and not Record.HasFields(TextoFactura, [OC] & "|" & [Clave])),
            t = Table.FromRecords(ok, type table [OC = text, Clave = text, V = any, Texto = text, Bruto = any]),
            g = Table.Group(t, {"OC", "Clave"}, {{"Texto", each List.First([Texto]), type text},
                {"Bruto", each FnSumaDin([Bruto]), type number}})
        in Table.SelectRows(g, each [Bruto] >= 1),
    AsignaSaldo = let
            mapaS = Record.FromList(SaldoDin[__Dif], SaldoDin[__OC]),
            cand = Table.SelectRows(ProvSinFactOra, each Record.FieldOrDefault(mapaS, [OC], 0) >= 1),
            porOC = Table.Group(cand, {"OC"}, {{"L", each Table.Sort(_, {{"Clave", Order.Ascending}}), type table}}),
            filas = List.Combine(List.Transform(Table.ToRecords(porOC), (g) =>
                List.Accumulate(Table.ToRecords(g[L]), [R = Record.Field(mapaS, g[OC]), F = {}], (st, f) =>
                    let a = List.Min({st[R], f[Bruto]}) in if a < 1 then st
                    else [R = st[R] - a, F = st[F] & {[OC = g[OC], Clave = f[Clave], Factura = f[Texto], #"Invertido factura" = a]}])[F]))
        in Table.Buffer(Table.FromRecords(filas, type table [OC = text, Clave = text, Factura = text, #"Invertido factura" = number])),
    MapaAsignado = let g = Table.Group(AsignaSaldo, {"OC"}, {{"A", each List.Sum([Invertido factura]), type number}}) in Record.FromList(g[A], g[OC]),
    TextoFactura2 = Record.Combine({TextoFactura, Record.FromList(AsignaSaldo[Factura], List.Transform(Table.ToRecords(AsignaSaldo), each [OC] & "|" & [Clave]))}),
    FilasFacturaBase = Table.Combine({
        Table.SelectColumns(Table.SelectRows(PorFactura, each [FacturaClave] <> ""), {"OC", "Factura", "Invertido factura"}),
        Table.SelectColumns(AsignaSaldo, {"OC", "Factura", "Invertido factura"}),
        Table.Group(Table.Combine({
            Table.SelectColumns(Table.TransformColumns(Table.SelectRows(PorFactura, each [FacturaClave] = ""), {{"Factura", each "(sin factura)", type text}}), {"OC", "Factura", "Invertido factura"}),
            Table.FromRecords(List.Select(List.Transform(Table.ToRecords(SaldoDin), (r) => [OC = r[__OC], Factura = "(sin factura)",
                #"Invertido factura" = r[__Dif] - Record.FieldOrDefault(MapaAsignado, r[__OC], 0)]), each Number.Abs([Invertido factura]) >= 1),
                type table [OC = text, Factura = text, #"Invertido factura" = number])}),
            {"OC", "Factura"}, {{"Invertido factura", each List.Sum([Invertido factura]), type number}})}),
    FilasFactura = Table.AddColumn(Table.AddColumn(Table.AddColumn(Table.AddColumn(FilasFacturaBase,
        "Tipo", each "FACTURA", type text),
        "# OC / Contrato", each [OC], type text),
        "Centro de Costos", each FnCCOC([OC]), type text),
        "# CC - Comparativo", each "SIN CUADRO COMPARATIVO", type text),
    ConFacturas = Table.Combine({ConOCd, Table.AddColumn(FilasFactura, "__OC", each [OC], type text)}),
    // OC y factura de cada fila. Provision (Oracle, 2026-12-04): cascada; el contratista sale de Oracle por la OC.
    //  1 OC escrita + factura en esa OC (OK) / 2 NIT + factura (corrige la OC escrita) / 3 lo mismo con la factura
    //  limpia (AJTE, NC-, AJT-FRA...: cada parte con digitos) / 4 factura sola si su numero es unico en Oracle /
    //  5 OC escrita sin factura, si existe y es del mismo NIT / si no, sin OC. "Validacion OC" deja la marca.
    FactLlaves = Table.Buffer(Table.SelectRows(Table.AddColumn(FactTodas, "__N", each FnNITDin([NIT]), type text),
        each [FacturaClave] <> "" and [OC] <> "")),
    SetOCFact = let k = List.Distinct(List.Transform(Table.ToRecords(FactLlaves), each [OC] & "|" & [FacturaClave]))
        in Record.FromList(List.Repeat({true}, List.Count(k)), k),
    MapaFactUnica = let g = Table.Group(FactLlaves, {"FacturaClave"}, {{"N", each List.Count(List.Distinct([__N])), Int64.Type},
            {"OC", each List.Mode([OC]), type text}}), u = Table.SelectRows(g, each [N] = 1)
        in Record.FromList(u[OC], u[FacturaClave]),
    MapaNitOC = let g = Table.Group(Table.SelectRows(FactLlaves, each [__N] <> ""), {"OC"}, {{"N", each List.Mode([__N]), type text}})
        in Record.FromList(g[N], g[OC]),
    FacturadoNF = let g = Table.Group(FactLlaves, {"__N", "FacturaClave"}, {{"V", each List.Sum(List.Transform([Valor], each _ ?? 0)), type number}})
        in Record.FromList(g[V], List.Transform(Table.ToRecords(g), each [__N] & "|" & [FacturaClave])),
    ProvisionadoNF = let
            t = Table.SelectRows(Table.AddColumn(Table.SelectRows(ConOCd, each [Tipo] = "PROVISIONES"), "__K",
                each FnNITDin([NIT]) & "|" & FnFacturaDin([No_Factura]), type text), each not Text.EndsWith([__K], "|")),
            g = Table.Group(t, {"__K"}, {{"V", each FnSumaDin([VR_Bruto_con_desc]), type number}})
        in Record.FromList(g[V], g[__K]),
    FnOCValida = (oc as nullable text) as logical => oc <> null and oc <> "" and List.Contains(OCsValidas, oc),
    FnUbicarProv = (w as nullable text, nit as text, clave as text, crudo as text) as record =>
        let
            w1 = if FnOCValida(w) then w else null,
            porNit = (c as text) as nullable text => if c = "" or nit = "" then null else Record.FieldOrDefault(MapaFactOC, nit & "|" & c, null),
            partes = List.Select(List.Transform(Text.SplitAny(Text.Upper(crudo), " -_/.#"), FnFacturaDin),
                each _ <> "" and _ <> clave and Text.Select(_, {"0".."9"}) <> ""),
            ocLimpia = List.First(List.Select(List.Transform(partes, (c) => [C = c, O = porNit(c)]), each FnOCValida([O])), null),
            ocNit = porNit(clave),
            ocUnica = if clave = "" then null else Record.FieldOrDefault(MapaFactUnica, clave, null),
            nitW = if w1 = null then null else Record.FieldOrDefault(MapaNitOC, w1, null),
            r = if w1 <> null and clave <> "" and Record.HasFields(SetOCFact, w1 & "|" & clave) then [O = w1, C = clave, V = "OK"]
                else if FnOCValida(ocNit) then [O = ocNit, C = clave, V = if w1 = null then "Tomada de la factura" else "Corregida por factura"]
                else if ocLimpia <> null then [O = ocLimpia[O], C = ocLimpia[C], V = if w1 = null or w1 = ocLimpia[O] then "Tomada de la factura (formato)" else "Corregida por factura (formato)"]
                else if FnOCValida(ocUnica) then [O = ocUnica, C = clave, V = "Tomada de la factura (NIT distinto)"]
                else if w1 <> null and (nitW = null or nit = "" or nitW = nit) then [O = w1, C = clave, V = "Tomada de la OC escrita"]
                else if w1 <> null then [O = null, C = clave, V = "Revisar: OC de otro proveedor"]
                else if w <> null and w <> "" then [O = null, C = clave, V = "Revisar: OC escrita no existe"]
                else [O = null, C = clave, V = "Sin OC ni factura en Oracle"],
            fact = Record.FieldOrDefault(FacturadoNF, nit & "|" & r[C], null),
            prov = Record.FieldOrDefault(ProvisionadoNF, nit & "|" & r[C], null),
            dup = r[O] <> null and fact <> null and prov <> null and fact > 0 and prov - fact > 1000000
        in if dup then r & [V = "Posible duplicado"] else r,
    ConUbicacion = Table.AddColumn(ConFacturas, "__U", each
        if [Tipo] = "FACTURA" then [O = [OC], F = [Factura], V = null]
        else if [Tipo] = "PROVISIONES" then
            let
                clave = FnFacturaDin([No_Factura]),
                u = FnUbicarProv([__OC], FnNITDin([NIT]), clave, FnTextoODef([No_Factura])),
                oc = u[O]
            in [O = oc, V = u[V], F = if clave = "" then "(sin factura)"
                    else Record.FieldOrDefault(TextoFactura2, (if oc = null then "" else oc) & "|" & u[C], FnTextoODef([No_Factura]))]
        // Descuentos (2026-12-10): la factura de su acta de pago (ORA_DESCUENTOS[No_Factura]) si esta en la OC
        else let o = if List.Contains(OCsValidas, [__OC]) then [__OC] else null, cl = FnFacturaDin([No_Factura])
            in [O = o, F = if o <> null and cl <> "" then Record.FieldOrDefault(TextoFactura2, o & "|" & cl, "(sin factura)") else "(sin factura)", V = null]),
    Ubicadas = Table.Buffer(Table.AddColumn(Table.AddColumn(Table.AddColumn(
        Table.RemoveColumns(ConUbicacion, {"OC", "Factura"}, MissingField.Ignore),
        "OC", each [__U][O], type text), "Factura", each if [__U][O] = null then null else [__U][F], type text),
        "Validacion OC", each [__U][V], type nullable text)),
    NoProvPorOC = Table.Group(Table.SelectRows(Ubicadas, each [OC] <> null and FnTieneTexto([No_Prov])), {"OC"}, {
        {"No_Prov OC", each Text.Combine(List.Sort(List.Distinct(List.Transform([No_Prov], each Text.From(try Int64.From(Number.From(_)) otherwise _))), each try Number.From(_) otherwise 0), " | "), type text}}),
    ConDimOC = Table.ExpandTableColumn(Table.NestedJoin(Ubicadas, {"OC"}, DimOCCompleta, {"__OC"}, "D", JoinKind.LeftOuter),
        "D", {"Tipo OC", "CC OC", "Contratista OC", "Clasificador OC"}),
    ConNoProv = Table.ExpandTableColumn(Table.NestedJoin(ConDimOC, {"OC"}, NoProvPorOC, {"OC"}, "N", JoinKind.LeftOuter), "N", {"No_Prov OC"}),
    // Las filas fuera de la dinamica de contratos llevan "(no aplica)": ese item va oculto en la dinamica.
    InsSinDesperdicio = {"T_TRANSPORTE CONCRETO (M3)"},
    ConSal = Table.AddColumn(ConNoProv, "__Sal", each [Tipo] = "COMPRAS" and FnTieneTexto([#"#SALIDA"]), type logical),
    ConDesp = Table.AddColumn(Table.AddColumn(ConSal,
        "Clasif desperdicio", each if ([Tipo] = "TEORICO" or [__Sal]) and not List.Contains(InsSinDesperdicio, FnTextoODef([Ins])) then [Clasificador] else "(no aplica)", type text),
        "Contratista almacen", each if [Tipo] = "TEORICO" then "(TEORICO)" else if [__Sal] then [Nombre Contratista] else "(no aplica)", type text),
    ConSinProv = Table.TransformColumns(ConDesp, {{"Tipo OC", each if _ = null then "(no aplica)" else _, type text}}),
    ConProvTxt = Table.AddColumn(Table.RenameColumns(ConSinProv, {{"No_Prov OC", "__NP"}}), "No_Prov OC", each
        if [OC] = null then null else if [__NP] = null then "(sin provision)" else [__NP], type text),
    // FILAS DE APOYO PARA FILTRAR SIN MODELO DE DATOS (Tipo FACTURA: las demas dinamicas ya lo excluyen).
    // Provision: una OC puede tener varias, asi que cada par OC-provision repite los valores de la OC en columnas aparte.
    // La dinamica usa esas columnas solo cuando el filtro deja fuera las filas reales (campo calculado con "Fila real").
    ConSeg = Table.AddColumn(Table.AddColumn(ConProvTxt,
        "No_Prov seg", each if [Tipo] = "PROVISIONES" and [OC] <> null and FnTieneTexto([No_Prov]) then Text.From(try Int64.From(Number.From([No_Prov])) otherwise [No_Prov])
            else if [No_Prov OC] = "(sin provision)" then "(sin provision)" else "(otros registros)", type text),
        "Fila real", each if [Tipo] = "PROVISIONES" and [OC] <> null and FnTieneTexto([No_Prov]) then null else 1, Int64.Type),
    ValoresOC = Table.Group(Table.SelectRows(ConSeg, each [OC] <> null), {"OC"}, {
        {"Aseg prov", each List.Sum([VT Asegurada]), type number},
        {"Comp prov", each List.Sum([VR total aprobacion]), type number},
        {"Inv prov", each List.Sum([Invertido factura]), type number},
        {"Desc prov", each List.Sum([Valor descuento]), type number}}),
    ParesOCProv = Table.Distinct(Table.SelectColumns(Table.SelectRows(ConSeg, each [Fila real] = null),
        {"OC", "No_Prov seg", "Tipo OC", "CC OC", "Contratista OC", "Clasificador OC"})),
    FilasProvOC = Table.ExpandTableColumn(Table.NestedJoin(ParesOCProv, {"OC"}, ValoresOC, {"OC"}, "V", JoinKind.LeftOuter), "V", {"Aseg prov", "Comp prov", "Inv prov", "Desc prov"}),
    // Cruce por factura: cada provision muestra todas las facturas de su OC con sus entradas y suma el total de la OC; lo que ninguna factura explica queda en (sin factura).
    InvPorFactura = Table.Group(Table.SelectRows(ConSeg, each [Tipo] = "FACTURA" and [Factura] <> "(sin factura)"), {"OC", "Factura"}, {{"Inv prov", each List.Sum([Invertido factura]), type number}}),
    // Asegurado y comparativos por factura: SINCO no los asigna por factura, se reparten segun las entradas de cada una.
    // Si las facturas pasan del valor de la OC, a prorrata; lo no repartido queda en (sin factura). El total de la OC no cambia.
    SumaFactOC = Table.Buffer(Table.Group(InvPorFactura, {"OC"}, {{"__S", each List.Sum([Inv prov]), type number}})),
    ValoresOCB = Table.Buffer(ValoresOC),
    MapaSumaFact = Record.FromList(SumaFactOC[__S], SumaFactOC[OC]),
    MapaAseg = Record.FromList(ValoresOCB[Aseg prov], ValoresOCB[OC]),
    MapaComp = Record.FromList(ValoresOCB[Comp prov], ValoresOCB[OC]),
    FnFactorOC = (mapa as record, oc as text) as number =>
        let v = Record.FieldOrDefault(mapa, oc, null), s = Record.FieldOrDefault(MapaSumaFact, oc, null)
        in if v = null or s = null or v <= 0 or s <= 0 then 0 else List.Min({1, v / s}),
    FnNz = (n as nullable number) as number => if n = null then 0 else n,
    // Descuentos por factura (2026-12-10): la factura del descuento entra al cruce aunque no tenga entradas
    DescPorFactura = Table.Group(Table.SelectRows(ConSeg, each [OC] <> null and [Factura] <> null and [Factura] <> "(sin factura)" and FnNz([Valor descuento]) <> 0),
        {"OC", "Factura"}, {{"Desc prov", each List.Sum([Valor descuento]), type number}}),
    FactApoyo = Table.Group(Table.Combine({Table.AddColumn(InvPorFactura, "Desc prov", each 0, type number), Table.AddColumn(DescPorFactura, "Inv prov", each 0, type number)}),
        {"OC", "Factura"}, {{"Inv prov", each List.Sum([Inv prov]), type number}, {"Desc prov", each List.Sum([Desc prov]), type number}}),
    FilasProvFact0 = Table.ExpandTableColumn(Table.NestedJoin(ParesOCProv, {"OC"}, FactApoyo, {"OC"}, "V", JoinKind.Inner), "V", {"Factura", "Inv prov", "Desc prov"}),
    FilasProvFact = Table.AddColumn(Table.AddColumn(FilasProvFact0,
        "Aseg prov", each FnNz([Inv prov]) * FnFactorOC(MapaAseg, [OC]), type number),
        "Comp prov", each FnNz([Inv prov]) * FnFactorOC(MapaComp, [OC]), type number),
    RepartidoProv = Table.Group(FilasProvFact, {"OC", "No_Prov seg"}, {
        {"__Rep", each List.Sum([Inv prov]), type number}, {"__RepA", each List.Sum([Aseg prov]), type number}, {"__RepC", each List.Sum([Comp prov]), type number},
        {"__RepD", each List.Sum([Desc prov]), type number}}),
    FnResta = (tabla as table, col as text, rep as text) as table =>
        Table.ReplaceValue(tabla, each Record.Field(_, col), each FnNz(Record.Field(_, col)) - FnNz(Record.Field(_, rep)), Replacer.ReplaceValue, {col}),
    FilasProvResto = Table.RemoveColumns(FnResta(FnResta(FnResta(FnResta(
        Table.ExpandTableColumn(Table.NestedJoin(FilasProvOC, {"OC", "No_Prov seg"}, RepartidoProv, {"OC", "No_Prov seg"}, "R", JoinKind.LeftOuter), "R", {"__Rep", "__RepA", "__RepC", "__RepD"}),
        "Inv prov", "__Rep"), "Aseg prov", "__RepA"), "Comp prov", "__RepC"), "Desc prov", "__RepD"), {"__Rep", "__RepA", "__RepC", "__RepD"}),
    // (sin factura) que queda toda en 0 no debe verse: la fila de apoyo se quita si la provision ya tiene facturas.
    FnClavePar = (oc as text, prov as text) as text => oc & "|" & prov,
    PrimeraParT = Table.Buffer(Table.Group(FilasProvFact, {"OC", "No_Prov seg"}, {{"__F", each List.Min([Factura]), type text}})),
    MapaPrimeraPar = Record.FromList(PrimeraParT[__F], List.Transform(Table.ToRecords(PrimeraParT), each FnClavePar([OC], [#"No_Prov seg"]))),
    FnRestoCero = (r as record) as logical => Number.Abs(FnNz(r[Aseg prov])) < 1 and Number.Abs(FnNz(r[Comp prov])) < 1 and Number.Abs(FnNz(r[Inv prov])) < 1 and Number.Abs(FnNz(r[Desc prov])) < 1,
    FilasProvRestoV = Table.SelectRows(FilasProvResto, each not (FnRestoCero(_) and Record.HasFields(MapaPrimeraPar, FnClavePar([OC], [#"No_Prov seg"])))),
    FilasProvBase = Table.Combine({Table.AddColumn(FilasProvRestoV, "Factura", each "(sin factura)", type text), FilasProvFact}),
    // Teorico: se repite por contratista para que siga visible al filtrar uno.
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
    // Sin filtro de provision: la factura recibe su parte y la fila (sin factura) de la OC la descuenta (suma 0 por OC).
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
    // Si la fila (sin factura) de una OC suma 0 en todo, sus registros pasan a una factura de la OC: los valores no cambian y la fila no se ve.
    ConRealBase = Table.Buffer(Table.Combine({ConSegRep, FilasResto})),
    SinFactBase = Table.Buffer(Table.SelectRows(ConRealBase, each [OC] <> null and [Factura] = "(sin factura)")),
    FnCeroLista = (l as list) as logical => Number.Abs(FnSumaDin(l)) < 1,
    CeroOC = Table.SelectRows(Table.Group(SinFactBase, {"OC"}, {{"__Cero", each FnCeroLista([VT Asegurada]) and FnCeroLista([VR total aprobacion]) and FnCeroLista([Invertido factura]) and FnCeroLista([VR_Bruto_con_desc]) and FnCeroLista([Valor descuento]), type logical}}), each [__Cero]),
    PrimeraOCT = Table.Buffer(Table.Group(InvPorFactura, {"OC"}, {{"__F", each List.Min([Factura]), type text}})),
    MapaPrimeraOC = Record.FromList(PrimeraOCT[__F], PrimeraOCT[OC]),
    MapaCeroOC = Record.FromList(List.Repeat({true}, Table.RowCount(CeroOC)), CeroOC[OC]),
    // Provision: su fila (sin factura) tambien se mueve si en esa provision todo da 0.
    BrutoPar = Table.Group(Table.SelectRows(SinFactBase, each [Fila real] = null), {"OC", "No_Prov seg"}, {{"__B", each FnSumaDin([VR_Bruto_con_desc]), type number}}),
    MapaBrutoPar = Record.FromList(BrutoPar[__B], List.Transform(Table.ToRecords(BrutoPar), each FnClavePar([OC], [#"No_Prov seg"]))),
    RestosCero = Table.SelectRows(FilasProvResto, each FnRestoCero(_) and Number.Abs(Record.FieldOrDefault(MapaBrutoPar, FnClavePar([OC], [#"No_Prov seg"]), 0)) < 1),
    MapaParCero = Record.FromList(List.Repeat({true}, Table.RowCount(RestosCero)), List.Transform(Table.ToRecords(RestosCero), each FnClavePar([OC], [#"No_Prov seg"]))),
    FnFacturaFinal = (r as record) as nullable text =>
        if r[OC] = null or r[Factura] <> "(sin factura)" then r[Factura]
        else let
            ocCero = Record.HasFields(MapaCeroOC, r[OC]) and Record.HasFields(MapaPrimeraOC, r[OC]),
            esProv = r[Fila real] = null,
            par = if esProv then FnClavePar(r[OC], r[#"No_Prov seg"]) else "",
            enPar = if esProv then Record.FieldOrDefault(MapaPrimeraPar, par, null) else null
        in if esProv and enPar <> null and (ocCero or Record.HasFields(MapaParCero, par)) then enPar
            else if ocCero then Record.Field(MapaPrimeraOC, r[OC]) else r[Factura],
    ConFacturaFinal = Table.AddColumn(Table.RenameColumns(ConRealBase, {{"Factura", "__FacturaBase"}}), "Factura", each FnFacturaFinal(_ & [Factura = [__FacturaBase]]), type text),
    ConApoyo = Table.Combine({ConFacturaFinal, FilasProv, FilasTeo}),
    ConCantidadClasificada = Table.AddColumn(ConApoyo, "Cantidad Oracle clasificado", each
        if [Tipo] = "CC" and List.Contains({"Contrato", "Orden de compra"}, [Tipo OC]) then ToNumber0([#"Cant. aprobacion"]) else 0, type number),
    ConValorClasificado = Table.AddColumn(ConCantidadClasificada, "VT Oracle clasificado", each
        if [Tipo] = "CC" and List.Contains({"Contrato", "Orden de compra"}, [Tipo OC]) then ToNumber0([#"VR total aprobacion"]) else 0, type number),
    FnClaveAseg = (r as record, nivel as number) as nullable text =>
        let oc = FnOCKeyValida(r[#"# OC / Contrato"]),
            cc = FnClaveMaestro(r[Centro de Costos]),
            ins = FnClaveMaestro(r[Ins]),
            act = FnTextoODef(r[Codigo act])
        in if oc = null or cc = "" or (nivel > 0 and ins = "") or (nivel > 1 and act = "") then null
           else cc & "|" & oc & (if nivel > 0 then "|" & ins else "") & (if nivel > 1 then "|" & act else ""),
    PuenteAseg = Table.Buffer(Table.SelectRows(FilasPuente, each
        not List.Contains({"SIN CUADRO COMPARATIVO", "POR ADJUDICAR"}, FnClaveComp(_)))),
    CompAsegExacto = FnMapaUnico(PuenteAseg, each FnClaveAseg(_, 2), "# CC - Comparativo"),
    CompAsegInsumo = FnMapaUnico(PuenteAseg, each FnClaveAseg(_, 1), "# CC - Comparativo"),
    CompAsegOC = FnMapaUnico(PuenteAseg, each FnClaveAseg(_, 0), "# CC - Comparativo"),
    ConComparativoAseg0 = Table.AddColumn(ConValorClasificado, "__ComparativoAseg", each
        if [Tipo] = "CONTRATO" or ([Tipo] = "COMPRAS" and ToNumber0([VT Asegurada]) <> 0) then
            let a = FnBuscar(CompAsegExacto, FnClaveAseg(_, 2)),
                b = if a <> null then a else FnBuscar(CompAsegInsumo, FnClaveAseg(_, 1)),
                c = if b <> null then b else FnBuscar(CompAsegOC, FnClaveAseg(_, 0))
            in if c = null then "SIN CUADRO COMPARATIVO" else c
        else [#"# CC - Comparativo"], type text),
    ConComparativoAseg = Table.RenameColumns(
        Table.RemoveColumns(ConComparativoAseg0, {"# CC - Comparativo"}), {{"__ComparativoAseg", "# CC - Comparativo"}}),
    ConCantidadAsegSINCO = Table.AddColumn(ConComparativoAseg, "Cantidad asegurada Oracle", each
        if [Tipo] = "CONTRATO" or [Tipo] = "COMPRAS" then ToNumber0([Cantidad asegurada]) else 0, type number),
    ConValorAsegSINCO = Table.AddColumn(ConCantidadAsegSINCO, "VT asegurado Oracle", each
        if [Tipo] = "CONTRATO" or [Tipo] = "COMPRAS" then ToNumber0([VT Asegurada]) else 0, type number),
    FinalRecortada = Table.SelectColumns(ConValorAsegSINCO, ColumnasFinalesArboleda & {"OC", "Tipo OC", "CC OC", "Contratista OC", "Clasificador OC", "Factura", "Invertido factura", "Validacion OC", "No_Prov seg", "Fila real", "Aseg prov", "Comp prov", "Inv prov", "Desc prov", "Teorico fijo", "Clasif desperdicio", "Contratista almacen", "VT Adicionales",
        "Cant. entradas", "Cant. salidas", "Cant. teorica", "Material", "Tipologia", "TipoElemento", "Piso", "Codigo ins", "Cantidad Oracle clasificado", "VT Oracle clasificado", "Cantidad asegurada Oracle", "VT asegurado Oracle"}, MissingField.UseNull),

    TablaMaestraFinal = Table.Buffer(FinalRecortada)
in
    TablaMaestraFinal
