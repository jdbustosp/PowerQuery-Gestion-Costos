// Fuentes de los desplegables (validaciones de MEMORIAS, CAT_TECNICO, ASIGNACION y Clasificador del catalogo) en una sola tabla Lista | Valor,
// ordenada por Lista para que cada lista quede contigua. Los nombres del libro (LISTA_*) son DESREF sobre esta tabla:
//   DESREF(<primera celda Valor>; COINCIDIR("<lista>"; <col Lista>; 0) - 1; 0; MAX(1; CONTAR.SI(<col Lista>; "<lista>")); 1)
// Reemplaza el bloque de formulas FILTRAR/UNICOS (que no se pueden usar directo en una validacion).
// Se actualiza al refrescar (no en vivo).
let
    // Rendimiento: cada tabla se pide por nombre (indexar una copia de Excel.CurrentWorkbook() cargaba todas, BD incluida)
    Tabla = (n as text) as table => try Excel.CurrentWorkbook(){[Name = n]}[Content] otherwise #table({}, {}),
    Txt = (v as any) as text => if v = null then "" else Text.Trim(Text.From(v)),
    Norm = (v as any) as text => Text.Replace(Text.Replace(Text.Upper(Txt(v)), Character.FromNumber(209), "N"), Character.FromNumber(241), "N"),
    Col = (t as table, c as text) as list => if Table.HasColumns(t, c) then Table.Column(t, c) else List.Repeat({null}, Table.RowCount(t)),
    // Lista vacia -> una fila con Valor nulo, para que el nombre DESREF no quede en #N/A
    Filas = (lista as text, valores as list) as list =>
        let v = List.Distinct(List.Select(List.Transform(valores, Txt), each _ <> ""))
        in if List.IsEmpty(v) then {{lista, null}} else List.Transform(v, each {lista, _}),
    // CAT_TECNICO
    Cat = Table.Buffer(Tabla("CAT_TECNICO")),
    CatRec = Table.ToRecords(Table.SelectColumns(Cat, {"Familia", "Categoria", "Tipo", "Parametro"}, MissingField.UseNull)),
    CatSel = (f as text, c as text, t as nullable text, campo as text) as list =>
        List.Transform(List.Select(CatRec, each Norm([Familia]) = Text.Upper(f) and Norm([Categoria]) = Text.Upper(c)
            and (t = null or Norm([Tipo]) = Norm(t))), each Record.Field(_, campo)),
    AceroRef = List.Select(CatRec, each Norm([Familia]) = "ACERO" and Norm([Categoria]) = "REFERENCIA" and Txt([Tipo]) <> ""),
    RefAcero = List.Combine(List.Transform(List.Distinct(List.Transform(AceroRef, each Txt([Tipo]))), (tp) =>
        Filas("REF ACERO|" & tp, List.Transform(List.Select(AceroRef, each Txt([Tipo]) = tp),
            each if Text.StartsWith(Text.Upper(tp), "BARRA") then "#" & Txt([Parametro]) else Txt([Parametro]))))),
    // CATALOGO_INSUMOS_CC: Clasificador = el efectivo (manual o de BD)
    Catalogo = Table.Buffer(Tabla("CATALOGO_INSUMOS_CC")),
    CatIns = List.Transform(Table.ToRecords(Table.SelectColumns(Catalogo, {"Ins", "Clasificador"}, MissingField.UseNull)),
        each [Ins = Txt([Ins]), Clase = Txt([Clasificador])]),
    // CLASIFICADORES (2026-11-30): desplegable de la columna Clasificador del catalogo. Lista maestra (antes tabla
    // "Clasificador" de la hoja Comparativos) + los que ya use el catalogo (uno solo, sin "|"); sin zOtros.
    ClasesMaestras = {
        "Acelerografo", "Acero", "Aditivos", "Administrativos",
        "Agregados", "Alfombras", "Alquiler equipos", "Alquiler formaleta sistema convencional",
        "Alquiler formaleta sistema industrializado", "Anclajes certificados", "Aparatos de cocina", "Aparatos sanitarios y griferias",
        "Ascensores", "Aseo", "Baños portatiles", "Bloques y ladrillos",
        "Bombeo concreto", "Caisson", "Caja menor", "Campamento y preliminares",
        "Carp. Madera", "Carp. Metalica", "Carp. en aluminio (ventaneria, puerta ventanas, rejillas)", "Caseton / aligeramiento",
        "Celaduria / Vigilancia", "Cementos", "Cerraduras", "Certificaciones ritel, retie y retilap",
        "Certificaciones varias", "Cinta PVC", "Cinta antideslizante escaleras", "Compra equipos",
        "Compra formaleta sistema convencional", "Compra formaleta sistema industrializado", "Concreto", "Demoliciones",
        "Deteccion de incendio", "Distanciadores", "Divisiones baño y espejos", "Dotacion personal",
        "Dotaciones y mobiliario", "Empradizacion", "Enchapes (MO)", "Enchapes, pegante y boquilla (SUM)",
        "Ensayos de laboratorio", "Equipos bombeo (Bombas), presion, RCI, eyectoras def.", "Equipos de oficina", "Estructura (MO)",
        "Estructura metalica", "Examenes y cursos", "Ferreteria y herramientas menores", "Gastos generales (Papeleria, planos, fotocopias, aseo campamento, etc)",
        "Geotextiles", "Icopor", "Iluminacion", "Impermeabilizaciones",
        "Imprevistos", "Inst. electricas", "Inst. hidrosanitarias", "Insumos SST",
        "Maderas", "Mamposteria y pañete (MO)", "Mantenimientos", "Medidores",
        "Mesones", "Montacoches", "Morteros", "Movimiento tierras (Excavaciones y llenos)",
        "Nomenclatura", "Obra civil prov obra (Servicios publicos) - Agua", "Obra civil prov obra (Servicios publicos) - Energia", "Obras redes exteriores servicios publicos",
        "PMT y PMA", "Pago servicios publicos aptos", "Pago servicios publicos obra", "Pilotaje (Pilotes, micropilotes, barretes, pantallas)",
        "Piso en madera", "Planta Electrica def", "Postventas", "Prefabricados",
        "Proteccion anticaidas (mamparas, redes, pasarelas, etc)", "Puertas acceso aptos", "Puertas baños", "Puertas cortafuego",
        "Puertas madera", "Puertas metalicas", "Puertas zonas comunes", "Remates",
        "Retiro de material (Escombros, RCD, maderas, residuos peligrosos)", "Señalizacion", "Shut basuras", "Shut basuras provisional",
        "Sum. Fachadas", "Superboard, drywall y pinturas", "Supervision tecnica", "Tala y compensacion arboles",
        "Topografia", "Torre grua (Alquiler, compra, montaje y desmonte, mantenimientos, etc)", "Urbanismo (MO)", "Varios carp. Madera",
        "Varios carp. Metalica"},
    ClasesCat = List.Select(List.Transform(CatIns, each [Clase]), each _ <> "" and not Text.Contains(_, "|")),
    NormC = (v as text) as text => Text.Upper(Text.Replace(Text.Replace(v, " - ", " / "), "  ", " ")),
    Clasificadores = let l = List.Select(ClasesMaestras & ClasesCat, each Text.Upper(_) <> "ZOTROS" and Text.Upper(_) <> "VARIOS CLASIFICADORES"),
            vistos = List.Accumulate(l, [k = {}, v = {}], (st, x) => if List.Contains(st[k], NormC(x)) then st else [k = st[k] & {NormC(x)}, v = st[v] & {x}])
        in List.Sort(vistos[v], Comparer.OrdinalIgnoreCase),
    // Insumos de la clase (manual o de BD) o que contengan alguna palabra clave (igual que el bloque de formulas anterior)
    InsDe = (clase as text, claves as list) as list => List.Sort(List.Distinct(List.Transform(List.Select(CatIns, each [Ins] <> "" and
        ([Clase] = clase or List.AnyTrue(List.Transform(claves, (k) => Text.Contains(Text.Upper([Ins]), k))))), each [Ins]))),
    InsConcretoMem = List.Sort(List.Distinct(List.Select(List.Transform(CatIns, each Text.Upper([Ins])), each
        (Text.StartsWith(_, "CONCRETO ") or Text.StartsWith(_, "M_CONCRETO ")) and Text.EndsWith(_, "(M3)")))),
    // ASIGNACION: estructuras/edificaciones
    Estructuras = List.Sort(List.Distinct(List.Select(List.Transform(Col(Tabla("ASIGNACION"), "Estructura"), Txt), each _ <> ""))),
    // Rendimiento: List.Buffer (sin el, ConOrden indexaba Todo{i} y recalculaba todas las listas en cada fila: ~30 s)
    Todo = List.Buffer(List.Combine({
        Filas("CONCRETO MEMORIAS", InsConcretoMem),
        Filas("ESTRUCTURAS", Estructuras),
        Filas("CLASIFICADORES", Clasificadores),
        Filas("MAT MAMP", CatSel("Mamposteria", "Material", null, "Tipo")),
        Filas("MORTERO PEGA", CatSel("Mamposteria", "Consumo", "Pega", "Parametro")),
        Filas("MORTERO PANETE", CatSel("Mamposteria", "Consumo", "Panete", "Parametro")),
        Filas("MORTERO GROUT", CatSel("Mamposteria", "Consumo", "Grout", "Parametro")),
        Filas("REF ENCHAPE", CatSel("Enchape", "Referencia", "Enchape", "Parametro")),
        Filas("REF MORTERO PISO", CatSel("Enchape", "Referencia", "Mortero piso", "Parametro")),
        Filas("TIPO ACERO", List.Sort(List.Transform(AceroRef, each Txt([Tipo])))),
        RefAcero,
        Filas("INS CONCRETO", InsDe("Concreto", {"CONCRETO"})),
        Filas("INS ACERO", InsDe("Acero", {"ACERO", "MALLA", "GRAFIL", "ALAMBRE"})),
        Filas("INS MORTERO", InsDe("Morteros", {"MORTERO", "CEMENTO", "ARENA", "GROUT"})),
        Filas("INS BLOQUES", InsDe("Bloques y ladrillos", {"BLOQUE", "LADRILLO"})),
        Filas("INS ENCHAPE", InsDe("Enchapes, pegante y boquilla (SUM)", {"CERAMICA", "PORCELANATO", "ENCHAPE", "PEGANTE", "BOQUILLA", "ADHESIVO", "PEGACOR", "ALFAQUICK"}))})),
    ConOrden = List.Transform(List.Positions(Todo), each Todo{_} & {_}),
    Ordenada = Table.Sort(#table(type table [Lista = text, Valor = text, __i = number], ConOrden), {{"Lista", Order.Ascending}, {"__i", Order.Ascending}}),
    Final = Table.RemoveColumns(Ordenada, {"__i"})
in
    Final
