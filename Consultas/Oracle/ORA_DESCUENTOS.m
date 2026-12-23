// ORA_DESCUENTOS: descuentos Oracle (ASEGURADO.xls, Proceso DESCUENTOS) con el MISMO esquema que
// DESCUENTOS de SINCO. Oracle los trae negativos; aqui van en positivo como en SINCO.
// El valor y la actividad salen de ASEGURADO (una fila por registro y CBS). El registro es un acta AD-;
// su contrato sale del informe ACTA DE DESCUENTO (ORA_FUENTES[ACTA_DESCUENTO], opcional): asi el descuento
// queda en "# OC / Contrato" del contrato/OC. Si el acta no esta o no trae el AD, se deja el AD como antes.
// Contratista y descripcion: los del contrato/OC (ORA_MOV); si no estan, los del acta.
// No_Factura (2026-12-10): la factura (Numero) del acta de pago del acta (No. Acta = Recepcion ACP- de FACTURACION);
// BD_BASE la usa para dejar el descuento en esa factura. Sin acta de pago o sin numero: vacia ((sin factura)).
// 2026-12-22: varios centros: actas de todos los centros, con el AD- unico de ORA_FUENTES[FnReg] (igual que ORA_ASEGURADO).
let
    Limpiar = ORA_ARBOL[Limpiar],
    Mov = Table.Distinct(Table.SelectColumns(ORA_MOV, {"Orden", "Razon Social", "Titulo"}), {"Orden"}),
    DictRazon = Record.FromList(Mov[Razon Social], Mov[Orden]),
    DictTitulo = Record.FromList(Mov[Titulo], Mov[Orden]),
    VacioActa = #table({"AD", "Contrato", "Razon", "Objeto", "ACP"}, {}),
    FnActa = (Fuentes as record) as table => try
        let
            t = Fuentes[ACTA_DESCUENTO],
            FnCol = (n as text) as list => if Table.HasColumns(t, n) then List.Transform(Table.Column(t, n), Limpiar) else List.Repeat({""}, Table.RowCount(t)),
            a = Table.FromColumns({List.Transform(FnCol("Record No."), Fuentes[FnReg]), FnCol("No. Contrato"), FnCol("Razon Social"), FnCol("Objeto"), FnCol("No. Acta")}, {"AD", "Contrato", "Razon", "Objeto", "ACP"})
        in Table.Distinct(Table.SelectRows(a, each [AD] <> "" and [Contrato] <> ""), {"AD"})
        otherwise VacioActa,
    Acta = Table.Buffer(Table.Combine(List.Transform(ORA_FUENTES[PorCC], FnActa))),
    DictContrato = Record.FromList(Acta[Contrato], Acta[AD]),
    DictRazonActa = Record.FromList(List.Transform(Acta[Razon], each if _ = "" then null else _), Acta[AD]),
    DictObjetoActa = Record.FromList(List.Transform(Acta[Objeto], each if _ = "" then null else _), Acta[AD]),
    DictACP = Record.FromList(Acta[ACP], Acta[AD]),
    // Recepcion ACP- -> factura; si una recepcion tiene varias, la menor (orden fijo)
    FactACP = try let f = Table.Group(Table.SelectRows(ORA_FACTURAS, each [Documento] <> null and [Documento] <> "" and [Factura] <> null and [Factura] <> ""),
            {"OC", "Documento"}, {{"F", each List.Min([Factura]), type text}})
        in Record.FromList(f[F], List.Transform(Table.ToRecords(f), each [OC] & "|" & [Documento])) otherwise [],
    Desc = Table.SelectRows(ORA_ASEGURADO, each [Proceso] = "DESCUENTOS" and ([VT] ?? 0) <> 0),
    Filas = Table.FromRecords(List.Transform(Table.ToRecords(Desc), (r) =>
        let
            Arbol = ORA_ARBOL[FnCC](r[Centro de Costos]),
            esCbs = List.Count(Text.Split(r[CBS], "-")) >= 3,
            oc = Record.FieldOrDefault(DictContrato, r[Registro], r[Registro]),
            acp = Record.FieldOrDefault(DictACP, r[Registro], "")
        in [
        #"Centro de Costos" = r[Centro de Costos],
        #"Codigo act" = if esCbs then Arbol[FnCodAct](r[CBS], r[Paquete]) else null,
        Actividad = if esCbs then Arbol[FnActividad](r[CBS]) else null,
        Capitulo = if esCbs then Arbol[FnNiveles](r[CBS])[Nivel 1] else null,
        Subcapitulo = if r[Paquete] = "" then null else r[Paquete],
        #"# OC / Contrato" = oc,
        #"Nombre Contratista" = Record.FieldOrDefault(DictRazon, oc, Record.FieldOrDefault(DictRazonActa, r[Registro], null)),
        #"Descripcion contrato" = Record.FieldOrDefault(DictTitulo, oc, Record.FieldOrDefault(DictObjetoActa, r[Registro], null)),
        #"Valor descuento" = -r[VT],
        No_Factura = if acp = "" then null else Record.FieldOrDefault(FactACP, oc & "|" & acp, null),
        Tipo = "Descuento"]),
        type table [#"Centro de Costos" = text, #"Codigo act" = text, Actividad = text, Capitulo = text, Subcapitulo = text,
            #"# OC / Contrato" = text, #"Nombre Contratista" = text, #"Descripcion contrato" = text,
            #"Valor descuento" = number, No_Factura = nullable text, Tipo = text])
in
    Table.Buffer(Filas)
