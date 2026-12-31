"""Genera los productos Excel de Planillas Listas. Uso: python3 build_products.py <carpeta_salida>"""
import sys, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, DataBarRule
from openpyxl.chart import BarChart, Reference

OUT = sys.argv[1] if len(sys.argv) > 1 else "productos"
os.makedirs(OUT, exist_ok=True)
VERDE = "1F7A4D"; CLARO = "E8F5EE"; ROJO = "FDE2E1"
H = Font(bold=True, color="FFFFFF"); HF = PatternFill("solid", fgColor=VERDE)
IN = PatternFill("solid", fgColor="FFF8DC")  # celdas para completar
thin = Side(style="thin", color="CCCCCC"); B = Border(left=thin, right=thin, top=thin, bottom=thin)
MON = '"$"#,##0.00'

def head(ws, row, cols, widths=None):
    for i, c in enumerate(cols, 1):
        x = ws.cell(row=row, column=i, value=c); x.font = H; x.fill = HF
        x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True); x.border = B
    if widths:
        for i, w in enumerate(widths, 1): ws.column_dimensions[chr(64 + i)].width = w
    ws.freeze_panes = ws.cell(row=row + 1, column=1)

def title(ws, t, sub):
    ws["A1"] = t; ws["A1"].font = Font(bold=True, size=16, color=VERDE)
    ws["A2"] = sub; ws["A2"].font = Font(italic=True, color="666666")

def instr(wb, nombre, pasos):
    ws = wb.create_sheet("Instrucciones", 0)
    title(ws, nombre, "Planillas Listas · Completá solo las celdas amarillas. El resto se calcula solo.")
    for i, p in enumerate(pasos, 4):
        ws.cell(row=i, column=1, value=f"{i-3}. {p}")
    ws.column_dimensions["A"].width = 110
    ws.cell(row=len(pasos) + 6, column=1, value="Soporte y actualizaciones gratis: respondé el mail de compra.").font = Font(color="666666")

# ---------- 1. Control de Stock y Ventas ----------
def stock():
    wb = Workbook(); P = wb.active; P.title = "Productos"
    title(P, "Productos y Stock", "Cargá tus productos una vez. El stock se actualiza con Compras y Ventas.")
    head(P, 4, ["Código", "Producto", "Costo unit.", "Precio venta", "Margen %", "Stock inicial", "Compras", "Ventas", "Stock actual", "Stock mínimo", "Estado", "Valor stock"],
         [10, 28, 12, 12, 10, 11, 10, 10, 11, 11, 12, 14])
    C = wb.create_sheet("Compras"); title(C, "Compras / Ingresos de mercadería", "")
    head(C, 4, ["Fecha", "Código", "Producto", "Cantidad", "Costo unit.", "Total", "Proveedor"], [12, 10, 28, 10, 12, 14, 22])
    V = wb.create_sheet("Ventas"); title(V, "Ventas", "")
    head(V, 4, ["Fecha", "Código", "Producto", "Cantidad", "Precio unit.", "Total", "Ganancia", "Cliente", "Medio de pago"], [12, 10, 28, 10, 12, 14, 14, 22, 16])
    N = 300
    for r in range(5, 5 + 200):
        for col in "ABCDFJ": P[f"{col}{r}"].fill = IN
        P[f"E{r}"] = f'=IF(AND(C{r}>0,D{r}>0),(D{r}-C{r})/D{r},"")'
        P[f"G{r}"] = f'=IF(A{r}="","",SUMIF(Compras!$B$5:$B${N},A{r},Compras!$D$5:$D${N}))'
        P[f"H{r}"] = f'=IF(A{r}="","",SUMIF(Ventas!$B$5:$B${N},A{r},Ventas!$D$5:$D${N}))'
        P[f"I{r}"] = f'=IF(A{r}="","",F{r}+G{r}-H{r})'
        P[f"K{r}"] = f'=IF(A{r}="","",IF(I{r}<=0,"SIN STOCK",IF(I{r}<=J{r},"REPONER","OK")))'
        P[f"L{r}"] = f'=IF(A{r}="","",I{r}*C{r})'
        for col in "CDL": P[f"{col}{r}"].number_format = MON
        P[f"E{r}"].number_format = "0.0%"
    P.conditional_formatting.add("K5:K204", CellIsRule(operator="equal", formula=['"REPONER"'], fill=PatternFill("solid", fgColor="FFE699")))
    P.conditional_formatting.add("K5:K204", CellIsRule(operator="equal", formula=['"SIN STOCK"'], fill=PatternFill("solid", fgColor=ROJO)))
    lk = lambda r: f'=IF(B{r}="","",IFERROR(VLOOKUP(B{r},Productos!$A$5:$D$204,2,FALSE),"código inexistente"))'
    dvp = DataValidation(type="list", formula1='"Efectivo,Transferencia,Débito,Crédito,Mercado Pago,Otro"', allow_blank=True); V.add_data_validation(dvp)
    for r in range(5, N + 1):
        for col in "ABDE": C[f"{col}{r}"].fill = IN
        C[f"C{r}"] = lk(r); C[f"F{r}"] = f'=IF(D{r}="","",D{r}*E{r})'; C[f"G{r}"].fill = IN
        C[f"A{r}"].number_format = "dd/mm/yyyy"
        for col in "ABDEHI": V[f"{col}{r}"].fill = IN
        V[f"C{r}"] = lk(r)
        V[f"E{r}"] = f'=IF(B{r}="","",IFERROR(VLOOKUP(B{r},Productos!$A$5:$D$204,4,FALSE),""))'
        V[f"E{r}"].fill = PatternFill("solid", fgColor=CLARO)
        V[f"F{r}"] = f'=IF(D{r}="","",D{r}*E{r})'
        V[f"G{r}"] = f'=IF(D{r}="","",F{r}-D{r}*IFERROR(VLOOKUP(B{r},Productos!$A$5:$D$204,3,FALSE),0))'
        V[f"A{r}"].number_format = "dd/mm/yyyy"
        for col in "EF": C[f"{col}{r}"].number_format = MON
        for col in "EFG": V[f"{col}{r}"].number_format = MON
        dvp.add(f"I{r}")
    R = wb.create_sheet("Resumen", 1); title(R, "Resumen del negocio", "Elegí mes y año.")
    R["A4"], R["B4"] = "Mes (1-12)", 1; R["A5"], R["B5"] = "Año", 2026
    R["B4"].fill = IN; R["B5"].fill = IN
    rows = [("Ventas del mes", f'=SUMPRODUCT((MONTH(Ventas!A5:A{N})=B4)*(YEAR(Ventas!A5:A{N})=B5)*(Ventas!A5:A{N}<>""),N(+Ventas!F5:F{N}))'),
            ("Ganancia bruta del mes", f'=SUMPRODUCT((MONTH(Ventas!A5:A{N})=B4)*(YEAR(Ventas!A5:A{N})=B5)*(Ventas!A5:A{N}<>""),N(+Ventas!G5:G{N}))'),
            ("Compras del mes", f'=SUMPRODUCT((MONTH(Compras!A5:A{N})=B4)*(YEAR(Compras!A5:A{N})=B5)*(Compras!A5:A{N}<>""),N(+Compras!F5:F{N}))'),
            ("Ventas totales (histórico)", f"=SUM(Ventas!F5:F{N})"),
            ("Valor del stock actual", "=SUM(Productos!L5:L204)"),
            ("Productos a reponer", '=COUNTIF(Productos!K5:K204,"REPONER")+COUNTIF(Productos!K5:K204,"SIN STOCK")')]
    for i, (k, f) in enumerate(rows, 7):
        R[f"A{i}"] = k; R[f"B{i}"] = f; R[f"A{i}"].font = Font(bold=True)
        if i < 12: R[f"B{i}"].number_format = MON
    R.column_dimensions["A"].width = 30; R.column_dimensions["B"].width = 18
    # ejemplo
    P.append([]);
    for r, row in enumerate([("A001", "Remera algodón", 4500, 9900, 10, 3), ("A002", "Buzo frisa", 9800, 21000, 5, 2)], 5):
        for col, v in zip("ABCDFJ", row): P[f"{col}{r}"] = v
    instr(wb, "Control de Stock y Ventas", [
        "En 'Productos' cargá código, nombre, costo, precio, stock inicial y stock mínimo (hay 2 de ejemplo: borralos).",
        "Cada vez que entra mercadería, anotala en 'Compras' con el código. El nombre aparece solo.",
        "Cada venta va en 'Ventas': fecha, código y cantidad. El precio, total y ganancia se calculan solos.",
        "La columna 'Estado' te avisa en amarillo cuándo reponer y en rojo cuando no hay stock.",
        "En 'Resumen' elegí mes y año para ver ventas, ganancia y compras del mes.",
        "Funciona en Excel y en Google Sheets (Archivo > Importar)."])
    wb.save(f"{OUT}/control-stock-ventas.xlsx")

# ---------- 2. Presupuesto y Finanzas Personales ----------
def finanzas():
    wb = Workbook(); M = wb.active; M.title = "Movimientos"
    title(M, "Movimientos", "Anotá cada ingreso y gasto.")
    head(M, 4, ["Fecha", "Tipo", "Categoría", "Detalle", "Monto"], [12, 12, 20, 34, 14])
    cats_g = ["Alquiler/Vivienda", "Supermercado", "Servicios", "Transporte", "Salud", "Educación", "Salidas", "Ropa", "Tarjeta/Deudas", "Ahorro", "Otros"]
    cats_i = ["Sueldo", "Ventas/Changas", "Otros ingresos"]
    dvt = DataValidation(type="list", formula1='"Ingreso,Gasto"'); dvc = DataValidation(type="list", formula1="=Categorias!$A$2:$A$15")
    M.add_data_validation(dvt); M.add_data_validation(dvc)
    N = 600
    for r in range(5, N + 1):
        for col in "ABCDE": M[f"{col}{r}"].fill = IN
        M[f"A{r}"].number_format = "dd/mm/yyyy"; M[f"E{r}"].number_format = MON
        dvt.add(f"B{r}"); dvc.add(f"C{r}")
    K = wb.create_sheet("Categorias"); K["A1"], K["B1"] = "Categoría", "Presupuesto mensual"; K["A1"].font = K["B1"].font = Font(bold=True)
    for i, c in enumerate(cats_i + cats_g, 2):
        K[f"A{i}"] = c; K[f"B{i}"].fill = IN; K[f"B{i}"].number_format = MON
    K.column_dimensions["A"].width = 22; K.column_dimensions["B"].width = 20
    R = wb.create_sheet("Mes", 1); title(R, "Tablero del mes", "Elegí mes y año.")
    R["A4"], R["B4"], R["A5"], R["B5"] = "Mes (1-12)", 1, "Año", 2026; R["B4"].fill = R["B5"].fill = IN
    cond = f'(MONTH(Movimientos!$A$5:$A${N})=$B$4)*(YEAR(Movimientos!$A$5:$A${N})=$B$5)*(Movimientos!$A$5:$A${N}<>"")'
    R["A7"], R["B7"] = "Ingresos", f'=SUMPRODUCT({cond}*(Movimientos!$B$5:$B${N}="Ingreso"),N(+Movimientos!$E$5:$E${N}))'
    R["A8"], R["B8"] = "Gastos", f'=SUMPRODUCT({cond}*(Movimientos!$B$5:$B${N}="Gasto"),N(+Movimientos!$E$5:$E${N}))'
    R["A9"], R["B9"] = "Te queda", "=B7-B8"
    R["A10"], R["B10"] = "% ahorrado", '=IF(B7=0,"",B9/B7)'; R["B10"].number_format = "0.0%"
    for c in ("B7", "B8", "B9"): R[c].number_format = MON
    for c in ("A7", "A8", "A9", "A10"): R[c].font = Font(bold=True)
    head(R, 12, ["Categoría", "Gastado", "Presupuesto", "Diferencia", "Estado"], [22, 14, 14, 14, 14]); R.freeze_panes = None
    for i, c in enumerate(cats_g, 13):
        R[f"A{i}"] = c
        R[f"B{i}"] = f'=SUMPRODUCT({cond}*(Movimientos!$B$5:$B${N}="Gasto")*(Movimientos!$C$5:$C${N}=A{i}),N(+Movimientos!$E$5:$E${N}))'
        R[f"C{i}"] = f"=IFERROR(VLOOKUP(A{i},Categorias!$A$2:$B$15,2,FALSE),0)"
        R[f"D{i}"] = f"=C{i}-B{i}"
        R[f"E{i}"] = f'=IF(C{i}=0,"",IF(B{i}>C{i},"TE PASASTE","OK"))'
        for col in "BCD": R[f"{col}{i}"].number_format = MON
    last = 12 + len(cats_g)
    R.conditional_formatting.add(f"E13:E{last}", CellIsRule(operator="equal", formula=['"TE PASASTE"'], fill=PatternFill("solid", fgColor=ROJO)))
    ch = BarChart(); ch.title = "Gasto vs presupuesto"; ch.height = 8; ch.width = 18
    ch.add_data(Reference(R, min_col=2, max_col=3, min_row=12, max_row=last), titles_from_data=True)
    ch.set_categories(Reference(R, min_col=1, min_row=13, max_row=last)); R.add_chart(ch, "G4")
    instr(wb, "Presupuesto y Finanzas Personales", [
        "En 'Categorias' poné cuánto querés gastar por mes en cada rubro (podés renombrar categorías).",
        "En 'Movimientos' anotá cada ingreso y gasto: fecha, tipo, categoría y monto.",
        "En 'Mes' elegí mes y año: ves cuánto entró, cuánto salió, cuánto te queda y en qué te pasaste.",
        "El gráfico compara lo gastado contra lo presupuestado.",
        "Tip: cargá los gastos una vez por día, te lleva 2 minutos."])
    wb.save(f"{OUT}/presupuesto-finanzas-personales.xlsx")

# ---------- 3. Pagos y comisiones por quincena ----------
def quincena():
    wb = Workbook(); E = wb.active; E.title = "Personal"
    title(E, "Personal", "Cargá a cada persona y cómo se le paga.")
    head(E, 4, ["Nombre", "Tarifa por tarea", "Tarifa por hora", "% comisión"], [22, 16, 16, 12])
    for r in range(5, 35):
        for col in "ABCD": E[f"{col}{r}"].fill = IN
        E[f"B{r}"].number_format = E[f"C{r}"].number_format = MON; E[f"D{r}"].number_format = "0.0%"
    for r, row in enumerate([("Juan", 3000, 2500, 0.05), ("Ana", 3500, 2800, 0.05)], 5):
        for col, v in zip("ABCD", row): E[f"{col}{r}"] = v
    D = wb.create_sheet("Registro diario"); title(D, "Registro diario", "Una fila por persona por día.")
    head(D, 4, ["Fecha", "Nombre", "Tareas", "Horas", "Ventas generadas", "Adelanto", "Quincena", "A pagar"], [12, 22, 10, 10, 16, 12, 22, 14])
    dv = DataValidation(type="list", formula1="=Personal!$A$5:$A$34"); D.add_data_validation(dv)
    N = 1000
    for r in range(5, N + 1):
        for col in "ABCDEF": D[f"{col}{r}"].fill = IN
        D[f"A{r}"].number_format = "dd/mm/yyyy"; dv.add(f"B{r}")
        D[f"G{r}"] = f'=IF(A{r}="","",TEXT(MONTH(A{r}),"00")&"/"&YEAR(A{r})&IF(DAY(A{r})<=15," - 1ra"," - 2da"))'
        D[f"H{r}"] = (f'=IF(B{r}="","",C{r}*IFERROR(VLOOKUP(B{r},Personal!$A$5:$D$34,2,FALSE),0)'
                      f'+D{r}*IFERROR(VLOOKUP(B{r},Personal!$A$5:$D$34,3,FALSE),0)'
                      f'+E{r}*IFERROR(VLOOKUP(B{r},Personal!$A$5:$D$34,4,FALSE),0)-F{r})')
        for col in "EFH": D[f"{col}{r}"].number_format = MON
    L = wb.create_sheet("Liquidación", 1); title(L, "Liquidación de quincena", "Elegí la quincena con el formato mm/aaaa - 1ra o 2da (ej: 01/2026 - 1ra).")
    L["A4"], L["B4"] = "Quincena", "01/2026 - 1ra"; L["B4"].fill = IN; L["A4"].font = Font(bold=True)
    head(L, 6, ["Nombre", "Tareas", "Horas", "Ventas", "Adelantos", "TOTAL A PAGAR"], [22, 12, 12, 16, 14, 18]); L.freeze_panes = None
    rg = lambda c: f"'Registro diario'!${c}$5:${c}${N}"
    for i in range(7, 37):
        p = i - 2
        L[f"A{i}"] = f'=IF(Personal!A{p}="","",Personal!A{p})'
        for col, src in zip("BCDE", "CDEF"):
            L[f"{col}{i}"] = f'=IF(A{i}="","",SUMIFS({rg(src)},{rg("B")},A{i},{rg("G")},$B$4))'
        L[f"F{i}"] = f'=IF(A{i}="","",SUMIFS({rg("H")},{rg("B")},A{i},{rg("G")},$B$4))'
        for col in "DEF": L[f"{col}{i}"].number_format = MON
        L[f"F{i}"].font = Font(bold=True)
    L["E38"], L["F38"] = "TOTAL", "=SUM(F7:F36)"; L["E38"].font = L["F38"].font = Font(bold=True); L["F38"].number_format = MON
    instr(wb, "Pagos y Comisiones por Quincena", [
        "En 'Personal' cargá a cada persona: lo que cobra por tarea, por hora y su % de comisión (dejá en 0 lo que no use).",
        "En 'Registro diario' anotá cada día qué hizo cada uno: tareas, horas, ventas y adelantos.",
        "La quincena se calcula sola según la fecha (1 al 15 = 1ra, 16 a fin de mes = 2da).",
        "En 'Liquidación' escribí la quincena (ej: 01/2026 - 1ra) y ves cuánto pagarle a cada uno, ya descontados los adelantos.",
        "Ideal para comercios, talleres, delivery, limpieza, vendedores y equipos con pago por tarea."])
    wb.save(f"{OUT}/pagos-comisiones-quincena.xlsx")

# ---------- 4. Presupuestos y cotizaciones para clientes ----------
def presupuestos():
    import datetime
    wb = Workbook(); P = wb.active; P.title = "Presupuesto"
    title(P, "Presupuesto / Cotización", "Completá los datos y los ítems. Subtotales, descuentos, IVA y total se calculan solos.")
    D = wb.create_sheet("Datos"); title(D, "Datos del negocio y del cliente", "Se completan una vez y salen en cada presupuesto.")
    D.column_dimensions["A"].width = 26; D.column_dimensions["B"].width = 40
    datos = [(4, "NEGOCIO", None), (5, "Nombre / Razón social", "Estudio Ejemplo"), (6, "CUIT / DNI", "20-12345678-9"), (7, "Dirección", "Av. Siempre Viva 123"),
             (8, "Teléfono", "11 5555-1234"), (9, "Email", "hola@ejemplo.com"), (11, "CLIENTE", None), (12, "Nombre / Razón social", "Cliente de Ejemplo SA"),
             (13, "CUIT / DNI", "30-98765432-1"), (14, "Dirección", "Calle Falsa 456"), (15, "Teléfono", "11 4444-5678"), (16, "Email", "cliente@ejemplo.com")]
    for r, k, v in datos:
        D[f"A{r}"] = k; D[f"A{r}"].font = Font(bold=True)
        if v is None: D[f"A{r}"].font = Font(bold=True, color=VERDE)
        else: D[f"B{r}"] = v; D[f"B{r}"].fill = IN
    labels = [(4, "Número de presupuesto", "0001", None), (5, "Fecha", datetime.date(2026, 1, 15), "dd/mm/yyyy"), (6, "Validez (días)", 15, "0"),
              (7, "Válido hasta", '=IF(B5="","",B5+B6)', "dd/mm/yyyy"), (8, "IVA %", 0.21, "0.0%"), (9, "Descuento general %", 0.05, "0.0%"),
              (10, "Condiciones de pago", "50% al aceptar, 50% a la entrega", None)]
    for r, k, v, f in labels:
        P[f"A{r}"] = k; P[f"A{r}"].font = Font(bold=True); P[f"B{r}"] = v
        if f: P[f"B{r}"].number_format = f
        if r != 7: P[f"B{r}"].fill = IN
    P["D4"], P["D5"], P["D6"] = "Negocio", "Cliente", "Email cliente"
    P["E4"], P["E5"], P["E6"] = '=IF(Datos!B5="","",Datos!B5)', '=IF(Datos!B12="","",Datos!B12)', '=IF(Datos!B16="","",Datos!B16)'
    for c in ("D4", "D5", "D6"): P[c].font = Font(bold=True)
    head(P, 12, ["Descripción", "Cantidad", "Precio unitario", "Desc. %", "Subtotal"], [42, 14, 16, 12, 18]); P.freeze_panes = None
    dvp = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", allow_blank=True,
                         error="Ingresá un porcentaje entre 0% y 100%", errorTitle="Descuento inválido"); P.add_data_validation(dvp)
    F, L = 13, 42
    for r in range(F, L + 1):
        for col in "ABCD": P[f"{col}{r}"].fill = IN
        P[f"E{r}"] = f'=IF(OR(B{r}="",C{r}=""),"",B{r}*C{r}*(1-N(D{r})))'
        P[f"C{r}"].number_format = MON; P[f"E{r}"].number_format = MON; P[f"D{r}"].number_format = "0.0%"
        dvp.add(f"D{r}")
    for r, row in enumerate([("Diseño de logo", 1, 50000, 0), ("Hosting anual", 2, 12000, 0.10), ("Mantenimiento mensual", 5, 8000, 0)], F):
        for col, v in zip("ABCD", row): P[f"{col}{r}"] = v
    tot = [(44, "Subtotal ítems", f"=SUM(E{F}:E{L})"), (45, "Descuento general", "=-E44*B9"),
           (46, "Subtotal con descuento", "=E44+E45"), (47, "IVA", "=E46*B8"), (48, "TOTAL FINAL", "=E46+E47")]
    for r, k, f in tot:
        P[f"D{r}"] = k; P[f"E{r}"] = f; P[f"E{r}"].number_format = MON; P[f"D{r}"].font = Font(bold=True)
    P["D48"].font = P["E48"].font = Font(bold=True, size=13, color=VERDE)
    P.column_dimensions["D"].width = 24
    H_ = wb.create_sheet("Historial", 2); title(H_, "Historial de presupuestos", "Una fila por presupuesto enviado. Actualizá el estado cuando el cliente responda.")
    head(H_, 4, ["N°", "Fecha", "Cliente", "Concepto", "Total", "Válido hasta", "Estado", "Fecha respuesta", "Vigencia"], [8, 12, 26, 32, 16, 13, 13, 15, 12])
    dve = DataValidation(type="list", formula1='"Enviado,Aceptado,Rechazado"', allow_blank=True, error="Elegí Enviado, Aceptado o Rechazado", errorTitle="Estado inválido")
    H_.add_data_validation(dve)
    N = 300
    ej = [("0001", datetime.date(2026, 1, 15), "Cliente de Ejemplo SA", "Logo, hosting y mantenimiento", 128284.2, datetime.date(2026, 1, 30), "Aceptado", datetime.date(2026, 1, 20)),
          ("0002", datetime.date(2026, 1, 22), "Otro Cliente SRL", "Rediseño de sitio web", 350000, datetime.date(2026, 2, 6), "Rechazado", datetime.date(2026, 2, 1)),
          ("0003", datetime.date(2026, 2, 3), "Juan Pérez", "Mantenimiento anual", 96000, datetime.date(2026, 2, 18), "Enviado", None)]
    for r in range(5, N + 1):
        for col in "ABCDEFGH": H_[f"{col}{r}"].fill = IN
        H_[f"I{r}"] = f'=IF(G{r}="","",IF(G{r}<>"Enviado","",IF(AND(F{r}<>"",TODAY()>F{r}),"VENCIDO","Vigente")))'
        for col in "BFH": H_[f"{col}{r}"].number_format = "dd/mm/yyyy"
        H_[f"E{r}"].number_format = MON; dve.add(f"G{r}")
    for r, row in enumerate(ej, 5):
        for col, v in zip("ABCDEFGH", row): H_[f"{col}{r}"] = v
    H_.conditional_formatting.add(f"G5:G{N}", CellIsRule(operator="equal", formula=['"Aceptado"'], fill=PatternFill("solid", fgColor="C6EFCE")))
    H_.conditional_formatting.add(f"G5:G{N}", CellIsRule(operator="equal", formula=['"Rechazado"'], fill=PatternFill("solid", fgColor=ROJO)))
    H_.conditional_formatting.add(f"I5:I{N}", CellIsRule(operator="equal", formula=['"VENCIDO"'], fill=PatternFill("solid", fgColor="FFE699")))
    H_["K4"], H_["L4"], H_["M4"] = "Estado", "Cantidad", "Monto"
    for c in ("K4", "L4", "M4"): H_[c].font = Font(bold=True)
    for i, est in enumerate(["Enviado", "Aceptado", "Rechazado"], 5):
        H_[f"K{i}"] = est; H_[f"L{i}"] = f'=COUNTIF($G$5:$G${N},K{i})'
        H_[f"M{i}"] = f'=SUMIF($G$5:$G${N},K{i},$E$5:$E${N})'; H_[f"M{i}"].number_format = MON
    H_["K8"], H_["L8"] = "% aceptación", '=IF(L6+L7=0,"",L6/(L6+L7))'; H_["L8"].number_format = "0.0%"; H_["K8"].font = Font(bold=True)
    H_.column_dimensions["K"].width = 14; H_.column_dimensions["L"].width = 12; H_.column_dimensions["M"].width = 18
    instr(wb, "Presupuestos y Cotizaciones para Clientes", [
        "En 'Datos' cargá los datos de tu negocio y del cliente (hay datos de ejemplo: reemplazalos).",
        "En 'Presupuesto' completá número, fecha, validez en días, IVA (21% por defecto) y descuento general. La fecha de vencimiento se calcula sola.",
        "Cargá los ítems: descripción, cantidad, precio unitario y descuento % por ítem (opcional). El subtotal de cada línea se calcula solo.",
        "Abajo ves el subtotal, el descuento general, el IVA y el TOTAL FINAL. Si no cobrás IVA, poné 0% en la celda de IVA.",
        "Cuando envíes el presupuesto, copiá número, fecha, cliente y total en 'Historial' y marcá el estado: Enviado, Aceptado o Rechazado.",
        "En 'Historial' ves cuántos presupuestos tenés por estado, los montos y tu % de aceptación; los enviados que pasaron su fecha se marcan VENCIDO.",
        "Para imprimir o mandar en PDF: Archivo > Imprimir (o Guardar como PDF) desde la hoja 'Presupuesto'.",
        "Funciona en Excel y en Google Sheets (Archivo > Importar)."])
    wb.save(f"{OUT}/presupuestos.xlsx")

def caja():
    wb = Workbook(); M = wb.active; M.title = "Movimientos"
    title(M, "Movimientos de caja", "Una fila por movimiento. Completá fecha, concepto, tipo, medio de pago y monto.")
    head(M, 4, ["Fecha", "Concepto", "Tipo", "Medio de pago", "Monto", "Observaciones", "Monto con signo"], [13, 34, 12, 18, 16, 34, 18])
    dvt = DataValidation(type="list", formula1='"Ingreso,Egreso"', allow_blank=True, error="Elegí Ingreso o Egreso", errorTitle="Tipo inválido")
    dvm = DataValidation(type="list", formula1='"Efectivo,Débito,Crédito,Transferencia,MercadoPago"', allow_blank=True,
                         error="Elegí un medio de pago de la lista", errorTitle="Medio inválido")
    dvf = DataValidation(type="date", operator="greaterThan", formula1="36526", allow_blank=True, error="Ingresá una fecha válida (dd/mm/aaaa)", errorTitle="Fecha inválida")
    dvn = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True, error="Ingresá el monto en positivo; el tipo define si suma o resta", errorTitle="Monto inválido")
    for d in (dvt, dvm, dvf, dvn): M.add_data_validation(d)
    N = 300
    for r in range(5, N + 1):
        for col in "ABCDEF": M[f"{col}{r}"].fill = IN
        M[f"A{r}"].number_format = "dd/mm/yyyy"; M[f"E{r}"].number_format = MON; M[f"G{r}"].number_format = MON
        M[f"G{r}"] = f'=IF(OR(E{r}="",C{r}=""),"",IF(C{r}="Ingreso",E{r},-E{r}))'
        dvt.add(f"C{r}"); dvm.add(f"D{r}"); dvf.add(f"A{r}"); dvn.add(f"E{r}")
    M.conditional_formatting.add(f"C5:C{N}", CellIsRule(operator="equal", formula=['"Ingreso"'], fill=PatternFill("solid", fgColor="C6EFCE")))
    M.conditional_formatting.add(f"C5:C{N}", CellIsRule(operator="equal", formula=['"Egreso"'], fill=PatternFill("solid", fgColor=ROJO)))
    rng = lambda c: f"Movimientos!${c}$5:${c}${N}"

    C = wb.create_sheet("Cierre diario"); title(C, "Cierre de caja diario", "Una fila por día. Cargá la fecha y, al cerrar, el efectivo que contaste en el cajón.")
    head(C, 4, ["Fecha", "Saldo inicial", "Ingresos en efectivo", "Egresos en efectivo", "Saldo teórico", "Efectivo contado", "Diferencia", "Estado"], [13, 16, 18, 18, 16, 18, 16, 14])
    dvc = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True, error="Ingresá un monto mayor o igual a 0", errorTitle="Monto inválido")
    dvd = DataValidation(type="date", operator="greaterThan", formula1="36526", allow_blank=True, error="Ingresá una fecha válida (dd/mm/aaaa)", errorTitle="Fecha inválida")
    C.add_data_validation(dvc); C.add_data_validation(dvd)
    D = 370
    for r in range(5, D + 1):
        for col in "AF": C[f"{col}{r}"].fill = IN
        if r == 5:
            C["B5"].fill = IN
            C["B5"].number_format = MON
        else:
            C[f"B{r}"] = f'=IF(A{r}="","",IF(F{r-1}<>"",F{r-1},IF(E{r-1}<>"",E{r-1},0)))'
        C[f"C{r}"] = f'=IF(A{r}="","",SUMIFS({rng("E")},{rng("A")},A{r},{rng("C")},"Ingreso",{rng("D")},"Efectivo"))'
        C[f"D{r}"] = f'=IF(A{r}="","",SUMIFS({rng("E")},{rng("A")},A{r},{rng("C")},"Egreso",{rng("D")},"Efectivo"))'
        C[f"E{r}"] = f'=IF(A{r}="","",N(B{r})+C{r}-D{r})'
        C[f"G{r}"] = f'=IF(OR(A{r}="",F{r}=""),"",F{r}-E{r})'
        C[f"H{r}"] = f'=IF(OR(A{r}="",F{r}=""),"",IF(ROUND(G{r},2)=0,"OK",IF(G{r}<0,"FALTANTE","SOBRANTE")))'
        C[f"A{r}"].number_format = "dd/mm/yyyy"
        for col in "BCDEFG": C[f"{col}{r}"].number_format = MON
        C[f"H{r}"].alignment = Alignment(horizontal="center")
        dvd.add(f"A{r}"); dvc.add(f"F{r}")
    dvc.add("B5"); C.freeze_panes = "A5"
    C.conditional_formatting.add(f"H5:H{D}", CellIsRule(operator="equal", formula=['"OK"'], fill=PatternFill("solid", fgColor="C6EFCE")))
    C.conditional_formatting.add(f"H5:H{D}", CellIsRule(operator="equal", formula=['"FALTANTE"'], fill=PatternFill("solid", fgColor=ROJO)))
    C.conditional_formatting.add(f"H5:H{D}", CellIsRule(operator="equal", formula=['"SOBRANTE"'], fill=PatternFill("solid", fgColor="FFE699")))

    R = wb.create_sheet("Resumen"); title(R, "Resumen del mes", "Escribí cualquier fecha del mes que querés ver (ej. 01/03/2026).")
    R["A4"] = "Mes a resumir"; R["A4"].font = Font(bold=True); R["B4"] = None; R["B4"].fill = IN; R["B4"].number_format = "mm/yyyy"
    dvr = DataValidation(type="date", operator="greaterThan", formula1="36526", allow_blank=True, error="Ingresá una fecha válida (dd/mm/aaaa)", errorTitle="Fecha inválida")
    R.add_data_validation(dvr); dvr.add("B4")
    R["C4"] = '=IF(B4="","",DATE(YEAR(B4),MONTH(B4),1))'; R["C4"].number_format = "dd/mm/yyyy"; R["C4"].font = Font(color="FFFFFF")
    R["D4"] = '=IF(B4="","",EDATE(C4,1))'; R["D4"].number_format = "dd/mm/yyyy"; R["D4"].font = Font(color="FFFFFF")
    head(R, 6, ["Medio de pago", "Ingresos", "Egresos", "Neto"], [26, 18, 18, 18]); R.freeze_panes = None
    medios = ["Efectivo", "Débito", "Crédito", "Transferencia", "MercadoPago"]
    for i, m in enumerate(medios, 7):
        R[f"A{i}"] = m
        for col, t in (("B", "Ingreso"), ("C", "Egreso")):
            R[f"{col}{i}"] = f'=IF($B$4="","",SUMIFS({rng("E")},{rng("D")},$A{i},{rng("C")},"{t}",{rng("A")},">="&$C$4,{rng("A")},"<"&$D$4))'
        R[f"D{i}"] = f'=IF($B$4="","",B{i}-C{i})'
    R["A12"] = "TOTAL"
    for col in "BCD": R[f"{col}12"] = f'=IF($B$4="","",SUM({col}7:{col}11))'
    for c in "ABCD": R[f"{c}12"].font = Font(bold=True, color=VERDE)
    for r in range(7, 13):
        for col in "BCD": R[f"{col}{r}"].number_format = MON
    R["A14"] = "Ingresos vs egresos"; R["A14"].font = Font(bold=True, color=VERDE)
    R["A15"], R["B15"] = "Total ingresos", '=IF($B$4="","",B12)'
    R["A16"], R["B16"] = "Total egresos", '=IF($B$4="","",C12)'
    R["A17"], R["B17"] = "Resultado del mes", '=IF($B$4="","",B15-B16)'
    R["A18"], R["B18"] = "Egresos sobre ingresos", '=IF(OR($B$4="",N(B15)=0),"",B16/B15)'
    for r in (15, 16, 17): R[f"B{r}"].number_format = MON
    R["B18"].number_format = "0.0%"
    for r in range(15, 19): R[f"A{r}"].font = Font(bold=True)
    R["A19"] = "Diferencias de caja del mes"; R["A19"].font = Font(bold=True)
    R["B19"] = f'=IF($B$4="","",SUMIFS(\'Cierre diario\'!$G$5:$G${D},\'Cierre diario\'!$A$5:$A${D},">="&$C$4,\'Cierre diario\'!$A$5:$A${D},"<"&$D$4))'
    R["B19"].number_format = MON
    ch = BarChart(); ch.type = "col"; ch.title = "Ingresos y egresos por medio de pago"; ch.height = 8; ch.width = 16
    ch.add_data(Reference(R, min_col=2, max_col=3, min_row=6, max_row=11), titles_from_data=True)
    ch.set_categories(Reference(R, min_col=1, min_row=7, max_row=11)); R.add_chart(ch, "F6")

    instr(wb, "Control de Caja Diaria para Comercios", [
        "En 'Movimientos' anotá cada ingreso y egreso: fecha, concepto, tipo (Ingreso o Egreso), medio de pago (lista) y monto siempre en positivo.",
        "En 'Cierre diario' escribí la fecha de cada día en una fila nueva. Solo en la primera fila cargá el saldo inicial (lo que había en caja al empezar).",
        "Los ingresos y egresos en efectivo de cada día se traen solos desde 'Movimientos'. El saldo teórico es lo que tendría que haber en el cajón.",
        "Al cerrar, contá el efectivo real y cargalo en 'Efectivo contado'. Aparece la diferencia y el estado: OK, FALTANTE o SOBRANTE.",
        "El saldo inicial del día siguiente se toma solo del efectivo contado del día anterior (o del saldo teórico si no lo cargaste).",
        "En 'Resumen' escribí una fecha del mes que querés revisar y ves los totales por medio de pago, ingresos vs egresos y el gráfico.",
        f"Hay lugar para {N-4} movimientos y {D-4} días. Funciona en Excel y en Google Sheets (Archivo > Importar)."])
    wb.save(f"{OUT}/caja.xlsx")

def agenda():
    import datetime
    wb = Workbook(); C = wb.active; C.title = "Clientes"
    NC, NS, NT = 300, 60, 500
    title(C, "Clientes", "Una fila por cliente. Los turnos y el total gastado se calculan solos desde la hoja Turnos.")
    head(C, 4, ["Nombre", "Teléfono", "Email", "Notas", "Turnos atendidos", "Total gastado"], [28, 18, 28, 36, 16, 18])
    ejc = [("Lucía Fernández", "11 5555-0101", "lucia@ejemplo.com", "Alergia a tintura con amoníaco"),
           ("Martín Gómez", "11 5555-0202", "martin@ejemplo.com", "Prefiere turnos a la tarde"),
           ("Carolina Ruiz", "11 5555-0303", "", "Clienta nueva"),
           ("Sofía Díaz", "11 5555-0404", "sofia@ejemplo.com", "")]
    for r in range(5, NC + 1):
        for col in "ABCD": C[f"{col}{r}"].fill = IN
        C[f"E{r}"] = f'=IF(A{r}="","",COUNTIFS(Turnos!$C$5:$C${NT},A{r},Turnos!$F$5:$F${NT},"Atendido"))'
        C[f"F{r}"] = f'=IF(A{r}="","",SUMIFS(Turnos!$E$5:$E${NT},Turnos!$C$5:$C${NT},A{r},Turnos!$F$5:$F${NT},"Atendido",Turnos!$G$5:$G${NT},"Sí"))'
        C[f"F{r}"].number_format = MON; C[f"E{r}"].number_format = "0"
    for r, row in enumerate(ejc, 5):
        for col, v in zip("ABCD", row):
            if v: C[f"{col}{r}"] = v

    S = wb.create_sheet("Servicios"); title(S, "Servicios", "Lista de servicios con su duración y precio. Se usa para elegir el servicio en Turnos.")
    head(S, 4, ["Servicio", "Duración (min)", "Precio", "Turnos del mes"], [30, 16, 16, 16])
    dvdur = DataValidation(type="whole", operator="greaterThan", formula1="0", allow_blank=True, error="Ingresá minutos (número entero mayor a 0)", errorTitle="Duración inválida")
    dvpr = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True, error="Ingresá un precio mayor o igual a 0", errorTitle="Precio inválido")
    S.add_data_validation(dvdur); S.add_data_validation(dvpr)
    ejs = [("Corte de pelo", 45, 12000), ("Color", 120, 35000), ("Manicura", 60, 9000), ("Consulta", 30, 15000)]
    for r in range(5, NS + 1):
        for col in "ABC": S[f"{col}{r}"].fill = IN
        S[f"C{r}"].number_format = MON
        S[f"D{r}"] = (f'=IF(OR(A{r}="",Resumen!$C$4=""),"",COUNTIFS(Turnos!$D$5:$D${NT},A{r},Turnos!$F$5:$F${NT},"<>Cancelado",'
                      f'Turnos!$A$5:$A${NT},">="&Resumen!$C$4,Turnos!$A$5:$A${NT},"<"&Resumen!$D$4))')
        dvdur.add(f"B{r}"); dvpr.add(f"C{r}")
    for r, row in enumerate(ejs, 5):
        for col, v in zip("ABC", row): S[f"{col}{r}"] = v

    T = wb.create_sheet("Turnos"); title(T, "Turnos", "Una fila por turno. Elegí cliente y servicio de la lista; el precio se completa solo.")
    head(T, 4, ["Fecha", "Hora", "Cliente", "Servicio", "Precio", "Estado", "Pagado", "Notas"], [13, 9, 28, 26, 16, 14, 11, 34])
    dvf = DataValidation(type="date", operator="greaterThan", formula1="36526", allow_blank=True, error="Ingresá una fecha válida (dd/mm/aaaa)", errorTitle="Fecha inválida")
    dvcl = DataValidation(type="list", formula1=f"=Clientes!$A$5:$A${NC}", allow_blank=True, error="Elegí un cliente cargado en la hoja Clientes", errorTitle="Cliente inválido")
    dvsv = DataValidation(type="list", formula1=f"=Servicios!$A$5:$A${NS}", allow_blank=True, error="Elegí un servicio cargado en la hoja Servicios", errorTitle="Servicio inválido")
    dve = DataValidation(type="list", formula1='"Reservado,Atendido,Cancelado,Ausente"', allow_blank=True, error="Elegí Reservado, Atendido, Cancelado o Ausente", errorTitle="Estado inválido")
    dvp = DataValidation(type="list", formula1='"Sí,No"', allow_blank=True, error="Elegí Sí o No", errorTitle="Valor inválido")
    for d in (dvf, dvcl, dvsv, dve, dvp): T.add_data_validation(d)
    ej = [(datetime.date(2026, 3, 2), datetime.time(10, 0), "Lucía Fernández", "Corte de pelo", "Atendido", "Sí", ""),
          (datetime.date(2026, 3, 2), datetime.time(11, 0), "Martín Gómez", "Consulta", "Atendido", "Sí", "Control mensual"),
          (datetime.date(2026, 3, 3), datetime.time(15, 30), "Carolina Ruiz", "Color", "Ausente", "No", "No avisó"),
          (datetime.date(2026, 3, 4), datetime.time(16, 0), "Sofía Díaz", "Manicura", "Cancelado", "No", "Avisó con anticipación"),
          (datetime.date(2026, 3, 5), datetime.time(10, 30), "Lucía Fernández", "Color", "Atendido", "No", "Queda pendiente el pago"),
          (datetime.date(2026, 3, 9), datetime.time(17, 0), "Sofía Díaz", "Corte de pelo", "Reservado", "No", "")]
    for r in range(5, NT + 1):
        for col in "ABCDFGH": T[f"{col}{r}"].fill = IN
        T[f"E{r}"] = f'=IF(D{r}="","",IFERROR(VLOOKUP(D{r},Servicios!$A$5:$C${NS},3,FALSE),""))'
        T[f"A{r}"].number_format = "dd/mm/yyyy"; T[f"B{r}"].number_format = "hh:mm"; T[f"E{r}"].number_format = MON
        dvf.add(f"A{r}"); dvcl.add(f"C{r}"); dvsv.add(f"D{r}"); dve.add(f"F{r}"); dvp.add(f"G{r}")
    for r, (f, h, c, sv, e, pg, n) in enumerate(ej, 5):
        T[f"A{r}"], T[f"B{r}"], T[f"C{r}"], T[f"D{r}"], T[f"F{r}"], T[f"G{r}"] = f, h, c, sv, e, pg
        if n: T[f"H{r}"] = n
    for txt, color in (("Atendido", "C6EFCE"), ("Cancelado", ROJO), ("Ausente", "FFE699")):
        T.conditional_formatting.add(f"F5:F{NT}", CellIsRule(operator="equal", formula=[f'"{txt}"'], fill=PatternFill("solid", fgColor=color)))

    R = wb.create_sheet("Resumen"); title(R, "Resumen del mes", "Escribí cualquier fecha del mes que querés ver (ej. 01/03/2026).")
    R["A4"] = "Mes a resumir"; R["A4"].font = Font(bold=True); R["B4"] = datetime.date(2026, 3, 1); R["B4"].fill = IN; R["B4"].number_format = "mm/yyyy"
    dvr = DataValidation(type="date", operator="greaterThan", formula1="36526", allow_blank=True, error="Ingresá una fecha válida (dd/mm/aaaa)", errorTitle="Fecha inválida")
    R.add_data_validation(dvr); dvr.add("B4")
    R["C4"] = '=IF(B4="","",DATE(YEAR(B4),MONTH(B4),1))'; R["C4"].number_format = "dd/mm/yyyy"; R["C4"].font = Font(color="FFFFFF")
    R["D4"] = '=IF(B4="","",EDATE(C4,1))'; R["D4"].number_format = "dd/mm/yyyy"; R["D4"].font = Font(color="FFFFFF")
    head(R, 6, ["Indicador", "Valor"], [34, 22]); R.freeze_panes = None
    tr = lambda c: f"Turnos!${c}$5:${c}${NT}"
    mes = f'{tr("A")},">="&$C$4,{tr("A")},"<"&$D$4'
    cnt = lambda est: f'=IF($B$4="","",COUNTIFS({mes},{tr("F")},"{est}"))'
    filas = [("Turnos del mes", f'=IF($B$4="","",COUNTIFS({mes}))', "0"),
             ("Atendidos", cnt("Atendido"), "0"),
             ("Cancelados", cnt("Cancelado"), "0"),
             ("Ausentes", cnt("Ausente"), "0"),
             ("Cancelados + ausentes", '=IF($B$4="","",B9+B10)', "0"),
             ("% de ausentismo", '=IF(OR($B$4="",N(B7)=0),"",B10/B7)', "0.0%"),
             ("Ingresos cobrados", f'=IF($B$4="","",SUMIFS({tr("E")},{mes},{tr("F")},"Atendido",{tr("G")},"Sí"))', MON),
             ("Pendiente de cobro (atendidos)", f'=IF($B$4="","",SUMIFS({tr("E")},{mes},{tr("F")},"Atendido",{tr("G")},"No"))', MON),
             ("Servicio más pedido", f'=IF($B$4="","",IF(MAX(Servicios!$D$5:$D${NS})=0,"",INDEX(Servicios!$A$5:$A${NS},MATCH(MAX(Servicios!$D$5:$D${NS}),Servicios!$D$5:$D${NS},0))))', None)]
    for i, (k, f, nf) in enumerate(filas, 7):
        R[f"A{i}"] = k; R[f"A{i}"].font = Font(bold=True); R[f"B{i}"] = f
        if nf: R[f"B{i}"].number_format = nf
        R[f"B{i}"].alignment = Alignment(horizontal="right")
    R["A13"].font = R["B13"].font = Font(bold=True, color=VERDE)

    instr(wb, "Agenda de Turnos y Clientes", [
        "En 'Servicios' cargá lo que ofrecés: nombre, duración en minutos y precio (hay ejemplos: reemplazalos).",
        "En 'Clientes' anotá nombre, teléfono, email y notas de cada cliente. Los turnos atendidos y el total gastado se calculan solos.",
        "En 'Turnos' cargá una fila por turno: fecha, hora, y elegí el cliente y el servicio de la lista desplegable. El precio se completa solo.",
        "Actualizá el estado del turno: Reservado, Atendido, Cancelado o Ausente. Marcá 'Pagado' con Sí o No cuando cobres.",
        "Si un cliente o servicio nuevo no aparece en la lista, primero cargalo en 'Clientes' o 'Servicios'.",
        "En 'Resumen' escribí una fecha del mes que querés revisar y ves turnos, atendidos, cancelados, ausentismo, ingresos cobrados y el servicio más pedido.",
        f"Hay lugar para {NC-4} clientes, {NS-4} servicios y {NT-4} turnos. Funciona en Excel y en Google Sheets (Archivo > Importar)."])
    wb.move_sheet("Resumen", offset=0)
    wb.save(f"{OUT}/agenda.xlsx")

def emprendimiento():
    import datetime
    wb = Workbook(); N = 500
    dvf = DataValidation(type="date", operator="greaterThan", formula1="36526", allow_blank=True, error="Ingresá una fecha válida (dd/mm/aaaa)", errorTitle="Fecha inválida")
    dvn = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True, error="Ingresá el monto en positivo (mayor o igual a 0)", errorTitle="Monto inválido")
    hojas = [("Ingresos", "Ingresos", "Una fila por ingreso. Completá fecha, concepto, categoría y monto.",
              "Ventas de productos,Servicios,Cobro de señas,Otros ingresos", "Elegí una categoría de la lista", 
              [(datetime.date(2026, 3, 3), "Venta pedido mayorista", "Ventas de productos", 480000),
               (datetime.date(2026, 3, 12), "Servicio de instalación", "Servicios", 150000),
               (datetime.date(2026, 4, 8), "Venta online", "Ventas de productos", 620000)]),
             ("Costos fijos", "Costos fijos", "Gastos que pagás todos los meses, ventas o no: alquiler, sueldos, internet.",
              "Alquiler,Sueldos,Servicios (luz, internet),Impuestos y monotributo,Seguros,Otros fijos", "Elegí una categoría de la lista",
              [(datetime.date(2026, 3, 5), "Alquiler del local", "Alquiler", 250000),
               (datetime.date(2026, 3, 10), "Internet y telefonía", "Servicios (luz, internet)", 35000),
               (datetime.date(2026, 4, 5), "Alquiler del local", "Alquiler", 250000)]),
             ("Costos variables", "Costos variables", "Gastos que cambian según cuánto vendés: mercadería, envíos, comisiones.",
              "Mercadería e insumos,Packaging,Envíos,Comisiones y cobros,Publicidad,Otros variables", "Elegí una categoría de la lista",
              [(datetime.date(2026, 3, 4), "Compra de mercadería", "Mercadería e insumos", 210000),
               (datetime.date(2026, 3, 15), "Envíos a clientes", "Envíos", 28000),
               (datetime.date(2026, 4, 9), "Compra de insumos", "Mercadería e insumos", 190000)])]
    for i, (nom, tit, sub, cats, msg, ejs) in enumerate(hojas):
        ws = wb.active if i == 0 else wb.create_sheet()
        ws.title = nom; title(ws, tit, sub)
        head(ws, 4, ["Fecha", "Concepto", "Categoría", "Monto"], [13, 38, 28, 18])
        dvc = DataValidation(type="list", formula1=f'"{cats}"', allow_blank=True, error=msg, errorTitle="Categoría inválida")
        ws.add_data_validation(dvc)
        for r in range(5, N + 1):
            for col in "ABCD": ws[f"{col}{r}"].fill = IN
            ws[f"A{r}"].number_format = "dd/mm/yyyy"; ws[f"D{r}"].number_format = MON
        dvf.add(f"A5:A{N}"); dvn.add(f"D5:D{N}"); dvc.add(f"C5:C{N}")
        for r, (f, c, k, m) in enumerate(ejs, 5):
            ws[f"A{r}"], ws[f"B{r}"], ws[f"C{r}"], ws[f"D{r}"] = f, c, k, m
    for nom in ("Ingresos", "Costos fijos", "Costos variables"):
        wb[nom].add_data_validation(dvf); wb[nom].add_data_validation(dvn)
    q = lambda h, c: f"'{h}'!${c}$5:${c}${N}"

    R = wb.create_sheet("Resumen mensual"); title(R, "Resumen mensual", "Escribí el año que querés ver. Todo se calcula solo desde las hojas de carga.")
    R["A4"] = "Año"; R["A4"].font = Font(bold=True); R["B4"] = 2026; R["B4"].fill = IN
    dva = DataValidation(type="whole", operator="between", formula1="2000", formula2="2100", allow_blank=False, error="Ingresá un año válido (ej. 2026)", errorTitle="Año inválido")
    R.add_data_validation(dva); dva.add("B4")
    head(R, 6, ["Mes", "Ingresos", "Costos fijos", "Costos variables", "Resultado", "Margen %"], [16, 18, 18, 18, 18, 12]); R.freeze_panes = None
    for m in range(1, 13):
        r = 6 + m
        R[f"A{r}"] = f"=DATE($B$4,{m},1)"; R[f"A{r}"].number_format = "mmmm yyyy"
        rango = lambda h: f'=SUMIFS({q(h, "D")},{q(h, "A")},">="&$A{r},{q(h, "A")},"<"&EDATE($A{r},1))'
        R[f"B{r}"] = rango("Ingresos"); R[f"C{r}"] = rango("Costos fijos"); R[f"D{r}"] = rango("Costos variables")
        R[f"E{r}"] = f"=B{r}-C{r}-D{r}"
        R[f"F{r}"] = f'=IF(B{r}=0,"",E{r}/B{r})'
    R["A19"] = "TOTAL"
    for col in "BCDE": R[f"{col}19"] = f"=SUM({col}7:{col}18)"
    R["F19"] = '=IF(B19=0,"",E19/B19)'
    for c in "ABCDEF": R[f"{c}19"].font = Font(bold=True, color=VERDE)
    for r in range(7, 20):
        for col in "BCDE": R[f"{col}{r}"].number_format = MON
        R[f"F{r}"].number_format = "0.0%"
    R.conditional_formatting.add("E7:E19", CellIsRule(operator="lessThan", formula=["0"], fill=PatternFill("solid", fgColor=ROJO)))
    R.conditional_formatting.add("E7:E19", CellIsRule(operator="greaterThan", formula=["0"], fill=PatternFill("solid", fgColor="C6EFCE")))
    ch = BarChart(); ch.type = "col"; ch.title = "Ingresos y costos por mes"; ch.height = 8; ch.width = 18
    ch.add_data(Reference(R, min_col=2, max_col=4, min_row=6, max_row=18), titles_from_data=True)
    ch.set_categories(Reference(R, min_col=1, min_row=7, max_row=18)); R.add_chart(ch, "H6")

    instr(wb, "Control de Gastos de un Emprendimiento", [
        "En 'Ingresos' cargá cada cobro o venta: fecha, concepto, categoría (lista) y monto siempre en positivo (hay ejemplos: reemplazalos).",
        "En 'Costos fijos' cargá los gastos que pagás todos los meses, vendas o no: alquiler, sueldos, internet, impuestos.",
        "En 'Costos variables' cargá los gastos que dependen de lo que vendés: mercadería, insumos, envíos, comisiones, publicidad.",
        "En 'Resumen mensual' escribí el año que querés ver. Se calculan solos los ingresos, costos fijos, costos variables, resultado y margen % de cada mes y del total.",
        "Resultado = ingresos - costos fijos - costos variables. Margen % = resultado sobre ingresos. Si el resultado es negativo, se marca en rojo.",
        "Las categorías se eligen de una lista desplegable; si necesitás otra, usá 'Otros' y aclará en el concepto.",
        f"Hay lugar para {N-4} filas en cada hoja de carga. Funciona en Excel y en Google Sheets (Archivo > Importar)."])
    wb.move_sheet("Resumen mensual", offset=0)
    wb.save(f"{OUT}/emprendimiento.xlsx")

def deudas():
    import datetime
    wb = Workbook(); ND = 34; NP = 500
    D = wb.active; D.title = "Deudas"
    title(D, "Mis deudas", "Una fila por deuda. Completá acreedor, saldo, tasa anual, cuota mínima y, si querés, un pago extra.")
    head(D, 4, ["Acreedor / deuda", "Saldo actual", "Tasa anual %", "Cuota mínima mensual", "Pago extra mensual", "Interés del mes", "Cuota total mensual", "Meses para cancelar", "Intereses totales estimados"],
         [30, 16, 13, 18, 16, 16, 18, 16, 20])
    dvn = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True, error="Ingresá un monto mayor o igual a 0", errorTitle="Monto inválido")
    dvt = DataValidation(type="decimal", operator="between", formula1="0", formula2="10", allow_blank=True, error="Ingresá la tasa anual como porcentaje (ej. 60%)", errorTitle="Tasa inválida")
    D.add_data_validation(dvn); D.add_data_validation(dvt)
    ejs = [("Tarjeta de crédito", 450000, 0.95, 40000, 10000), ("Préstamo personal", 1200000, 0.60, 90000, 0), ("Cuotas del celular", 180000, 0.0, 30000, 0)]
    for r in range(5, ND + 1):
        for col in "ABCDE": D[f"{col}{r}"].fill = IN
        D[f"B{r}"].number_format = MON; D[f"D{r}"].number_format = MON; D[f"E{r}"].number_format = MON
        D[f"C{r}"].number_format = "0.0%"
        D[f"F{r}"] = f'=IF(B{r}="","",B{r}*N(C{r})/12)'
        D[f"G{r}"] = f'=IF(B{r}="","",N(D{r})+N(E{r}))'
        D[f"H{r}"] = f'=IF(B{r}="","",IF(B{r}<=0,0,IFERROR(ROUNDUP(NPER(N(C{r})/12,-G{r},B{r}),0),"Cuota insuficiente")))'
        D[f"I{r}"] = f'=IF(B{r}="","",IF(B{r}<=0,0,IFERROR(MAX(0,G{r}*NPER(N(C{r})/12,-G{r},B{r})-B{r}),"Cuota insuficiente")))'
        for col in "FGI": D[f"{col}{r}"].number_format = MON
        D[f"H{r}"].number_format = "0"; D[f"H{r}"].alignment = Alignment(horizontal="center")
    dvn.add(f"B5:B{ND}"); dvn.add(f"D5:E{ND}"); dvt.add(f"C5:C{ND}")
    for r, (a, sd, t, cm, ex) in enumerate(ejs, 5):
        D[f"A{r}"], D[f"B{r}"], D[f"C{r}"], D[f"D{r}"], D[f"E{r}"] = a, sd, t, cm, ex
    D.conditional_formatting.add(f"H5:I{ND}", CellIsRule(operator="equal", formula=['"Cuota insuficiente"'], fill=PatternFill("solid", fgColor=ROJO)))

    P = wb.create_sheet("Pagos"); title(P, "Pagos realizados", "Una fila por pago. Elegí la deuda de la lista y cargá fecha y monto.")
    head(P, 4, ["Fecha", "Acreedor / deuda", "Monto pagado", "Saldo restante", "Observaciones"], [13, 30, 16, 18, 34])
    dvf = DataValidation(type="date", operator="greaterThan", formula1="36526", allow_blank=True, error="Ingresá una fecha válida (dd/mm/aaaa)", errorTitle="Fecha inválida")
    dva = DataValidation(type="list", formula1=f"=Deudas!$A$5:$A${ND}", allow_blank=True, error="Elegí una deuda cargada en la hoja 'Deudas'", errorTitle="Deuda inválida")
    P.add_data_validation(dvf); P.add_data_validation(dva); P.add_data_validation(dvn)
    for r in range(5, NP + 1):
        for col in "ABCE": P[f"{col}{r}"].fill = IN
        P[f"A{r}"].number_format = "dd/mm/yyyy"; P[f"C{r}"].number_format = MON; P[f"D{r}"].number_format = MON
        P[f"D{r}"] = f'=IF(OR(B{r}="",C{r}=""),"",MAX(0,SUMIFS(Deudas!$B$5:$B${ND},Deudas!$A$5:$A${ND},B{r})-SUMIFS($C$5:C{r},$B$5:B{r},B{r})))'
    dvf.add(f"A5:A{NP}"); dva.add(f"B5:B{NP}"); dvn.add(f"C5:C{NP}")
    for r, (f, a, m) in enumerate([(datetime.date(2026, 3, 10), "Tarjeta de crédito", 50000), (datetime.date(2026, 3, 12), "Préstamo personal", 90000), (datetime.date(2026, 4, 10), "Tarjeta de crédito", 50000)], 5):
        P[f"A{r}"], P[f"B{r}"], P[f"C{r}"] = f, a, m

    R = wb.create_sheet("Resumen"); title(R, "Resumen de deudas", "Todo se calcula solo desde las hojas 'Deudas' y 'Pagos'.")
    rd = lambda c: f"Deudas!${c}$5:${c}${ND}"
    filas = [("Deuda total", f"=SUM({rd('B')})", MON),
             ("Cuota total mensual", f"=SUM({rd('G')})", MON),
             ("Intereses del mes", f"=SUM({rd('F')})", MON),
             ("Total pagado hasta hoy", f"=SUM(Pagos!$C$5:$C${NP})", MON),
             ("Cantidad de deudas activas", f'=COUNTIF({rd("B")},">0")', "0"),
             ("Mayor tasa (método avalancha): pagá extra a", f'=IF(COUNT({rd("C")})=0,"",INDEX({rd("A")},MATCH(MAX({rd("C")}),{rd("C")},0)))', "@"),
             ("   Tasa anual de esa deuda", f'=IF(COUNT({rd("C")})=0,"",MAX({rd("C")}))', "0.0%"),
             ("Menor saldo (bola de nieve): pagá extra a", f'=IF(COUNTIF({rd("B")},">0")=0,"",INDEX({rd("A")},MATCH(_xlfn.MINIFS({rd("B")},{rd("B")},">0"),{rd("B")},0)))', "@"),
             ("   Saldo de esa deuda", f'=IF(COUNTIF({rd("B")},">0")=0,"",_xlfn.MINIFS({rd("B")},{rd("B")},">0"))', MON),
             ("Meses hasta quedar libre de deudas", f'=IF(COUNT({rd("H")})=0,"",IF(COUNTIF({rd("H")},"Cuota insuficiente")>0,"Revisá las cuotas",MAX({rd("H")})))', "0"),
             ("Intereses totales estimados", f'=IF(COUNT({rd("I")})=0,0,SUM({rd("I")}))', MON)]
    for i, (k, f, nf) in enumerate(filas, 4):
        R[f"A{i}"] = k; R[f"A{i}"].font = Font(bold=True); R[f"B{i}"] = f; R[f"B{i}"].number_format = nf
        R[f"B{i}"].alignment = Alignment(horizontal="right")
    R.column_dimensions["A"].width = 46; R.column_dimensions["B"].width = 26

    instr(wb, "Planificador de Deudas y Cuotas", [
        "En 'Deudas' cargá cada deuda: acreedor, saldo actual, tasa anual (ej. 60%), cuota mínima mensual y, si podés, un pago extra mensual (hay ejemplos: reemplazalos).",
        "Para préstamos sin interés o cuotas sin recargo, poné tasa 0%.",
        "La planilla calcula el interés del mes, la cuota total, los meses estimados para cancelar y los intereses totales, suponiendo que pagás siempre la misma cuota.",
        "Si la cuota no alcanza ni para cubrir el interés, aparece 'Cuota insuficiente' en rojo: subí la cuota o el pago extra.",
        "En 'Pagos' registrá cada pago (fecha, deuda de la lista y monto). Ves el saldo restante de esa deuda descontando tus pagos.",
        "En 'Resumen' ves la deuda total, la cuota mensual, los meses para quedar libre y dos estrategias: avalancha (pagar extra a la deuda con mayor tasa, ahorra más intereses) y bola de nieve (pagar extra a la de menor saldo, da victorias rápidas).",
        "Los cálculos son estimaciones con tasa nominal anual dividida en 12; el costo real puede variar según tu acreedor.",
        f"Hay lugar para {ND-4} deudas y {NP-4} pagos. Funciona en Excel y en Google Sheets (Archivo > Importar)."])
    wb.move_sheet("Resumen", offset=-2)
    wb.save(f"{OUT}/deudas.xlsx")

def alquileres():
    import datetime
    wb = Workbook(); NP = 34; NC = 600
    P = wb.active; P.title = "Propiedades"
    title(P, "Propiedades e inquilinos", "Una fila por contrato. Completá las celdas amarillas (hay ejemplos: reemplazalos).")
    head(P, 4, ["Propiedad", "Inquilino", "Contacto", "Inicio de contrato", "Fin de contrato", "Monto inicial", "Índice de ajuste", "Frecuencia de ajuste (meses)", "% de ajuste por período", "Día de vencimiento", "Depósito"],
         [32, 24, 22, 14, 14, 16, 14, 16, 14, 13, 16])
    dvf = DataValidation(type="date", operator="greaterThan", formula1="36526", allow_blank=True, error="Ingresá una fecha válida (dd/mm/aaaa)", errorTitle="Fecha inválida")
    dvm = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True, error="Ingresá un monto mayor o igual a 0", errorTitle="Monto inválido")
    dvi = DataValidation(type="list", formula1='"ICL,IPC,Casa Propia,Fijo,Otro"', allow_blank=True, error="Elegí un índice de la lista", errorTitle="Índice inválido")
    dvq = DataValidation(type="whole", operator="between", formula1="0", formula2="60", allow_blank=True, error="Ingresá meses (0 si no hay ajuste)", errorTitle="Frecuencia inválida")
    dvp = DataValidation(type="decimal", operator="between", formula1="0", formula2="5", allow_blank=True, error="Ingresá el porcentaje (ej. 15%)", errorTitle="Porcentaje inválido")
    dvd = DataValidation(type="whole", operator="between", formula1="1", formula2="31", allow_blank=True, error="Ingresá un día entre 1 y 31", errorTitle="Día inválido")
    for d in (dvf, dvm, dvi, dvq, dvp, dvd): P.add_data_validation(d)
    ejp = [("Depto 2B - Av. Rivadavia 1200", "Ana Pereyra", "11 5555-1111", datetime.date(2026, 1, 1), datetime.date(2027, 12, 31), 400000, "ICL", 6, 0.15, 5, 400000),
           ("Casa - Los Aromos 45", "Carlos Méndez", "11 5555-2222", datetime.date(2025, 9, 1), datetime.date(2026, 12, 31), 650000, "IPC", 12, 0.30, 10, 650000),
           ("Local 3 - Galería Centro", "Estudio Rossi SRL", "11 5555-3333", datetime.date(2026, 3, 1), datetime.date(2029, 2, 28), 900000, "Fijo", 3, 0.08, 1, 1800000)]
    for r in range(5, NP + 1):
        for col in "ABCDEFGHIJK": P[f"{col}{r}"].fill = IN
        P[f"D{r}"].number_format = "dd/mm/yyyy"; P[f"E{r}"].number_format = "dd/mm/yyyy"
        P[f"F{r}"].number_format = MON; P[f"K{r}"].number_format = MON; P[f"I{r}"].number_format = "0.0%"
    dvf.add(f"D5:E{NP}"); dvm.add(f"F5:F{NP}"); dvm.add(f"K5:K{NP}"); dvi.add(f"G5:G{NP}"); dvq.add(f"H5:H{NP}"); dvp.add(f"I5:I{NP}"); dvd.add(f"J5:J{NP}")
    for r, row in enumerate(ejp, 5):
        for col, v in zip("ABCDEFGHIJK", row): P[f"{col}{r}"] = v
    pr = lambda c: f"Propiedades!${c}$5:${c}${NP}"

    C = wb.create_sheet("Cobros"); title(C, "Cobros mensuales", "Una fila por mes y propiedad. Escribí el primer día del mes, elegí la propiedad y cargá lo cobrado.")
    head(C, 4, ["Mes", "Propiedad", "Inquilino", "Monto esperado", "Monto cobrado", "Fecha de pago", "Vencimiento", "Estado", "Días de atraso", "Deuda", "Fila"],
         [12, 32, 24, 16, 16, 14, 14, 12, 12, 16, 6])
    dvmes = DataValidation(type="date", operator="greaterThan", formula1="36526", allow_blank=True, error="Ingresá una fecha válida (ej. 01/10/2026)", errorTitle="Fecha inválida")
    dvpr = DataValidation(type="list", formula1=f"=Propiedades!$A$5:$A${NP}", allow_blank=True, error="Elegí una propiedad cargada en la hoja 'Propiedades'", errorTitle="Propiedad inválida")
    for d in (dvmes, dvpr): C.add_data_validation(d)
    dvmes.add(f"A5:A{NC}"); dvpr.add(f"B5:B{NC}"); dvm.add(f"E5:E{NC}"); dvf.add(f"F5:F{NC}")
    ejc = [(datetime.date(2026, 10, 1), "Depto 2B - Av. Rivadavia 1200", 460000, datetime.date(2026, 10, 4)),
           (datetime.date(2026, 10, 1), "Casa - Los Aromos 45", 845000, datetime.date(2026, 10, 12)),
           (datetime.date(2026, 10, 1), "Local 3 - Galería Centro", 1049760, datetime.date(2026, 10, 1)),
           (datetime.date(2026, 11, 1), "Depto 2B - Av. Rivadavia 1200", 460000, datetime.date(2026, 11, 5)),
           (datetime.date(2026, 11, 1), "Casa - Los Aromos 45", 400000, datetime.date(2026, 11, 10)),
           (datetime.date(2026, 11, 1), "Local 3 - Galería Centro", 1049760, datetime.date(2026, 11, 3)),
           (datetime.date(2026, 12, 1), "Depto 2B - Av. Rivadavia 1200", 460000, datetime.date(2026, 12, 4)),
           (datetime.date(2026, 12, 1), "Casa - Los Aromos 45", None, None),
           (datetime.date(2026, 12, 1), "Local 3 - Galería Centro", None, None)]
    for r in range(5, NC + 1):
        for col in "ABEF": C[f"{col}{r}"].fill = IN
        C[f"K{r}"] = f'=IF(B{r}="","",IFERROR(MATCH(B{r},{pr("A")},0),""))'
        C[f"K{r}"].font = Font(color="999999")
        C[f"C{r}"] = f'=IF(K{r}="","",INDEX({pr("B")},K{r}))'
        C[f"D{r}"] = (f'=IF(OR(K{r}="",A{r}=""),"",INDEX({pr("F")},K{r})*(1+N(INDEX({pr("I")},K{r})))^IF(N(INDEX({pr("H")},K{r}))>0,'
                      f'INT(MAX(0,(YEAR(A{r})-YEAR(INDEX({pr("D")},K{r})))*12+MONTH(A{r})-MONTH(INDEX({pr("D")},K{r})))/INDEX({pr("H")},K{r})),0))')
        C[f"G{r}"] = f'=IF(OR(K{r}="",A{r}=""),"",DATE(YEAR(A{r}),MONTH(A{r}),MIN(DAY(EOMONTH(A{r},0)),MAX(1,N(INDEX({pr("J")},K{r}))))))'
        C[f"H{r}"] = f'=IF(OR(K{r}="",A{r}=""),"",IF(AND(N(E{r})>0,N(E{r})>=D{r}),"Pagado",IF(N(E{r})>0,"Parcial",IF(TODAY()>G{r},"Atrasado","Pendiente"))))'
        C[f"I{r}"] = f'=IF(H{r}="","",IF(OR(H{r}="Pendiente",H{r}="Atrasado"),MAX(0,TODAY()-G{r}),IF(F{r}="",0,MAX(0,F{r}-G{r}))))'
        C[f"J{r}"] = f'=IF(H{r}="","",IF(OR(H{r}="Atrasado",H{r}="Parcial"),D{r}-N(E{r}),0))'
        C[f"A{r}"].number_format = "mm/yyyy"
        for col in "FG": C[f"{col}{r}"].number_format = "dd/mm/yyyy"
        for col in "DEJ": C[f"{col}{r}"].number_format = MON
        C[f"I{r}"].number_format = "0"
    for r, (m, p, e, f) in enumerate(ejc, 5):
        C[f"A{r}"], C[f"B{r}"] = m, p
        if e is not None: C[f"E{r}"], C[f"F{r}"] = e, f
    for txt, color in (("Pagado", "C6EFCE"), ("Parcial", "FFE699"), ("Atrasado", ROJO)):
        C.conditional_formatting.add(f"H5:H{NC}", CellIsRule(operator="equal", formula=[f'"{txt}"'], fill=PatternFill("solid", fgColor=color)))

    A = wb.create_sheet("Ajustes"); title(A, "Ajustes de alquiler", "Se calcula solo desde 'Propiedades': cuántos ajustes ya se aplicaron, el monto vigente y el próximo aumento.")
    head(A, 4, ["Propiedad", "Monto inicial", "Inicio", "Frecuencia (meses)", "% de ajuste", "Ajustes aplicados", "Monto vigente hoy", "Próximo ajuste", "Nuevo monto desde esa fecha", "Aumento"],
         [32, 16, 14, 14, 12, 12, 18, 14, 20, 16])
    for i in range(5, NP + 1):
        g = lambda c: f"Propiedades!{c}{i}"
        A[f"A{i}"] = f'=IF({g("A")}="","",{g("A")})'
        A[f"B{i}"] = f'=IF(A{i}="","",N({g("F")}))'
        A[f"C{i}"] = f'=IF(OR(A{i}="",{g("D")}=""),"",{g("D")})'
        A[f"D{i}"] = f'=IF(A{i}="","",N({g("H")}))'
        A[f"E{i}"] = f'=IF(A{i}="","",N({g("I")}))'
        A[f"F{i}"] = f'=IF(OR(A{i}="",C{i}=""),"",IF(D{i}>0,INT(MAX(0,(YEAR(TODAY())-YEAR(C{i}))*12+MONTH(TODAY())-MONTH(C{i}))/D{i}),0))'
        A[f"G{i}"] = f'=IF(F{i}="","",B{i}*(1+E{i})^F{i})'
        A[f"H{i}"] = f'=IF(F{i}="","",IF(D{i}>0,EDATE(C{i},(F{i}+1)*D{i}),"Sin ajuste"))'
        A[f"I{i}"] = f'=IF(F{i}="","",IF(D{i}>0,G{i}*(1+E{i}),G{i}))'
        A[f"J{i}"] = f'=IF(F{i}="","",I{i}-G{i})'
        for col in "BGIJ": A[f"{col}{i}"].number_format = MON
        A[f"C{i}"].number_format = "dd/mm/yyyy"; A[f"H{i}"].number_format = "dd/mm/yyyy"; A[f"E{i}"].number_format = "0.0%"
        A[f"H{i}"].alignment = Alignment(horizontal="right")

    R = wb.create_sheet("Resumen"); title(R, "Resumen de alquileres", "Cobrado vs esperado por mes, deuda por inquilino y contratos por vencer. Todo se calcula solo.")
    R["A4"] = "Mes inicial"; R["A4"].font = Font(bold=True); R["B4"] = datetime.date(2026, 1, 1); R["B4"].fill = IN; R["B4"].number_format = "mm/yyyy"
    dvr = DataValidation(type="date", operator="greaterThan", formula1="36526", allow_blank=True, error="Ingresá una fecha válida (ej. 01/01/2026)", errorTitle="Fecha inválida")
    R.add_data_validation(dvr); dvr.add("B4")
    head(R, 6, ["Mes", "Esperado", "Cobrado", "Diferencia", "% cobrado"], [34, 18, 18, 18, 14]); R.freeze_panes = None
    cc = lambda c: f"Cobros!${c}$5:${c}${NC}"
    for i in range(12):
        r = 7 + i
        R[f"A{r}"] = f'=IF($B$4="","",EDATE(DATE(YEAR($B$4),MONTH($B$4),1),{i}))'; R[f"A{r}"].number_format = "mm/yyyy"; R[f"A{r}"].alignment = Alignment(horizontal="left")
        crit = f'{cc("A")},">="&$A{r},{cc("A")},"<"&EDATE($A{r},1)'
        R[f"B{r}"] = f'=IF($A{r}="","",SUMIFS({cc("D")},{crit}))'
        R[f"C{r}"] = f'=IF($A{r}="","",SUMIFS({cc("E")},{crit}))'
        R[f"D{r}"] = f'=IF($A{r}="","",C{r}-B{r})'
        R[f"E{r}"] = f'=IF(OR($A{r}="",N(B{r})=0),"",C{r}/B{r})'
        for col in "BCD": R[f"{col}{r}"].number_format = MON
        R[f"E{r}"].number_format = "0.0%"
    R["A19"] = "Total"; R["B19"] = "=SUM(B7:B18)"; R["C19"] = "=SUM(C7:C18)"; R["D19"] = "=C19-B19"; R["E19"] = '=IF(B19=0,"",C19/B19)'
    for col in "ABCDE": R[f"{col}19"].font = Font(bold=True, color=VERDE)
    for col in "BCD": R[f"{col}19"].number_format = MON
    R["E19"].number_format = "0.0%"
    R["A21"] = "Deuda total de inquilinos"; R["B21"] = f'=SUM({cc("J")})'; R["B21"].number_format = MON
    R["A22"] = "Contratos que vencen en los próximos 60 días"; R["B22"] = f'=COUNTIF($F$26:$F${25 + NP - 4},"Vence pronto")'
    for c in ("A21", "A22", "B21", "B22"): R[c].font = Font(bold=True)
    head(R, 25, ["Propiedad", "Inquilino", "Deuda (atrasado + parcial)", "Fin de contrato", "Días para vencer", "Aviso"], [34, 24, 24, 16, 16, 16]); R.freeze_panes = None
    for k in range(NP - 4):
        r = 26 + k; i = 5 + k
        R[f"A{r}"] = f'=IF(Propiedades!A{i}="","",Propiedades!A{i})'
        R[f"B{r}"] = f'=IF(A{r}="","",Propiedades!B{i})'
        R[f"C{r}"] = f'=IF(A{r}="","",SUMIFS({cc("J")},{cc("B")},A{r}))'
        R[f"D{r}"] = f'=IF(OR(A{r}="",Propiedades!E{i}=""),"",Propiedades!E{i})'
        R[f"E{r}"] = f'=IF(D{r}="","",D{r}-TODAY())'
        R[f"F{r}"] = f'=IF(E{r}="","",IF(E{r}<0,"Vencido",IF(E{r}<=60,"Vence pronto","")))'
        R[f"C{r}"].number_format = MON; R[f"D{r}"].number_format = "dd/mm/yyyy"; R[f"E{r}"].number_format = "0"
    R.conditional_formatting.add(f"F26:F{25 + NP - 4}", CellIsRule(operator="equal", formula=['"Vence pronto"'], fill=PatternFill("solid", fgColor="FFE699")))
    R.conditional_formatting.add(f"F26:F{25 + NP - 4}", CellIsRule(operator="equal", formula=['"Vencido"'], fill=PatternFill("solid", fgColor=ROJO)))
    R.conditional_formatting.add(f"C26:C{25 + NP - 4}", CellIsRule(operator="greaterThan", formula=["0"], fill=PatternFill("solid", fgColor=ROJO)))

    instr(wb, "Gestión de Alquileres", [
        "En 'Propiedades' cargá una fila por contrato: propiedad, inquilino, contacto, fechas, monto inicial, índice, cada cuántos meses se ajusta, % de ajuste, día de vencimiento y depósito (hay ejemplos: reemplazalos).",
        "Si el contrato no tiene ajuste, poné frecuencia 0. El % de ajuste es el aumento por período (ej. 15%).",
        "En 'Cobros' agregá una fila por mes y propiedad: escribí el primer día del mes (ej. 01/12/2026) y elegí la propiedad de la lista. El monto esperado se calcula solo con los ajustes ya aplicados.",
        "Cuando cobres, cargá el monto cobrado y la fecha de pago. El estado cambia solo: Pagado, Parcial, Pendiente (todavía no venció) o Atrasado (venció y no se cobró).",
        "Los días de atraso se calculan desde el vencimiento hasta la fecha de pago, o hasta hoy si todavía no pagó.",
        "'Ajustes' muestra el monto vigente hoy, la fecha del próximo ajuste y el nuevo monto. El % es el que cargaste: actualizalo cuando conozcas el índice real (ICL, IPC, etc.).",
        "En 'Resumen' ves lo esperado vs cobrado de 12 meses (cambiá el mes inicial), la deuda de cada inquilino y los contratos que vencen en los próximos 60 días.",
        f"Hay lugar para {NP-4} propiedades y {NC-4} cobros. Funciona en Excel y en Google Sheets (Archivo > Importar)."])
    wb.move_sheet("Resumen", offset=-3)
    wb.save(f"{OUT}/alquileres.xlsx")

def ventas_redes():
    import datetime
    wb = Workbook(); C = wb.active; C.title = "Clientes"
    NC, NP = 300, 500
    rp = lambda c: f"Pedidos!${c}$5:${c}${NP}"
    mes = f'{rp("A")},">="&DATE(Resumen!$B$5,Resumen!$B$4,1),{rp("A")},"<"&DATE(Resumen!$B$5,Resumen!$B$4+1,1)'

    title(C, "Clientes", "Una fila por cliente, sin repetir nombres. Los pedidos y el total comprado se calculan solos.")
    head(C, 4, ["Nombre", "Canal", "Teléfono / usuario", "Ciudad", "Pedidos", "Total comprado", "Comprado en el mes", "Orden"], [28, 14, 24, 20, 10, 18, 20, 8])
    dvcc = DataValidation(type="list", formula1='"Instagram,WhatsApp,Otro"', allow_blank=True, error="Elegí Instagram, WhatsApp u Otro", errorTitle="Canal inválido")
    C.add_data_validation(dvcc); dvcc.add(f"B5:B{NC}")
    for r in range(5, NC + 1):
        for col in "ABCD": C[f"{col}{r}"].fill = IN
        C[f"E{r}"] = f'=IF(A{r}="","",COUNTIFS({rp("B")},A{r}))'
        C[f"F{r}"] = f'=IF(A{r}="","",SUMIFS({rp("G")},{rp("B")},A{r}))'
        C[f"G{r}"] = f'=IF(A{r}="","",SUMIFS({rp("G")},{rp("B")},A{r},{mes}))'
        C[f"H{r}"] = f'=IF(N(G{r})>0,G{r}+ROW()/1000000,"")'  # desempata el top de clientes
        C[f"F{r}"].number_format = MON; C[f"G{r}"].number_format = MON
    C.column_dimensions["H"].hidden = True
    ejc = [("Valentina López", "Instagram", "@valen.lopez", "Córdoba"),
           ("Julieta Sosa", "WhatsApp", "351 555-0142", "Córdoba"),
           ("Nicolás Herrera", "Instagram", "@nico.herrera", "Rosario"),
           ("Camila Torres", "WhatsApp", "11 5555-0177", "Buenos Aires"),
           ("Florencia Paz", "Instagram", "@flor.paz", "Mendoza"),
           ("Diego Ramírez", "Otro", "diego@ejemplo.com", "La Plata")]
    for r, row in enumerate(ejc, 5):
        for col, v in zip("ABCD", row): C[f"{col}{r}"] = v

    P = wb.create_sheet("Pedidos"); title(P, "Pedidos", "Una fila por pedido (un producto por fila). Total, saldo y estado de pago se calculan solos.")
    head(P, 4, ["Fecha", "Cliente", "Canal", "Producto", "Cantidad", "Precio unitario", "Total", "Seña / cobrado", "Saldo pendiente", "Estado de pago", "Estado de envío", "Forma de envío", "Costo de envío"],
         [13, 26, 13, 28, 10, 16, 16, 16, 16, 15, 15, 20, 15])
    dvf = DataValidation(type="date", operator="greaterThan", formula1="36526", allow_blank=True, error="Ingresá una fecha válida (dd/mm/aaaa)", errorTitle="Fecha inválida")
    dvcl = DataValidation(type="list", formula1=f"=Clientes!$A$5:$A${NC}", allow_blank=True, error="Elegí un cliente cargado en la hoja Clientes", errorTitle="Cliente inválido")
    dvca = DataValidation(type="list", formula1='"Instagram,WhatsApp,Otro"', allow_blank=True, error="Elegí Instagram, WhatsApp u Otro", errorTitle="Canal inválido")
    dvn = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True, error="Ingresá un número mayor o igual a 0", errorTitle="Valor inválido")
    dve = DataValidation(type="list", formula1='"Preparando,Enviado,Entregado"', allow_blank=True, error="Elegí Preparando, Enviado o Entregado", errorTitle="Estado inválido")
    dvfe = DataValidation(type="list", formula1='"Correo,Moto / cadete,Retira en persona,Punto de encuentro,Otro"', allow_blank=True, error="Elegí una forma de envío de la lista", errorTitle="Envío inválido")
    for d in (dvf, dvcl, dvca, dvn, dve, dvfe): P.add_data_validation(d)
    dvf.add(f"A5:A{NP}"); dvcl.add(f"B5:B{NP}"); dvca.add(f"C5:C{NP}"); dvn.add(f"E5:F{NP}"); dvn.add(f"H5:H{NP}"); dve.add(f"K5:K{NP}"); dvfe.add(f"L5:L{NP}"); dvn.add(f"M5:M{NP}")
    for r in range(5, NP + 1):
        for col in "ABCDEFHKLM": P[f"{col}{r}"].fill = IN
        P[f"G{r}"] = f'=IF(OR(E{r}="",F{r}=""),"",E{r}*F{r})'
        P[f"I{r}"] = f'=IF(N(G{r})=0,"",MAX(0,G{r}-N(H{r})))'
        P[f"J{r}"] = f'=IF(N(G{r})=0,"",IF(N(H{r})>=G{r},"Pagado",IF(N(H{r})>0,"Parcial","Pendiente")))'
        P[f"A{r}"].number_format = "dd/mm/yyyy"
        for col in "FGHIM": P[f"{col}{r}"].number_format = MON
    d = lambda m, x: datetime.date(2026, m, x)
    ej = [(d(3, 2), "Valentina López", "Instagram", "Set de velas aromáticas", 2, 8500, 17000, "Entregado", "Moto / cadete", 2500),
          (d(3, 3), "Julieta Sosa", "WhatsApp", "Taza personalizada", 4, 6000, 12000, "Entregado", "Retira en persona", 0),
          (d(3, 5), "Nicolás Herrera", "Instagram", "Remera estampada", 3, 12000, 36000, "Enviado", "Correo", 6500),
          (d(3, 9), "Camila Torres", "WhatsApp", "Agenda artesanal", 1, 14500, 0, "Preparando", "Correo", 6500),
          (d(3, 12), "Florencia Paz", "Instagram", "Set de velas aromáticas", 1, 8500, 8500, "Enviado", "Correo", 7200),
          (d(3, 15), "Valentina López", "Instagram", "Taza personalizada", 2, 6000, 12000, "Entregado", "Punto de encuentro", 0),
          (d(3, 18), "Diego Ramírez", "Otro", "Remera estampada", 2, 12000, 10000, "Preparando", "Moto / cadete", 3000),
          (d(3, 21), "Julieta Sosa", "WhatsApp", "Agenda artesanal", 2, 14500, 29000, "Enviado", "Moto / cadete", 2500),
          (d(3, 26), "Camila Torres", "WhatsApp", "Set de velas aromáticas", 3, 8500, 10000, "Preparando", "Correo", 6500),
          (d(4, 2), "Nicolás Herrera", "Instagram", "Taza personalizada", 1, 6000, 0, "Preparando", "Correo", 6500)]
    for r, row in enumerate(ej, 5):
        for col, v in zip("ABCDEFHKLM", row): P[f"{col}{r}"] = v
    for col, txt, color in (("J", "Pagado", "C6EFCE"), ("J", "Parcial", "FFE699"), ("J", "Pendiente", ROJO), ("K", "Entregado", "C6EFCE"), ("K", "Enviado", CLARO), ("K", "Preparando", "FFE699")):
        P.conditional_formatting.add(f"{col}5:{col}{NP}", CellIsRule(operator="equal", formula=[f'"{txt}"'], fill=PatternFill("solid", fgColor=color)))

    R = wb.create_sheet("Resumen"); title(R, "Resumen del mes", "Elegí mes y año.")
    R["A4"], R["B4"], R["A5"], R["B5"] = "Mes (1-12)", 3, "Año", 2026; R["B4"].fill = R["B5"].fill = IN
    R["A4"].font = R["A5"].font = Font(bold=True)
    dvm = DataValidation(type="whole", operator="between", formula1="1", formula2="12", error="Ingresá un mes entre 1 y 12", errorTitle="Mes inválido")
    dva = DataValidation(type="whole", operator="between", formula1="2000", formula2="2100", error="Ingresá un año válido (ej. 2026)", errorTitle="Año inválido")
    R.add_data_validation(dvm); R.add_data_validation(dva); dvm.add("B4"); dva.add("B5")
    head(R, 7, ["Indicador", "Valor"], [34, 22]); R.freeze_panes = None
    filas = [("Pedidos del mes", f'=COUNTIFS({mes})', "0"),
             ("Vendido", f'=SUMIFS({rp("G")},{mes})', MON),
             ("Cobrado (de los pedidos del mes)", f'=SUMIFS({rp("H")},{mes})', MON),
             ("Pendiente de cobro", f'=SUMIFS({rp("I")},{mes})', MON),
             ("Pedidos sin enviar", f'=COUNTIFS({mes},{rp("K")},"<>Enviado",{rp("K")},"<>Entregado")', "0"),
             ("Costo de envíos", f'=SUMIFS({rp("M")},{mes})', MON)]
    for i, (k, f, nf) in enumerate(filas, 8):
        R[f"A{i}"] = k; R[f"A{i}"].font = Font(bold=True); R[f"B{i}"] = f; R[f"B{i}"].number_format = nf
    head(R, 15, ["Ventas por canal", "Vendido", "Pedidos", "% del total"], [34, 22, 12, 12]); R.freeze_panes = None
    for i, canal in enumerate(["Instagram", "WhatsApp", "Otro"], 16):
        R[f"A{i}"] = canal
        R[f"B{i}"] = f'=SUMIFS({rp("G")},{rp("C")},A{i},{mes})'; R[f"B{i}"].number_format = MON
        R[f"C{i}"] = f'=COUNTIFS({rp("C")},A{i},{mes})'
        R[f"D{i}"] = f'=IF(N($B$9)=0,"",B{i}/$B$9)'; R[f"D{i}"].number_format = "0.0%"
    head(R, 20, ["Top 5 clientes del mes", "Comprado"], [34, 22]); R.freeze_panes = None
    orden = f"Clientes!$H$5:$H${NC}"
    for n in range(1, 6):
        r = 20 + n
        pos = f"MATCH(LARGE({orden},{n}),{orden},0)"
        R[f"A{r}"] = f'=IF(COUNT({orden})<{n},"",INDEX(Clientes!$A$5:$A${NC},{pos}))'
        R[f"B{r}"] = f'=IF(COUNT({orden})<{n},"",INDEX(Clientes!$G$5:$G${NC},{pos}))'
        R[f"B{r}"].number_format = MON
    ch = BarChart(); ch.type = "col"; ch.title = "Ventas por canal"; ch.height = 7; ch.width = 14; ch.legend = None
    ch.add_data(Reference(R, min_col=2, min_row=15, max_row=18), titles_from_data=True)
    ch.set_categories(Reference(R, min_col=1, min_row=16, max_row=18)); R.add_chart(ch, "F7")

    instr(wb, "Control de Ventas por Instagram y WhatsApp", [
        "En 'Clientes' anotá nombre, canal (Instagram, WhatsApp u Otro), teléfono o usuario y ciudad (hay ejemplos: reemplazalos). No repitas nombres.",
        "En 'Pedidos' cargá una fila por pedido: fecha, cliente (lista desplegable), canal, producto, cantidad y precio unitario. El total se calcula solo.",
        "En 'Seña / cobrado' anotá todo lo que te pagaron de ese pedido. El saldo pendiente y el estado (Pagado, Parcial o Pendiente) salen solos.",
        "Actualizá el estado de envío: Preparando, Enviado o Entregado. Elegí la forma de envío y anotá el costo.",
        "El costo de envío se informa aparte y no se suma al total. Si se lo cobrás al cliente, cargalo como otra fila (producto 'Envío').",
        "En 'Resumen' elegí mes y año: pedidos, vendido, cobrado, pendiente, pedidos sin enviar, ventas por canal y tus 5 mejores clientes.",
        f"Hay lugar para {NC-4} clientes y {NP-4} pedidos. Funciona en Excel y en Google Sheets (Archivo > Importar)."])
    wb.save(f"{OUT}/ventas-instagram-whatsapp.xlsx")

def metas_ahorro():
    import datetime
    wb = Workbook(); M = wb.active; M.title = "Metas"
    NM, NA = 34, 500
    ap = lambda c: f"Aportes!${c}$5:${c}${NA}"

    title(M, "Metas de ahorro", "Una fila por meta, sin repetir nombres. Completá las celdas amarillas (hay ejemplos: reemplazalos).")
    head(M, 4, ["Meta", "Monto objetivo", "Fecha objetivo", "Ahorrado", "Falta", "% avance", "Meses restantes", "Aporte mensual sugerido", "Estado"],
         [30, 18, 16, 16, 16, 18, 12, 18, 14])
    dvm = DataValidation(type="decimal", operator="greaterThan", formula1="0", allow_blank=True, showErrorMessage=True, error="Ingresá un monto mayor a 0", errorTitle="Monto inválido")
    dvf = DataValidation(type="date", operator="greaterThan", formula1="36526", allow_blank=True, showErrorMessage=True, error="Ingresá una fecha válida (dd/mm/aaaa)", errorTitle="Fecha inválida")
    M.add_data_validation(dvm); M.add_data_validation(dvf); dvm.add(f"B5:B{NM}"); dvf.add(f"C5:C{NM}")
    for r in range(5, NM + 1):
        for col in "ABC": M[f"{col}{r}"].fill = IN
        M[f"D{r}"] = f'=IF(A{r}="","",SUMIF({ap("B")},A{r},{ap("C")}))'
        M[f"E{r}"] = f'=IF(OR(A{r}="",N(B{r})<=0),"",MAX(0,B{r}-D{r}))'
        M[f"F{r}"] = f'=IF(E{r}="","",IFERROR(MAX(0,MIN(1,D{r}/B{r})),""))'
        M[f"G{r}"] = f'=IF(OR(E{r}="",N(C{r})=0),"",IFERROR(IF(C{r}<TODAY(),0,MAX(1,(YEAR(C{r})-YEAR(TODAY()))*12+MONTH(C{r})-MONTH(TODAY()))),""))'
        M[f"H{r}"] = f'=IF(G{r}="","",IFERROR(E{r}/MAX(1,G{r}),""))'
        M[f"I{r}"] = f'=IF(E{r}="","",IF(E{r}=0,"Cumplida",IF(G{r}="","Sin fecha",IF(G{r}=0,"Vencida","En curso"))))'
        for col in "BDEH": M[f"{col}{r}"].number_format = MON
        M[f"C{r}"].number_format = "dd/mm/yyyy"; M[f"F{r}"].number_format = "0.0%"; M[f"G{r}"].number_format = "0"
    M.conditional_formatting.add(f"F5:F{NM}", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color=VERDE))
    for txt, color in (("Cumplida", "C6EFCE"), ("Vencida", ROJO), ("Sin fecha", "FFE699")):
        M.conditional_formatting.add(f"I5:I{NM}", CellIsRule(operator="equal", formula=[f'"{txt}"'], fill=PatternFill("solid", fgColor=color)))
    ejm = [("Fondo de emergencia", 900000, datetime.date(2027, 12, 31)),
           ("Vacaciones de invierno", 600000, datetime.date(2027, 6, 30)),
           ("Notebook nueva", 1200000, datetime.date(2027, 9, 30)),
           ("Regalo de cumpleaños", 80000, datetime.date(2027, 3, 31))]
    for r, row in enumerate(ejm, 5):
        for col, v in zip("ABC", row): M[f"{col}{r}"] = v

    A = wb.create_sheet("Aportes"); title(A, "Aportes", "Anotá cada vez que separás plata para una meta. Si la sacás, cargá el monto en negativo.")
    head(A, 4, ["Fecha", "Meta", "Monto"], [14, 30, 18])
    dvfa = DataValidation(type="date", operator="greaterThan", formula1="36526", allow_blank=True, showErrorMessage=True, error="Ingresá una fecha válida (dd/mm/aaaa)", errorTitle="Fecha inválida")
    dvl = DataValidation(type="list", formula1=f"=Metas!$A$5:$A${NM}", allow_blank=True, showErrorMessage=True, error="Elegí una meta cargada en la hoja Metas", errorTitle="Meta inválida")
    dvn = DataValidation(type="decimal", operator="between", formula1="-1000000000000", formula2="1000000000000", allow_blank=True, showErrorMessage=True, error="Ingresá un número", errorTitle="Monto inválido")
    for d in (dvfa, dvl, dvn): A.add_data_validation(d)
    dvfa.add(f"A5:A{NA}"); dvl.add(f"B5:B{NA}"); dvn.add(f"C5:C{NA}")
    for r in range(5, NA + 1):
        for col in "ABC": A[f"{col}{r}"].fill = IN
        A[f"A{r}"].number_format = "dd/mm/yyyy"; A[f"C{r}"].number_format = MON
    d = lambda m, x: datetime.date(2026, m, x)
    eja = [(d(10, 5), "Fondo de emergencia", 100000), (d(10, 6), "Vacaciones de invierno", 50000),
           (d(11, 5), "Fondo de emergencia", 100000), (d(11, 6), "Notebook nueva", 180000),
           (d(11, 10), "Regalo de cumpleaños", 40000), (d(12, 5), "Fondo de emergencia", 100000),
           (d(12, 6), "Vacaciones de invierno", 100000), (d(12, 10), "Notebook nueva", 120000),
           (d(12, 15), "Regalo de cumpleaños", 40000)]
    for r, row in enumerate(eja, 5):
        for col, v in zip("ABC", row): A[f"{col}{r}"] = v

    R = wb.create_sheet("Resumen", 0); title(R, "Resumen de tus metas", "Se calcula solo desde 'Metas' y 'Aportes'.")
    head(R, 4, ["Indicador", "Valor"], [34, 22]); R.freeze_panes = None
    mm = lambda c: f"Metas!${c}$5:${c}${NM}"
    filas = [("Total objetivo", f'=SUMIF({mm("A")},"?*",{mm("B")})', MON),
             ("Total ahorrado en tus metas", f'=SUM({mm("D")})', MON),
             ("Total que falta", f'=SUM({mm("E")})', MON),
             ("% de avance general", '=IF(N(B5)=0,"",(B5-B7)/B5)', "0.0%"),
             ("Aporte mensual sugerido (total)", f'=SUM({mm("H")})', MON),
             ("Metas cumplidas", f'=COUNTIF({mm("I")},"Cumplida")', "0"),
             ("Metas vencidas", f'=COUNTIF({mm("I")},"Vencida")', "0"),
             ("Aportes sin meta válida", f'=SUM({ap("C")})-SUM({mm("D")})', MON)]
    for i, (k, f, nf) in enumerate(filas, 5):
        R[f"A{i}"] = k; R[f"A{i}"].font = Font(bold=True); R[f"B{i}"] = f; R[f"B{i}"].number_format = nf
    R.conditional_formatting.add("B8", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color=VERDE))

    instr(wb, "Planificador de Metas de Ahorro", [
        "En 'Metas' cargá una fila por meta: nombre, monto objetivo y fecha para lograrla (hay ejemplos: reemplazalos, junto con los de 'Aportes'). No repitas nombres.",
        "Cada vez que separás plata, anotala en 'Aportes': fecha, meta (lista desplegable) y monto.",
        "En 'Metas' se calculan solos lo ahorrado, lo que falta, el % de avance (con barra) y los meses que quedan.",
        "El aporte mensual sugerido es lo que falta dividido los meses restantes (mínimo 1). Si la fecha ya pasó, la meta figura como Vencida: poné una fecha nueva.",
        "En 'Resumen' ves el total de todas tus metas. Si 'Aportes sin meta válida' no da 0, revisá que los nombres coincidan.",
        f"Hay lugar para {NM-4} metas y {NA-4} aportes. Funciona en Excel y en Google Sheets (Archivo > Importar)."])
    wb.active = 0
    wb.save(f"{OUT}/metas-ahorro.xlsx")

stock(); finanzas(); quincena(); presupuestos(); caja(); agenda(); emprendimiento(); deudas(); alquileres(); ventas_redes(); metas_ahorro(); print("ok", os.listdir(OUT))
