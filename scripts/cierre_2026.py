"""Movimientos de noviembre y diciembre, conciliados con el plan semestral."""
from decimal import Decimal

import openpyxl
import pandas as pd

from helpers import InformeMes, fmt_soles


def importe(hoja, celda):
    valor = hoja[celda].value
    if type(valor) not in (float, int):
        raise ValueError(f"Falta un monto en {hoja.title}!{celda}. Recalcula y guarda el Excel.")
    return Decimal(str(valor)).quantize(Decimal("0.01"))


def verificar(hoja, controles):
    for celda, esperado in controles.items():
        valor = importe(hoja, celda)
        if valor != esperado:
            raise ValueError(f"No cuadra {hoja.title}!{celda}: {valor} en lugar de {esperado}")


def informe(mes, inicial, entradas, salidas, nota):
    # Un mismo detalle alimenta el cálculo, las tarjetas y los gráficos.
    ingresos = sum(m for _, m, _ in entradas)
    gastos = sum(m for _, m, _, _, pago in salidas if not pago)
    pagos = sum(m for _, m, _, _, pago in salidas if pago)
    filas = [("Ingreso", nombre, float(m)) for nombre, m, _ in entradas]
    filas += [("Pago de deuda" if pago else "Egreso", nombre, float(m))
              for nombre, m, _, _, pago in salidas]
    df = pd.DataFrame(filas, columns=["Tipo", "Descripcion", "Monto"])
    info = InformeMes(
        mes=mes, ciclo="2026-2", responsable="Mateo Gaona", actualizacion="19/12/2026",
        saldo_inicial=float(inicial), ingresos=float(ingresos), egresos_op=float(gastos),
        pago_deuda=float(pagos), inversion=0.0, saldo_final=float(inicial + ingresos - gastos - pagos),
        df=df, df_ingresos=df[df.Tipo == "Ingreso"].copy(),
        df_egresos=df[df.Tipo == "Egreso"].copy(), df_inversion=df.iloc[:0].copy(),
    )
    narrativa = {
        "fuentes_ingresos": [
            {"nombre": nombre, "monto": float(m), "detalle": detalle}
            for nombre, m, detalle in entradas
        ],
        "egresos": [
            {"titulo": nombre, "monto": float(m), "categoria_ui": categoria,
             "para_que": detalle, "pago_deuda": pago}
            for nombre, m, categoria, detalle, pago in salidas
        ],
        "nota_cierre": nota,
        "fuente_titulo": "Movimientos de noviembre y diciembre de 2026",
        "fuente_detalle": "La hoja 1 contiene el detalle de noviembre y la hoja 2, los pagos de diciembre.",
    }
    return info, narrativa


def cargar_cierre(detalle, plan, octubre, deuda_octubre):
    if octubre.mes != "Octubre":
        raise ValueError("Se requiere el cierre de octubre para conciliar noviembre.")
    libro = openpyxl.load_workbook(detalle, data_only=True)
    semestre = openpyxl.load_workbook(plan, data_only=True)
    try:
        nov, dic = libro["Hoja 1"], libro["Hoja 2"]
        flujo = semestre["Flujo de Caja"]
        if (str(nov["A2"].value).strip(), str(dic["A1"].value).strip()) != ("noviembre", "diciembre"):
            raise ValueError("Revisar las hojas del detalle de noviembre y diciembre.")

        # El saldo de partida ya descuenta la deuda de octubre. O34 es un ajuste.
        ajuste = Decimal(str(deuda_octubre))
        inicial = Decimal(str(octubre.saldo_final)) - ajuste
        membresias, conexion = [
            sum(importe(nov, c.coordinate) for fila in nov[rango] for c in fila if c.value is not None)
            for rango in ("B4:B26", "C4:C26")
        ]
        premios = importe(nov, "F3")
        ingresos = membresias + conexion
        cierre_nov = inicial + ingresos - premios
        verificar(nov, {"B27": membresias, "C27": conexion, "D27": ingresos,
                        "B29": inicial, "B31": inicial + ingresos, "B33": cierre_nov})
        verificar(flujo, {"O34": ajuste, "O45": inicial, "Q9": membresias, "Q12": conexion,
                          "Q32": premios, "R45": cierre_nov})

        certificados, catering, pago, post = [importe(dic, f"G{r}") for r in range(3, 7)]
        if min(membresias, conexion, premios, certificados, catering, pago, post) < 0:
            raise ValueError("Revisar signos en el detalle de noviembre y diciembre.")
        egresos = certificados + catering + pago + post
        cierre_dic = cierre_nov - egresos
        verificar(dic, {"B2": cierre_nov, "G7": egresos, "B6": cierre_dic})
        verificar(flujo, {"S7": cierre_nov, "T33": catering, "T34": pago, "T35": post,
                          "T36": certificados, "T42": egresos, "T45": cierre_dic})
        verificar(semestre["Proyecciones"], {"F9": cierre_nov, "C10": 0, "D10": egresos,
                                               "F10": cierre_dic})

        noviembre, texto_nov = informe(
            "Noviembre", inicial,
            [("Membresías", membresias, "Aportes de los miembros durante noviembre."),
             ("Conexión 180", conexion, "Recaudación de la actividad Conexión 180.")],
            [("Premios", premios, "Premios", "Gasto en premios de noviembre.", False)],
            f"Las membresías y Conexión 180 aportaron **{fmt_soles(ingresos)}**. "
            f"Tras cubrir los premios, el saldo aumentó **{fmt_soles(ingresos - premios)}**.",
        )
        texto_nov["ajuste_inicial"] = float(ajuste)
        diciembre, texto_dic = informe(
            "Diciembre", cierre_nov, [],
            [("Certificados", certificados, "Certificados", "Gastos de certificación.", False),
             ("Catering de 180 Talks", catering, "180 Talks", "Servicio de catering del evento.", False),
             ("Pago de deuda anterior", pago, "Pago de deuda", "Pago registrado en diciembre.", True),
             ("Post 180 Talks", post, "180 Talks", "Pago por la actividad posterior a 180 Talks.", False)],
            f"El catering y la actividad posterior a 180 Talks sumaron **{fmt_soles(catering + post)}**. "
            f"También se registraron {fmt_soles(certificados)} en certificados y "
            f"{fmt_soles(pago)} por el pago de una deuda anterior.",
        )
        texto_dic["corte"] = "19/12/2026"
        return {"noviembre": (noviembre, texto_nov), "diciembre": (diciembre, texto_dic)}
    finally:
        libro.close()
        semestre.close()
