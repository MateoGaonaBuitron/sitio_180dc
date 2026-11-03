"""Importa el registro de octubre y verifica sus totales y saldos por movimiento."""
from datetime import datetime
from decimal import Decimal
import openpyxl
import pandas as pd
from helpers import InformeMes


def cargar_octubre(path, anterior, deuda_anterior):
    with open(path, 'rb') as source:
        book = openpyxl.load_workbook(source, data_only=True)
    try:
        sheet = book['Movimientos Octubre']
        expected = ['N°', 'Fecha', 'Tipo', 'Categoría', 'Concepto', 'Ingreso (S/)', 'Egreso (S/)', 'Saldo (S/)', 'Motivo / Razón']
        if [sheet.cell(6, c).value for c in range(1, 10)] != expected:
            raise ValueError('Cambió el formato del registro de octubre')

        def money(cell, blank=False):
            value = sheet[cell].value
            if value is None and blank:
                return Decimal('0')
            if isinstance(value, bool) or not isinstance(value, (int, float)):
                raise ValueError(f'Monto ausente o inválido en {cell}')
            result = Decimal(str(value))
            if not result.is_finite():
                raise ValueError(f'Monto no finito en {cell}')
            return result.quantize(Decimal('0.01'))

        initial = money('F4')
        if initial != Decimal(str(anterior.saldo_final)):
            raise ValueError('Octubre no continúa el saldo de caja de septiembre')
        balance, income, expense = initial, Decimal('0'), Decimal('0')
        rows, fuentes, egresos = [], [], []
        row = 7
        while isinstance(sheet.cell(row, 1).value, (int, float)):
            incoming, outgoing = money(f'F{row}', True), money(f'G{row}', True)
            tipo = sheet.cell(row, 3).value
            if min(incoming, outgoing) < 0 or (incoming and outgoing):
                raise ValueError(f'Importes incompatibles en fila {row}')
            if tipo not in ('Ingreso', 'Egreso') or (tipo == 'Ingreso' and outgoing) or (tipo == 'Egreso' and incoming):
                raise ValueError(f'Tipo de movimiento incompatible en fila {row}')
            fecha = sheet.cell(row, 2).value
            if isinstance(fecha, datetime):
                if (fecha.year, fecha.month) != (2026, 10):
                    raise ValueError('Fecha fuera de octubre de 2026')
                fecha = fecha.strftime('%d/%m/%Y')
            elif fecha == 'Oct-2026 (por confirmar)':
                fecha = 'Octubre 2026'
            else:
                raise ValueError(f'Revisar fecha en fila {row}')
            title, detail, category = sheet.cell(row, 5).value, sheet.cell(row, 9).value, sheet.cell(row, 4).value
            if not all(isinstance(v, str) and v.strip() for v in (title, detail, category)):
                raise ValueError(f'Descripción incompleta en fila {row}')
            income += incoming
            expense += outgoing
            balance += incoming - outgoing
            if money(f'H{row}') != balance:
                raise ValueError(f'No cuadra el saldo de la fila {row}')
            amount = float(incoming if tipo == 'Ingreso' else outgoing)
            rows.append({'Tipo': tipo, 'Monto': amount, 'Descripcion': title, 'Categoria': category, 'Fecha': fecha})
            if tipo == 'Ingreso':
                fuentes.append({'nombre': title, 'monto': amount, 'fecha': fecha, 'categoria_ui': category, 'detalle': detail})
            else:
                egresos.append({'titulo': title, 'monto': amount, 'fecha': fecha, 'categoria_ui': category, 'para_que': detail})
            row += 1
        if not rows or sheet.cell(row, 5).value != 'TOTAL OCTUBRE':
            raise ValueError('Falta el total de movimientos de octubre')
        debt = money('F20')
        if debt != Decimal(str(deuda_anterior['monto'])):
            raise ValueError('Revisar cambio de deuda pendiente respecto de septiembre')
        for cell, expected_value in {
            f'F{row}': income, f'G{row}': expense, f'H{row}': balance,
            'F15': initial, 'F16': income, 'F17': expense, 'F18': income-expense,
            'F19': balance, 'F21': balance-debt,
        }.items():
            if money(cell) != expected_value:
                raise ValueError(f'No cuadra {cell}. Recalcula y guarda el Excel.')
        frame = pd.DataFrame(rows)
        info = InformeMes(mes='Octubre', ciclo='2026-2', responsable='Mateo Gaona', actualizacion='02/11/2026',
            saldo_inicial=float(initial), ingresos=float(income), egresos_op=float(expense), inversion=0.0,
            saldo_final=float(balance), df=frame, df_ingresos=frame[frame.Tipo=='Ingreso'].copy(),
            df_egresos=frame[frame.Tipo=='Egreso'].copy(), df_inversion=frame.iloc[:0].copy())
        narrativa = {
            'saldo_despues_de_deuda': True, 'fuentes_ingresos': fuentes, 'egresos': egresos,
            'deuda': {**deuda_anterior, 'partidas': [p.copy() for p in deuda_anterior['partidas']]},
            'nota_cierre': 'Octubre registra el cobro de las cuotas semestrales de membresía. Los gastos corresponden al premio del área ganadora de la competencia interna y a los dulces y adornos del stand pro-fondos. Continúa pendiente la deuda con la Universidad del Pacífico por el catering de 180 Talks 2026-1.',
            'fuente_titulo': 'Movimientos de octubre 2026',
            'fuente_detalle': 'Registro de ingresos, gastos, saldo de caja y deuda pendiente del mes.',
        }
        return info, narrativa
    finally:
        book.close()
