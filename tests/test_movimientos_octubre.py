from pathlib import Path
import sys
import unittest
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT/'scripts'))
from config_mes import AGOSTO
from plan_sostenibilidad import cargar_agosto_plan
from resumen_rifa import cargar_septiembre_rifa
from movimientos_octubre import cargar_octubre


class OctubreTests(unittest.TestCase):
    def test_cuadre_y_fechas(self):
        agosto, a = cargar_agosto_plan(ROOT/'data/180DC_PUCP_Plan_Sostenibilidad_2026-II.xlsx', AGOSTO)
        septiembre, s = cargar_septiembre_rifa(ROOT/'data/resumen_rifa_septiembre.xlsx', agosto, a['deuda'])
        info, n = cargar_octubre(ROOT/'data/180DC_PUCP_Movimientos_Octubre_2026.xlsx', septiembre, s['deuda'])
        self.assertEqual((info.saldo_inicial, info.ingresos, info.egresos_op, info.saldo_final), (259.37, 660, 60, 859.37))
        self.assertEqual(info.pago_deuda, 0)
        self.assertEqual(n['deuda']['monto'], 38.62)
        self.assertEqual(round(info.saldo_final-n['deuda']['monto'], 2), 820.75)
        self.assertEqual([e['monto'] for e in n['egresos']], [35, 22, 3])
        self.assertEqual(n['egresos'][0]['fecha'], '03/10/2026')
        self.assertEqual(n['fuentes_ingresos'][0]['fecha'], 'Octubre 2026')
        self.assertEqual(len(info.df), 4)

    def test_pagina_y_archivo_descargable(self):
        filename = '180DC_PUCP_Movimientos_Octubre_2026.xlsx'
        self.assertEqual((ROOT/'data'/filename).read_bytes(), (ROOT/'site/downloads'/filename).read_bytes())
        html = (ROOT/'site/meses/octubre.html').read_text(encoding='utf-8')
        for text in ['S/ 820.75', 'S/ 859.37', 'S/ 660.00', 'S/ 60.00', 'Mateo Gaona', '02/11/2026', filename]:
            self.assertIn(text, html)
        self.assertIn('meses/octubre.html', (ROOT/'site/index.html').read_text(encoding='utf-8'))


if __name__ == '__main__':
    unittest.main()
