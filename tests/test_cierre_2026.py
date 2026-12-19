from pathlib import Path
import sys
import unittest
from types import SimpleNamespace

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from build import DETALLE_CIERRE, PLAN_CIERRE
from cierre_2026 import cargar_cierre


class CierreTests(unittest.TestCase):
    def test_saldos_sin_duplicar_membresias_ni_deuda(self):
        datos = cargar_cierre(ROOT / "data" / DETALLE_CIERRE, ROOT / "data" / PLAN_CIERRE,
                              SimpleNamespace(mes="Octubre", saldo_final=859.37), 38.62)
        nov, _ = datos["noviembre"]
        dic, detalle = datos["diciembre"]
        self.assertEqual((nov.saldo_inicial, nov.ingresos, nov.egresos_op, nov.pago_deuda),
                         (820.75, 196, 10.88, 0))
        self.assertEqual(nov.saldo_final, 1005.87)
        self.assertEqual(dic.saldo_inicial, nov.saldo_final)
        self.assertEqual((dic.ingresos, dic.egresos_op, dic.pago_deuda, dic.saldo_final),
                         (0, 427.08, 39.62, 539.17))
        self.assertAlmostEqual(sum(e["monto"] for e in detalle["egresos"]), 466.70)

    def test_publicacion_y_descargas(self):
        site = ROOT / "site"
        inicio = (site / "index.html").read_text(encoding="utf-8")
        self.assertIn('<div class="hero-saldo-big">S/ 539.17</div>', inicio)
        self.assertIn("S/ 1,480.00", inicio)
        for mes, saldo in [("noviembre", "1,005.87"), ("diciembre", "539.17")]:
            self.assertIn(f'href="meses/{mes}.html"', inicio)
            pagina = (site / "meses" / f"{mes}.html").read_text(encoding="utf-8")
            self.assertIn(f'<div class="hero-saldo-num">S/ {saldo}</div>', pagina)
            for archivo in (DETALLE_CIERRE, PLAN_CIERRE):
                self.assertIn(f'href="../downloads/{archivo}" download', pagina)
                self.assertEqual((ROOT / "data" / archivo).read_bytes(),
                                 (site / "downloads" / archivo).read_bytes())
