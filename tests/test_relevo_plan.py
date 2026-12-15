import os
import pathlib
import re
import shutil
import sys
import tempfile
import unittest

ROOT = pathlib.Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

_TEST_TMP_DIR = tempfile.mkdtemp(prefix="envasado_relevo_test_")
os.environ["ENVASADO_DB_PATH"] = os.path.join(_TEST_TMP_DIR, "relevo_test.db")
os.environ["ENVASADO_DISABLE_BG_TIMERS"] = "1"
os.environ["DATABASE_URL"] = ""

import app as app_module  # noqa: E402
import db_compat  # noqa: E402
import seguridad  # noqa: E402


class RelevoPlanTestCase(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        app_module.app.config["TESTING"] = True
        app_module.init_db()
        with db_compat.get_db() as conn:
            db_compat.upsert_user(conn, "sup_relevo", "SuperPass#2026", "Supervisor Relevo", rol="supervisor")
            db_compat.upsert_user(conn, "mant_relevo", "MantPass#2026", "Jefe Mant", rol="mantenimiento")
            db_compat.upsert_user(conn, "tv_relevo", "TvPass#2026", "Pantalla TV", rol="tv")

    @classmethod
    def tearDownClass(cls) -> None:
        db_compat.close_all_pools()
        shutil.rmtree(_TEST_TMP_DIR, ignore_errors=True)

    def setUp(self) -> None:
        seguridad.reset_security_state_for_tests()
        app_module.invalidate_board_cache()
        self.client = app_module.app.test_client()
        with db_compat.get_db() as conn:
            conn.execute("DELETE FROM operadores WHERE tipo_personal = 'operador'")
            conn.execute("DELETE FROM historial")
            conn.execute("DELETE FROM tablero_snapshots")

    def _login(self, username: str, password: str) -> str:
        with self.client.session_transaction() as sess:
            sess.clear()
        r_get = self.client.get("/login")
        self.assertEqual(r_get.status_code, 200)
        m = re.search(r'name="csrf_token"\s+value="([^"]+)"', r_get.get_data(as_text=True))
        self.assertIsNotNone(m)
        r_post = self.client.post(
            "/login",
            data={"username": username, "password": password, "csrf_token": m.group(1)},
            follow_redirects=False,
        )
        self.assertIn(r_post.status_code, (200, 302))
        me = self.client.get("/api/auth/me").get_json()
        self.assertTrue(me["authenticated"])
        return me["csrf_token"]

    def _create_relevo_op(self, csrf: str, nombre: str = "Jesús Pérez", grupo: str = "Grupo A") -> str:
        r = self.client.post(
            "/api/operadores",
            json={"nombre": nombre, "columna": "RELEVO", "puesto": "Relevo", "grupo": grupo},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r.status_code, 201, r.get_data(as_text=True))
        data = r.get_json()
        relevos = data["tablero"]["RELEVO"]
        found = next(o for o in relevos if o["nombre"] == nombre)
        return found["id"]

    def test_relevo_plan_crud_snapshot_and_audit(self) -> None:
        csrf = self._login("sup_relevo", "SuperPass#2026")
        op_id = self._create_relevo_op(csrf, "Jesús Pérez")

        plan = {
            "modo": "auto",
            "paso_actual": 0,
            "paradas": [
                {"linea": "L1", "puesto": "Horno", "inicio": "08:00", "fin": "09:00"},
                {"linea": "L3", "puesto": "Llenadora", "inicio": "09:00", "fin": "10:00"},
                {"linea": "L2", "puesto": "Posicionadora", "inicio": "10:00", "fin": "11:00"},
            ],
        }
        r_patch = self.client.patch(
            f"/api/operadores/{op_id}",
            json={"relevo_plan": plan},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_patch.status_code, 200, r_patch.get_data(as_text=True))
        payload = r_patch.get_json()
        op = next(o for o in payload["tablero"]["RELEVO"] if o["id"] == op_id)
        self.assertEqual(op["relevo_plan"]["modo"], "auto")
        self.assertEqual(op["relevo_plan"]["paso_actual"], 0)
        self.assertEqual(len(op["relevo_plan"]["paradas"]), 3)
        self.assertEqual(op["relevo_plan"]["paradas"][0]["linea"], "L1")
        self.assertEqual(op["relevo_plan"]["paradas"][0]["puesto"], "Horno")
        self.assertEqual(op["relevo_plan"]["paradas"][1]["linea"], "L3")
        self.assertEqual(op["relevo_plan"]["paradas"][2]["puesto"], "Posicionadora")

        # Verificar bitácora
        self.assertTrue(
            any("Ruta de relevo de Jesús Pérez" in h["descripcion"] and "L1 · Horno" in h["descripcion"] for h in payload["historial"]),
            payload["historial"],
        )

        # Verificar snapshot histórico conserva la ruta de relevo
        r_snap = self.client.get(f"/api/historial/snapshot?fecha={payload['today']}")
        self.assertEqual(r_snap.status_code, 200)
        snap = r_snap.get_json()
        self.assertTrue(snap["encontrado"])
        snap_rel = next(x for x in snap["snapshot"]["lineas"]["RELEVO"] if x["nombre"] == "Jesús Pérez")
        self.assertEqual(len(snap_rel["relevo_plan"]["paradas"]), 3)

        # Avanzar manualmente al paso 2
        plan["modo"] = "manual"
        plan["paso_actual"] = 1
        r_adv = self.client.patch(
            f"/api/operadores/{op_id}",
            json={"relevo_plan": plan},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_adv.status_code, 200)
        op_adv = next(o for o in r_adv.get_json()["tablero"]["RELEVO"] if o["id"] == op_id)
        self.assertEqual(op_adv["relevo_plan"]["modo"], "manual")
        self.assertEqual(op_adv["relevo_plan"]["paso_actual"], 1)

        # Limpiar ruta explícitamente
        r_clear = self.client.patch(
            f"/api/operadores/{op_id}",
            json={"relevo_plan": ""},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_clear.status_code, 200)
        op_cleared = next(o for o in r_clear.get_json()["tablero"]["RELEVO"] if o["id"] == op_id)
        self.assertEqual(op_cleared["relevo_plan"]["paradas"], [])

    def test_relevo_plan_validation_and_midnight_wrap(self) -> None:
        csrf = self._login("sup_relevo", "SuperPass#2026")
        op_id = self._create_relevo_op(csrf, "Carlos Relevo")

        # Línea inválida
        r_bad_line = self.client.patch(
            f"/api/operadores/{op_id}",
            json={"relevo_plan": {"paradas": [{"linea": "L99", "puesto": "Horno", "inicio": "08:00", "fin": "09:00"}]}},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_bad_line.status_code, 400)

        # Hora inválida
        r_bad_time = self.client.patch(
            f"/api/operadores/{op_id}",
            json={"relevo_plan": {"paradas": [{"linea": "L1", "puesto": "Horno", "inicio": "25:90", "fin": "09:00"}]}},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_bad_time.status_code, 400)

        # Solo hora inicio sin hora fin
        r_half_time = self.client.patch(
            f"/api/operadores/{op_id}",
            json={"relevo_plan": {"paradas": [{"linea": "L1", "puesto": "Horno", "inicio": "08:00", "fin": ""}]}},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_half_time.status_code, 400)

        # Más de 16 paradas
        too_many = [{"linea": "L1", "puesto": "Llenadora", "inicio": "", "fin": ""} for _ in range(17)]
        r_many = self.client.patch(
            f"/api/operadores/{op_id}",
            json={"relevo_plan": {"paradas": too_many}},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_many.status_code, 400)

        # Cruce de medianoche (turno nocturno T3) + parada sin horario
        r_ok = self.client.patch(
            f"/api/operadores/{op_id}",
            json={
                "relevo_plan": {
                    "modo": "auto",
                    "paso_actual": 99,
                    "paradas": [
                        {"linea": "L3", "puesto": "Horno", "inicio": "23:30", "fin": "00:30"},
                        {"linea": "L4", "puesto": "", "inicio": "", "fin": ""},
                    ],
                }
            },
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_ok.status_code, 200)
        op = next(o for o in r_ok.get_json()["tablero"]["RELEVO"] if o["id"] == op_id)
        self.assertEqual(op["relevo_plan"]["paso_actual"], 1)  # clamped to last index
        self.assertEqual(op["relevo_plan"]["paradas"][1]["puesto"], "Toda la línea")

    def test_relevo_plan_clears_on_pool_inactive_limpiar_and_enforces_rbac(self) -> None:
        csrf = self._login("sup_relevo", "SuperPass#2026")
        op1 = self._create_relevo_op(csrf, "Luis Apoyo", "Grupo A")
        op2 = self._create_relevo_op(csrf, "Pedro Apoyo", "Grupo A")
        plan = {"modo": "auto", "paso_actual": 0, "paradas": [{"linea": "L2", "puesto": "Posicionadora", "inicio": "07:00", "fin": "08:00"}]}

        for oid in (op1, op2):
            r = self.client.patch(f"/api/operadores/{oid}", json={"relevo_plan": plan}, headers={"X-CSRF-Token": csrf})
            self.assertEqual(r.status_code, 200)

        # Mover op1 a POOL limpia su ruta
        r_pool = self.client.post(
            "/api/asignaciones/mover",
            json={"operador_id": op1, "destino": "POOL"},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_pool.status_code, 200)
        op1_pool = next(o for o in r_pool.get_json()["pool"] if o["id"] == op1)
        self.assertEqual(op1_pool["relevo_plan"]["paradas"], [])

        # Marcar op2 como ausente limpia su ruta
        r_aus = self.client.patch(
            f"/api/operadores/{op2}",
            json={"estado": "ausente"},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_aus.status_code, 200)
        op2_pool = next(o for o in r_aus.get_json()["pool"] if o["id"] == op2)
        self.assertEqual(op2_pool["relevo_plan"]["paradas"], [])

        # RBAC: mantenimiento y TV no pueden modificar la ruta de un operador
        op3 = self._create_relevo_op(csrf, "Mario Relevo", "Grupo A")
        csrf_mant = self._login("mant_relevo", "MantPass#2026")
        r_mant = self.client.patch(f"/api/operadores/{op3}", json={"relevo_plan": plan}, headers={"X-CSRF-Token": csrf_mant})
        self.assertEqual(r_mant.status_code, 403)

        csrf_tv = self._login("tv_relevo", "TvPass#2026")
        r_tv = self.client.patch(f"/api/operadores/{op3}", json={"relevo_plan": plan}, headers={"X-CSRF-Token": csrf_tv})
        self.assertEqual(r_tv.status_code, 403)

    def test_index_html_native_relevo_dialog_structure(self) -> None:
        html = (ROOT / "index.html").read_text(encoding="utf-8")
        m = re.search(r'<dialog[^>]*id="modal-relevo-plan"[^>]*>', html)
        self.assertIsNotNone(m, "Debe existir el diálogo nativo #modal-relevo-plan")
        tag = m.group(0)
        self.assertIn('closedby="any"', tag)
        self.assertIn('aria-labelledby="relevo-modal-title"', tag)
        self.assertNotIn('role="dialog"', tag)
        self.assertNotIn('aria-modal', tag)
        self.assertIn("dialog.relevo-dialog:modal", html)
        self.assertIn("overscroll-behavior: contain;", html)
        self.assertIn("('closedBy' in HTMLDialogElement.prototype)", html)


if __name__ == "__main__":
    unittest.main()
