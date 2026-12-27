"""
Pruebas de calendario festivo contractual (SINTRAMAPEPC), caché versionado y reemplazo en líneas.
"""

import os
import pathlib
import shutil
import sys
import tempfile
import threading
import unittest
from concurrent.futures import ThreadPoolExecutor
from datetime import date

ROOT = pathlib.Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

_TMP_DIR = tempfile.mkdtemp(prefix="envasado_holidays_")
os.environ.setdefault("SQLITE_DB_PATH", os.path.join(_TMP_DIR, "test_holidays.db"))
os.environ.setdefault("FLASK_SECRET_KEY", "test-secret-key-at-least-64-chars-long-0123456789abcdef0123456789")

import app as app_module  # noqa: E402
import db_compat  # noqa: E402
import observabilidad  # noqa: E402
import seguridad  # noqa: E402


class HolidaysAndMovesTestCase(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls._prev_db_path = os.environ.get("SQLITE_DB_PATH")
        os.environ["SQLITE_DB_PATH"] = os.path.join(_TMP_DIR, "test_holidays.db")
        db_compat.close_all_pools()
        app_module._db_initialized_keys.clear()
        db_compat._auth_tables_ready.clear()
        app_module.init_db()
        with db_compat.get_db() as conn:
            db_compat.upsert_user(conn, "sup_hol", "SuperPass#2026", "Supervisor Feriados", rol="supervisor")

    @classmethod
    def tearDownClass(cls) -> None:
        db_compat.close_all_pools()
        app_module._db_initialized_keys.clear()
        db_compat._auth_tables_ready.clear()
        if cls._prev_db_path is None:
            os.environ.pop("SQLITE_DB_PATH", None)
        else:
            os.environ["SQLITE_DB_PATH"] = cls._prev_db_path
        shutil.rmtree(_TMP_DIR, ignore_errors=True)

    def setUp(self) -> None:
        seguridad.reset_security_state_for_tests()
        app_module.invalidate_board_cache()
        self.client = app_module.app.test_client()

    def test_contractual_holidays_2026_and_2027(self):
        h2026 = app_module.get_contractual_holidays(2026)
        # Pascua 2026: 5 de abril -> Carnaval 16-17 feb, Semana Santa 1-4 abr
        expected_2026 = {
            date(2026, 1, 1),
            date(2026, 2, 16),
            date(2026, 2, 17),
            date(2026, 4, 1),
            date(2026, 4, 2),
            date(2026, 4, 3),
            date(2026, 4, 4),
            date(2026, 4, 19),
            date(2026, 5, 1),
            date(2026, 6, 24),
            date(2026, 6, 29),
            date(2026, 7, 5),
            date(2026, 7, 24),
            date(2026, 10, 12),
            date(2026, 10, 21),
            date(2026, 12, 24),
            date(2026, 12, 25),
            date(2026, 12, 31),
        }
        self.assertEqual(set(h2026.keys()), expected_2026)

        # Semana Santa 2026 (lun 30 mar - dom 5 abr): solo lunes 30 y martes 31 son hábiles
        self.assertEqual(app_module.count_business_days_inclusive(date(2026, 3, 30), date(2026, 4, 5)), 2)
        # Reingreso después del 31 de marzo (en plena Semana Santa) salta 1-4 abr y dom 5 -> lun 6 abr
        self.assertEqual(app_module.next_business_day(date(2026, 3, 31)), date(2026, 4, 6))

        # Navidad y fin de año 2026: jue 24, vie 25, jue 31 dic + vie 1 ene 2027
        # Rango 23 dic 2026 (mié) al 3 ene 2027 (dom): hábiles son 23, 28, 29, 30 dic = 4 días
        self.assertEqual(app_module.count_business_days_inclusive(date(2026, 12, 23), date(2027, 1, 3)), 4)
        self.assertEqual(app_module.next_business_day(date(2026, 12, 30)), date(2027, 1, 4))

        # 21 oct 2026 (miércoles, Día de Los Teques) no es hábil
        self.assertEqual(app_module.count_business_days_inclusive(date(2026, 10, 19), date(2026, 10, 23)), 4)

    def test_ttl_cache_set_if_version_rejects_stale_write(self):
        cache = observabilidad.TTLCache(default_ttl_s=15.0)
        v1 = cache.version
        cache.invalidate()
        self.assertFalse(cache.set_if_version("tablero:k", {"stale": True}, expected_version=v1))
        hit, _, _ = cache.get("tablero:k")
        self.assertFalse(hit)
        v2 = cache.version
        self.assertTrue(cache.set_if_version("tablero:k", {"fresh": True}, expected_version=v2))
        hit, val, _ = cache.get("tablero:k")
        self.assertTrue(hit)
        self.assertEqual(val, {"fresh": True})

    def test_mover_replacement_logs_and_returns_reemplazado(self):
        self.client.get("/login")
        import re
        r_get = self.client.get("/login")
        csrf_login = re.search(r'name="csrf_token"\s+value="([^"]+)"', r_get.get_data(as_text=True)).group(1)
        self.client.post("/login", data={"username": "sup_hol", "password": "SuperPass#2026", "csrf_token": csrf_login})
        csrf = self.client.get("/api/auth/me").get_json()["csrf_token"]

        r1 = self.client.post("/api/operadores", json={"nombre": "Operador Uno", "columna": "L1"}, headers={"X-CSRF-Token": csrf})
        self.assertEqual(r1.status_code, 201)
        op1_id = r1.get_json()["tablero"]["L1"][0]["id"]

        r2 = self.client.post("/api/operadores", json={"nombre": "Operador Dos", "columna": "POOL"}, headers={"X-CSRF-Token": csrf})
        self.assertEqual(r2.status_code, 201)
        op2_id = next(o["id"] for o in r2.get_json()["pool"] if o["nombre"] == "Operador Dos")

        r_rep = self.client.post(
            "/api/asignaciones/mover",
            json={"operador_id": op2_id, "destino": "L1", "posicion": 0},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_rep.status_code, 200)
        data = r_rep.get_json()
        self.assertEqual(data.get("reemplazado"), "Operador Uno")
        self.assertTrue(any("Operador Uno" in h["descripcion"] and "Nómina Disponible" in h["descripcion"] for h in data["historial"]))
        self.assertTrue(any(o["id"] == op1_id for o in data["pool"]))

    def test_cambio_turno_and_cambio_grupo_across_groups(self):
        import re
        r_get = self.client.get("/login")
        csrf_login = re.search(r'name="csrf_token"\s+value="([^"]+)"', r_get.get_data(as_text=True)).group(1)
        self.client.post("/login", data={"username": "sup_hol", "password": "SuperPass#2026", "csrf_token": csrf_login})
        csrf = self.client.get("/api/auth/me").get_json()["csrf_token"]

        # Operador del Grupo B entra a cubrir en Grupo A como cambio_turno
        r_create = self.client.post(
            "/api/operadores",
            json={"nombre": "Operador Cambio B", "columna": "POOL", "grupo": "Grupo B"},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_create.status_code, 201)
        op_id = next(o["id"] for o in r_create.get_json()["pool"] if o["nombre"] == "Operador Cambio B")

        r_move = self.client.post(
            "/api/asignaciones/mover",
            json={
                "operador_id": op_id,
                "destino": "RELEVO",
                "estado": "cambio_turno",
                "cambio_grupo": "Grupo A",
            },
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_move.status_code, 200)
        rel_op = next(o for o in r_move.get_json()["tablero"]["RELEVO"] if o["id"] == op_id)
        self.assertEqual(rel_op["estado"], "cambio_turno")
        self.assertEqual(rel_op["grupo"], "Grupo B")
        self.assertEqual(rel_op["cambio_grupo"], "Grupo A")

        # Cambiar cambio_grupo a Grupo C vía PATCH
        r_patch = self.client.patch(
            f"/api/operadores/{op_id}",
            json={"estado": "cambio_turno", "cambio_grupo": "Grupo C"},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_patch.status_code, 200)
        rel_op2 = next(o for o in r_patch.get_json()["tablero"]["RELEVO"] if o["id"] == op_id)
        self.assertEqual(rel_op2["cambio_grupo"], "Grupo C")

        # Volver a estado normal limpia cambio_grupo
        r_norm = self.client.patch(
            f"/api/operadores/{op_id}",
            json={"estado": "normal"},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_norm.status_code, 200)
        rel_op3 = next(o for o in r_norm.get_json()["tablero"]["RELEVO"] if o["id"] == op_id)
        self.assertEqual(rel_op3["estado"], "normal")
        self.assertEqual(rel_op3["cambio_grupo"], "")

    def test_relevo_unlimited_slots(self):
        import re
        r_get = self.client.get("/login")
        csrf_login = re.search(r'name="csrf_token"\s+value="([^"]+)"', r_get.get_data(as_text=True)).group(1)
        self.client.post("/login", data={"username": "sup_hol", "password": "SuperPass#2026", "csrf_token": csrf_login})
        csrf = self.client.get("/api/auth/me").get_json()["csrf_token"]

        self.assertGreaterEqual(len(app_module.SLOTS_DEFINICION["RELEVO"]), 8)

        for i in range(10):
            r = self.client.post(
                "/api/operadores",
                json={"nombre": f"Relevo Extra {i + 1}", "columna": "RELEVO"},
                headers={"X-CSRF-Token": csrf},
            )
            self.assertEqual(r.status_code, 201)

        r_high = self.client.post(
            "/api/operadores",
            json={"nombre": "Relevo Sin Limite 250", "columna": "RELEVO", "posicion": 250},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_high.status_code, 201)
        relevos = r_high.get_json()["tablero"]["RELEVO"]
        self.assertTrue(any(o["nombre"] == "Relevo Sin Limite 250" and o["posicion"] == 250 for o in relevos))

    def test_supervision_seed_move_lineas_cargo_and_import_preserve(self):
        import re
        with db_compat.get_db() as conn:
            conn.execute("UPDATE operadores SET columna = 'POOL', estado = 'normal', vacaciones_inicio = '', vacaciones_fin = '' WHERE tipo_personal = 'supervision'")
        app_module.invalidate_board_cache()
        r_get = self.client.get("/login")
        csrf_login = re.search(r'name="csrf_token"\s+value="([^"]+)"', r_get.get_data(as_text=True)).group(1)
        self.client.post("/login", data={"username": "sup_hol", "password": "SuperPass#2026", "csrf_token": csrf_login})
        csrf = self.client.get("/api/auth/me").get_json()["csrf_token"]

        board = self.client.get("/api/tablero").get_json()
        pool_sup = [o for o in board["pool"] if o.get("tipo_personal") == "supervision"]
        self.assertEqual(len(pool_sup), 8)
        raynier = next(o for o in pool_sup if "Raynier" in o["nombre"])
        self.assertEqual(raynier["nombre"], "Raynier Córdoba")
        self.assertEqual(raynier["puesto"], "Supervisor")

        # Mover 4 personas de supervisión/técnico/especialista a SUPERVISION (sin límite ni reemplazos)
        selected_ids = [o["id"] for o in pool_sup[:4]]
        for idx, op_id in enumerate(selected_ids):
            r_mv = self.client.post(
                "/api/asignaciones/mover",
                json={"operador_id": op_id, "destino": "SUPERVISION"},
                headers={"X-CSRF-Token": csrf},
            )
            self.assertEqual(r_mv.status_code, 200)
            payload = r_mv.get_json()
            self.assertEqual(len(payload["supervision"]), idx + 1)
            self.assertEqual(payload["resumen"]["supervision"], idx + 1)

        # Asignar líneas a cargo y foto a un supervisor en turno
        sup_op_id = selected_ids[0]
        r_patch = self.client.patch(
            f"/api/operadores/{sup_op_id}",
            json={
                "grupo": "Grupo A",
                "tipo_personal": "supervision",
                "lineas_cargo": ["L1", "L2"],
                "foto_url": "data:image/webp;base64,UklGRh4AAABXRUJQVlA4TBEAAAAvAAAAAAfQ//73v/+BiOh/AAA=",
            },
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_patch.status_code, 200)
        sup_updated = next(o for o in r_patch.get_json()["supervision"] if o["id"] == sup_op_id)
        self.assertEqual(sup_updated["grupo"], "Grupo A")
        self.assertEqual(sup_updated["lineas_cargo"], "L1,L2")
        self.assertTrue(sup_updated["foto_url"].startswith("data:image/webp"))

        # Limpiar líneas NO quita a supervisión ni reemplazo de importación borra supervisión
        r_clear = self.client.post("/api/tablero/limpiar_lineas", json={}, headers={"X-CSRF-Token": csrf})
        self.assertEqual(r_clear.status_code, 200)
        self.assertEqual(len(r_clear.get_json()["supervision"]), 4)

        r_imp = self.client.post(
            "/api/importar/aplicar",
            json={
                "operadores": [{"nombre": "Nuevo Operador Excel", "columna": "L1", "puesto": "Maquinista", "grupo": "Grupo A"}],
                "modo": "reemplazar",
                "destino_carga": "pool",
                "titulo": "Carga Prueba",
            },
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_imp.status_code, 200)
        after_imp = self.client.get("/api/tablero").get_json()
        self.assertEqual(len(after_imp["supervision"]), 4)
        all_sup = after_imp["supervision"] + [o for o in after_imp["pool"] if o.get("tipo_personal") == "supervision"]
        self.assertEqual(len(all_sup), 8)
        preserved = next(o for o in after_imp["supervision"] if o["id"] == sup_op_id)
        self.assertEqual(preserved["lineas_cargo"], "L1,L2")
        self.assertTrue(preserved["foto_url"].startswith("data:image/webp"))

    def test_slim_response_photo_cache_and_concurrent_multiuser_ops(self):
        import re
        r_get = self.client.get("/login")
        csrf_login = re.search(r'name="csrf_token"\s+value="([^"]+)"', r_get.get_data(as_text=True)).group(1)
        self.client.post("/login", data={"username": "sup_hol", "password": "SuperPass#2026", "csrf_token": csrf_login})
        csrf = self.client.get("/api/auth/me").get_json()["csrf_token"]

        # Crear un operador con foto WebP válida (>128 bytes para probar slim mode)
        tiny_webp = "data:image/webp;base64," + ("UklGRh4AAABXRUJQVlA4TBEAAAAvAAAAAAfQ//73v/+BiOh/AAA=" + "A" * 160)
        # Usar payload WebP real generado por PIL si está disponible, si no PNG válido >=130 chars
        import base64, io
        from PIL import Image
        buf = io.BytesIO()
        Image.new("RGB", (48, 48), (0, 120, 215)).save(buf, format="WEBP", quality=80)
        real_webp = "data:image/webp;base64," + base64.b64encode(buf.getvalue()).decode("ascii")

        r_c = self.client.post(
            "/api/operadores",
            json={"nombre": "Foto Veloz", "columna": "POOL", "foto_url": real_webp},
            headers={"X-CSRF-Token": csrf, "X-Board-Slim": "1"},
        )
        self.assertEqual(r_c.status_code, 201)
        data_c = r_c.get_json()
        self.assertGreater(data_c.get("state_version", 0), 0)
        op_slim = next(o for o in data_c["pool"] if o["nombre"] == "Foto Veloz")
        op_id = op_slim["id"]
        self.assertTrue(op_slim["foto_url"].startswith(f"/api/operadores/{op_id}/foto?v="))
        foto_v = op_slim["foto_v"]
        self.assertTrue(foto_v)

        # Endpoint de foto con caché ETag / immutable + 304
        r_f1 = self.client.get(op_slim["foto_url"])
        self.assertEqual(r_f1.status_code, 200)
        self.assertEqual(r_f1.mimetype, "image/webp")
        self.assertIn("immutable", r_f1.headers.get("Cache-Control", ""))
        etag = r_f1.headers.get("ETag")
        self.assertTrue(etag)
        r_f304 = self.client.get(op_slim["foto_url"], headers={"If-None-Match": etag})
        self.assertEqual(r_f304.status_code, 304)

        # Caché caliente inmediatamente tras mutación (version coincide)
        cached_payload, _ = app_module.get_cached_state_payload()
        self.assertEqual(cached_payload["state_version"], data_c["state_version"])

        # Crear 6 operadores para prueba concurrente multipersona (lecturas + movimientos paralelos)
        op_ids = [op_id]
        for i in range(6):
            r_op = self.client.post(
                "/api/operadores",
                json={"nombre": f"Concurrente {i}", "columna": "POOL"},
                headers={"X-CSRF-Token": csrf, "X-Board-Slim": "1"},
            )
            self.assertEqual(r_op.status_code, 201)
            op_ids.append(next(o["id"] for o in r_op.get_json()["pool"] if o["nombre"] == f"Concurrente {i}"))

        def worker(idx: int):
            c = app_module.app.test_client()
            rg = c.get("/login")
            clogin = re.search(r'name="csrf_token"\s+value="([^"]+)"', rg.get_data(as_text=True)).group(1)
            c.post("/login", data={"username": "sup_hol", "password": "SuperPass#2026", "csrf_token": clogin})
            tok = c.get("/api/auth/me").get_json()["csrf_token"]
            rtab = c.get("/api/tablero")
            if rtab.status_code != 200:
                return rtab.status_code
            rmv = c.post(
                "/api/asignaciones/mover",
                json={"operador_id": op_ids[idx % len(op_ids)], "destino": "RELEVO"},
                headers={"X-CSRF-Token": tok, "X-Board-Slim": "1"},
            )
            return rmv.status_code

        with ThreadPoolExecutor(max_workers=8) as ex:
            statuses = list(ex.map(worker, range(12)))
        self.assertTrue(all(st == 200 for st in statuses), f"Estados inesperados: {statuses}")

    def test_independent_lines_and_capacity_per_group_a_and_b(self):
        import re
        r_get = self.client.get("/login")
        csrf_login = re.search(r'name="csrf_token"\s+value="([^"]+)"', r_get.get_data(as_text=True)).group(1)
        self.client.post("/login", data={"username": "sup_hol", "password": "SuperPass#2026", "csrf_token": csrf_login})
        csrf = self.client.get("/api/auth/me").get_json()["csrf_token"]

        def create_pool(nombre, grupo, puesto="Pela paletas"):
            r = self.client.post(
                "/api/operadores",
                json={"nombre": nombre, "columna": "POOL", "grupo": grupo, "puesto": puesto},
                headers={"X-CSRF-Token": csrf},
            )
            self.assertEqual(r.status_code, 201)
            return next(o["id"] for o in r.get_json()["pool"] if o["nombre"] == nombre)

        id_a1 = create_pool("Operador GA L1", "Grupo A")
        id_b1 = create_pool("Operador GB L1", "Grupo B")

        # Ambos grupos pueden ocupar L1 casilla 0 (Pela paletas compartido L1+L2) sin desplazarse entre sí
        r_a = self.client.post(
            "/api/asignaciones/mover",
            json={"operador_id": id_a1, "destino": "L1", "posicion": 0, "target_group": "Grupo A"},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_a.status_code, 200)
        r_b = self.client.post(
            "/api/asignaciones/mover",
            json={"operador_id": id_b1, "destino": "L1", "posicion": 0, "target_group": "Grupo B"},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_b.status_code, 200)
        data_b = r_b.get_json()
        l1_ids = {o["id"] for o in data_b["tablero"]["L1"]}
        l2_ids = {o["id"] for o in data_b["tablero"]["L2"]}
        self.assertIn(id_a1, l1_ids)
        self.assertIn(id_b1, l1_ids)
        self.assertIn(id_a1, l2_ids)
        self.assertIn(id_b1, l2_ids)

        # Capacidad de SIAT (máx 4, 2 base + 2 opcionales cuando corren las 4 líneas) también es independiente por grupo
        siat_a = [create_pool(f"Siat GA {i}", "Grupo A", "Siat") for i in range(4)]
        siat_b = [create_pool(f"Siat GB {i}", "Grupo B", "Siat") for i in range(4)]
        for sid, grp in [(s, "Grupo A") for s in siat_a] + [(s, "Grupo B") for s in siat_b]:
            rm = self.client.post(
                "/api/asignaciones/mover",
                json={"operador_id": sid, "destino": "SIAT", "target_group": grp},
                headers={"X-CSRF-Token": csrf},
            )
            self.assertEqual(rm.status_code, 200)

        # Un 5to SIAT en Grupo A sí debe fallar por cupo 4/4 de Grupo A
        extra_a = create_pool("Siat GA Extra", "Grupo A", "Siat")
        r_full = self.client.post(
            "/api/asignaciones/mover",
            json={"operador_id": extra_a, "destino": "SIAT", "target_group": "Grupo A"},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_full.status_code, 400)

        # Limpiar líneas de Grupo A deja intacto a Grupo B
        r_clean_a = self.client.post(
            "/api/tablero/limpiar_lineas",
            json={"grupo": "Grupo A"},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_clean_a.status_code, 200)
        after_clean = r_clean_a.get_json()
        self.assertFalse(any(o["id"] == id_a1 for o in after_clean["tablero"]["L1"]))
        self.assertTrue(any(o["id"] == id_b1 for o in after_clean["tablero"]["L1"]))
        self.assertEqual(len([o for o in after_clean["tablero"]["SIAT"] if o["grupo"] == "Grupo B"]), 4)

        # Limpiar Grupo B al finalizar para no dejar ocupantes en tests siguientes
        self.client.post("/api/tablero/limpiar_lineas", json={"grupo": "Grupo B"}, headers={"X-CSRF-Token": csrf})

    def test_supervision_stays_in_selected_group_a_or_b_and_rescues_ungrouped(self):
        import re
        r_get = self.client.get("/login")
        csrf_login = re.search(r'name="csrf_token"\s+value="([^"]+)"', r_get.get_data(as_text=True)).group(1)
        self.client.post("/login", data={"username": "sup_hol", "password": "SuperPass#2026", "csrf_token": csrf_login})
        csrf = self.client.get("/api/auth/me").get_json()["csrf_token"]

        board = self.client.get("/api/tablero").get_json()
        all_sup = board["supervision"] + [o for o in board["pool"] if o.get("tipo_personal") == "supervision"]
        sup_target = next(o for o in all_sup if "José" in o["nombre"])

        # Asignar supervisor mientras se está en Grupo A -> debe quedar en Grupo A (no en Todos sin grupo)
        r_a = self.client.post(
            "/api/asignaciones/mover",
            json={"operador_id": sup_target["id"], "destino": "SUPERVISION", "target_group": "Grupo A"},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_a.status_code, 200)
        assigned_a = next(o for o in r_a.get_json()["supervision"] if o["id"] == sup_target["id"])
        self.assertEqual(assigned_a["grupo"], "Grupo A")

        # Si luego se selecciona ese supervisor estando en Grupo B -> pasa a Grupo B (no se queda pegado en Grupo A ni en Todos)
        r_b = self.client.post(
            "/api/asignaciones/mover",
            json={"operador_id": sup_target["id"], "destino": "SUPERVISION", "target_group": "Grupo B"},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_b.status_code, 200)
        assigned_b = next(o for o in r_b.get_json()["supervision"] if o["id"] == sup_target["id"])
        self.assertEqual(assigned_b["grupo"], "Grupo B")

        # Limpiar supervisión sin grupo si queda atrapada cuando ya existen grupos nombrados (rescate en init_db)
        self.client.patch(f"/api/operadores/{sup_target['id']}", json={"grupo": ""}, headers={"X-CSRF-Token": csrf})
        r_chk = self.client.get("/api/tablero").get_json()
        self.assertTrue(any(o["id"] == sup_target["id"] and o["columna"] == "SUPERVISION" for o in r_chk["supervision"]))
        with app_module.get_db() as conn:
            conn.execute("DELETE FROM config_meta WHERE key = 'fix_ungrouped_supervision_v1'")
        app_module._db_initialized_keys.clear()
        app_module.invalidate_board_cache()
        app_module.init_db()
        r_rescued = self.client.get("/api/tablero").get_json()
        self.assertFalse(any(o["id"] == sup_target["id"] for o in r_rescued["supervision"]))
        self.assertTrue(any(o["id"] == sup_target["id"] and o["columna"] == "POOL" for o in r_rescued["pool"]))

    def test_edit_group_normalization_and_cross_group_cambio_turno_no_slot_collision(self):
        import re
        r_get = self.client.get("/login")
        csrf_login = re.search(r'name="csrf_token"\s+value="([^"]+)"', r_get.get_data(as_text=True)).group(1)
        self.client.post("/login", data={"username": "sup_hol", "password": "SuperPass#2026", "csrf_token": csrf_login})
        csrf = self.client.get("/api/auth/me").get_json()["csrf_token"]

        # Crear operador en Grupo A puesto 2 de L1 y otro en Grupo B puesto 0 de L1
        r_a = self.client.post(
            "/api/operadores",
            json={"nombre": "Operador Cruzado A", "columna": "L1", "posicion": 2, "grupo": "grupo a"},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_a.status_code, 201)
        op_a = next(o for o in r_a.get_json()["tablero"]["L1"] if o["nombre"] == "Operador Cruzado A")
        self.assertEqual(op_a["grupo"], "Grupo A")

        r_b = self.client.post(
            "/api/operadores",
            json={"nombre": "Operador Fijo B", "columna": "L1", "posicion": 0, "grupo": "b"},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_b.status_code, 201)
        op_b = next(o for o in r_b.get_json()["tablero"]["L1"] if o["nombre"] == "Operador Fijo B")
        self.assertEqual(op_b["grupo"], "Grupo B")

        # 1) Cambiar grupo escribiendo "b" mientras estaba en L1 de Grupo A -> pasa a POOL de Grupo B (NO a la misma posición en L1)
        r_chg = self.client.patch(
            f"/api/operadores/{op_a['id']}",
            json={"grupo": "b"},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_chg.status_code, 200)
        op_a_pool = next(o for o in r_chg.get_json()["pool"] if o["id"] == op_a["id"])
        self.assertEqual(op_a_pool["grupo"], "Grupo B")
        self.assertEqual(op_a_pool["columna"], "POOL")

        # 2) Devolverlo a Grupo A (L1 pos 2) y hacer Cambio de Turno cubriendo Grupo B vía PATCH -> también va a POOL sin pisar L1 de Grupo B
        self.client.patch(f"/api/operadores/{op_a['id']}", json={"grupo": "Grupo A"}, headers={"X-CSRF-Token": csrf})
        self.client.post("/api/asignaciones/mover", json={"operador_id": op_a["id"], "destino": "L1", "posicion": 2, "target_group": "Grupo A"}, headers={"X-CSRF-Token": csrf})
        r_cam = self.client.patch(
            f"/api/operadores/{op_a['id']}",
            json={"estado": "cambio_turno", "cambio_grupo": "grupo b"},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_cam.status_code, 200)
        op_a_cam_pool = next(o for o in r_cam.get_json()["pool"] if o["id"] == op_a["id"])
        self.assertEqual(op_a_cam_pool["estado"], "cambio_turno")
        self.assertEqual(op_a_cam_pool["cambio_grupo"], "Grupo B")

        # 3) Moverlo desde línea de Grupo A directo a L1 pos 0 en Grupo B: reemplaza a op_b hacia POOL (no mete a op_b en Grupo A)
        self.client.patch(f"/api/operadores/{op_a['id']}", json={"estado": "normal"}, headers={"X-CSRF-Token": csrf})
        self.client.post("/api/asignaciones/mover", json={"operador_id": op_a["id"], "destino": "L1", "posicion": 2, "target_group": "Grupo A"}, headers={"X-CSRF-Token": csrf})
        r_mv_cross = self.client.post(
            "/api/asignaciones/mover",
            json={"operador_id": op_a["id"], "destino": "L1", "posicion": 0, "target_group": "Grupo B"},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_mv_cross.status_code, 200)
        d_mv = r_mv_cross.get_json()
        op_a_moved = next(o for o in d_mv["tablero"]["L1"] if o["id"] == op_a["id"])
        self.assertEqual(op_a_moved["estado"], "cambio_turno")
        self.assertEqual(op_a_moved["cambio_grupo"], "Grupo B")
        self.assertEqual(op_a_moved["posicion"], 0)
        self.assertTrue(any(o["id"] == op_b["id"] and o["columna"] == "POOL" for o in d_mv["pool"]))

        # Limpiar línea al finalizar
        self.client.post("/api/tablero/limpiar_lineas", json={"grupo": "Grupo B"}, headers={"X-CSRF-Token": csrf})

    def test_mantenimiento_create_with_photo_move_lineas_cargo_and_import_preserve(self):
        import base64
        import io
        import re
        from PIL import Image

        r_get = self.client.get("/login")
        csrf_login = re.search(r'name="csrf_token"\s+value="([^"]+)"', r_get.get_data(as_text=True)).group(1)
        self.client.post("/login", data={"username": "sup_hol", "password": "SuperPass#2026", "csrf_token": csrf_login})
        csrf = self.client.get("/api/auth/me").get_json()["csrf_token"]

        buf = io.BytesIO()
        Image.new("RGB", (48, 48), (217, 119, 6)).save(buf, format="WEBP", quality=80)
        real_webp = "data:image/webp;base64," + base64.b64encode(buf.getvalue()).decode("ascii")

        # 1) Crear personal de mantenimiento con foto desde POST /api/operadores (auto-inferido por puesto y/o explícito)
        r_create = self.client.post(
            "/api/operadores",
            json={
                "nombre": "Carlos Mantenedor",
                "columna": "POOL",
                "puesto": "Mecánico",
                "grupo": "Grupo A",
                "lineas_cargo": ["L1", "L3"],
                "foto_url": real_webp,
            },
            headers={"X-CSRF-Token": csrf, "X-Board-Slim": "1"},
        )
        self.assertEqual(r_create.status_code, 201)
        data_create = r_create.get_json()
        mant_pool = next(o for o in data_create["pool"] if o["nombre"] == "Carlos Mantenedor")
        self.assertEqual(mant_pool["tipo_personal"], "mantenimiento")
        self.assertEqual(mant_pool["lineas_cargo"], "L1,L3")
        self.assertTrue(mant_pool["foto_url"].startswith(f"/api/operadores/{mant_pool['id']}/foto?v="))

        # Verificar que la foto se sirve correctamente con ETag
        r_foto = self.client.get(mant_pool["foto_url"])
        self.assertEqual(r_foto.status_code, 200)
        self.assertEqual(r_foto.mimetype, "image/webp")

        # 2) Crear un segundo técnico de mantenimiento directo en MANTENIMIENTO
        r_create2 = self.client.post(
            "/api/operadores",
            json={
                "nombre": "Elena Eléctrica",
                "columna": "MANTENIMIENTO",
                "puesto": "Eléctrico",
                "grupo": "Grupo A",
                "lineas_cargo": "TODAS",
                "foto_url": real_webp,
            },
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_create2.status_code, 201)
        data_c2 = r_create2.get_json()
        self.assertEqual(len(data_c2["mantenimiento"]), 1)
        self.assertEqual(data_c2["resumen"]["mantenimiento"], 1)

        # 3) Mover el primero desde POOL a MANTENIMIENTO en Grupo A
        r_mv = self.client.post(
            "/api/asignaciones/mover",
            json={"operador_id": mant_pool["id"], "destino": "MANTENIMIENTO", "target_group": "Grupo A"},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_mv.status_code, 200)
        mv_payload = r_mv.get_json()
        self.assertEqual(len(mv_payload["mantenimiento"]), 2)
        self.assertEqual(mv_payload["resumen"]["mantenimiento"], 2)

        # 4) Limpiar líneas y re-importar operadores en modo 'reemplazar' NO borra mantenimiento ni sus fotos
        r_clear = self.client.post("/api/tablero/limpiar_lineas", json={}, headers={"X-CSRF-Token": csrf})
        self.assertEqual(r_clear.status_code, 200)
        self.assertEqual(len(r_clear.get_json()["mantenimiento"]), 2)

        r_imp = self.client.post(
            "/api/importar/aplicar",
            json={
                "operadores": [{"nombre": "Operador Post Mant", "columna": "L1", "puesto": "Llenadora", "grupo": "Grupo A"}],
                "modo": "reemplazar",
                "destino_carga": "pool",
                "titulo": "Carga Prueba Mant",
            },
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_imp.status_code, 200)
        after_imp = self.client.get("/api/tablero").get_json()
        self.assertEqual(len(after_imp["mantenimiento"]), 2)
        preserved_mant = next(o for o in after_imp["mantenimiento"] if o["id"] == mant_pool["id"])
        self.assertEqual(preserved_mant["lineas_cargo"], "L1,L3")
        self.assertTrue(preserved_mant["foto_url"].startswith("data:image/webp"))

        # 5) Inferencia de tipo_personal para puestos de mantenimiento vs supervisión
        self.assertEqual(app_module.infer_tipo_personal("Instrumentista", "POOL"), "mantenimiento")
        self.assertEqual(app_module.infer_tipo_personal("Supervisor de Mantenimiento", "POOL"), "mantenimiento")
        self.assertEqual(app_module.infer_tipo_personal("Supervisor", "POOL"), "supervision")

        # 6) Carga inicial de los 13 técnicos de mantenimiento con su foto WebP 120x120
        all_mant = after_imp["mantenimiento"] + [o for o in after_imp["pool"] if o.get("tipo_personal") == "mantenimiento"]
        seeded_names = {o["nombre"] for o in all_mant}
        for exp_nombre, _, _ in app_module.MANTENIMIENTO_INITIAL_SEED:
            self.assertIn(exp_nombre, seeded_names)
            rec = next(o for o in all_mant if o["nombre"] == exp_nombre)
            self.assertTrue(rec["foto_url"].startswith("data:image/webp;base64,"), f"Falta foto WebP para {exp_nombre}")

    def test_weekly_friday_2330_reset_preserves_inactives_and_empties_board(self):
        import re
        from datetime import datetime
        from unittest.mock import patch

        r_get = self.client.get("/login")
        csrf_login = re.search(r'name="csrf_token"\s+value="([^"]+)"', r_get.get_data(as_text=True)).group(1)
        self.client.post("/login", data={"username": "sup_hol", "password": "SuperPass#2026", "csrf_token": csrf_login})
        csrf = self.client.get("/api/auth/me").get_json()["csrf_token"]

        # Verificar cálculo exacto de corte viernes 23:30
        fri_before = datetime(2026, 11, 27, 23, 29, 59)
        fri_exact = datetime(2026, 11, 27, 23, 30, 0)
        sat_morning = datetime(2026, 11, 28, 8, 15, 0)
        self.assertEqual(app_module.latest_friday_reset_cutoff(fri_before), datetime(2026, 11, 20, 23, 30, 0))
        self.assertEqual(app_module.latest_friday_reset_cutoff(fri_exact), datetime(2026, 11, 27, 23, 30, 0))
        self.assertEqual(app_module.latest_friday_reset_cutoff(sat_morning), datetime(2026, 11, 27, 23, 30, 0))

        # Preparar trabajadores en distintos estados: línea, relevo, cambio_turno, supervisión, mantenimiento,
        # vacaciones activas, vacaciones programadas a futuro, ausente y licencia (anclado a fri_before para determinismo)
        with patch.object(app_module, "plant_now", return_value=fri_before):
            op_l1 = self.client.post(
                "/api/operadores",
                json={"nombre": "Viernes Linea L1", "columna": "L1", "grupo": "Grupo A"},
                headers={"X-CSRF-Token": csrf},
            ).get_json()["tablero"]["L1"][0]["id"]

            op_cambio = self.client.post(
                "/api/operadores",
                json={
                    "nombre": "Viernes Cambio Turno",
                    "columna": "RELEVO",
                    "grupo": "Grupo B",
                    "estado": "cambio_turno",
                    "cambio_grupo": "Grupo A",
                },
                headers={"X-CSRF-Token": csrf},
            ).get_json()["tablero"]["RELEVO"]
            op_cambio_id = next(o["id"] for o in op_cambio if o["nombre"] == "Viernes Cambio Turno")

            op_sup_id = self.client.post(
                "/api/operadores",
                json={"nombre": "Viernes Sup Activo", "columna": "SUPERVISION", "puesto": "Supervisor", "grupo": "Grupo A"},
                headers={"X-CSRF-Token": csrf},
            ).get_json()["supervision"][0]["id"]

            op_mant_id = self.client.post(
                "/api/operadores",
                json={"nombre": "Viernes Mant Activo", "columna": "MANTENIMIENTO", "puesto": "Mecánico", "grupo": "Grupo A"},
                headers={"X-CSRF-Token": csrf},
            ).get_json()["mantenimiento"][0]["id"]

            r_vac = self.client.post(
                "/api/operadores",
                json={
                    "nombre": "Viernes En Vacaciones",
                    "columna": "POOL",
                    "grupo": "Grupo A",
                    "estado": "vacaciones",
                    "vacaciones_inicio": "2026-11-23",
                    "vacaciones_fin": "2026-12-10",
                    "nota_estado": "Vacaciones anuales",
                },
                headers={"X-CSRF-Token": csrf},
            ).get_json()["pool"]
            op_vac_id = next(o["id"] for o in r_vac if o["nombre"] == "Viernes En Vacaciones")

            r_aus = self.client.post(
                "/api/operadores",
                json={"nombre": "Viernes Ausente", "columna": "POOL", "estado": "ausente", "nota_estado": "Reposo médico"},
                headers={"X-CSRF-Token": csrf},
            ).get_json()["pool"]
            op_aus_id = next(o["id"] for o in r_aus if o["nombre"] == "Viernes Ausente")

            r_lic = self.client.post(
                "/api/operadores",
                json={"nombre": "Viernes Licencia", "columna": "POOL", "estado": "licencia", "nota_estado": "Permiso"},
                headers={"X-CSRF-Token": csrf},
            ).get_json()["pool"]
            op_lic_id = next(o["id"] for o in r_lic if o["nombre"] == "Viernes Licencia")

            # Programar vacaciones futuras en trabajador asignado a L2 para verificar que pasa a POOL sin perder fechas
            op_fut_id = self.client.post(
                "/api/operadores",
                json={"nombre": "Viernes Vac Programadas", "columna": "L2", "grupo": "Grupo A"},
                headers={"X-CSRF-Token": csrf},
            ).get_json()["tablero"]["L2"]
            op_fut_id = next(o["id"] for o in op_fut_id if o["nombre"] == "Viernes Vac Programadas")
            self.client.patch(
                f"/api/operadores/{op_fut_id}",
                json={
                    "estado": "vacaciones",
                    "vacaciones_inicio": "2026-12-15",
                    "vacaciones_fin": "2026-12-28",
                    "nota_estado": "Programadas dic",
                },
                headers={"X-CSRF-Token": csrf},
            )

        # Fijar último corte guardado en el viernes anterior y probar antes de 23:30 (NO debe vaciar)
        with db_compat.get_db() as conn:
            conn.execute(
                """
                INSERT INTO config_meta (key, value) VALUES (?, ?)
                ON CONFLICT (key) DO UPDATE SET value = EXCLUDED.value
                """,
                (app_module.WEEKLY_RESET_META_KEY, "2026-11-20 23:30:00"),
            )
            self.assertFalse(app_module.sync_weekly_friday_reset(conn, now_dt=fri_before))

        # Simular viernes 23:31 PM entrando a GET /api/tablero (como cuando el sistema corre o despierta)
        with patch.object(app_module, "plant_now", return_value=datetime(2026, 11, 27, 23, 31, 0)):
            app_module.invalidate_board_cache()
            r_board = self.client.get("/api/tablero")
            self.assertEqual(r_board.status_code, 200)
            b = r_board.get_json()

        # Las rotaciones/asignaciones de la pizarra se conservan intactas tras viernes 23:30 (solo se archiva respaldo)
        self.assertTrue(any(o["id"] == op_l1 for o in b["tablero"]["L1"]))
        self.assertTrue(any(o["id"] == op_sup_id for o in b["supervision"]))
        self.assertTrue(any(o["id"] == op_mant_id for o in b["mantenimiento"]))
        self.assertGreaterEqual(b["resumen"]["en_lineas"], 1)

        # Vacaciones, ausencias, licencias y vacaciones programadas a futuro también conservadas
        all_map = {o["id"]: o for o in b["pool"]}
        for col_items in b["tablero"].values():
            for o in col_items:
                all_map[o["id"]] = o
        self.assertEqual(all_map[op_vac_id]["estado"], "vacaciones")
        self.assertEqual(all_map[op_vac_id]["vacaciones_fin"], "2026-12-10")
        self.assertEqual(all_map[op_vac_id]["nota_estado"], "Vacaciones anuales")
        self.assertEqual(all_map[op_aus_id]["estado"], "ausente")
        self.assertEqual(all_map[op_aus_id]["nota_estado"], "Reposo médico")
        self.assertEqual(all_map[op_lic_id]["estado"], "licencia")
        self.assertEqual(all_map[op_lic_id]["nota_estado"], "Permiso")
        self.assertEqual(all_map[op_fut_id]["vacaciones_inicio"], "2026-12-15")
        self.assertEqual(all_map[op_fut_id]["nota_estado"], "Programadas dic")

        self.assertTrue(any("Cierre semanal automático" in h["descripcion"] for h in b["historial"]))

        # El lunes siguiente las rotaciones siguen exactamente ahí sin borrarse
        with patch.object(app_module, "plant_now", return_value=datetime(2026, 11, 30, 7, 0, 0)):
            app_module.invalidate_board_cache()
            r_mon = self.client.get("/api/tablero").get_json()
        self.assertTrue(any(o["id"] == op_l1 for o in r_mon["tablero"]["L1"]))
        self.assertEqual(r_mon["tablero"]["L1"][0]["id"], op_l1)

    def test_cross_turn_swap_and_pass_to_pool_and_ui_updates(self):
        import re
        r_get = self.client.get("/login")
        csrf_login = re.search(r'name="csrf_token"\s+value="([^"]+)"', r_get.get_data(as_text=True)).group(1)
        self.client.post("/login", data={"username": "sup_hol", "password": "SuperPass#2026", "csrf_token": csrf_login})
        csrf = self.client.get("/api/auth/me").get_json()["csrf_token"]

        # Crear operador Grupo A (L1 pos 2) y operador Grupo B (L2 pos 3)
        r_a = self.client.post(
            "/api/operadores",
            json={"nombre": "Juan Turno A", "columna": "L1", "grupo": "Grupo A", "puesto": "Llenadora"},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_a.status_code, 201)
        op_a_id = next(o["id"] for o in r_a.get_json()["tablero"]["L1"] if o["nombre"] == "Juan Turno A")
        op_a_pos = next(o["posicion"] for o in r_a.get_json()["tablero"]["L1"] if o["id"] == op_a_id)

        r_b = self.client.post(
            "/api/operadores",
            json={"nombre": "Pedro Turno B", "columna": "L2", "grupo": "Grupo B", "puesto": "Llenadora"},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_b.status_code, 201)
        op_b_id = next(o["id"] for o in r_b.get_json()["tablero"]["L2"] if o["nombre"] == "Pedro Turno B")
        op_b_pos = next(o["posicion"] for o in r_b.get_json()["tablero"]["L2"] if o["id"] == op_b_id)

        # Intercambio directo entre Juan (Grupo A, L1) y Pedro (Grupo B, L2)
        r_swap = self.client.post(
            "/api/asignaciones/intercambiar",
            json={"operador_a_id": op_a_id, "operador_b_id": op_b_id},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_swap.status_code, 200)
        b_swap = r_swap.get_json()
        juan_after = next(o for o in b_swap["tablero"]["L2"] if o["id"] == op_a_id)
        pedro_after = next(o for o in b_swap["tablero"]["L1"] if o["id"] == op_b_id)
        self.assertEqual(juan_after["posicion"], op_b_pos)
        self.assertEqual(juan_after["estado"], "cambio_turno")
        self.assertEqual(juan_after["grupo"], "Grupo A")
        self.assertEqual(juan_after["cambio_grupo"], "Grupo B")
        self.assertEqual(pedro_after["posicion"], op_a_pos)
        self.assertEqual(pedro_after["estado"], "cambio_turno")
        self.assertEqual(pedro_after["grupo"], "Grupo B")
        self.assertEqual(pedro_after["cambio_grupo"], "Grupo A")
        self.assertTrue(any("Intercambio de turno" in h["descripcion"] for h in b_swap["historial"]))

        # Si se vuelven a intercambiar, cada uno regresa a su grupo original como 'normal'
        r_swap_back = self.client.post(
            "/api/asignaciones/intercambiar",
            json={"operador_a_id": op_a_id, "operador_b_id": op_b_id},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_swap_back.status_code, 200)
        b_back = r_swap_back.get_json()
        juan_back = next(o for o in b_back["tablero"]["L1"] if o["id"] == op_a_id)
        pedro_back = next(o for o in b_back["tablero"]["L2"] if o["id"] == op_b_id)
        self.assertEqual(juan_back["estado"], "normal")
        self.assertEqual(juan_back["cambio_grupo"], "")
        self.assertEqual(pedro_back["estado"], "normal")
        self.assertEqual(pedro_back["cambio_grupo"], "")

        # Pasar operador de Grupo A a Disponible (POOL) del Grupo B
        r_pass_pool = self.client.post(
            "/api/asignaciones/mover",
            json={
                "operador_id": op_a_id,
                "destino": "POOL",
                "target_group": "Grupo B",
                "estado": "cambio_turno",
                "cambio_grupo": "Grupo B",
            },
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_pass_pool.status_code, 200)
        juan_pool = next(o for o in r_pass_pool.get_json()["pool"] if o["id"] == op_a_id)
        self.assertEqual(juan_pool["estado"], "cambio_turno")
        self.assertEqual(juan_pool["cambio_grupo"], "Grupo B")

        # Rechazar intercambio con trabajador inactivo o rol incompatible en tira especial
        r_aus = self.client.post(
            "/api/operadores",
            json={"nombre": "Ausente Test", "columna": "POOL", "estado": "ausente", "grupo": "Grupo B"},
            headers={"X-CSRF-Token": csrf},
        )
        aus_id = next(o["id"] for o in r_aus.get_json()["pool"] if o["nombre"] == "Ausente Test")
        r_bad_swap = self.client.post(
            "/api/asignaciones/intercambiar",
            json={"operador_a_id": op_b_id, "operador_b_id": aus_id},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_bad_swap.status_code, 400)

        # Verificar cambios clave en index.html
        html = (ROOT / "index.html").read_text(encoding="utf-8")
        self.assertIn("<span>Asignados:</span>", html)
        self.assertNotIn("<span>Usados:</span>", html)
        self.assertNotIn("<span>En vista:</span>", html)
        self.assertIn("syncPoolSidebarVisibility(", html)
        self.assertIn("const activePoolCount =", html)
        self.assertNotIn("availOps.length + supAvailOps.length + mantAvailOps.length", html)

    def test_role_based_access_for_mantenimiento_supervision_coordinador_and_delete_lock(self):
        import re
        with db_compat.get_db() as conn:
            db_compat.upsert_user(conn, "admin_rbac", "AdminPass#2026", "Admin RBAC", rol="admin")

        def login_as(uname, pwd):
            with self.client.session_transaction() as sess:
                sess.clear()
            r_get = self.client.get("/login")
            csrf_login = re.search(r'name="csrf_token"\s+value="([^"]+)"', r_get.get_data(as_text=True)).group(1)
            self.client.post("/login", data={"username": uname, "password": pwd, "csrf_token": csrf_login})
            return self.client.get("/api/auth/me").get_json()["csrf_token"]

        # 1) Admin crea usuarios mantenimiento, supervision y coordinador vía /api/usuarios
        csrf_adm = login_as("admin_rbac", "AdminPass#2026")
        for uname, nombre, rol in (
            ("mant_jefe", "Jefe Mantenimiento", "mantenimiento"),
            ("sup_jefe", "Jefe Supervisores", "supervision"),
            ("coord_sm", "Coordinador Sup y Mant", "coordinador"),
        ):
            r_u = self.client.post(
                "/api/usuarios",
                json={"username": uname, "nombre": nombre, "rol": rol, "password": "RolePass#2026"},
                headers={"X-CSRF-Token": csrf_adm},
            )
            self.assertEqual(r_u.status_code, 201)

        # Admin crea un operador de línea, un supervisor y un técnico de mantenimiento
        r_op = self.client.post(
            "/api/operadores",
            json={"nombre": "Operador Linea RBAC", "columna": "L1", "grupo": "Grupo A", "puesto": "Llenadora"},
            headers={"X-CSRF-Token": csrf_adm},
        )
        self.assertEqual(r_op.status_code, 201)
        op_id = next(o["id"] for o in r_op.get_json()["tablero"]["L1"] if o["nombre"] == "Operador Linea RBAC")

        r_sup = self.client.post(
            "/api/operadores",
            json={"nombre": "Supervisor RBAC", "columna": "POOL", "puesto": "Supervisor", "tipo_personal": "supervision"},
            headers={"X-CSRF-Token": csrf_adm},
        )
        self.assertEqual(r_sup.status_code, 201)
        sup_id = next(o["id"] for o in r_sup.get_json()["pool"] if o["nombre"] == "Supervisor RBAC")

        r_mant = self.client.post(
            "/api/operadores",
            json={"nombre": "Mecanico RBAC", "columna": "POOL", "puesto": "Mecánico", "tipo_personal": "mantenimiento"},
            headers={"X-CSRF-Token": csrf_adm},
        )
        self.assertEqual(r_mant.status_code, 201)
        mant_id = next(o["id"] for o in r_mant.get_json()["pool"] if o["nombre"] == "Mecanico RBAC")

        # 2) Usuario normal 'supervisor' NO puede eliminar trabajadores (403) ni ver /api/usuarios (403)
        csrf_lin = login_as("sup_hol", "SuperPass#2026")
        self.assertEqual(self.client.delete(f"/api/operadores/{op_id}", headers={"X-CSRF-Token": csrf_lin}).status_code, 403)
        self.assertEqual(self.client.get("/api/usuarios").status_code, 403)

        # 3) Rol 'mantenimiento': ve todo, mueve y carga ausentes/vacaciones SOLO en mantenimiento; NO líneas ni supervisión
        csrf_mant = login_as("mant_jefe", "RolePass#2026")
        self.assertEqual(self.client.get("/api/tablero").status_code, 200)
        self.assertEqual(
            self.client.post(
                "/api/asignaciones/mover",
                json={"operador_id": mant_id, "destino": "MANTENIMIENTO", "target_group": "Grupo A"},
                headers={"X-CSRF-Token": csrf_mant},
            ).status_code,
            200,
        )
        self.assertEqual(
            self.client.patch(
                f"/api/operadores/{mant_id}",
                json={"estado": "ausente", "nota_estado": "Permiso médico"},
                headers={"X-CSRF-Token": csrf_mant},
            ).status_code,
            200,
        )
        # Bloqueado para líneas, supervisión, limpiar líneas y eliminar
        self.assertEqual(
            self.client.post(
                "/api/asignaciones/mover",
                json={"operador_id": op_id, "destino": "L2"},
                headers={"X-CSRF-Token": csrf_mant},
            ).status_code,
            403,
        )
        self.assertEqual(
            self.client.post(
                "/api/asignaciones/mover",
                json={"operador_id": sup_id, "destino": "SUPERVISION"},
                headers={"X-CSRF-Token": csrf_mant},
            ).status_code,
            403,
        )
        self.assertEqual(
            self.client.post(
                "/api/asignaciones/mover",
                json={"operador_id": mant_id, "destino": "L1"},
                headers={"X-CSRF-Token": csrf_mant},
            ).status_code,
            403,
        )
        self.assertEqual(self.client.post("/api/tablero/limpiar_lineas", json={}, headers={"X-CSRF-Token": csrf_mant}).status_code, 403)
        self.assertEqual(self.client.delete(f"/api/operadores/{mant_id}", headers={"X-CSRF-Token": csrf_mant}).status_code, 403)

        # 4) Rol 'supervision': ve todo, mueve y carga vacaciones en supervisión; NO líneas ni mantenimiento
        csrf_sup = login_as("sup_jefe", "RolePass#2026")
        self.assertEqual(self.client.get("/api/tablero").status_code, 200)
        self.assertEqual(
            self.client.post(
                "/api/asignaciones/mover",
                json={"operador_id": sup_id, "destino": "SUPERVISION", "target_group": "Grupo A"},
                headers={"X-CSRF-Token": csrf_sup},
            ).status_code,
            200,
        )
        from datetime import timedelta as _td
        _vac_ini = app_module.plant_now().date().strftime("%Y-%m-%d")
        _vac_fin = (app_module.plant_now().date() + _td(days=5)).strftime("%Y-%m-%d")
        self.assertEqual(
            self.client.patch(
                f"/api/operadores/{sup_id}",
                json={"estado": "vacaciones", "vacaciones_inicio": _vac_ini, "vacaciones_fin": _vac_fin},
                headers={"X-CSRF-Token": csrf_sup},
            ).status_code,
            200,
        )
        self.assertEqual(
            self.client.post(
                "/api/asignaciones/mover",
                json={"operador_id": op_id, "destino": "L2"},
                headers={"X-CSRF-Token": csrf_sup},
            ).status_code,
            403,
        )
        self.assertEqual(
            self.client.post(
                "/api/asignaciones/mover",
                json={"operador_id": mant_id, "destino": "MANTENIMIENTO"},
                headers={"X-CSRF-Token": csrf_sup},
            ).status_code,
            403,
        )

        # 5) Rol 'coordinador' (superusuario de Supervisión + Mantenimiento): mueve ambos, NO líneas ni eliminar
        csrf_coord = login_as("coord_sm", "RolePass#2026")
        self.assertEqual(
            self.client.patch(
                f"/api/operadores/{sup_id}",
                json={"estado": "normal"},
                headers={"X-CSRF-Token": csrf_coord},
            ).status_code,
            200,
        )
        self.assertEqual(
            self.client.patch(
                f"/api/operadores/{mant_id}",
                json={"estado": "normal"},
                headers={"X-CSRF-Token": csrf_coord},
            ).status_code,
            200,
        )
        self.assertEqual(
            self.client.post(
                "/api/asignaciones/mover",
                json={"operador_id": op_id, "destino": "L2"},
                headers={"X-CSRF-Token": csrf_coord},
            ).status_code,
            403,
        )
        self.assertEqual(self.client.delete(f"/api/operadores/{sup_id}", headers={"X-CSRF-Token": csrf_coord}).status_code, 403)

        # 6) Admin sí puede eliminar operador y verificar textos limpios sin '(opcional)' en Líneas / Áreas a cargo
        csrf_adm2 = login_as("admin_rbac", "AdminPass#2026")
        self.assertEqual(self.client.delete(f"/api/operadores/{op_id}", headers={"X-CSRF-Token": csrf_adm2}).status_code, 200)
        self.assertEqual(self.client.delete(f"/api/operadores/{sup_id}", headers={"X-CSRF-Token": csrf_adm2}).status_code, 200)
        self.assertEqual(self.client.delete(f"/api/operadores/{mant_id}", headers={"X-CSRF-Token": csrf_adm2}).status_code, 200)
        html = (ROOT / "index.html").read_text(encoding="utf-8")
        self.assertNotIn("Líneas / Áreas a cargo (opcional)", html)
        self.assertNotIn("Ubicar / Mover a Línea o Área (Un Toque)", html)
        self.assertIn('id="btn-unassign-op"', html)

    def test_pg_pool_recovers_stale_connection_and_pool_exhaustion(self):
        from psycopg2.pool import PoolError

        class FakeCursor:
            def __init__(self, fail_ping: bool) -> None:
                self.fail_ping = fail_ping

            def __enter__(self):
                return self

            def __exit__(self, exc_type, exc, tb):
                return False

            def execute(self, sql: str) -> None:
                if self.fail_ping:
                    raise OSError("SSL SYSCALL error: EOF detected")

        class FakeConn:
            def __init__(self, fail_ping: bool, closed: int = 0) -> None:
                self.fail_ping = fail_ping
                self.closed = closed
                self.autocommit = False
                self.rollbacks = 0

            def rollback(self) -> None:
                self.rollbacks += 1

            def cursor(self):
                return FakeCursor(self.fail_ping)

        class FakePool:
            def __init__(self) -> None:
                self.calls = 0
                self.closed_conns = []
                self.stale = FakeConn(fail_ping=True, closed=0)
                self.healthy = FakeConn(fail_ping=False, closed=0)

            def getconn(self):
                self.calls += 1
                if self.calls == 1:
                    return self.stale
                if self.calls == 2:
                    raise PoolError("connection pool exhausted")
                return self.healthy

            def putconn(self, conn, close: bool = False) -> None:
                if close:
                    self.closed_conns.append(conn)

        pool = FakePool()
        acquired = db_compat._acquire_healthy_pg_conn(pool)
        self.assertIs(acquired, pool.healthy)
        self.assertIn(pool.stale, pool.closed_conns)

    def test_mantenimiento_rotation_swap_pass_and_json_500_handler(self):
        from unittest.mock import patch

        with db_compat.get_db() as conn:
            db_compat.upsert_user(conn, "admin_rot", "AdminPass#2026", "Admin Rot", rol="admin")
            db_compat.upsert_user(conn, "mant_rot", "MantPass#2026", "Mant Rot", rol="mantenimiento")

        def login_as(username: str, password: str) -> str:
            with self.client.session_transaction() as _s:
                _s.clear()
            resp = self.client.get("/login")
            m = __import__("re").search(r'name="csrf_token"\s+value="([^"]+)"', resp.get_data(as_text=True))
            login_csrf = m.group(1) if m else ""
            lr = self.client.post(
                "/login",
                data={"username": username, "password": password, "csrf_token": login_csrf},
                follow_redirects=False,
            )
            self.assertEqual(lr.status_code, 302)
            me = self.client.get("/api/auth/me").get_json()
            return me["csrf_token"]

        csrf_adm = login_as("admin_rot", "AdminPass#2026")
        r_a = self.client.post(
            "/api/operadores",
            json={"nombre": "Mant Rot A", "puesto": "Mecánico", "grupo": "Grupo A", "columna": "POOL", "tipo_personal": "mantenimiento"},
            headers={"X-CSRF-Token": csrf_adm},
        )
        r_b = self.client.post(
            "/api/operadores",
            json={"nombre": "Mant Rot B", "puesto": "Eléctrico", "grupo": "Grupo B", "columna": "MANTENIMIENTO", "tipo_personal": "mantenimiento"},
            headers={"X-CSRF-Token": csrf_adm},
        )
        self.assertEqual(r_a.status_code, 201)
        self.assertEqual(r_b.status_code, 201)
        id_a = next(o["id"] for o in r_a.get_json()["pool"] if o["nombre"] == "Mant Rot A")
        id_b = next(o["id"] for o in r_b.get_json()["mantenimiento"] if o["nombre"] == "Mant Rot B")

        try:
            csrf_mant = login_as("mant_rot", "MantPass#2026")
            app_module._db_initialized_keys.clear()
            r1 = self.client.post(
                "/api/asignaciones/mover",
                json={"operador_id": id_a, "destino": "MANTENIMIENTO", "posicion": None, "target_group": "Grupo A"},
                headers={"X-CSRF-Token": csrf_mant, "X-Board-Slim": "1"},
            )
            self.assertEqual(r1.status_code, 200)

            r2 = self.client.post(
                "/api/asignaciones/mover",
                json={"operador_id": id_a, "destino": "MANTENIMIENTO", "posicion": None, "target_group": "Grupo B", "estado": "cambio_turno", "cambio_grupo": "Grupo B"},
                headers={"X-CSRF-Token": csrf_mant, "X-Board-Slim": "1"},
            )
            self.assertEqual(r2.status_code, 200)

            r3 = self.client.post(
                "/api/asignaciones/intercambiar",
                json={"operador_a_id": id_a, "operador_b_id": id_b},
                headers={"X-CSRF-Token": csrf_mant, "X-Board-Slim": "1"},
            )
            self.assertEqual(r3.status_code, 200)

            r4 = self.client.post(
                "/api/asignaciones/mover",
                json={"operador_id": id_a, "destino": "POOL", "posicion": None},
                headers={"X-CSRF-Token": csrf_mant, "X-Board-Slim": "1"},
            )
            self.assertEqual(r4.status_code, 200)

            prev_prop = app_module.app.config.get("PROPAGATE_EXCEPTIONS")
            app_module.app.config["PROPAGATE_EXCEPTIONS"] = False
            try:
                with patch.object(app_module, "get_db", side_effect=RuntimeError("boom")):
                    r500 = self.client.post(
                        "/api/asignaciones/mover",
                        json={"operador_id": id_a, "destino": "MANTENIMIENTO"},
                        headers={"X-CSRF-Token": csrf_mant},
                    )
                self.assertEqual(r500.status_code, 500)
                body = r500.get_json()
                self.assertIsInstance(body, dict)
                self.assertIn("error", body)
                self.assertNotIn("boom", body["error"])
            finally:
                app_module.app.config["PROPAGATE_EXCEPTIONS"] = prev_prop
        finally:
            csrf_cleanup = login_as("admin_rot", "AdminPass#2026")
            self.client.delete(f"/api/operadores/{id_a}", headers={"X-CSRF-Token": csrf_cleanup})
            self.client.delete(f"/api/operadores/{id_b}", headers={"X-CSRF-Token": csrf_cleanup})

    def test_cuaderno_envases_fo003_pizarra_link_escaner_role_and_excel_io(self):
        import io as _io
        from datetime import datetime as _dt
        import cuaderno_envases as _ce

        # Verificar horarios de turno: T1 (06:00-14:30), T2 (14:30-22:30), T3 (22:30-06:00)
        self.assertEqual(_ce._infer_current_turno(_dt(2026, 11, 25, 5, 59)), "T3")
        self.assertEqual(_ce._infer_current_turno(_dt(2026, 11, 25, 6, 0)), "T1")
        self.assertEqual(_ce._infer_current_turno(_dt(2026, 11, 25, 14, 29)), "T1")
        self.assertEqual(_ce._infer_current_turno(_dt(2026, 11, 25, 14, 30)), "T2")
        self.assertEqual(_ce._infer_current_turno(_dt(2026, 11, 25, 22, 29)), "T2")
        self.assertEqual(_ce._infer_current_turno(_dt(2026, 11, 25, 22, 30)), "T3")

        with db_compat.get_db() as conn:
            db_compat.upsert_user(conn, "admin_cuad", "AdminPass#2026", "Admin Cuaderno", rol="admin")
            db_compat.upsert_user(conn, "sup_cuad", "SupPass#2026", "Supervisor Area", rol="supervisor")
            db_compat.upsert_user(conn, "op_scan", "ScanPass#2026", "Javier L.", rol="escaner")

        def login_as(username: str, password: str) -> str:
            with self.client.session_transaction() as _s:
                _s.clear()
            resp = self.client.get("/login")
            m = __import__("re").search(r'name="csrf_token"\s+value="([^"]+)"', resp.get_data(as_text=True))
            login_csrf = m.group(1) if m else ""
            lr = self.client.post(
                "/login",
                data={"username": username, "password": password, "csrf_token": login_csrf},
                follow_redirects=False,
            )
            self.assertEqual(lr.status_code, 302)
            me = self.client.get("/api/auth/me").get_json()
            return me["csrf_token"]

        # 1) Asignar Despaletizadores en Grupo A y Grupo B en la Pizarra de Envasado
        today_str = app_module.today_iso()
        cur_turno = _ce._infer_current_turno()
        other_turno = "T2" if cur_turno == "T1" else "T1"
        csrf_adm = login_as("admin_cuad", "AdminPass#2026")
        r_op_a = self.client.post(
            "/api/operadores",
            json={"nombre": "Javier L.", "puesto": "Despaletizador 1", "grupo": "Grupo A", "columna": "L4", "posicion": 0},
            headers={"X-CSRF-Token": csrf_adm},
        )
        r_op_b = self.client.post(
            "/api/operadores",
            json={"nombre": "Carlos Ruiz", "puesto": "Despaletizador 1", "grupo": "Grupo B", "columna": "L4", "posicion": 0},
            headers={"X-CSRF-Token": csrf_adm},
        )
        r_op_b2 = self.client.post(
            "/api/operadores",
            json={"nombre": "Pedro Bolívar", "puesto": "Despaletizador 1", "grupo": "Grupo B", "columna": "POOL"},
            headers={"X-CSRF-Token": csrf_adm},
        )
        self.assertEqual(r_op_a.status_code, 201)
        self.assertEqual(r_op_b.status_code, 201)
        self.assertEqual(r_op_b2.status_code, 201)
        op_desp_id = next(o["id"] for o in r_op_a.get_json()["tablero"]["L4"] if o["nombre"] == "Javier L.")
        op_b_id = next(o["id"] for o in r_op_b.get_json()["tablero"]["L4"] if o["nombre"] == "Carlos Ruiz")
        op_b2_id = next(o["id"] for o in r_op_b2.get_json()["pool"] if o["nombre"] == "Pedro Bolívar")

        try:
            # 2) Rol 'escaner': redirige de '/' a '/cuaderno', bloquea Pizarra y permite escanear en tiempo real
            csrf_scan = login_as("op_scan", "ScanPass#2026")
            r_root = self.client.get("/", follow_redirects=False)
            self.assertEqual(r_root.status_code, 302)
            self.assertIn("/cuaderno", r_root.headers["Location"])
            self.assertEqual(self.client.get("/api/tablero").status_code, 403)
            self.assertEqual(
                self.client.post(
                    "/api/asignaciones/mover",
                    json={"operador_id": op_desp_id, "destino": "POOL"},
                    headers={"X-CSRF-Token": csrf_scan},
                ).status_code,
                403,
            )
            self.assertEqual(self.client.get(f"/api/cuaderno/exportar?fecha={today_str}&linea=L4&turno=T1").status_code, 403)

            r_page = self.client.get(f"/cuaderno?fecha={today_str}&linea=L4&turno={cur_turno}")
            self.assertEqual(r_page.status_code, 200)
            self.assertIn("camera=(self)", r_page.headers.get("Permissions-Policy", ""))
            page_html = r_page.get_data(as_text=True)
            self.assertNotIn('id="btn-print-sheet"', page_html)
            self.assertIn('id="btn-export-hoja" type="button" class="btn btn-emerald hidden"', page_html)
            self.assertIn('body class="role-no-print"', page_html)

            # Verificar casamiento automático con el Despaletizador del grupo en turno esta semana
            rot_sem = db_compat.get_weekly_group_shift_schedule(today_str)
            expected_init_group = rot_sem.get(cur_turno) or "Grupo A"
            expected_init_op = "Javier L." if expected_init_group == "Grupo A" else "Carlos Ruiz"
            r_hoja = self.client.get(f"/api/cuaderno/hoja?fecha={today_str}&linea=L4&turno={cur_turno}")
            self.assertEqual(r_hoja.status_code, 200)
            hoja_data = r_hoja.get_json()
            self.assertEqual(hoja_data["hoja"]["operador"], expected_init_op)
            self.assertEqual(hoja_data["hoja"]["grupo"], expected_init_group)
            self.assertTrue(hoja_data["turno_abierto"])

            # Al cambiar el Cuaderno a Grupo A y luego a Grupo B, se casa inmediatamente con cada operador
            r_grp_a = self.client.patch(
                "/api/cuaderno/hoja",
                json={"fecha": today_str, "linea": "L4", "turno": cur_turno, "grupo": "Grupo A"},
                headers={"X-CSRF-Token": csrf_scan},
            )
            self.assertEqual(r_grp_a.status_code, 200)
            self.assertEqual(r_grp_a.get_json()["hoja"]["operador"], "Javier L.")

            r_grp_b = self.client.patch(
                "/api/cuaderno/hoja",
                json={"fecha": today_str, "linea": "L4", "turno": cur_turno, "grupo": "Grupo B"},
                headers={"X-CSRF-Token": csrf_scan},
            )
            self.assertEqual(r_grp_b.status_code, 200)
            self.assertEqual(r_grp_b.get_json()["hoja"]["operador"], "Carlos Ruiz")

            # Bloqueo estricto: no se puede escanear en un turno cerrado/distinto al turno activo
            r_closed_turno = self.client.post(
                "/api/cuaderno/registros",
                json={
                    "fecha": today_str,
                    "linea": "L4",
                    "turno": other_turno,
                    "raw_barcode": "LTG9990001",
                },
                headers={"X-CSRF-Token": csrf_scan},
            )
            self.assertEqual(r_closed_turno.status_code, 400)
            self.assertTrue(r_closed_turno.get_json().get("turno_bloqueado"))

            # Escaneo 1: Etiqueta real AMCOR alfanumérica (50034396 + 11/18/26 + 09:23 + LTG3228973 -> LT + G3228973)
            r_s1 = self.client.post(
                "/api/cuaderno/registros",
                json={
                    "fecha": today_str,
                    "linea": "L4",
                    "turno": cur_turno,
                    "lote_sap": "260904",
                    "raw_barcode": "50034396 11/18/26 09:23 LTG3228973",
                    "observacion": "(2 camadas)",
                },
                headers={"X-CSRF-Token": csrf_scan},
            )
            self.assertEqual(r_s1.status_code, 201)
            regs1 = r_s1.get_json()["registros"]
            self.assertEqual(len(regs1), 1)
            self.assertEqual(regs1[0]["prefijo_proveedor"], "LT")
            self.assertEqual(regs1[0]["codigo_bull"], "G3228973")
            self.assertEqual(regs1[0]["fecha_prod"], "11/18/26")
            self.assertEqual(regs1[0]["hora_prod"], "09:23")
            self.assertEqual(r_s1.get_json()["hoja"]["material_sap"], "50034396")
            self.assertEqual(r_s1.get_json()["hoja"]["facilitador"], "Javier L.")

            # Protección estricta contra doble escaneo (ni siquiera con permitir_duplicado ni en otra línea)
            r_dup = self.client.post(
                "/api/cuaderno/registros",
                json={"fecha": today_str, "linea": "L4", "turno": cur_turno, "raw_barcode": "LTG3228973", "permitir_duplicado": True},
                headers={"X-CSRF-Token": csrf_scan},
            )
            self.assertEqual(r_dup.status_code, 409)
            self.assertTrue(r_dup.get_json().get("duplicado"))

            r_dup_other = self.client.post(
                "/api/cuaderno/registros",
                json={"fecha": today_str, "linea": "L1", "turno": cur_turno, "raw_barcode": "LTG3228973"},
                headers={"X-CSRF-Token": csrf_scan},
            )
            self.assertEqual(r_dup_other.status_code, 409)
            self.assertTrue(r_dup_other.get_json().get("duplicado"))

            # Verificar código superior sin cero inicial (LT 0115 y Valencia VL 0111)
            parsed_upper = _ce.parse_bull_barcode("11562976017")
            self.assertEqual(parsed_upper["prefijo_proveedor"], "LT")
            self.assertEqual(parsed_upper["codigo_bull"], "G2976017")  # el 6 de la barra central = letra G del Bull
            self.assertEqual(_ce.parse_bull_barcode("011563228973")["codigo_bull"], "G3228973")
            parsed_vl = _ce.parse_bull_barcode("011162853755")
            self.assertEqual(parsed_vl["prefijo_proveedor"], "VL")
            self.assertEqual(parsed_vl["codigo_bull"], "G2853755")
            self.assertEqual(parsed_vl["origen_planta"], "Valencia")

            # Escaneo 2: Etiqueta VL numérica (AMCOR), genera automáticamente Lote SAP desde fecha_prod + siglas proveedor ('260904AMR')
            r_s2 = self.client.post(
                "/api/cuaderno/registros",
                json={"fecha": today_str, "linea": "L4", "turno": cur_turno, "raw_barcode": "VL62477488 09/04/26 23:19"},
                headers={"X-CSRF-Token": csrf_scan},
            )
            self.assertEqual(r_s2.status_code, 201)
            self.assertEqual(r_s2.get_json()["registros"][1]["lote_sap"], "260904AMR")

            # Escaneo en Línea 2 (1500 ml) con proveedor OTRO y etiqueta real 50033037 / LTG2976017 y prefijo de otro proveedor
            r_l2_hdr = self.client.patch(
                "/api/cuaderno/hoja",
                json={
                    "fecha": today_str,
                    "linea": "L2",
                    "turno": cur_turno,
                    "presentacion": "1500 ml",
                    "proveedor_envase": "OTRO",
                    "proveedor_otro": "VENVIDRIO",
                },
                headers={"X-CSRF-Token": csrf_scan},
            )
            self.assertEqual(r_l2_hdr.status_code, 200)
            self.assertEqual(r_l2_hdr.get_json()["hoja"]["presentacion"], "1500 ml")
            self.assertEqual(r_l2_hdr.get_json()["hoja"]["proveedor_envase"], "OTRO")
            self.assertEqual(r_l2_hdr.get_json()["hoja"]["proveedor_otro"], "VENVIDRIO")

            r_l2_scan = self.client.post(
                "/api/cuaderno/registros",
                json={
                    "fecha": today_str,
                    "linea": "L2",
                    "turno": cur_turno,
                    "lote_sap": "261015",
                    "raw_barcode": "PL88776655 10/24/26 22:33",
                },
                headers={"X-CSRF-Token": csrf_scan},
            )
            self.assertEqual(r_l2_scan.status_code, 201)
            l2_reg = r_l2_scan.get_json()["registros"][0]
            self.assertEqual(l2_reg["prefijo_proveedor"], "PL")
            self.assertEqual(l2_reg["codigo_bull"], "88776655")

            # 3) Si el Supervisor rota al Despaletizador en Grupo B en la Pizarra, el Cuaderno se actualiza solo en vivo
            csrf_sup = login_as("sup_cuad", "SupPass#2026")
            r_rot_pizarra = self.client.post(
                "/api/asignaciones/mover",
                json={"operador_id": op_b2_id, "destino": "L4", "posicion": 0, "target_group": "Grupo B"},
                headers={"X-CSRF-Token": csrf_sup},
            )
            self.assertEqual(r_rot_pizarra.status_code, 200)
            r_after_rot = self.client.get(f"/api/cuaderno/hoja?fecha={today_str}&linea=L4&turno={cur_turno}")
            self.assertEqual(r_after_rot.get_json()["hoja"]["operador"], "Pedro Bolívar")

            # 4) Supervisor exporta el Excel FO003 (.xlsx) de hoja y de día completo (todas las líneas L1..L4) y reimporta
            r_xlsx = self.client.get(f"/api/cuaderno/exportar?fecha={today_str}&linea=L4&turno={cur_turno}")
            self.assertEqual(r_xlsx.status_code, 200)
            xlsx_bytes = r_xlsx.data
            self.assertTrue(xlsx_bytes.startswith(b"PK\x03\x04"))

            r_xlsx_dia = self.client.get(f"/api/cuaderno/exportar?fecha={today_str}&linea=L1&turno={cur_turno}&scope=dia")
            self.assertEqual(r_xlsx_dia.status_code, 200)
            import zipfile as _zf
            with _zf.ZipFile(_io.BytesIO(r_xlsx_dia.data), "r") as zchk:
                names = zchk.namelist()
                self.assertIn("xl/media/image1.png", names)
                self.assertIn("xl/media/image3.png", names)
                self.assertIn("xl/media/image4.png", names)
                d1_txt = zchk.read("xl/drawings/drawing1.xml").decode("utf-8")
                # Imagen guía, flechas guía y checkbox de proveedor AMCOR eliminados del Excel
                self.assertNotIn("Imagen 8", d1_txt)
                self.assertNotIn("Conector recto de flecha", d1_txt)
                self.assertNotIn("Rectángulo redondeado 24", d1_txt)
                self.assertIn("Rectángulo redondeado 25", d1_txt)

            from openpyxl import load_workbook as _load_wb
            wb_dia = _load_wb(_io.BytesIO(r_xlsx_dia.data), data_only=True)
            try:
                self.assertEqual(wb_dia.sheetnames[:4], [f"L1_{cur_turno}", f"L2_{cur_turno}", f"L3_{cur_turno}", f"L4_{cur_turno}"])
                ws_l1 = wb_dia[f"L1_{cur_turno}"]
                ws_l2 = wb_dia[f"L2_{cur_turno}"]
                ws_l3 = wb_dia[f"L3_{cur_turno}"]
                ws_l4 = wb_dia[f"L4_{cur_turno}"]
                # Presentaciones conservadas, códigos de barras de cada línea eliminados
                self.assertEqual(str(ws_l1["AN8"].value), "355 ml")
                self.assertEqual(ws_l1["AR7"].value or "", "")
                self.assertEqual(ws_l1["AR8"].value or "", "")
                self.assertEqual(str(ws_l1["AN9"].value or ""), "")
                self.assertEqual(str(ws_l2["AN8"].value), "600 ml")
                self.assertEqual(str(ws_l2["AN9"].value), "1500 ml")
                self.assertEqual(ws_l2["AR8"].value or "", "")
                self.assertEqual(ws_l2["AR9"].value or "", "")
                # Fila de PROVEEDOR (AMCOR/OTRO) eliminada del encabezado
                self.assertEqual(ws_l2["A11"].value or "", "")
                self.assertEqual(ws_l2["G11"].value or "", "")
                self.assertEqual(ws_l2["M11"].value or "", "")
                self.assertEqual(ws_l2["Q11"].value or "", "")
                self.assertEqual(str(ws_l3["AN8"].value), "5 Litros (5L)")
                self.assertEqual(ws_l3["AR8"].value or "", "")
                self.assertEqual(str(ws_l4["AN8"].value), "500 ml")
                self.assertFalse(ws_l4["AN11"].value)
                self.assertFalse(ws_l4["AR11"].value)
                # Encabezados actualizados en 2 líneas, anchos calibrados, sin columna azul extra y Lote de Proveedor con espacio LT/VL
                self.assertEqual(str(ws_l1["A16"].value), "N°")
                self.assertEqual(str(ws_l1["C16"].value), "LOTE SAP")
                self.assertEqual(str(ws_l1["H16"].value), "HORA\nDESPALETIZADO")
                self.assertEqual(str(ws_l1["M16"].value), "LOTE DE\nPROVEEDOR")
                self.assertEqual(str(ws_l1["W16"].value), "FECHA\nPRODUCCIÓN")
                self.assertEqual(str(ws_l1["AC16"].value), "HORA\nPRODUCCIÓN")
                self.assertEqual(str(ws_l1["AG16"].value), "OBSERVACIÓN")
                merged_strs_l1 = {str(m) for m in ws_l1.merged_cells.ranges}
                self.assertIn("A7:M7", merged_strs_l1)
                self.assertIn("F9:Q9", merged_strs_l1)
                self.assertIn("W9:AL9", merged_strs_l1)
                self.assertIn("AG16:AV17", merged_strs_l1)
                self.assertIn("AG18:AV18", merged_strs_l1)
                self.assertGreaterEqual(ws_l1.column_dimensions["H"].width, 3.0)
                self.assertGreaterEqual(ws_l1.column_dimensions["AC"].width, 3.2)
                self.assertEqual(int(ws_l1["A18"].value), 1)
                self.assertEqual(str(ws_l1["C18"].value), "/////")
                self.assertEqual(str(ws_l1["AG18"].value), "/////")
                self.assertEqual(str(ws_l2["M18"].value), "PL 88776655")
            finally:
                wb_dia.close()

            r_imp_l2 = self.client.post(
                "/api/cuaderno/importar",
                data={
                    "fecha": today_str,
                    "linea": "L2",
                    "turno": cur_turno,
                    "modo": "reemplazar",
                    "file": (_io.BytesIO(r_xlsx_dia.data), "FO003_Dia_Completo.xlsx"),
                },
                headers={"X-CSRF-Token": csrf_sup},
            )
            self.assertEqual(r_imp_l2.status_code, 200)
            self.assertEqual(r_imp_l2.get_json()["registros"][0]["codigo_bull"], "88776655")
            self.assertEqual(r_imp_l2.get_json()["registros"][0]["prefijo_proveedor"], "PL")

            r_imp = self.client.post(
                "/api/cuaderno/importar",
                data={
                    "fecha": today_str,
                    "linea": "L4",
                    "turno": other_turno,
                    "modo": "reemplazar",
                    "file": (_io.BytesIO(xlsx_bytes), f"FO003_L4_{cur_turno}.xlsx"),
                },
                headers={"X-CSRF-Token": csrf_sup},
            )
            self.assertEqual(r_imp.status_code, 200)
            imp_json = r_imp.get_json()
            self.assertEqual(imp_json["importados"], 2)
            self.assertEqual([r["codigo_bull"] for r in imp_json["registros"]], ["G3228973", "62477488"])

            # 5) Detección automática de línea, presentación y proveedor al escanear desde otra línea (en turno activo)
            r_auto_l2 = self.client.post(
                "/api/cuaderno/registros",
                json={
                    "fecha": today_str,
                    "linea": "L1",
                    "turno": cur_turno,
                    "auto_detect_linea": True,
                    "raw_barcode": "50033037 F,WT,1.5LT,1260,30G,MINALBA AMCOR 10/24/26 22:33 LTG2976017",
                },
                headers={"X-CSRF-Token": csrf_sup},
            )
            self.assertEqual(r_auto_l2.status_code, 201)
            auto_json = r_auto_l2.get_json()
            self.assertEqual(auto_json["hoja"]["linea"], "L2")
            self.assertEqual(auto_json["redirigido_desde_linea"], "L1")
            self.assertEqual(auto_json["hoja"]["presentacion"], "1500 ml")
            self.assertEqual(auto_json["hoja"]["proveedor_envase"], "AMCOR")
            self.assertEqual(auto_json["hoja"]["material_sap"], "50033037")
            self.assertEqual(auto_json["registros"][-1]["codigo_bull"], "G2976017")

            # Aprendizaje de Material SAP en L1 para auto-detección futura
            r_l1_sap = self.client.patch(
                "/api/cuaderno/hoja",
                json={
                    "fecha": today_str,
                    "linea": "L1",
                    "turno": cur_turno,
                    "presentacion": "355 ml",
                    "proveedor_envase": "OTRO",
                    "proveedor_otro": "PLASTIPAK",
                    "material_sap": "50099111",
                },
                headers={"X-CSRF-Token": csrf_sup},
            )
            self.assertEqual(r_l1_sap.status_code, 200)
            r_auto_l1 = self.client.post(
                "/api/cuaderno/registros",
                json={
                    "fecha": today_str,
                    "linea": "L4",
                    "turno": cur_turno,
                    "auto_detect_linea": True,
                    "raw_barcode": "50099111 VL77889900",
                },
                headers={"X-CSRF-Token": csrf_sup},
            )
            self.assertEqual(r_auto_l1.status_code, 201)
            self.assertEqual(r_auto_l1.get_json()["hoja"]["linea"], "L1")
            self.assertEqual(r_auto_l1.get_json()["hoja"]["proveedor_envase"], "OTRO")
            self.assertEqual(r_auto_l1.get_json()["hoja"]["proveedor_otro"], "PLASTIPAK")
            self.assertEqual(r_auto_l1.get_json()["registros"][0]["codigo_bull"], "77889900")
        finally:
            csrf_clean = login_as("admin_cuad", "AdminPass#2026")
            self.client.delete(f"/api/operadores/{op_desp_id}", headers={"X-CSRF-Token": csrf_clean})
            self.client.delete(f"/api/operadores/{op_b_id}", headers={"X-CSRF-Token": csrf_clean})
            self.client.delete(f"/api/operadores/{op_b2_id}", headers={"X-CSRF-Token": csrf_clean})

    def test_ascending_vacation_order_and_ausente_reposo_stays_in_ausentes_with_autoreactivate(self):
        from datetime import timedelta
        with db_compat.get_db() as conn:
            db_compat.upsert_user(conn, "admin_ord", "AdminPass#2026", "Admin Orden", rol="admin")

        with self.client.session_transaction() as _s:
            _s.clear()
        resp = self.client.get("/login")
        m = __import__("re").search(r'name="csrf_token"\s+value="([^"]+)"', resp.get_data(as_text=True))
        login_csrf = m.group(1) if m else ""
        self.client.post("/login", data={"username": "admin_ord", "password": "AdminPass#2026", "csrf_token": login_csrf})
        csrf = self.client.get("/api/auth/me").get_json()["csrf_token"]

        today = app_module.plant_now().date()
        created_ids = []
        try:
            # 1) Crear 3 trabajadores en vacaciones en orden inverso: 30 días, 10 días, 2 días
            for name, days_ahead in (("Vac 30 Dias", 30), ("Vac 10 Dias", 10), ("Vac 2 Dias", 2)):
                r_c = self.client.post(
                    "/api/operadores",
                    json={"nombre": name, "columna": "POOL", "grupo": "Grupo A"},
                    headers={"X-CSRF-Token": csrf},
                )
                self.assertEqual(r_c.status_code, 201)
                oid = next(o["id"] for o in r_c.get_json()["pool"] if o["nombre"] == name)
                created_ids.append(oid)
                r_v = self.client.patch(
                    f"/api/operadores/{oid}",
                    json={
                        "estado": "vacaciones",
                        "vacaciones_inicio": today.strftime("%Y-%m-%d"),
                        "vacaciones_fin": (today + timedelta(days=days_ahead)).strftime("%Y-%m-%d"),
                    },
                    headers={"X-CSRF-Token": csrf},
                )
                self.assertEqual(r_v.status_code, 200)

            board = self.client.get("/api/tablero").get_json()
            vac_names = [o["nombre"] for o in board["pool"] if o["nombre"].startswith("Vac ")]
            self.assertEqual(vac_names, ["Vac 2 Dias", "Vac 10 Dias", "Vac 30 Dias"])

            # 2) Ausente por reposo (días) y por tiempo (minutos) deben quedar en 'ausente' (NUNCA en 'licencia') y orden ascendente
            r_a1 = self.client.post("/api/operadores", json={"nombre": "Aus Reposo 5d", "columna": "L1", "grupo": "Grupo A"}, headers={"X-CSRF-Token": csrf})
            r_a2 = self.client.post("/api/operadores", json={"nombre": "Aus Tiempo 45m", "columna": "L2", "grupo": "Grupo A"}, headers={"X-CSRF-Token": csrf})
            self.assertEqual(r_a1.status_code, 201)
            self.assertEqual(r_a2.status_code, 201)
            id_a1 = next(o["id"] for o in r_a1.get_json()["tablero"]["L1"] if o["nombre"] == "Aus Reposo 5d")
            id_a2 = next(o["id"] for o in r_a2.get_json()["tablero"]["L2"] if o["nombre"] == "Aus Tiempo 45m")
            created_ids.extend([id_a1, id_a2])

            r_p1 = self.client.patch(
                f"/api/operadores/{id_a1}",
                json={
                    "estado": "ausente",
                    "ausencia_inicio": today.strftime("%Y-%m-%d"),
                    "ausencia_fin": (today + timedelta(days=5)).strftime("%Y-%m-%d"),
                    "nota_estado": "Reposo médico",
                },
                headers={"X-CSRF-Token": csrf},
            )
            self.assertEqual(r_p1.status_code, 200)
            r_p2 = self.client.patch(
                f"/api/operadores/{id_a2}",
                json={"estado": "ausente", "ausencia_minutos": 45, "nota_estado": "Permiso por tiempo"},
                headers={"X-CSRF-Token": csrf},
            )
            self.assertEqual(r_p2.status_code, 200)

            b2 = r_p2.get_json()
            aus_ops = [o for o in b2["pool"] if o["id"] in (id_a1, id_a2)]
            self.assertEqual([o["nombre"] for o in aus_ops], ["Aus Tiempo 45m", "Aus Reposo 5d"])
            self.assertTrue(all(o["estado"] == "ausente" for o in aus_ops))
            self.assertGreater(aus_ops[0]["minutos_ausencia_restantes"], 0)
            self.assertGreater(aus_ops[1]["dias_ausencia_restantes"], 0)

            # 3) Vencimiento automático de ausencia reactiva al trabajador
            past_ts = (app_module.plant_now() - timedelta(minutes=2)).strftime("%Y-%m-%d %H:%M:%S")
            with db_compat.get_db() as conn:
                conn.execute("UPDATE operadores SET ausencia_hasta = ? WHERE id = ?", (past_ts, id_a2))
                changed = app_module.sync_expired_vacations(conn)
                self.assertTrue(changed)
                row_after = conn.execute("SELECT estado, ausencia_hasta FROM operadores WHERE id = ?", (id_a2,)).fetchone()
                self.assertEqual(row_after["estado"], "normal")
                self.assertEqual(row_after["ausencia_hasta"], "")

            # 4) Verificar UI drag-to-status y orden ascendente en index.html
            idx_html = (ROOT / "index.html").read_text(encoding="utf-8")
            self.assertIn('data-drop-status="vacaciones"', idx_html)
            self.assertIn('data-drop-status="ausente"', idx_html)
            self.assertIn('data-drop-status="licencia"', idx_html)
            self.assertIn("openEstadoModal(dragSession.opId, { presetEstado: target.dropStatus })", idx_html)
            self.assertIn("compareByReturnAsc", idx_html)
        finally:
            for oid in created_ids:
                self.client.delete(f"/api/operadores/{oid}", headers={"X-CSRF-Token": csrf})

    def test_cuaderno_amcor_valencia_50039501_photo_compression_web_only_and_etag_304(self):
        import base64 as _b64
        import io as _io
        import zipfile as _zf
        from PIL import Image as _Img
        import cuaderno_envases as _ce

        with db_compat.get_db() as conn:
            db_compat.upsert_user(conn, "admin_vl", "AdminPass#2026", "Admin VL", rol="admin")

        with self.client.session_transaction() as _s:
            _s.clear()
        resp = self.client.get("/login")
        m = __import__("re").search(r'name="csrf_token"\s+value="([^"]+)"', resp.get_data(as_text=True))
        login_csrf = m.group(1) if m else ""
        self.client.post("/login", data={"username": "admin_vl", "password": "AdminPass#2026", "csrf_token": login_csrf})
        csrf = self.client.get("/api/auth/me").get_json()["csrf_token"]

        today_str = app_module.today_iso()
        cur_turno = _ce._infer_current_turno()

        # Generar foto realista (~120 KB) para verificar compresión WebP ligera (<=45 KB) en servidor
        big_img = _Img.effect_noise((600, 800), 16).convert("RGB")
        buf = _io.BytesIO()
        big_img.save(buf, format="JPEG", quality=88)
        orig_len = len(buf.getvalue())
        self.assertGreater(orig_len, 45 * 1024)
        self.assertLess(orig_len, 340 * 1024)
        big_data_url = "data:image/jpeg;base64," + _b64.b64encode(buf.getvalue()).decode("ascii")

        # Escanear etiqueta AMCOR Valencia 50039501 (500ML Sparkling) estando en L1 -> debe redirigir a L4 automáticamente
        full_label_ocr = "50039501 F,WT,500ML,2660,21.5 GMINALB,CL,SPARKLING AMCOR Valencia 2660 4511PK05 10/12/26 22:09 VLG2853755 GOMEZES"
        r_scan = self.client.post(
            "/api/cuaderno/registros",
            json={
                "fecha": today_str,
                "linea": "L1",
                "turno": cur_turno,
                "auto_detect_linea": True,
                "raw_barcode": full_label_ocr,
                "foto_etiqueta": big_data_url,
            },
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_scan.status_code, 201)
        data = r_scan.get_json()
        self.assertEqual(data["hoja"]["linea"], "L4")
        self.assertEqual(data["redirigido_desde_linea"], "L1")
        self.assertEqual(data["hoja"]["presentacion"], "500 ml")
        self.assertEqual(data["hoja"]["sabor"], "Sparkling")
        self.assertEqual(data["hoja"]["material_sap"], "50039501")

        reg = next(r for r in data["registros"] if r["codigo_bull"] == "G2853755")
        self.assertEqual(reg["prefijo_proveedor"], "VL")
        self.assertEqual(reg["fecha_prod"], "10/12/26")
        self.assertEqual(reg["hora_prod"], "22:09")
        self.assertEqual(reg["cantidad"], "2660")
        self.assertEqual(reg["operador_proveedor"], "GOMEZES")
        self.assertTrue(reg["tiene_foto"])
        self.assertGreater(reg["foto_kb"], 0)
        self.assertLess(reg["foto_kb"], orig_len / 1024.0)

        # Verificar que la foto se sirve en la web en formato WebP comprimido
        r_foto = self.client.get(reg["foto_url"])
        self.assertEqual(r_foto.status_code, 200)
        self.assertEqual(r_foto.mimetype, "image/webp")
        self.assertLess(len(r_foto.data), orig_len)

        # Verificar que el Excel FO003 exportado NO incluye fotos escaneadas (solo las 4 imágenes estáticas del encabezado oficial)
        # y que NO tiene celdas combinadas solapadas (causa de error/reparación y cierre al imprimir en Excel)
        import openpyxl as _oxl
        for _scope in ("hoja", "dia"):
            r_xlsx = self.client.get(f"/api/cuaderno/exportar?fecha={today_str}&linea=L4&turno={cur_turno}&scope={_scope}")
            self.assertEqual(r_xlsx.status_code, 200)
            with _zf.ZipFile(_io.BytesIO(r_xlsx.data), "r") as zchk:
                media_files = sorted(n for n in zchk.namelist() if n.startswith("xl/media/"))
                self.assertEqual(
                    media_files,
                    ["xl/media/image1.png", "xl/media/image2.jpeg", "xl/media/image3.png", "xl/media/image4.png"],
                )
            _wb_chk = _oxl.load_workbook(_io.BytesIO(r_xlsx.data))
            for _ws_chk in _wb_chk.worksheets:
                _seen_cells = {}
                for _rng in _ws_chk.merged_cells.ranges:
                    for _rr in range(_rng.min_row, _rng.max_row + 1):
                        for _cc in range(_rng.min_col, _rng.max_col + 1):
                            self.assertNotIn((_rr, _cc), _seen_cells, msg=f"Celdas combinadas solapadas en {_ws_chk.title}: {_rng} vs {_seen_cells.get((_rr, _cc))}")
                            _seen_cells[(_rr, _cc)] = str(_rng)
                self.assertTrue(_ws_chk.print_area)

        # Verificar ETag / 304 en /api/cuaderno/hoja para sincronización en vivo ultra-ligera
        r_h1 = self.client.get(f"/api/cuaderno/hoja?fecha={today_str}&linea=L4&turno={cur_turno}")
        self.assertEqual(r_h1.status_code, 200)
        etag = r_h1.headers.get("ETag")
        self.assertTrue(etag)
        r_h304 = self.client.get(
            f"/api/cuaderno/hoja?fecha={today_str}&linea=L4&turno={cur_turno}",
            headers={"If-None-Match": etag},
        )
        self.assertEqual(r_h304.status_code, 304)

        # Verificar modal nativo <dialog> de foto y sincronización en vivo en cuaderno.html
        cuad_html = (ROOT / "templates" / "cuaderno.html").read_text(encoding="utf-8")
        self.assertIn('<dialog id="modal-foto-etiqueta"', cuad_html)
        self.assertIn('closedby="any"', cuad_html)
        self.assertIn("overscroll-behavior: contain", cuad_html)
        self.assertIn("refreshCurrentSheetSilent", cuad_html)
        self.assertIn("compressLabelPhotoForWeb", cuad_html)

        # Limpiar registro y hoja de prueba para no contaminar otros tests de Cuaderno
        self.client.delete(f"/api/cuaderno/registros/{reg['id']}", headers={"X-CSRF-Token": csrf})
        with db_compat.get_db() as conn:
            conn.execute("DELETE FROM cuaderno_hojas WHERE id = ?", (data["hoja"]["id"],))

    def test_duplicate_mutation_guard_burst_throttle_and_fast_button_locks(self):
        import re
        def do_login():
            with self.client.session_transaction() as sess:
                sess.clear()
            r_get = self.client.get("/login")
            csrf_login = re.search(r'name="csrf_token"\s+value="([^"]+)"', r_get.get_data(as_text=True)).group(1)
            self.client.post("/login", data={"username": "sup_hol", "password": "SuperPass#2026", "csrf_token": csrf_login})
            return self.client.get("/api/auth/me").get_json()["csrf_token"]

        csrf = do_login()

        # 1) Envío duplicado idéntico en ráfaga (sin X-Idempotency-Key) debe bloquearse con 429
        r1 = self.client.post(
            "/api/operadores",
            json={"nombre": "Doble Clic Prueba", "columna": "POOL", "grupo": "Grupo A"},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r1.status_code, 201)
        r1_dup = self.client.post(
            "/api/operadores",
            json={"nombre": "Doble Clic Prueba", "columna": "POOL", "grupo": "Grupo A"},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r1_dup.status_code, 429)
        self.assertTrue(r1_dup.get_json().get("duplicado_peticion"))

        # 2) Misma clave X-Idempotency-Key bloquea repetición aunque cambie el payload; clave nueva sí pasa
        idem = "idem-test-key-001"
        r2 = self.client.post(
            "/api/operadores",
            json={"nombre": "Idem Uno", "columna": "POOL", "grupo": "Grupo A"},
            headers={"X-CSRF-Token": csrf, "X-Idempotency-Key": idem},
        )
        self.assertEqual(r2.status_code, 201)
        r2_dup = self.client.post(
            "/api/operadores",
            json={"nombre": "Idem Dos", "columna": "POOL", "grupo": "Grupo A"},
            headers={"X-CSRF-Token": csrf, "X-Idempotency-Key": idem},
        )
        self.assertEqual(r2_dup.status_code, 429)
        self.assertTrue(r2_dup.get_json().get("duplicado_peticion"))

        # 3) Ráfaga excesiva de mutaciones en la misma ruta (> BURST_MUTACIONES_MAX en 5s) debe devolver 429
        seguridad.reset_security_state_for_tests()
        csrf = do_login()
        op_id = next(o["id"] for o in r2.get_json()["pool"] if o["nombre"] == "Idem Uno")
        got_burst_429 = False
        for idx in range(seguridad.BURST_MUTACIONES_MAX + 3):
            rr = self.client.patch(
                f"/api/operadores/{op_id}",
                json={"nota_estado": f"Nota {idx}"},
                headers={"X-CSRF-Token": csrf, "X-Idempotency-Key": f"burst-{idx}"},
            )
            if rr.status_code == 429:
                got_burst_429 = True
                self.assertTrue(rr.get_json().get("rate_limited"))
                break
            self.assertEqual(rr.status_code, 200)
        self.assertTrue(got_burst_429, "El throttle de ráfagas debe bloquear exceso de mutaciones seguidas")

        # 4) Verificar bloqueo rápido de botones, throttle y X-Idempotency-Key en los 3 frontends
        idx_html = (ROOT / "index.html").read_text(encoding="utf-8")
        cuad_html = (ROOT / "templates" / "cuaderno.html").read_text(encoding="utf-8")
        login_html = (ROOT / "templates" / "login.html").read_text(encoding="utf-8")
        self.assertIn("withButtonLock", idx_html)
        self.assertIn("X-Idempotency-Key", idx_html)
        self.assertIn("inFlightMutations", idx_html)
        self.assertIn("withButtonLock", cuad_html)
        self.assertIn("X-Idempotency-Key", cuad_html)
        self.assertIn("inFlightMutations", cuad_html)
        self.assertIn("aria-busy", login_html)

    def test_historical_calendar_friday_reset_archive_and_record_notes(self):
        import re

        with db_compat.get_db() as conn:
            db_compat.upsert_user(conn, "sup_cal", "SuperPass#2026", "Sup Calendario", rol="supervisor")
            db_compat.upsert_user(conn, "tv_cal", "TvPass#2026", "TV Calendario", rol="tv")
            db_compat.upsert_user(conn, "esc_cal", "EscPass#2026", "Escaner Calendario", rol="escaner")

        def login_as(uname, pwd):
            with self.client.session_transaction() as sess:
                sess.clear()
            r_get = self.client.get("/login")
            csrf_login = re.search(r'name="csrf_token"\s+value="([^"]+)"', r_get.get_data(as_text=True)).group(1)
            self.client.post("/login", data={"username": uname, "password": pwd, "csrf_token": csrf_login})
            return self.client.get("/api/auth/me").get_json()["csrf_token"]

        csrf = login_as("sup_cal", "SuperPass#2026")
        r_op = self.client.post(
            "/api/operadores",
            json={"nombre": "Record Operador L2", "columna": "POOL", "puesto": "Llenadora", "grupo": "Grupo A"},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_op.status_code, 201)
        op_id = next(o["id"] for o in r_op.get_json()["pool"] if o["nombre"] == "Record Operador L2")

        # 1) Mover a L2 archiva automáticamente hoy en tablero_snapshots
        r_mv = self.client.post(
            "/api/asignaciones/mover",
            json={"operador_id": op_id, "destino": "L2", "posicion": 3},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_mv.status_code, 200)

        # 2) Cierre automático de un viernes pasado (hace 2 meses: 2026-09-25 23:30) archiva respaldo conservando líneas
        with db_compat.get_db() as conn:
            app_module._perform_weekly_board_reset(conn, "2026-09-25 23:30:00", "2026-09-25 23:30:05")
            row_after = conn.execute("SELECT columna FROM operadores WHERE id = ?", (op_id,)).fetchone()
            self.assertEqual(row_after["columna"], "L2")

        # 3) Anotar récord en ese viernes pasado (2026-09-25) y consultarlo por calendario y snapshot
        r_note = self.client.post(
            "/api/historial/snapshot",
            json={"fecha": "2026-09-25", "nota_record": "Récord producción L2: 54.000 cajas"},
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_note.status_code, 200)
        snap_data = r_note.get_json()
        self.assertEqual(snap_data["tipo"], "cierre_viernes")
        self.assertEqual(snap_data["nota_record"], "Récord producción L2: 54.000 cajas")
        l2_names = [x["nombre"] for x in snap_data["snapshot"]["lineas"]["L2"]]
        self.assertIn("Record Operador L2", l2_names)

        r_cal = self.client.get("/api/historial/calendario?mes=2026-09")
        self.assertEqual(r_cal.status_code, 200)
        cal_json = r_cal.get_json()
        self.assertTrue(any(d["fecha"] == "2026-09-25" and d["tipo"] == "cierre_viernes" for d in cal_json["dias"]))
        self.assertTrue(any(d["fecha"] == "2026-09-25" and "54.000" in d["nota_record"] for d in cal_json["destacados"]))
        self.assertIn("2026-09", cal_json["meses_disponibles"])

        # 4) RBAC: TV puede consultar el calendario pero no escribir notas; escaner no puede consultar pizarra
        tv_csrf = login_as("tv_cal", "TvPass#2026")
        self.assertEqual(self.client.get("/api/historial/calendario?mes=2026-09").status_code, 200)
        self.assertEqual(self.client.get("/api/historial/snapshot?fecha=2026-09-25").status_code, 200)
        self.assertEqual(
            self.client.post(
                "/api/historial/snapshot",
                json={"fecha": "2026-09-25", "nota_record": "Intento TV"},
                headers={"X-CSRF-Token": tv_csrf},
            ).status_code,
            403,
        )

        login_as("esc_cal", "EscPass#2026")
        self.assertEqual(self.client.get("/api/historial/calendario?mes=2026-09").status_code, 403)
        self.assertEqual(self.client.get("/api/historial/snapshot?fecha=2026-09-25").status_code, 403)

        # 5) Verificar controles del calendario en index.html
        idx_html = (ROOT / "index.html").read_text(encoding="utf-8")
        self.assertIn('id="modal-calendario"', idx_html)
        self.assertIn('/api/historial/calendario', idx_html)
        self.assertIn('/api/historial/snapshot', idx_html)

    def test_cuaderno_lote_sap_yymmdd_prefijo_and_auto_redirect_all_lines(self):
        import cuaderno_envases as _ce

        # 1) Formato Lote SAP: AAMMDD + siglas oficiales de proveedor (AMCOR->AMR, PROPET->PRY, ENVASES INDUSTRIALES DEL CENTRO->EIC)
        self.assertEqual(_ce.build_lote_sap("12/01/26", "AMCOR"), "261201AMR")
        self.assertEqual(_ce.build_lote_sap("11/23/26", "AMCOR"), "261123AMR")
        self.assertEqual(_ce.build_lote_sap("12/16/18", "AMCOR"), "181216AMR")
        self.assertEqual(_ce.build_lote_sap("10/12/26", "OTRO", "PROPET"), "261012PRY")
        self.assertEqual(_ce.build_lote_sap("2026-12-01", "OTRO", "ENVASES INDUSTRIALES DEL CENTRO"), "261201EIC")
        self.assertEqual(_ce.build_lote_sap("18/11/26", "OTRO", "EIC"), "261118EIC")
        self.assertEqual(_ce.build_lote_sap("", "AMCOR"), "")

        with db_compat.get_db() as conn:
            db_compat.upsert_user(conn, "admin_lote", "AdminPass#2026", "Admin Lote", rol="admin")
        with self.client.session_transaction() as _s:
            _s.clear()
        resp = self.client.get("/login")
        m = __import__("re").search(r'name="csrf_token"\s+value="([^"]+)"', resp.get_data(as_text=True))
        login_csrf = m.group(1) if m else ""
        self.client.post("/login", data={"username": "admin_lote", "password": "AdminPass#2026", "csrf_token": login_csrf})
        csrf = self.client.get("/api/auth/me").get_json()["csrf_token"]

        today_str = app_module.today_iso()
        cur_turno = _ce._infer_current_turno()

        # 2) Redirección automática por presentación/sabor y Lote SAP automático (AAMMDD + AMR/PRY/EIC)
        cases = [
            # (start_linea, raw_barcode, expected_linea, expected_lote_sap, expected_bull)
            ("L1", "50039501 F,WT,500ML SPARKLING AMCOR 12/01/26 08:15 VLG8800001", "L4", "261201AMR", "G8800001"),
            ("L1", "50034396 F,WT,5L,390 AMCOR 12/01/26 08:20 LTG8800002", "L3", "261201AMR", "G8800002"),
            ("L1", "50028404 SERVSOPF,WT,600ML3040 AMCOR 12/16/18 05:37 LT88000003", "L2", "181216AMR", "88000003"),
            ("L1", "50034443 F,WT,600ML,3040,17G, MINALBATR,CL,29/25 3040 4515PK01 11/23/26 09:12 LTG3279556 BLANCOAN", "L2", "261123AMR", "G3279556"),
            ("L1", "50033037 F,WT,1.5L PROPET 12/01/26 08:25 VLG8800004", "L2", "261201PRY", "G8800004"),
            ("L4", "F,WT,355ML MINALBA ENVASES INDUSTRIALES DEL CENTRO 12/01/26 08:30 LTG8800005", "L1", "261201EIC", "G8800005"),
        ]
        created_reg_ids = []
        created_hoja_ids = set()
        try:
            for start_ln, raw_bc, exp_ln, exp_lote, exp_bull in cases:
                r = self.client.post(
                    "/api/cuaderno/registros",
                    json={
                        "fecha": today_str,
                        "linea": start_ln,
                        "turno": cur_turno,
                        "auto_detect_linea": True,
                        "raw_barcode": raw_bc,
                    },
                    headers={"X-CSRF-Token": csrf},
                )
                self.assertEqual(r.status_code, 201, msg=f"Falló caso {exp_bull}: {r.get_data(as_text=True)}")
                body = r.get_json()
                self.assertEqual(body["hoja"]["linea"], exp_ln)
                self.assertEqual(body.get("redirigido_desde_linea"), start_ln)
                reg = next(x for x in body["registros"] if x["codigo_bull"] == exp_bull)
                self.assertEqual(reg["lote_sap"], exp_lote)
                created_reg_ids.append(reg["id"])
                created_hoja_ids.add(body["hoja"]["id"])
        finally:
            for rid in created_reg_ids:
                self.client.delete(f"/api/cuaderno/registros/{rid}", headers={"X-CSRF-Token": csrf})
            with db_compat.get_db() as conn:
                for hid in created_hoja_ids:
                    conn.execute("DELETE FROM cuaderno_hojas WHERE id = ?", (hid,))

        # 2b) Anti-confusión 600ml -> 500ml: etiqueta L2 (50034443 / MINALBATR / 3040) con OCR '500ML' NO debe redirigir a L4
        p_600_sap = _ce.parse_bull_barcode("50034443 F,WT,500ML,3040,17G, MINALBATR,CL,29/25 11/23/26 09:12 LTG3279557")
        self.assertEqual(p_600_sap["linea_detectada"], "L2")
        self.assertEqual(p_600_sap["presentacion_detectada"], "600 ml")
        p_600_nosap = _ce.parse_bull_barcode("F,WT,500ML,3040,17G, MINALBATR,CL,29/25 11/23/26 09:12 LTG3279558")
        self.assertEqual(p_600_nosap["linea_detectada"], "L2")
        self.assertEqual(p_600_nosap["presentacion_detectada"], "600 ml")
        # Escaneo desde L2 con '500ML' ambiguo (sin Sparkling ni SAP L4) se mantiene en L2
        r_stay_l2 = self.client.post(
            "/api/cuaderno/registros",
            json={
                "fecha": today_str,
                "linea": "L2",
                "turno": cur_turno,
                "auto_detect_linea": True,
                "raw_barcode": "F,WT,500ML AMCOR 11/23/26 09:12 LTG3279559",
            },
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_stay_l2.status_code, 201)
        b_stay = r_stay_l2.get_json()
        self.assertEqual(b_stay["hoja"]["linea"], "L2")
        reg_stay = next(x for x in b_stay["registros"] if x["codigo_bull"] == "G3279559")
        self.client.delete(f"/api/cuaderno/registros/{reg_stay['id']}", headers={"X-CSRF-Token": csrf})

        # 2c) Multi-proveedor simultáneo en la MISMA línea (09:20 PROPET, 09:22 AMCOR, 09:24 EIC)
        r_mp1 = self.client.post(
            "/api/cuaderno/registros",
            json={
                "fecha": today_str,
                "linea": "L2",
                "turno": cur_turno,
                "hora_desp": "09:20:00",
                "prefijo_proveedor": "PR",
                "codigo_bull": "99001122",
                "fecha_prod": "12/02/26",
                "hora_prod": "08:10",
                "proveedor_detectado": "OTRO",
                "proveedor_otro_detectado": "PROPET",
            },
            headers={"X-CSRF-Token": csrf},
        )
        r_mp2 = self.client.post(
            "/api/cuaderno/registros",
            json={
                "fecha": today_str,
                "linea": "L2",
                "turno": cur_turno,
                "hora_desp": "09:22:00",
                "prefijo_proveedor": "VL",
                "codigo_bull": "G2853999",
                "fecha_prod": "12/02/26",
                "hora_prod": "08:15",
                "proveedor_detectado": "AMCOR",
                "proveedor_otro_detectado": "",
            },
            headers={"X-CSRF-Token": csrf},
        )
        r_mp3 = self.client.post(
            "/api/cuaderno/registros",
            json={
                "fecha": today_str,
                "linea": "L2",
                "turno": cur_turno,
                "hora_desp": "09:24:00",
                "prefijo_proveedor": "EC",
                "codigo_bull": "77445566",
                "fecha_prod": "12/02/26",
                "hora_prod": "08:20",
                "proveedor_detectado": "OTRO",
                "proveedor_otro_detectado": "ENVASES INDUSTRIALES DEL CENTRO",
            },
            headers={"X-CSRF-Token": csrf},
        )
        self.assertEqual(r_mp1.status_code, 201)
        self.assertEqual(r_mp2.status_code, 201)
        self.assertEqual(r_mp3.status_code, 201)
        regs_mp = r_mp3.get_json()["registros"]
        mp_by_bull = {x["codigo_bull"]: x for x in regs_mp}
        self.assertEqual(mp_by_bull["99001122"]["lote_sap"], "261202PRY")
        self.assertEqual(mp_by_bull["99001122"]["prefijo_proveedor"], "PR")
        self.assertEqual(mp_by_bull["G2853999"]["lote_sap"], "261202AMR")
        self.assertEqual(mp_by_bull["G2853999"]["prefijo_proveedor"], "VL")
        self.assertEqual(mp_by_bull["77445566"]["lote_sap"], "261202EIC")
        self.assertEqual(mp_by_bull["77445566"]["prefijo_proveedor"], "EC")
        for bcode in ("99001122", "G2853999", "77445566"):
            self.client.delete(f"/api/cuaderno/registros/{mp_by_bull[bcode]['id']}", headers={"X-CSRF-Token": csrf})

        # 3) Verificar helpers de Lote SAP automático, recorte OCR, nuevo formato sin '#', anti-falsos cámara en cuaderno.html
        cuad_html = (ROOT / "templates" / "cuaderno.html").read_text(encoding="utf-8")
        self.assertIn("buildLoteSapClient", cuad_html)
        self.assertIn("syncAutoLoteSapInput", cuad_html)
        self.assertIn("quickAutoSubmitTimer", cuad_html)
        self.assertIn("detectWhiteLabelCropBox", cuad_html)
        self.assertIn("fixOcrDateDigits", cuad_html)
        self.assertIn("isValidLabelBarcode", cuad_html)
        self.assertIn("CAMERA_WARMUP_MS", cuad_html)
        self.assertIn("LOTE DE<br />PROVEEDOR", cuad_html)
        self.assertIn("HORA<br />DESPALETIZADO", cuad_html)
        self.assertIn("FECHA<br />PRODUCCIÓN", cuad_html)
        self.assertIn("HORA<br />PRODUCCIÓN", cuad_html)
        self.assertNotIn("bull-ref-frame", cuad_html.split("</style>", 1)[1])
        self.assertNotIn("chk-prov-amcor", cuad_html)
        self.assertNotIn("hdr-codigo-linea", cuad_html)
        self.assertNotIn("#${reg.num_item}", cuad_html)

        # 4) Verificar que L1 y L2 vinculan al cargo Pela paletas y L3/L4 al Despaletizador
        op_ids_pela = []
        try:
            r_pp = self.client.post(
                "/api/operadores",
                json={"nombre": "Luis Pela", "puesto": "Pela paletas", "grupo": "Grupo A", "columna": "L1", "posicion": 0},
                headers={"X-CSRF-Token": csrf},
            )
            r_d1 = self.client.post(
                "/api/operadores",
                json={"nombre": "Mario Desp1", "puesto": "Despaletizador", "grupo": "Grupo A", "columna": "L1", "posicion": 1},
                headers={"X-CSRF-Token": csrf},
            )
            r_d2 = self.client.post(
                "/api/operadores",
                json={"nombre": "Jose Desp2", "puesto": "Despaletizador", "grupo": "Grupo A", "columna": "L2", "posicion": 1},
                headers={"X-CSRF-Token": csrf},
            )
            r_d3 = self.client.post(
                "/api/operadores",
                json={"nombre": "Raul Desp3", "puesto": "Despaletizador 1", "grupo": "Grupo A", "columna": "L3", "posicion": 0},
                headers={"X-CSRF-Token": csrf},
            )
            self.assertEqual(r_pp.status_code, 201)
            self.assertEqual(r_d1.status_code, 201)
            self.assertEqual(r_d2.status_code, 201)
            self.assertEqual(r_d3.status_code, 201)
            tab = r_d3.get_json()["tablero"]
            for col_k, nm in (("L1", "Luis Pela"), ("L1", "Mario Desp1"), ("L2", "Jose Desp2"), ("L3", "Raul Desp3")):
                found = next((o["id"] for o in tab[col_k] if o["nombre"] == nm), None)
                if found:
                    op_ids_pela.append(found)

            with db_compat.get_db() as conn:
                piz_l1 = _ce.resolve_pizarra_link(conn, "L1", "Grupo A")
                piz_l2 = _ce.resolve_pizarra_link(conn, "L2", "Grupo A")
                piz_l3 = _ce.resolve_pizarra_link(conn, "L3", "Grupo A")
                self.assertEqual(piz_l1["operador_sugerido"], "Luis Pela")
                self.assertEqual(piz_l1["puesto_vinculado"], "Pela paletas")
                self.assertEqual(piz_l2["operador_sugerido"], "Luis Pela")
                self.assertEqual(piz_l2["puesto_vinculado"], "Pela paletas")
                self.assertEqual(piz_l3["operador_sugerido"], "Raul Desp3")
                self.assertEqual(piz_l3["puesto_vinculado"], "Despaletizador")
        finally:
            for oid in op_ids_pela:
                self.client.delete(f"/api/operadores/{oid}", headers={"X-CSRF-Token": csrf})

    def test_cuaderno_digital_signatures_invalidation_and_blank_voiding(self):
        """Verifica firmas digitales (Facilitador + Analista), foto en papel transparente, invalidación automática y ///// en espacios en blanco."""
        import base64 as _b64
        import io as _io
        import zipfile as _zf
        import cuaderno_envases as _ce
        from openpyxl import load_workbook as _load_wb
        from PIL import Image as _Image, ImageDraw as _ImageDraw

        with db_compat.get_db() as conn:
            db_compat.upsert_user(conn, "sup_firma", "SupPass#2026", "Supervisor Prueba", rol="supervisor")
            db_compat.upsert_user(conn, "esc_firma", "EscPass#2026", "Escaner Prueba", rol="escaner")

        def login_as(username, password):
            with self.client.session_transaction() as _s:
                _s.clear()
            r_get = self.client.get("/login")
            m_c = __import__("re").search(r'name="csrf_token"\s+value="([^"]+)"', r_get.get_data(as_text=True))
            lc = m_c.group(1) if m_c else ""
            r_p = self.client.post("/login", data={"username": username, "password": password, "csrf_token": lc})
            self.assertIn(r_p.status_code, (200, 302))
            return self.client.get("/api/auth/me").get_json()["csrf_token"]

        # Crear imagen simulada de firma en hoja blanca (fondo blanco opaco + trazo oscuro)
        paper_img = _Image.new("RGB", (320, 120), (252, 252, 250))
        draw = _ImageDraw.Draw(paper_img)
        draw.line([(30, 80), (110, 35), (180, 90), (270, 45)], fill=(18, 28, 60), width=5)
        buf_paper = _io.BytesIO()
        paper_img.save(buf_paper, format="JPEG", quality=92)
        paper_data_url = "data:image/jpeg;base64," + _b64.b64encode(buf_paper.getvalue()).decode("ascii")

        # Crear imagen transparente simulada de firma en canvas para Analista
        canvas_img = _Image.new("RGBA", (300, 110), (0, 0, 0, 0))
        draw2 = _ImageDraw.Draw(canvas_img)
        draw2.line([(20, 70), (140, 30), (250, 75)], fill=(15, 23, 42, 255), width=4)
        buf_canvas = _io.BytesIO()
        canvas_img.save(buf_canvas, format="PNG")
        canvas_data_url = "data:image/png;base64," + _b64.b64encode(buf_canvas.getvalue()).decode("ascii")

        today_str = _ce._today_ymd()
        cur_turno = _ce._infer_current_turno()

        # 1) RBAC: el rol escáner no puede guardar firma ni firmar hojas (403)
        csrf_esc = login_as("esc_firma", "EscPass#2026")
        r_esc_get = self.client.get("/api/cuaderno/mi-firma")
        self.assertEqual(r_esc_get.status_code, 403)
        r_esc_sign = self.client.post(
            "/api/cuaderno/firmar",
            json={"fecha": today_str, "linea": "L1", "turno": cur_turno, "tipo": "facilitador", "firma_png": canvas_data_url},
            headers={"X-CSRF-Token": csrf_esc},
        )
        self.assertEqual(r_esc_sign.status_code, 403)

        # 2) Supervisor guarda firma desde foto en papel -> fondo blanco se vuelve transparente PNG
        csrf_sup = login_as("sup_firma", "SupPass#2026")
        r_save_sig = self.client.post(
            "/api/cuaderno/mi-firma",
            json={"firma_png": paper_data_url},
            headers={"X-CSRF-Token": csrf_sup},
        )
        self.assertEqual(r_save_sig.status_code, 200)
        sig_out = r_save_sig.get_json()
        self.assertTrue(sig_out["has_firma"])
        self.assertTrue(sig_out["firma_png"].startswith("data:image/png;base64,"))
        norm_bytes = _b64.b64decode(sig_out["firma_png"].split(",", 1)[1])
        with _Image.open(_io.BytesIO(norm_bytes)) as norm_im:
            self.assertEqual(norm_im.mode, "RGBA")
            # Esquina superior izquierda debe ser transparente (alpha = 0)
            self.assertEqual(norm_im.getpixel((0, 0))[3], 0)

        # 3) Registrar una paleta en L3 con observación vacía para probar ///// solo en campos en blanco
        r_reg = self.client.post(
            "/api/cuaderno/registros",
            json={
                "fecha": today_str,
                "linea": "L3",
                "turno": cur_turno,
                "prefijo_proveedor": "LT",
                "codigo_bull": "G8811223",
                "fecha_prod": "12/03/26",
                "hora_prod": "08:15",
                "observacion": "",
            },
            headers={"X-CSRF-Token": csrf_sup},
        )
        self.assertEqual(r_reg.status_code, 201)
        reg_id = r_reg.get_json()["registro_creado_id"]

        try:
            # 4) Firmar como Facilitador (usando su firma guardada) y como Analista (trazo directo)
            r_f_fac = self.client.post(
                "/api/cuaderno/firmar",
                json={"fecha": today_str, "linea": "L3", "turno": cur_turno, "tipo": "facilitador", "firmante_nombre": "Facilitador Demo"},
                headers={"X-CSRF-Token": csrf_sup},
            )
            self.assertEqual(r_f_fac.status_code, 200)
            h_fac = r_f_fac.get_json()["hoja"]
            self.assertEqual(h_fac["firma_facilitador_por"], "Supervisor Prueba")
            self.assertEqual(h_fac["facilitador"], "Supervisor Prueba")
            self.assertEqual(int(h_fac["firma_facilitador_invalida"]), 0)
            self.assertTrue(len(h_fac["firma_facilitador_hash"]) == 12)

            r_f_ana = self.client.post(
                "/api/cuaderno/firmar",
                json={
                    "fecha": today_str,
                    "linea": "L3",
                    "turno": cur_turno,
                    "tipo": "analista",
                    "firmante_nombre": "Analista Demo",
                    "firma_png": canvas_data_url,
                },
                headers={"X-CSRF-Token": csrf_sup},
            )
            self.assertEqual(r_f_ana.status_code, 200)
            h_ana = r_f_ana.get_json()["hoja"]
            self.assertEqual(h_ana["firma_analista_por"], "Supervisor Prueba")
            self.assertEqual(int(h_ana["firma_analista_invalida"]), 0)

            # 5) Exportar Excel: debe incluir ambas firmas PNG embebidas y ///// en celdas vacías (no en celdas con datos)
            r_exp = self.client.get(f"/api/cuaderno/exportar?fecha={today_str}&linea=L3&turno={cur_turno}&scope=hoja")
            self.assertEqual(r_exp.status_code, 200)
            with _zf.ZipFile(_io.BytesIO(r_exp.data), "r") as zf:
                names = set(zf.namelist())
                self.assertIn("xl/media/sig_s1_facilitador.png", names)
                self.assertIn("xl/media/sig_s1_analista.png", names)
                d_xml = zf.read("xl/drawings/drawing1.xml").decode("utf-8")
                d_rels = zf.read("xl/drawings/_rels/drawing1.xml.rels").decode("utf-8")
                self.assertIn("rIdSig_facilitador", d_xml)
                self.assertIn("rIdSig_analista", d_xml)
                self.assertIn("../media/sig_s1_facilitador.png", d_rels)
                self.assertIn("../media/sig_s1_analista.png", d_rels)

            wb = _load_wb(_io.BytesIO(r_exp.data), data_only=True)
            try:
                ws = wb.active
                # Fila 18 tiene datos reales + observación vacía -> ///// solo en observación
                self.assertEqual(str(ws["M18"].value), "LT G8811223")
                self.assertEqual(str(ws["AC18"].value), "08:15")
                self.assertEqual(str(ws["AG18"].value), "/////")
                # Fila 19 está vacía -> todas las casillas de datos llevan /////
                self.assertEqual(int(ws["A19"].value), 2)
                self.assertEqual(str(ws["C19"].value), "/////")
                self.assertEqual(str(ws["H19"].value), "/////")
                self.assertEqual(str(ws["M19"].value), "/////")
                self.assertEqual(str(ws["W19"].value), "/////")
                self.assertEqual(str(ws["AC19"].value), "/////")
                self.assertEqual(str(ws["AG19"].value), "/////")
            finally:
                wb.close()

            # 6) Editar una paleta tras firmar debe invalidar automáticamente ambas firmas y quitarlas del Excel
            r_edit = self.client.patch(
                f"/api/cuaderno/registros/{reg_id}",
                json={"observacion": "Ajuste posterior"},
                headers={"X-CSRF-Token": csrf_sup},
            )
            self.assertEqual(r_edit.status_code, 200)
            h_inv = r_edit.get_json()["hoja"]
            self.assertEqual(int(h_inv["firma_facilitador_invalida"]), 1)
            self.assertEqual(int(h_inv["firma_analista_invalida"]), 1)

            r_exp_inv = self.client.get(f"/api/cuaderno/exportar?fecha={today_str}&linea=L3&turno={cur_turno}&scope=hoja")
            self.assertEqual(r_exp_inv.status_code, 200)
            with _zf.ZipFile(_io.BytesIO(r_exp_inv.data), "r") as zf:
                names_inv = set(zf.namelist())
                self.assertNotIn("xl/media/sig_s1_facilitador.png", names_inv)
                self.assertNotIn("xl/media/sig_s1_analista.png", names_inv)

            # 7) Re-firmar Facilitador restaura validez y vuelve a incrustar su firma PNG
            r_resign = self.client.post(
                "/api/cuaderno/firmar",
                json={"fecha": today_str, "linea": "L3", "turno": cur_turno, "tipo": "facilitador"},
                headers={"X-CSRF-Token": csrf_sup},
            )
            self.assertEqual(r_resign.status_code, 200)
            self.assertEqual(int(r_resign.get_json()["hoja"]["firma_facilitador_invalida"]), 0)
            r_exp_ok = self.client.get(f"/api/cuaderno/exportar?fecha={today_str}&linea=L3&turno={cur_turno}&scope=hoja")
            with _zf.ZipFile(_io.BytesIO(r_exp_ok.data), "r") as zf:
                self.assertIn("xl/media/sig_s1_facilitador.png", set(zf.namelist()))
                self.assertNotIn("xl/media/sig_s1_analista.png", set(zf.namelist()))
        finally:
            self.client.delete(f"/api/cuaderno/registros/{reg_id}", headers={"X-CSRF-Token": csrf_sup})
            self.client.delete("/api/cuaderno/mi-firma", headers={"X-CSRF-Token": csrf_sup})


if __name__ == "__main__":
    unittest.main(verbosity=2)
