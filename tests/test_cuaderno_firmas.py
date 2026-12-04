"""Pruebas de firmas digitales por supervisor en el Cuaderno Digital (FO003)."""

import base64
import io
import os
import pathlib
import sys
import tempfile
import unittest

from PIL import Image, ImageDraw

ROOT = pathlib.Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

if not os.environ.get("SQLITE_DB_PATH"):
    _TMP_DIR = tempfile.mkdtemp(prefix="envasado_firmas_test_")
    os.environ["SQLITE_DB_PATH"] = os.path.join(_TMP_DIR, "test_firmas.db")
if not os.environ.get("FLASK_SECRET_KEY"):
    os.environ["FLASK_SECRET_KEY"] = "test-secret-key-at-least-64-chars-long-0123456789abcdef0123456789"

import app as app_module  # noqa: E402
import db_compat  # noqa: E402
import seguridad  # noqa: E402


def _make_sig_data_url(color=(15, 23, 42, 255), stroke_y=25) -> str:
    img = Image.new("RGBA", (180, 60), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    draw.line([(12, stroke_y), (168, stroke_y + 10)], fill=color, width=4)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode("ascii")


class CuadernoFirmasSupervisoresTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls._tmp_dir = tempfile.mkdtemp(prefix="envasado_firmas_")
        cls._prev_db_path = os.environ.get("SQLITE_DB_PATH")
        os.environ["SQLITE_DB_PATH"] = os.path.join(cls._tmp_dir, "test_firmas.db")
        db_compat.close_all_pools()
        app_module._db_initialized_keys.clear()
        db_compat._auth_tables_ready.clear()
        app_module.init_db()
        with db_compat.get_db() as conn:
            db_compat.upsert_user(conn, "admin_firmas", "AdminPass#2026!", "Admin Envasado", rol="admin")
            db_compat.upsert_user(
                conn,
                "jose.useche@empresas-polar.com",
                "PolarPass#2026!",
                "José Useche",
                rol="supervisor",
            )
        cls.app = app_module.app
        cls.app.config["TESTING"] = True

    @classmethod
    def tearDownClass(cls) -> None:
        db_compat.close_all_pools()
        app_module._db_initialized_keys.clear()
        db_compat._auth_tables_ready.clear()
        if cls._prev_db_path is not None:
            os.environ["SQLITE_DB_PATH"] = cls._prev_db_path

    def setUp(self) -> None:
        seguridad.reset_security_state_for_tests()

    def _login(self, client, username: str, password: str) -> str:
        resp = client.get("/login")
        self.assertEqual(resp.status_code, 200)
        html = resp.get_data(as_text=True)
        marker = 'name="csrf_token" value="'
        idx = html.find(marker)
        self.assertNotEqual(idx, -1)
        start = idx + len(marker)
        csrf = html[start : html.find('"', start)]
        post = client.post(
            "/login",
            data={"username": username, "password": password, "csrf_token": csrf},
            follow_redirects=False,
        )
        self.assertIn(post.status_code, (302, 303))
        with client.session_transaction() as sess:
            return sess.get("csrf_token") or csrf

    def test_crud_and_auto_sign_by_supervisor(self) -> None:
        client = self.app.test_client()
        csrf = self._login(client, "admin_firmas", "AdminPass#2026!")
        headers = {"X-CSRF-Token": csrf}

        # 1. Listar supervisores iniciales (semilla de supervisión)
        r_list = client.get("/api/cuaderno/firmas-supervisores")
        self.assertEqual(r_list.status_code, 200)
        sups = r_list.get_json()["supervisores"]
        names = [s["nombre"] for s in sups]
        self.assertIn("José Useche", names)
        self.assertIn("Dany Blanco", names)

        # 2. Cargar firmas diferentes para dos supervisores
        sig_jose = _make_sig_data_url(color=(10, 30, 120, 255), stroke_y=20)
        sig_dany = _make_sig_data_url(color=(120, 10, 30, 255), stroke_y=35)

        r_save1 = client.post(
            "/api/cuaderno/firmas-supervisores",
            json={"nombre": "José Useche", "firma_png": sig_jose},
            headers=headers,
        )
        self.assertEqual(r_save1.status_code, 200)
        self.assertTrue(r_save1.get_json()["ok"])

        r_save2 = client.post(
            "/api/cuaderno/firmas-supervisores",
            json={"nombre": "Dany Blanco", "firma_png": sig_dany},
            headers=headers,
        )
        self.assertEqual(r_save2.status_code, 200)

        # Verificar que ambos aparecen con has_firma=True
        r_list2 = client.get("/api/cuaderno/firmas-supervisores")
        by_name = {s["nombre"]: s for s in r_list2.get_json()["supervisores"]}
        self.assertTrue(by_name["José Useche"]["has_firma"])
        self.assertTrue(by_name["Dany Blanco"]["has_firma"])
        self.assertTrue(by_name["José Useche"]["firma_png"].startswith("data:image/png;base64,"))
        self.assertNotEqual(by_name["José Useche"]["firma_png"], by_name["Dany Blanco"]["firma_png"])

        # 3. Firmar hoja seleccionando a José Useche (incluso sin acento) sin enviar firma_png
        fecha = "2026-12-04"
        r_sign1 = client.post(
            "/api/cuaderno/firmar",
            json={
                "fecha": fecha,
                "linea": "L1",
                "turno": "T1",
                "tipo": "facilitador",
                "supervisor_nombre": "Jose Useche",
            },
            headers=headers,
        )
        self.assertEqual(r_sign1.status_code, 200)
        p1 = r_sign1.get_json()
        self.assertEqual(p1["hoja"]["firma_facilitador_por"], "José Useche")
        self.assertEqual(p1["hoja"]["firma_facilitador_img"], by_name["José Useche"]["firma_png"])
        self.assertEqual(p1["hoja"]["firma_facilitador_invalida"], 0)
        self.assertIn("supervisores_firmas", p1)

        # 4. Cambiar de supervisor a Dany Blanco en la misma hoja: debe actualizar nombre y firma
        r_sign2 = client.post(
            "/api/cuaderno/firmar",
            json={
                "fecha": fecha,
                "linea": "L1",
                "turno": "T1",
                "tipo": "facilitador",
                "supervisor_nombre": "Dany Blanco",
            },
            headers=headers,
        )
        self.assertEqual(r_sign2.status_code, 200)
        p2 = r_sign2.get_json()
        self.assertEqual(p2["hoja"]["facilitador"], "Dany Blanco")
        self.assertEqual(p2["hoja"]["firma_facilitador_por"], "Dany Blanco")
        self.assertEqual(p2["hoja"]["firma_facilitador_img"], by_name["Dany Blanco"]["firma_png"])

        # 5. Cambiar facilitador a otro supervisor SIN firma (Saúl Colmenares):
        #    debe limpiar la firma anterior de Dany Blanco para no mostrar una firma ajena
        r_chg = client.patch(
            "/api/cuaderno/hoja",
            json={"fecha": fecha, "linea": "L1", "turno": "T1", "facilitador": "Saúl Colmenares"},
            headers=headers,
        )
        self.assertEqual(r_chg.status_code, 200)
        p_chg = r_chg.get_json()
        self.assertEqual(p_chg["hoja"]["facilitador"], "Saúl Colmenares")
        self.assertEqual(p_chg["hoja"]["firma_facilitador_por"], "")
        self.assertEqual(p_chg["hoja"]["firma_facilitador_en"], "")
        self.assertEqual(p_chg["hoja"]["firma_facilitador_img"], "")

        # 6. Registrar una paleta en la hoja activa y verificar que aparece en pendientes-firma hasta firmarse
        import cuaderno_envases as ce

        today_s = ce._today_ymd()
        turno_s = ce._infer_current_turno()
        r_add = client.post(
            "/api/cuaderno/registros",
            json={
                "fecha": today_s,
                "linea": "L1",
                "turno": turno_s,
                "prefijo_proveedor": "LT",
                "codigo_bull": "G9988771",
                "fecha_prod": "2026-12-04",
                "hora_prod": "08:00:00",
            },
            headers=headers,
        )
        self.assertIn(r_add.status_code, (200, 201))
        r_pend = client.get(f"/api/cuaderno/pendientes-firma?fecha={today_s}")
        self.assertEqual(r_pend.status_code, 200)
        pend_list = r_pend.get_json()["pendientes"]
        self.assertTrue(any(p["linea"] == "L1" and p["turno"] == turno_s for p in pend_list))

        # Firmar esa hoja con José Useche y comprobar que sale de pendientes-firma
        r_sign_today = client.post(
            "/api/cuaderno/firmar",
            json={
                "fecha": today_s,
                "linea": "L1",
                "turno": turno_s,
                "tipo": "facilitador",
                "supervisor_nombre": "José Useche",
            },
            headers=headers,
        )
        self.assertEqual(r_sign_today.status_code, 200)
        r_pend2 = client.get(f"/api/cuaderno/pendientes-firma?fecha={today_s}")
        self.assertEqual(r_pend2.status_code, 200)
        pend_list2 = r_pend2.get_json()["pendientes"]
        self.assertFalse(any(p["linea"] == "L1" and p["turno"] == turno_s for p in pend_list2))

        # 7. Eliminar la firma de Dany Blanco y verificar error claro al intentar firmar sin firma
        r_del = client.delete(
            "/api/cuaderno/firmas-supervisores",
            json={"nombre": "Dany Blanco"},
            headers=headers,
        )
        self.assertEqual(r_del.status_code, 200)
        r_sign_missing = client.post(
            "/api/cuaderno/firmar",
            json={
                "fecha": fecha,
                "linea": "L1",
                "turno": "T2",
                "tipo": "facilitador",
                "supervisor_nombre": "Dany Blanco",
            },
            headers=headers,
        )
        self.assertEqual(r_sign_missing.status_code, 400)
        self.assertIn("aún no tiene una firma cargada", r_sign_missing.get_json()["error"])

        # 8. Cuando José Useche inicia sesión con su propia cuenta de supervisor:
        #    - Ya tiene su firma precargada automáticamente en /api/cuaderno/mi-firma
        #    - No puede editar firmas de otros supervisores (403)
        #    - Al firmar una hoja, siempre firma como José Useche con su firma precargada
        sup_client = self.app.test_client()
        sup_csrf = self._login(sup_client, "jose.useche@empresas-polar.com", "PolarPass#2026!")
        sup_headers = {"X-CSRF-Token": sup_csrf}
        r_my_sig = sup_client.get("/api/cuaderno/mi-firma")
        self.assertEqual(r_my_sig.status_code, 200)
        self.assertTrue(r_my_sig.get_json()["has_firma"])
        self.assertEqual(r_my_sig.get_json()["firma_png"], by_name["José Useche"]["firma_png"])
        self.assertEqual(sup_client.get("/api/cuaderno/firmas-supervisores").status_code, 403)

        r_sup_sign = sup_client.post(
            "/api/cuaderno/firmar",
            json={
                "fecha": fecha,
                "linea": "L2",
                "turno": "T1",
                "tipo": "facilitador",
                "supervisor_nombre": "Dany Blanco",  # intento de suplantación ignorado por servidor
            },
            headers=sup_headers,
        )
        self.assertEqual(r_sup_sign.status_code, 200)
        p_sup = r_sup_sign.get_json()
        self.assertEqual(p_sup["hoja"]["facilitador"], "José Useche")
        self.assertEqual(p_sup["hoja"]["firma_facilitador_por"], "José Useche")
        self.assertEqual(p_sup["hoja"]["firma_facilitador_img"], by_name["José Useche"]["firma_png"])

    def test_corporate_email_user_and_webauthn_passkey_options(self) -> None:
        # Crear usuario con correo corporativo de Empresas Polar
        with db_compat.get_db() as conn:
            db_compat.upsert_user(
                conn,
                "jose.useche@empresas-polar.com",
                "PolarPass#2026!",
                "José Useche",
                rol="supervisor",
            )

        client = self.app.test_client()
        # Sin sesión, /api/auth/passkeys requiere autenticación
        self.assertEqual(client.get("/api/auth/passkeys").status_code, 401)

        # Login normal con correo corporativo
        csrf = self._login(client, "jose.useche@empresas-polar.com", "PolarPass#2026!")
        headers = {"X-CSRF-Token": csrf}

        # Listar passkeys del usuario
        r_list = client.get("/api/auth/passkeys")
        self.assertEqual(r_list.status_code, 200)
        self.assertTrue(r_list.get_json()["webauthn_enabled"])
        self.assertEqual(r_list.get_json()["passkeys"], [])

        # Generar opciones de registro biométrico (plataforma + residentKey + userVerification required)
        r_reg = client.post("/api/auth/passkeys/register/options", json={}, headers=headers)
        self.assertEqual(r_reg.status_code, 200)
        opts = r_reg.get_json()
        self.assertEqual(opts["user"]["name"], "jose.useche@empresas-polar.com")
        self.assertEqual(opts["authenticatorSelection"]["authenticatorAttachment"], "platform")
        self.assertEqual(opts["authenticatorSelection"]["userVerification"], "required")
        self.assertEqual(opts["authenticatorSelection"]["residentKey"], "required")

        # En un cliente sin sesión (pantalla de login), opciones de login biométrico funcionan con login_csrf
        anon = self.app.test_client()
        r_login_page = anon.get("/login")
        self.assertEqual(r_login_page.status_code, 200)
        html = r_login_page.get_data(as_text=True)
        self.assertIn("btn-biometric-login", html)
        marker = 'name="csrf_token" value="'
        start = html.find(marker) + len(marker)
        login_csrf = html[start : html.find('"', start)]

        r_auth_opt = anon.post(
            "/api/auth/passkeys/login/options",
            json={},
            headers={"X-CSRF-Token": login_csrf},
        )
        self.assertEqual(r_auth_opt.status_code, 200)
        auth_opts = r_auth_opt.get_json()
        self.assertTrue(auth_opts.get("challenge"))
        self.assertEqual(auth_opts.get("userVerification"), "required")

    def test_admin_password_change_and_kick_revokes_other_sessions(self) -> None:
        # Dos dispositivos inician sesión con la misma cuenta admin
        admin_dev1 = self.app.test_client()
        admin_dev2 = self.app.test_client()
        csrf1 = self._login(admin_dev1, "admin_firmas", "AdminPass#2026!")
        _ = self._login(admin_dev2, "admin_firmas", "AdminPass#2026!")

        # Ambos tienen acceso inicialmente
        self.assertEqual(admin_dev1.get("/api/usuarios").status_code, 200)
        self.assertEqual(admin_dev2.get("/api/usuarios").status_code, 200)

        # Dispositivo 1 cambia la contraseña de admin_firmas
        r_chg = admin_dev1.post(
            "/api/usuarios",
            json={
                "username": "admin_firmas",
                "nombre": "Admin Envasado",
                "rol": "admin",
                "password": "NuevaClave#2026!",
            },
            headers={"X-CSRF-Token": csrf1},
        )
        self.assertEqual(r_chg.status_code, 200)

        # Dispositivo 1 sigue conectado; Dispositivo 2 queda expulsado inmediatamente (401)
        self.assertEqual(admin_dev1.get("/api/usuarios").status_code, 200)
        self.assertEqual(admin_dev2.get("/api/usuarios").status_code, 401)

        # Restaurar contraseña original para no afectar otros tests del módulo
        admin_dev1.post(
            "/api/usuarios",
            json={
                "username": "admin_firmas",
                "nombre": "Admin Envasado",
                "rol": "admin",
                "password": "AdminPass#2026!",
            },
            headers={"X-CSRF-Token": csrf1},
        )

    def test_user_self_service_password_change(self) -> None:
        sup = self.app.test_client()
        csrf = self._login(sup, "jose.useche@empresas-polar.com", "PolarPass#2026!")
        headers = {"X-CSRF-Token": csrf}

        # Clave actual incorrecta -> 401
        r_bad = sup.post(
            "/api/auth/cambiar-clave",
            json={
                "clave_actual": "Incorrecta#123",
                "clave_nueva": "MiClaveNueva#2026!",
                "confirmar_clave": "MiClaveNueva#2026!",
            },
            headers=headers,
        )
        self.assertEqual(r_bad.status_code, 401)

        # Cambio válido -> 200 y mantiene sesión actual
        r_ok = sup.post(
            "/api/auth/cambiar-clave",
            json={
                "clave_actual": "PolarPass#2026!",
                "clave_nueva": "MiClaveNueva#2026!",
                "confirmar_clave": "MiClaveNueva#2026!",
            },
            headers=headers,
        )
        self.assertEqual(r_ok.status_code, 200)
        self.assertTrue(r_ok.get_json()["ok"])
        self.assertEqual(sup.get("/api/auth/me").get_json()["authenticated"], True)

        # Nuevo login funciona con la clave nueva
        sup2 = self.app.test_client()
        self._login(sup2, "jose.useche@empresas-polar.com", "MiClaveNueva#2026!")

        # Restaurar clave original
        with db_compat.get_db() as conn:
            db_compat.upsert_user(
                conn,
                "jose.useche@empresas-polar.com",
                "PolarPass#2026!",
                "José Useche",
                rol="supervisor",
            )


if __name__ == "__main__":
    unittest.main()
