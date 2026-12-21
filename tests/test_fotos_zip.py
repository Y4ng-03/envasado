"""
Pruebas para la descarga masiva de fotos del personal en formato ZIP (/api/operadores/fotos.zip).
"""

import base64
import csv
import io
import os
import pathlib
import re
import shutil
import sys
import tempfile
import unittest
import zipfile

from PIL import Image

ROOT = pathlib.Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

_TMP_DIR = tempfile.mkdtemp(prefix="envasado_fotos_zip_")
os.environ.setdefault("SQLITE_DB_PATH", os.path.join(_TMP_DIR, "test_fotos_zip.db"))
os.environ.setdefault("FLASK_SECRET_KEY", "test-secret-key-at-least-64-chars-long-0123456789abcdef0123456789")
os.environ.setdefault("LOGIN_MAX_FALLOS_IP", "5")
os.environ.setdefault("LOGIN_MAX_FALLOS_USUARIO", "5")

import app as app_module  # noqa: E402
import db_compat  # noqa: E402
import seguridad  # noqa: E402


def _make_data_url(fmt: str, mime: str) -> str:
    img = Image.new("RGB", (24, 24), color=(0, 158, 227))
    buf = io.BytesIO()
    img.save(buf, format=fmt)
    return f"data:{mime};base64," + base64.b64encode(buf.getvalue()).decode("ascii")


class FotosZipExportTestCase(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls._prev_db_path = os.environ.get("SQLITE_DB_PATH")
        os.environ["SQLITE_DB_PATH"] = os.path.join(_TMP_DIR, "test_fotos_zip.db")
        db_compat.close_all_pools()
        app_module._db_initialized_keys.clear()
        db_compat._auth_tables_ready.clear()
        app_module.init_db()
        with db_compat.get_db() as conn:
            db_compat.upsert_user(conn, "envasado", "SuperPass#2026", "Envasado", rol="admin")
            db_compat.upsert_user(conn, "otro_admin", "SuperPass#2026", "Otro Admin", rol="admin")
            db_compat.upsert_user(conn, "sup_zip", "SuperPass#2026", "Supervisor Zip", rol="supervisor")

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

    def _login(self, username: str = "envasado", password: str = "SuperPass#2026") -> None:
        r_get = self.client.get("/login")
        self.assertEqual(r_get.status_code, 200)
        m = re.search(r'name="csrf_token"\s+value="([^"]+)"', r_get.get_data(as_text=True))
        self.assertIsNotNone(m)
        r_post = self.client.post(
            "/login",
            data={"username": username, "password": password, "csrf_token": m.group(1)},
            follow_redirects=False,
        )
        self.assertIn(r_post.status_code, (302, 200))

    def test_requires_authentication(self) -> None:
        resp = self.client.get("/api/operadores/fotos.zip")
        self.assertEqual(resp.status_code, 401)

    def test_forbidden_for_non_envasado_users(self) -> None:
        self._login("sup_zip")
        self.assertEqual(self.client.get("/api/operadores/fotos.zip").status_code, 403)

        self.client = app_module.app.test_client()
        self._login("otro_admin")
        self.assertEqual(self.client.get("/api/operadores/fotos.zip").status_code, 403)

    def test_export_fotos_zip_converts_webp_deduplicates_and_includes_csv(self) -> None:
        webp_url = _make_data_url("WEBP", "image/webp")
        jpg_url = _make_data_url("JPEG", "image/jpeg")

        with db_compat.get_db() as conn:
            conn.execute("DELETE FROM operadores")
            now_iso = app_module.now_iso()
            rows = [
                ("op-1", "Juan Pérez", "L1", "normal", "Llenadora", "A", "operador", webp_url, now_iso),
                ("op-2", "Juan Pérez", "L2", "normal", "Horno", "B", "operador", jpg_url, now_iso),
                ("op-3", "María / López:Test*", "L3", "normal", "SMI", "A", "operador", jpg_url, now_iso),
                ("op-4", "Sin Foto", "POOL", "normal", "", "A", "operador", "", now_iso),
            ]
            for r in rows:
                conn.execute(
                    """
                    INSERT INTO operadores (id, nombre, columna, estado, puesto, grupo, tipo_personal, foto_url, updated_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    r,
                )

        self._login()
        resp = self.client.get("/api/operadores/fotos.zip")
        self.assertEqual(resp.status_code, 200)
        self.assertEqual(resp.mimetype, "application/zip")
        self.assertIn("attachment", resp.headers.get("Content-Disposition", ""))

        with zipfile.ZipFile(io.BytesIO(resp.data), "r") as zf:
            names = set(zf.namelist())
            self.assertIn("Juan Pérez.png", names)
            self.assertIn("Juan Pérez (2).jpg", names)
            self.assertIn("María López Test.jpg", names)
            self.assertIn("listado_personal.csv", names)
            self.assertEqual(len(names), 4)

            # Verify converted WebP is a valid PNG
            with Image.open(io.BytesIO(zf.read("Juan Pérez.png"))) as img:
                self.assertEqual(img.format, "PNG")

            # Verify CSV index (UTF-8 BOM)
            csv_raw = zf.read("listado_personal.csv")
            self.assertTrue(csv_raw.startswith(b"\xef\xbb\xbf"))
            csv_rows = list(csv.DictReader(io.StringIO(csv_raw.decode("utf-8-sig"))))
            self.assertEqual(len(csv_rows), 4)
            by_file = {r["Archivo_Foto"]: r for r in csv_rows}
            self.assertEqual(by_file["Juan Pérez.png"]["Tiene_Foto"], "Si")
            self.assertEqual(by_file["Juan Pérez (2).jpg"]["Tiene_Foto"], "Si")
            self.assertEqual(by_file["María López Test.jpg"]["Tiene_Foto"], "Si")
            no_photo = [r for r in csv_rows if r["Nombre"] == "Sin Foto"]
            self.assertEqual(len(no_photo), 1)
            self.assertEqual(no_photo[0]["Tiene_Foto"], "No")
            self.assertEqual(no_photo[0]["Archivo_Foto"], "")


if __name__ == "__main__":
    unittest.main()
