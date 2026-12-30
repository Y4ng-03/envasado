import base64
import io
import os
import sys
import tempfile
import unittest
from unittest.mock import MagicMock, patch

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from PIL import Image

import db_compat
import storage_supabase


def _make_jpeg_data_url(width: int, height: int, exif_orientation: int = 1) -> str:
    img = Image.new("RGB", (width, height), (30, 120, 210))
    buf = io.BytesIO()
    exif = img.getexif()
    if exif_orientation != 1:
        exif[274] = exif_orientation  # 6 = Rotate 90 CW
    img.save(buf, format="JPEG", quality=90, exif=exif.tobytes() if exif_orientation != 1 else b"")
    return "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode("ascii")


class StorageAndOptimizationTests(unittest.TestCase):
    def test_validate_supabase_url_strict_and_antissrf(self):
        with patch("storage_supabase.socket.getaddrinfo", return_value=[(2, 1, 6, "", ("104.18.38.10", 443))]):
            ok, norm = storage_supabase.validate_supabase_url("https://xyzproj123.supabase.co/", resolve_dns=True)
            self.assertTrue(ok)
            self.assertEqual(norm, "https://xyzproj123.supabase.co")

        # Rechaza HTTP, dominios externos, credenciales y puertos no estándar
        for bad in (
            "http://xyzproj123.supabase.co",
            "https://evil.com",
            "https://user:pass@xyzproj123.supabase.co",
            "https://xyzproj123.supabase.co:8443",
            "https://127.0.0.1",
        ):
            ok, _ = storage_supabase.validate_supabase_url(bad, resolve_dns=False)
            self.assertFalse(ok, f"Debió rechazar {bad}")

        # Bloquea DNS que resuelve a IP privada (Anti-SSRF)
        with patch("storage_supabase.socket.getaddrinfo", return_value=[(2, 1, 6, "", ("10.0.0.5", 443))]):
            ok, msg = storage_supabase.validate_supabase_url("https://xyzproj123.supabase.co", resolve_dns=True)
            self.assertFalse(ok)
            self.assertIn("Anti-SSRF", msg)

    def test_auth_headers_sb_secret_vs_legacy_jwt(self):
        h_new = storage_supabase.build_supabase_auth_headers("sb_secret_abc123")
        self.assertEqual(h_new, {"apikey": "sb_secret_abc123"})
        self.assertNotIn("Authorization", h_new)

        h_old = storage_supabase.build_supabase_auth_headers("eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.test")
        self.assertEqual(h_old["apikey"], "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.test")
        self.assertEqual(h_old["Authorization"], "Bearer eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.test")

    def test_optimize_exif_resize_and_webp(self):
        # Imagen 2000x1000 con orientación EXIF 6 (90° CW -> vertical 1000x2000 tras transponer)
        data_url = _make_jpeg_data_url(2000, 1000, exif_orientation=6)
        raw_bytes, err = storage_supabase.decode_and_validate_label_data_url(data_url)
        self.assertIsNone(err)
        self.assertIsNotNone(raw_bytes)

        main_b, thumb_b, opt_err = storage_supabase.optimize_label_image_bytes(raw_bytes)
        self.assertIsNone(opt_err)
        self.assertTrue(main_b.startswith(b"RIFF") and main_b[8:12] == b"WEBP")
        self.assertTrue(thumb_b.startswith(b"RIFF") and thumb_b[8:12] == b"WEBP")

        with Image.open(io.BytesIO(main_b)) as im_main:
            # Tras EXIF transpose: 1000x2000 (ancho <= 1400, no se escala hacia arriba)
            self.assertEqual(im_main.size, (1000, 2000))
        with Image.open(io.BytesIO(thumb_b)) as im_thumb:
            # Miniatura max width 480 -> 480x960
            self.assertEqual(im_thumb.size, (480, 960))

        # Imagen horizontal ancha 2400x1200 -> principal 1400x700, miniatura 480x240
        wide_url = _make_jpeg_data_url(2400, 1200, exif_orientation=1)
        wide_bytes, _ = storage_supabase.decode_and_validate_label_data_url(wide_url)
        main_w, thumb_w, _ = storage_supabase.optimize_label_image_bytes(wide_bytes)
        with Image.open(io.BytesIO(main_w)) as im_m:
            self.assertEqual(im_m.size, (1400, 700))
        with Image.open(io.BytesIO(thumb_w)) as im_t:
            self.assertEqual(im_t.size, (480, 240))

    def test_upload_to_supabase_storage_rest_and_local_fallback(self):
        data_url = _make_jpeg_data_url(1600, 800)
        captured_reqs = []

        class _FakeResp:
            status = 200

            def __enter__(self):
                return self

            def __exit__(self, *args):
                return False

        def _fake_urlopen(req, timeout=15):
            captured_reqs.append(req)
            return _FakeResp()

        env_sb = {
            "SUPABASE_URL": "https://demo123.supabase.co",
            "SUPABASE_STORAGE_KEY": "sb_secret_testkey",
            "SUPABASE_STORAGE_BUCKET": "cuaderno-etiquetas",
        }
        with patch.dict(os.environ, env_sb, clear=False), \
             patch("storage_supabase.socket.getaddrinfo", return_value=[(2, 1, 6, "", ("104.18.38.10", 443))]), \
             patch("storage_supabase.urllib.request.urlopen", side_effect=_fake_urlopen):
            main_url, thumb_url, size_b, err = storage_supabase.store_cuaderno_label_photo(
                "reg123", "2026-12-21", "L2", data_url
            )
            self.assertIsNone(err)
            self.assertGreater(size_b, 0)
            self.assertEqual(
                main_url,
                "https://demo123.supabase.co/storage/v1/object/public/cuaderno-etiquetas/etiquetas/2026/12/L2/reg123.webp",
            )
            self.assertEqual(
                thumb_url,
                "https://demo123.supabase.co/storage/v1/object/public/cuaderno-etiquetas/etiquetas/2026/12/L2/reg123_thumb.webp",
            )
            self.assertEqual(len(captured_reqs), 2)
            req_headers = {k.lower(): v for k, v in captured_reqs[0].header_items()}
            self.assertEqual(req_headers.get("apikey"), "sb_secret_testkey")
            self.assertNotIn("authorization", req_headers)
            self.assertEqual(req_headers.get("x-upsert"), "true")
            self.assertEqual(req_headers.get("cache-control"), "max-age=31536000")
            self.assertEqual(req_headers.get("content-type"), "image/webp")

        # Fallback automático a disco local sin variables Supabase
        with tempfile.TemporaryDirectory() as tmpdir:
            with patch.dict(os.environ, {"SUPABASE_URL": "", "SUPABASE_STORAGE_KEY": ""}, clear=False), \
                 patch.object(storage_supabase, "LOCAL_UPLOADS_ROOT", tmpdir):
                m_ref, t_ref, s_b, err2 = storage_supabase.store_cuaderno_label_photo(
                    "reglocal1", "2026-12-21", "L1", data_url
                )
                self.assertIsNone(err2)
                self.assertTrue(m_ref.startswith("local://cuaderno/"))
                self.assertTrue(t_ref.startswith("local://cuaderno/"))
                self.assertIsNotNone(storage_supabase.read_local_cuaderno_photo(m_ref))
                self.assertIsNotNone(storage_supabase.read_local_cuaderno_photo(t_ref))
                storage_supabase.delete_cuaderno_label_photo(m_ref, t_ref)
                self.assertIsNone(storage_supabase.read_local_cuaderno_photo(m_ref))

    def test_db_compat_enforces_sslmode_require_for_remote_pg(self):
        with patch.dict(
            os.environ,
            {"DATABASE_URL": "postgresql://postgres:pass@aws-0-us-east-1.pooler.supabase.com:6543/postgres"},
            clear=False,
        ):
            url = db_compat.get_database_url()
            self.assertIn("sslmode=require", url)

        with patch.dict(
            os.environ,
            {"DATABASE_URL": "postgresql://postgres:pass@localhost:5432/postgres"},
            clear=False,
        ):
            url_local = db_compat.get_database_url()
            self.assertNotIn("sslmode=require", url_local)

    def test_csp_img_src_allows_supabase_origin(self):
        import app as pizarra_app

        with patch.dict(os.environ, {"SUPABASE_URL": "https://miplanta123.supabase.co"}, clear=False):
            client = pizarra_app.app.test_client()
            resp = client.get("/login")
            csp = resp.headers.get("Content-Security-Policy", "")
            self.assertIn("img-src 'self' data: blob: https://miplanta123.supabase.co;", csp)
            self.assertIn("nonce-", csp)
            self.assertEqual(resp.headers.get("X-Content-Type-Options"), "nosniff")
            self.assertEqual(resp.headers.get("X-Frame-Options"), "SAMEORIGIN")
            self.assertEqual(resp.headers.get("Cross-Origin-Opener-Policy"), "same-origin")
            self.assertEqual(resp.headers.get("Cross-Origin-Resource-Policy"), "same-origin")

    def test_ensure_postgres_rls_enabled_noop_sqlite_and_enables_pg(self):
        class _FakeConn:
            def __init__(self, pg):
                self.pg = pg
                self.executed = []

            def execute(self, sql, params=None):
                self.executed.append((sql, params))

        sqlite_conn = _FakeConn(pg=False)
        self.assertFalse(db_compat.ensure_postgres_rls_enabled(sqlite_conn))
        self.assertEqual(sqlite_conn.executed, [])

        pg_conn = _FakeConn(pg=True)
        self.assertTrue(db_compat.ensure_postgres_rls_enabled(pg_conn))
        self.assertEqual(len(pg_conn.executed), 1)
        sql, params = pg_conn.executed[0]
        self.assertIsNone(params)
        self.assertIn("ENABLE ROW LEVEL SECURITY", sql)
        self.assertIn("WHERE schemaname = 'public' AND NOT rowsecurity", sql)


if __name__ == "__main__":
    unittest.main()
