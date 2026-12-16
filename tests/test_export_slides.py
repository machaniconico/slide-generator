"""POST /api/export-slides(PNG の ZIP と PDF)の試験。"""

import base64
import io
import json
import re
import struct
import tracemalloc
import unittest
import urllib.parse
import zipfile
import zlib

from PIL import Image, PdfParser

import web_app
from web_app import app

PREFIX = "data:image/png;base64,"


def png_bytes(size=(64, 36), color=(195, 75, 40), mode="RGB"):
    buf = io.BytesIO()
    Image.new(mode, size, color).save(buf, format="PNG")
    return buf.getvalue()


def chunk(ctype, data):
    return len(data).to_bytes(4, "big") + ctype + data + zlib.crc32(ctype + data).to_bytes(4, "big")


def with_chunk(raw, ctype, data):
    """IHDR(署名 8 + チャンク 25 バイト)の直後にチャンクを差し込む"""
    return raw[:33] + chunk(ctype, data) + raw[33:]


def make_png(width, height, pixels, depth=8, color=2, interlace=0, compression=0, filter_method=0):
    """IHDR・IDAT(pixels を zlib 圧縮したもの)・IEND だけの PNG を組み立てる"""
    ihdr = struct.pack(">IIBBBBB", width, height, depth, color, compression, filter_method, interlace)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IDAT", zlib.compress(pixels))
            + chunk(b"IEND", b""))


def data_url(raw):
    return PREFIX + base64.b64encode(raw).decode("ascii")


def pdf_pages(blob):
    with PdfParser.PdfParser(buf=blob) as pdf:
        return [pdf.read_indirect(ref) for ref in pdf.pages]


class ExportSlidesTests(unittest.TestCase):
    def setUp(self):
        self.client = app.test_client()

    def post(self, body, **kwargs):
        return self.client.post("/api/export-slides", json=body, **kwargs)

    def assert_rejected(self, body, needle=None):
        r = self.post(body)
        self.assertEqual(r.status_code, 400, r.get_data()[:300])
        message = r.get_json()["error"]
        if needle:
            self.assertIn(needle, message)

    def test_png_zip_keeps_each_png_byte_for_byte(self):
        raws = [png_bytes(color=(i * 20, 10, 10)) for i in range(10)]
        r = self.post({"format": "png_zip", "slides": [data_url(raw) for raw in raws]})
        self.assertEqual(r.status_code, 200, r.get_data()[:300])
        self.assertEqual(r.mimetype, "application/zip")
        with zipfile.ZipFile(io.BytesIO(r.data)) as archive:
            self.assertIsNone(archive.testzip())
            self.assertEqual(archive.namelist(), ["slide_%02d.png" % i for i in range(1, 11)])
            for name, raw in zip(archive.namelist(), raws):
                self.assertEqual(archive.read(name), raw)
                self.assertEqual(archive.getinfo(name).compress_type, zipfile.ZIP_DEFLATED)
                self.assertTrue(raw.startswith(b"\x89PNG\r\n\x1a\n"))

    def test_pdf_has_one_page_per_slide_at_150dpi(self):
        for count in (1, 3, 10):
            with self.subTest(count=count):
                r = self.post({"format": "pdf", "slides": [data_url(png_bytes((1920, 1080)))] * count})
                self.assertEqual(r.status_code, 200, r.get_data()[:300])
                self.assertEqual(r.mimetype, "application/pdf")
                self.assertTrue(r.data.startswith(b"%PDF-"))
                pages = pdf_pages(r.data)
                self.assertEqual(len(pages), count)
                box = pages[0][b"MediaBox"]
                self.assertEqual([round(v, 1) for v in box], [0, 0, 921.6, 518.4])

    def test_pdf_composites_transparency_on_white(self):
        transparent = png_bytes(color=(0, 0, 0, 0), mode="RGBA")
        r = self.post({"format": "pdf", "slides": [data_url(transparent)]})
        self.assertEqual(r.status_code, 200)
        jpeg = re.search(rb"\xff\xd8\xff.*?\xff\xd9", r.data, re.DOTALL).group()
        pixel = Image.open(io.BytesIO(jpeg)).convert("RGB").getpixel((10, 10))
        self.assertTrue(all(channel >= 250 for channel in pixel), pixel)

    def test_content_disposition_is_safe_ascii_and_utf8(self):
        cases = {
            "企画 伝わる プレゼン": "企画 伝わる プレゼン.pdf",
            "report.pdf": "report.pdf",
            '../../etc/pass"wd\r\nX-Evil: 1': "_.._etc_pass_wdX-Evil_ 1.pdf",
            "CON": "_CON.pdf",
            "a\u202egpj\ud800": "agpj.pdf",
            "   ...   ": "slides.pdf",
            "": "slides.pdf",
            None: "slides.pdf",
        }
        for given, expected in cases.items():
            with self.subTest(given=given):
                r = self.client.post("/api/export-slides", content_type="application/json",
                                     data=json.dumps({"format": "pdf", "filename": given,
                                                      "slides": [data_url(png_bytes())]}))
                self.assertEqual(r.status_code, 200, r.get_data()[:300])
                header = r.headers["Content-Disposition"]
                header.encode("ascii")
                self.assertTrue(header.startswith("attachment;"), header)
                self.assertNotIn("X-Evil", r.headers)
                star = re.search(r"filename\*=UTF-8''([^;]+)", header).group(1)
                self.assertEqual(urllib.parse.unquote(star), expected)
        long = self.post({"format": "png_zip", "filename": "あ" * 500, "slides": [data_url(png_bytes())]})
        star = re.search(r"filename\*=UTF-8''([^;]+)", long.headers["Content-Disposition"]).group(1)
        name = urllib.parse.unquote(star)
        self.assertLessEqual(len(name.encode("utf-8")), 160)
        self.assertTrue(name.endswith("あ.zip"), name)

    def test_invalid_format_and_shapes_are_400(self):
        good = [data_url(png_bytes())]
        for fmt in (None, "", "zip", "PDF", 1, [], {}):
            with self.subTest(format=fmt):
                self.assert_rejected({"format": fmt, "slides": good}, "format")
        for slides in (None, [], "x", {}, good * 11):
            with self.subTest(slides=str(slides)[:40]):
                self.assert_rejected({"format": "pdf", "slides": slides}, "slides")
        self.assert_rejected({"format": "pdf", "filename": 5, "slides": good}, "filename")
        self.assert_rejected(["pdf"])
        r = self.client.post("/api/export-slides", data="{bad", content_type="application/json")
        self.assertEqual(r.status_code, 400)

    def test_non_png_and_broken_data_are_400(self):
        jpeg = io.BytesIO()
        Image.new("RGB", (8, 8)).save(jpeg, format="JPEG")
        cases = {
            "not a string": 5,
            "jpeg mime": "data:image/jpeg;base64," + base64.b64encode(jpeg.getvalue()).decode(),
            "jpeg bytes with png mime": data_url(jpeg.getvalue()),
            "plain text": data_url(b"hello"),
            "empty": PREFIX,
            "bad base64": PREFIX + "@@@@",
            "non ascii": PREFIX + "あいうえ",
            "truncated png": data_url(png_bytes((200, 200))[:60]),
        }
        for label, slide in cases.items():
            with self.subTest(label):
                self.assert_rejected({"format": "png_zip", "slides": [data_url(png_bytes()), slide]}, "2枚目")

    def test_truncated_png_is_400_in_every_format(self):
        raw = png_bytes()
        # Pillow の load() は末尾の IEND や CRC が欠けても成功するので、切り詰め幅ごとに確かめる
        for cut in (1, 4, 12, 13, 16, 17, 30):
            for fmt in ("png_zip", "pdf"):
                with self.subTest(cut=cut, format=fmt):
                    self.assert_rejected({"format": fmt, "slides": [data_url(raw), data_url(raw[:-cut])]}, "2枚目")

    def test_corrupted_chunk_crc_is_400(self):
        raw = bytearray(png_bytes())
        raw[-13] ^= 0xFF    # IEND の直前 = IDAT の CRC
        for fmt in ("png_zip", "pdf"):
            with self.subTest(format=fmt):
                self.assert_rejected({"format": fmt, "slides": [data_url(bytes(raw))]}, "1枚目")

    def test_malformed_chunk_structure_is_400_even_with_valid_crc(self):
        raw = png_bytes()
        self.assertEqual(raw[-12:], chunk(b"IEND", b""))
        body = raw[:-12]
        cases = {
            # 長さ 1 の IEND(CRC は正しい)。Pillow は読めてしまう
            "iend with data": body + chunk(b"IEND", b"x"),
            "trailing bytes after iend": raw + b"\0",
            "trailing chunk after iend": raw + chunk(b"prVt", b""),
            "ihdr not first": raw[:8] + chunk(b"prVt", b"") + raw[8:],
            "ihdr wrong length": raw[:8] + chunk(b"IHDR", raw[16:29] + b"\0") + raw[33:],
            # 正しい IHDR が 2 つ続く(2 つ目も長さ 13・CRC 正)
            "duplicate ihdr": raw[:33] + raw[8:],
        }
        for label, broken in cases.items():
            for fmt in ("png_zip", "pdf"):
                with self.subTest(label, format=fmt):
                    self.assert_rejected({"format": fmt, "slides": [data_url(raw), data_url(broken)]}, "2枚目")
        # 補助チャンクを含む正しい PNG は通る
        ok = self.post({"format": "pdf", "slides": [data_url(with_chunk(raw, b"prVt", b"abc"))]})
        self.assertEqual(ok.status_code, 200, ok.get_data()[:300])

    def test_truncated_idat_with_valid_crc_is_400(self):
        raw = png_bytes()
        # 署名・IHDR・IEND は正しく、IDAT の CRC も正しいが、中身の zlib が途中で切れている
        broken = raw[:33] + chunk(b"IDAT", raw[41:-20]) + raw[-12:]
        idat = raw[33:-12]
        cases = {
            "truncated idat": broken,
            "no idat": raw[:33] + raw[-12:],
            "split idat": raw[:33] + idat + chunk(b"prVt", b"") + chunk(b"IDAT", b"") + raw[-12:],
            "data after zlib end": raw[:33] + chunk(b"IDAT", raw[41:-16] + b"\0") + raw[-12:],
            "zero width": raw[:16] + (0).to_bytes(4, "big") + raw[20:29]
                          + zlib.crc32(b"IHDR" + (0).to_bytes(4, "big") + raw[20:29]).to_bytes(4, "big") + raw[33:],
        }
        for label, data in cases.items():
            for fmt in ("png_zip", "pdf"):
                with self.subTest(label, format=fmt):
                    self.assert_rejected({"format": fmt, "slides": [data_url(raw), data_url(data)]}, "2枚目")
        self.assertFalse(web_app._png_is_complete(broken))
        self.assertTrue(web_app._png_is_complete(raw))

    def test_idat_must_expand_to_exact_length(self):
        # 1x1 RGB 8bit はフィルタ 1 + 画素 3 = 4 バイト。5 バイト・3 バイトに展開されるものは壊れた PNG
        exact = make_png(1, 1, b"\0" * 4)
        cases = {
            "one byte too long": make_png(1, 1, b"\0" * 5),
            "one byte too short": make_png(1, 1, b"\0" * 3),
            # 5x3 RGB の Adam7 は 4+4+4+10+14+16 = 52 バイト(3 番目のパスは空)。1 バイト多いもの
            "interlaced too long": make_png(5, 3, b"\0" * 53, interlace=1),
            "bad compression method": make_png(1, 1, b"\0" * 4, compression=1),
            "bad filter method": make_png(1, 1, b"\0" * 4, filter_method=1),
            "bad interlace method": make_png(1, 1, b"\0" * 4, interlace=2),
            "rgb with 4bit depth": make_png(1, 1, b"\0" * 2, depth=4),
            "unknown color type": make_png(1, 1, b"\0" * 4, color=5),
        }
        for label, broken in cases.items():
            self.assertFalse(web_app._png_is_complete(broken), label)
            for fmt in ("png_zip", "pdf"):
                with self.subTest(label, format=fmt):
                    self.assert_rejected({"format": fmt, "slides": [data_url(exact), data_url(broken)]}, "2枚目")
        # ちょうどの長さの PNG は通る(非インターレース・Adam7・16bit グレー・1bit グレー)
        valid = {
            "exact rgb": exact,
            "interlaced rgb": make_png(5, 3, b"\0" * 52, interlace=1),
            "16bit gray": make_png(3, 2, b"\0" * (2 * (1 + 6)), depth=16, color=0),
            "1bit gray": make_png(9, 2, b"\0" * (2 * (1 + 2)), depth=1, color=0),
        }
        for label, raw in valid.items():
            self.assertTrue(web_app._png_is_complete(raw), label)
            for fmt in ("png_zip", "pdf"):
                with self.subTest(label, format=fmt):
                    r = self.post({"format": fmt, "slides": [data_url(raw)]})
                    self.assertEqual(r.status_code, 200, r.get_data()[:300])
        # Pillow が書いたインターレースでない PNG(既存の生成方法)も通る
        for mode in ("RGB", "RGBA", "L", "LA", "P", "1", "I;16"):
            with self.subTest(mode=mode):
                self.assertTrue(web_app._png_is_complete(png_bytes((37, 11), 0, mode)))

    def test_dimension_and_size_limits(self):
        for size in ((2561, 10), (10, 1441), (20000, 20000)):
            with self.subTest(size=size):
                self.assert_rejected({"format": "pdf", "slides": [data_url(png_bytes(size, 0, "L"))]})
        ok = self.post({"format": "png_zip", "slides": [data_url(png_bytes((2560, 1440)))]})
        self.assertEqual(ok.status_code, 200)
        # 補助チャンクで詰めて、1 枚 4MiB と合計 20MiB の境界を作る(IEND の後ろの余りは不正なので使わない)
        def padded(size):
            raw = png_bytes()
            return data_url(with_chunk(raw, b"prVt", b"\0" * (size - len(raw) - 12)))

        limit = web_app.MAX_EXPORT_SLIDE_BYTES
        self.assertEqual(self.post({"format": "png_zip", "slides": [padded(limit)]}).status_code, 200)
        self.assert_rejected({"format": "png_zip", "slides": [padded(limit + 1)]}, "1枚4MiB")
        self.assertEqual(self.post({"format": "png_zip", "slides": [padded(limit)] * 5}).status_code, 200)
        self.assert_rejected({"format": "png_zip", "slides": [padded(limit)] * 5 + [padded(1000)]}, "合計")

    def test_body_limit_is_raised_only_for_export(self):
        self.assertEqual(web_app.MAX_BODY, 1024 * 1024)
        self.assertEqual(web_app.app.config["MAX_CONTENT_LENGTH"], web_app.MAX_BODY)
        over_default = {"format": "png_zip", "slides": [data_url(png_bytes())], "note": "a" * (2 * 1024 * 1024)}
        self.assertEqual(self.post(over_default).status_code, 200)
        self.assertEqual(self.client.post("/api/validate", json=over_default).status_code, 413)
        r = self.client.post("/api/export-slides", data=b" " * (web_app.MAX_EXPORT_BODY + 1),
                             content_type="application/json")
        self.assertEqual(r.status_code, 413)
        self.assertIn("28MiB", r.get_json()["error"])

    def test_unsized_body_uses_the_route_limit(self):
        def chunked(path, body):
            env = {"wsgi.input": io.BytesIO(body), "wsgi.input_terminated": True, "CONTENT_TYPE": "application/json"}
            return self.client.post(path, environ_overrides=env)

        body = json.dumps({"format": "png_zip", "slides": [data_url(png_bytes())]}).encode()
        self.assertEqual(chunked("/api/export-slides", body + b" " * (2 * 1024 * 1024)).status_code, 200)
        over = body + b" " * (web_app.MAX_EXPORT_BODY + 1 - len(body))
        self.assertEqual(chunked("/api/export-slides", over).status_code, 413)

    def test_foreign_origin_host_and_content_type_are_rejected(self):
        body = {"format": "pdf", "slides": [data_url(png_bytes())]}
        self.assertEqual(self.post(body, headers={"Origin": "https://unrelated.example"}).status_code, 403)
        self.assertEqual(self.post(body, headers={"Origin": "http://localhost:1"}).status_code, 403)
        self.assertEqual(self.post(body, headers={"Host": "evil.example.com"}).status_code, 403)
        self.assertEqual(self.client.post("/api/export-slides", data=json.dumps(body),
                                          content_type="text/plain").status_code, 415)
        self.assertEqual(self.post(body, headers={"Origin": "http://localhost"}).status_code, 200)

    def test_deep_nesting_is_400_even_behind_long_strings(self):
        deep = "[" * 50 + "]" * 50
        for prefix in ('"a"', '"\\\\"', '"\\"[[["', '"%s"' % ("x" * 100000)):
            with self.subTest(prefix=prefix[:12]):
                r = self.client.post("/api/export-slides", content_type="application/json",
                                     data='{"note":%s,"slides":%s}' % (prefix, deep))
                self.assertEqual(r.status_code, 400)
                self.assertIn("入れ子", r.get_json()["error"])
        self.assertFalse(web_app._nesting_too_deep(b'{"a":"' + b"[{" * 100 + b'"}'))
        self.assertFalse(web_app._nesting_too_deep(b'{"a":"\\"' + b"[" * 100 + b'"}'))
        self.assertFalse(web_app._nesting_too_deep(b'"unterminated ' + b"[" * 100))

    def test_nesting_scan_of_escaped_strings_uses_constant_memory(self):
        for label, value in (("newlines", "\n" * 524200), ("quotes", '"' * 100000),
                             ("backslashes", "\\" * 524200)):
            raw = json.dumps({"note": value}).encode()
            with self.subTest(label):
                tracemalloc.start()
                try:
                    self.assertFalse(web_app._nesting_too_deep(raw))
                    peak = tracemalloc.get_traced_memory()[1]
                finally:
                    tracemalloc.stop()
                self.assertLess(peak, 64 * 1024)
                deep = raw[:-1] + b',"deep":' + b"[" * 50 + b"]" * 50 + b"}"
                self.assertTrue(web_app._nesting_too_deep(deep))

    def test_nesting_scan_boundaries(self):
        limit = web_app.MAX_DEPTH + 2
        self.assertFalse(web_app._nesting_too_deep(b"[" * limit + b"]" * limit))
        self.assertTrue(web_app._nesting_too_deep(b"[" * (limit + 1)))
        # 偶数個のバックスラッシュの後の引用符は閉じ引用符、奇数個なら中身
        self.assertTrue(web_app._nesting_too_deep(b'["a\\\\",' + b"[" * limit))
        self.assertFalse(web_app._nesting_too_deep(b'["a\\\"' + b"[" * limit + b'"]'))
        self.assertFalse(web_app._nesting_too_deep(b""))
        self.assertFalse(web_app._nesting_too_deep(b'"'))


if __name__ == "__main__":
    unittest.main()
