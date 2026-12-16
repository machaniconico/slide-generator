"""ブランドロゴ(/api/generate の brand_logo)の検証と PPTX への埋め込み。"""

import base64
import copy
import io
import unittest

from PIL import Image, PngImagePlugin
from pptx import Presentation
from pptx.util import Pt

import web_app
from build_templates import SAMPLE


def data_url(size=(200, 100), fmt="PNG", mime=None, color=(200, 40, 30, 255), mode=None, **save):
    mode = mode or ("RGB" if fmt == "JPEG" else "RGBA")
    buf = io.BytesIO()
    Image.new(mode, size, color[:len(mode)]).save(buf, format=fmt, **save)
    return url_of(buf.getvalue(), mime or "image/" + fmt.lower())


def url_of(raw, mime="image/png"):
    return "data:%s;base64,%s" % (mime, base64.b64encode(raw).decode("ascii"))


def xmp_text(value):
    info = PngImagePlugin.PngInfo()
    info.add_text("xmp", value)
    return info


def logo(url=None, position="all_corners"):
    return {"data_url": data_url() if url is None else url, "position": position}


class DecodeBrandLogoTests(unittest.TestCase):
    def test_no_logo(self):
        for raw in (None, logo(position="none"), logo(url=""), {"position": "all_corners"}):
            with self.subTest(raw=str(raw)[:60]):
                self.assertIsNone(web_app._decode_brand_logo(raw))

    def test_png_is_reencoded_without_metadata(self):
        info = PngImagePlugin.PngInfo()
        info.add_text("Comment", "private")
        exif = Image.Exif()
        exif[0x010E] = "private"
        result = web_app._decode_brand_logo(logo(data_url(pnginfo=info, exif=exif.tobytes())))
        self.assertEqual((result["width"], result["height"], result["position"]), (200, 100, "all_corners"))
        self.assertNotIn(b"private", result["png_bytes"])
        image = Image.open(io.BytesIO(result["png_bytes"]))
        self.assertEqual((image.format, image.mode, image.info), ("PNG", "RGBA", {}))
        self.assertTrue(web_app._png_is_complete(result["png_bytes"]))

    def test_jpeg_becomes_clean_png_and_keeps_orientation(self):
        exif = Image.Exif()
        exif[0x0112] = 6          # 90 度回転して表示する指定
        exif[0x010E] = "private"
        result = web_app._decode_brand_logo(logo(data_url((200, 100), "JPEG", exif=exif.tobytes())))
        self.assertEqual((result["width"], result["height"]), (100, 200))
        self.assertNotIn(b"private", result["png_bytes"])
        image = Image.open(io.BytesIO(result["png_bytes"]))
        self.assertEqual((image.format, image.mode), ("PNG", "RGBA"))
        self.assertEqual(dict(image.getexif()), {})

    def test_cmyk_jpeg(self):
        result = web_app._decode_brand_logo(logo(data_url(fmt="JPEG", mode="CMYK", color=(0, 255, 255, 0))))
        self.assertEqual(Image.open(io.BytesIO(result["png_bytes"])).mode, "RGBA")

    def test_oversized_logo_is_resized_keeping_aspect(self):
        for source, expected in (((2000, 1000), (512, 256)), ((3000, 600), (512, 102)),
                                 ((600, 3000), (51, 256)), ((4096, 4096), (256, 256)), ((20, 10), (20, 10))):
            with self.subTest(source=source):
                result = web_app._decode_brand_logo(logo(data_url(source)))
                self.assertEqual((result["width"], result["height"]), expected)

    def test_transparency_is_kept(self):
        result = web_app._decode_brand_logo(logo(data_url(color=(10, 20, 30, 0))))
        self.assertEqual(Image.open(io.BytesIO(result["png_bytes"])).getpixel((0, 0))[3], 0)

    def test_invalid_input(self):
        png = base64.b64decode(data_url().split(",", 1)[1])
        jpeg_url = data_url(fmt="JPEG")
        jpeg = base64.b64decode(jpeg_url.split(",", 1)[1])
        cases = {
            "not dict": "x",
            "list": [1],
            "no position": {"data_url": data_url()},
            "bad position": logo(position="left"),
            "position type": logo(position=["all_corners"]),
            "url type": {"data_url": 1, "position": "all_corners"},
            "svg": logo("data:image/svg+xml;base64," + base64.b64encode(b"<svg/>").decode()),
            "gif": logo(data_url(fmt="GIF", mode="P", color=(1,))),
            "bad base64": logo("data:image/png;base64,@@@@"),
            "non ascii": logo("data:image/png;base64,あ"),
            "empty payload": logo("data:image/png;base64,"),
            "garbage": logo(url_of(b"not an image")),
            "truncated png": logo(url_of(png[:-20])),
            "png without IEND": logo(url_of(png[:-12])),
            "trailing data": logo(url_of(png + b"xx")),
            "truncated jpeg": logo(url_of(jpeg[:len(jpeg) // 2], "image/jpeg")),
            "jpeg declared png": logo(url_of(jpeg, "image/png")),
            "png declared jpeg": logo(url_of(png, "image/jpeg")),
            "too wide": logo(data_url((4097, 2))),
            "too tall": logo(data_url((2, 4097))),
            "too many bytes": logo(url_of(b"\x00" * (web_app.MAX_LOGO_BYTES + 1))),
            "corrupt exif": logo(data_url(exif=b"II*\x00")),
            "corrupt exif big endian": logo(data_url(exif=b"MM\x00*")),
            "non-xml xmp text": logo(data_url(pnginfo=xmp_text("abc"))),
        }
        for name, raw in cases.items():
            with self.subTest(name):
                with self.assertRaises(ValueError) as caught:
                    web_app._decode_brand_logo(raw)
                self.assertRegex(str(caught.exception), "[ぁ-んァ-ヶ一-龥]")


class GenerateWithLogoTests(unittest.TestCase):
    def setUp(self):
        self.client = web_app.app.test_client()

    def post(self, brand_logo=None, template_id="01_minimal_white", **extra):
        body = {"template_id": template_id, "content": copy.deepcopy(SAMPLE), **extra}
        if brand_logo is not None:
            body["brand_logo"] = brand_logo
        return self.client.post("/api/generate", json=body)

    def deck(self, response):
        self.assertEqual(response.status_code, 200, response.data[:300])
        return Presentation(io.BytesIO(response.data))

    def logos(self, deck):
        return [[s for s in slide.shapes if s.name == "deco:logo"] for slide in deck.slides]

    def test_all_corners_embeds_on_every_slide(self):
        deck = self.deck(self.post(logo()))
        found = self.logos(deck)
        self.assertEqual([len(f) for f in found], [1] * 10)
        cover, page = found[0][0], found[1][0]
        # 2:1 のロゴは高さで決まる: 表紙 90×45pt、以降 60×30pt
        self.assertEqual((cover.left, cover.top, cover.width, cover.height), (Pt(830), Pt(28), Pt(90), Pt(45)))
        self.assertEqual((page.left, page.top, page.width, page.height), (Pt(868), Pt(498), Pt(60), Pt(30)))
        self.assertEqual({f[0].image.sha1 for f in found}, {cover.image.sha1})
        for slide in deck.slides:      # 本文より手前に置く
            self.assertEqual(list(slide.shapes)[-1].name, "deco:logo")

    def test_cover_only(self):
        self.assertEqual([len(f) for f in self.logos(self.deck(self.post(logo(position="cover_top_right"))))],
                         [1] + [0] * 9)

    def test_none_embeds_nothing(self):
        self.assertEqual(sum(map(len, self.logos(self.deck(self.post(logo(position="none")))))), 0)

    def test_omitted_logo_is_unchanged(self):
        plain = self.deck(self.post())
        self.assertEqual(sum(map(len, self.logos(plain))), 0)
        with_null = self.deck(self.client.post("/api/generate", json={
            "template_id": "01_minimal_white", "content": copy.deepcopy(SAMPLE), "brand_logo": None}))
        names = lambda deck: [[s.name for s in slide.shapes] for slide in deck.slides]
        self.assertEqual(names(plain), names(with_null))
        with_logo = self.deck(self.post(logo()))
        self.assertEqual(names(plain), [n[:-1] for n in names(with_logo)])

    def test_jpeg_is_embedded_as_clean_png(self):
        exif = Image.Exif()
        exif[0x010E] = "private"
        picture = self.logos(self.deck(self.post(logo(data_url(fmt="JPEG", exif=exif.tobytes())))))[0][0]
        self.assertEqual(picture.image.content_type, "image/png")
        self.assertNotIn(b"private", picture.image.blob)

    def test_with_3d_template_and_animation(self):
        content = copy.deepcopy(SAMPLE)
        content["design"] = {"animation": "standard"}
        response = self.client.post("/api/generate", json={
            "template_id": "16_isometric_studio", "content": content, "brand_logo": logo()})
        self.assertEqual([len(f) for f in self.logos(self.deck(response))], [1] * 10)

    def test_largest_client_payload_fits_body_limit(self):
        import os
        buf = io.BytesIO()
        Image.frombytes("RGBA", (256, 256), os.urandom(256 * 256 * 4)).save(buf, format="PNG")
        url = url_of(buf.getvalue())
        self.assertLess(len(url), 360 * 1024)
        self.assertEqual(self.post(logo(url)).status_code, 200)

    def test_invalid_logo_is_400(self):
        for name, raw in (("corrupt", logo(url_of(b"broken"))), ("position", logo(position="top")),
                          ("corrupt exif", logo(data_url(exif=b"II*\x00"))),
                          ("type", "logo"), ("mime", logo("data:text/plain;base64,AAAA"))):
            with self.subTest(name):
                response = self.post(raw)
                self.assertEqual(response.status_code, 400)
                body = response.get_json()
                self.assertRegex(body["error"], "ロゴ")
                self.assertEqual(body["details"][0]["path"], "brand_logo")


if __name__ == "__main__":
    unittest.main()
