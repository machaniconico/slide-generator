"""受け入れテスト共通ヘルパ(実装の詳細には依存しない。SPEC の観測可能な振る舞いだけを扱う)。"""
import contextlib
import copy
import hashlib
import io
import json
import math
import os
import re
import subprocess
import sys
import tempfile
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

PY = sys.executable
GOLDEN = os.path.join(HERE, "golden", "baseline_parts.json")
XSD_DIR = os.path.join(HERE, "schemas", "ecma376-transitional")
NOARG = object()

BODY_ROLES = {"subtitle", "detail", "body", "card_desc", "stat_label", "timeline_desc"}
DENSITY_MULT = {"relaxed": (1.12, 1.06), "compact": (0.88, 0.94)}  # (BODY, other)
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"


def theme_ids():
    import build_templates
    return [t["id"] for t in build_templates.THEMES]


def theme_of(tid):
    import build_templates
    return next(t for t in build_templates.THEMES if t["id"] == tid)


def tpath(tid):
    return os.path.join(ROOT, "templates", tid + ".pptx")


def sample():
    import build_templates
    return copy.deepcopy(build_templates.SAMPLE)


def slide_kinds():
    import build_templates
    return list(build_templates.SLIDE_KINDS)


def H(x):
    return math.floor(2 * x + 0.5) / 2


# ---------- 色 ----------
def rgb(v):
    if isinstance(v, str):
        s = v.lstrip("#")
        assert re.fullmatch(r"[0-9A-Fa-f]{6}", s), v
        return tuple(int(s[i:i + 2], 16) for i in (0, 2, 4))
    return tuple(int(x) for x in v)


def hexs(v):
    return "#%02X%02X%02X" % rgb(v)


def lum(c):
    def ch(x):
        x /= 255.0
        return x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4
    r, g, b = rgb(c)
    return 0.2126 * ch(r) + 0.7152 * ch(g) + 0.0722 * ch(b)


def contrast(a, b):
    la, lb = lum(a), lum(b)
    hi, lo = max(la, lb), min(la, lb)
    return (hi + 0.05) / (lo + 0.05)


# ---------- 生成 ----------
def gen(tid_or_path, content=None, design=NOARG, **kw):
    """generate_presentation を呼び PPTX バイト列を返す。design 省略時は引数自体を渡さない。"""
    import generate_from_template as gft
    path = tid_or_path if os.path.isabs(tid_or_path) else tpath(tid_or_path)
    content = copy.deepcopy(content if content is not None else sample())
    extra = {} if design is NOARG else {"design": design}
    with tempfile.TemporaryDirectory() as td:
        out = os.path.join(td, "o.pptx")
        with contextlib.redirect_stdout(io.StringIO()):
            gft.generate_presentation(path, content, out, **extra, **kw)
        with open(out, "rb") as f:
            return f.read()


def parts(data):
    if isinstance(data, str):
        with open(data, "rb") as f:
            data = f.read()
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        return {n: hashlib.sha256(z.read(n)).hexdigest() for n in z.namelist() if not n.endswith("/")}


def prs_of(data):
    from pptx import Presentation
    return Presentation(io.BytesIO(data) if isinstance(data, (bytes, bytearray)) else data)


def prs_bytes(prs):
    b = io.BytesIO()
    prs.save(b)
    return b.getvalue()


def iter_shapes(shapes):
    for sh in shapes:
        yield sh
        if sh.shape_type == 6:
            yield from iter_shapes(sh.shapes)


def sg_shapes(prs):
    out = {}
    for si, slide in enumerate(prs.slides):
        for sh in iter_shapes(slide.shapes):
            if sh.name.startswith("sg:"):
                out[(si, sh.name)] = sh
    return out


def first_size(sh):
    for p in sh.text_frame.paragraphs:
        for r in p.runs:
            return r.font.size.pt if r.font.size is not None else None
    return None


def sg_sizes(prs):
    return {k: first_size(v) for k, v in sg_shapes(prs).items()}


def role_of(name):
    return name.split("|", 1)[1]


def binding_of(name):
    return name[3:].split("|", 1)[0]


def max_content():
    c = sample()
    a = lambda n: "あ" * n
    c["title_top"], c["title_mid"], c["title_bottom"] = a(6), a(8), a(8)
    c["subtitle"], c["closing_quote"] = a(30), a(30)
    for sec in c["sections"]:
        sec["name"] = a(10)
    ov = c["sections"][0]["slides"][0]
    ov.update(title_top=a(4), title_bottom=a(8), subtitle=a(15), detail=a(50), body=a(40))
    cs = c["sections"][1]["slides"][0]
    cs.update(title=a(15), body=a(40), cards=[[a(60), a(60)] for _ in range(4)])
    c["sections"][1]["slides"][1]["stats"] = [[a(60), a(60)] for _ in range(3)]
    tl = c["sections"][2]["slides"][0]
    tl.update(title=a(15), body=a(40), timeline=[[a(60), a(60), a(60)] for _ in range(3)])
    return c


# ---------- XSD ----------
_XSD = []


def xsd():
    if not _XSD:
        from lxml import etree
        p = os.path.join(XSD_DIR, "pml.xsd")
        if not os.path.isfile(p):
            raise AssertionError("pml.xsd が見つかりません: " + p)
        _XSD.append(etree.XMLSchema(etree.parse(p)))
    return _XSD[0]


MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"


def xsd_errors(slide):
    from lxml import etree
    el = etree.fromstring(etree.tostring(slide._element))
    el.attrib.pop("{%s}Ignorable" % MC_NS, None)  # §9 B: mc:Ignorable を除いて検査
    s = xsd()
    return None if s.validate(el) else str(s.error_log.last_error)


def lname(el):
    return el.tag.split("}")[1] if "}" in el.tag else el.tag


def child_order(slide):
    return [lname(c) for c in slide._element]


def pq(tag):
    return "{%s}%s" % (P_NS, tag)


# ---------- アニメーション期待値(SPEC §1 動き) ----------
def expected_groups(si, slide):
    """SPEC のグループ規則を test 側で再導出。grpSp 内は除外。戻り値は shape_id 集合のリスト。"""
    kind = slide_kinds()[si]
    buckets = {}
    for sh in slide.shapes:  # トップレベルのみ
        if not sh.name.startswith("sg:"):
            continue
        path = binding_of(sh.name)
        key = None
        if kind == "agenda":
            m = re.fullmatch(r"sections\.(\d+)\.(number|name)", path)
            key = int(m.group(1)) if m else None
        elif kind == "overview":
            if path.endswith(".detail"):
                key = 0
            elif path.endswith(".body"):
                key = 1
        elif kind in ("cards", "stats", "timeline"):
            m = re.search(r"\.%s\.(\d+)\.\d+$" % kind, path)
            key = int(m.group(1)) if m else None
        if key is not None:
            buckets.setdefault(key, []).append(sh.shape_id)
    if kind == "agenda":  # §9 D: 目次の静的説明 deco:agsubK もグループ K
        for sh in slide.shapes:
            m = re.fullmatch(r"deco:agsub(\d+)", sh.name)
            if m:
                buckets.setdefault(int(m.group(1)), []).append(sh.shape_id)
    return [sorted(buckets[k]) for k in sorted(buckets)]


def anim_for_binding(kind, path):
    """scene の anim(グループ番号か None)の期待値。"""
    if kind == "agenda":
        m = re.fullmatch(r"sections\.(\d+)\.(number|name)", path)
        return int(m.group(1)) if m else None
    if kind == "overview":
        return 0 if path.endswith(".detail") else 1 if path.endswith(".body") else None
    if kind in ("cards", "stats", "timeline"):
        m = re.search(r"\.%s\.(\d+)\.\d+$" % kind, path)
        return int(m.group(1)) if m else None
    return None


def effects(slide):
    """timing 内の登場効果(presetID 付き cTn)を文書順で返す。"""
    t = slide._element.find(pq("timing"))
    if t is None:
        return []
    return list(t.iter(pq("cTn")))


def ctn_spid(c):
    tg = c.find(".//" + pq("spTgt"))
    return int(tg.get("spid")) if tg is not None else None


def effect_cTns(slide):
    return [c for c in effects(slide) if c.get("presetID") is not None]


def run_cli(*args, cwd=None, env=None):
    full = dict(os.environ)
    full.update(env or {})
    return subprocess.run([PY, os.path.join(ROOT, "generate_from_json.py"), *args],
                          capture_output=True, text=True, encoding="utf-8",
                          cwd=cwd, env=full, timeout=180)


def wrapper_ctn(effect):
    """効果 cTn → 包み cTn(par の親 childTnLst の親)。"""
    return effect.getparent().getparent().getparent()


def cond_delay(ctn):
    return ctn.find(pq("stCondLst")).find(pq("cond")).get("delay")


def has_p14(root):
    for el in root.iter():
        if not isinstance(el.tag, str):
            continue
        if el.tag.startswith("{%s}" % P14_NS) or any(k.startswith("{%s}" % P14_NS) for k in el.attrib):
            return True
    return False


def motion_elems(slide):
    """切替・登場に関わる p:sld 直下の要素(AlternateContent / transition / timing)。"""
    return [c for c in slide._element if isinstance(c.tag, str)
            and lname(c) in ("AlternateContent", "transition", "timing")]


def c14n(el):
    from lxml import etree
    return etree.tostring(el, method="c14n", exclusive=True)


ALT_CONTENT_XML = (
    '<mc:AlternateContent xmlns:mc="%s" xmlns:p="%s" xmlns:p14="%s">'
    '<mc:Choice Requires="p14"><p:transition spd="slow" p14:dur="2000"><p14:prism/></p:transition></mc:Choice>'
    '<mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>'
    % (MC_NS, P_NS, P14_NS))


def write_json(path, obj):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False)


def prs_file(path_or_tid):
    from pptx import Presentation
    p = path_or_tid if os.path.isabs(path_or_tid) else tpath(path_or_tid)
    return Presentation(p)


# ---------- gate.py red 用: AssertionError 以外を「未実装」の失敗に変換する基底クラス ----------
import functools  # noqa: E402
import unittest  # noqa: E402

_SANITIZE = (
    ("ModuleNotFoundError", "モジュール未実装"),
    ("ImportError", "モジュール未実装"),
    ("SyntaxError", "構文異常"),
    ("No module named", "モジュール無し"),
    ("collected 0 items", "収集0件"),
    ("command not found", "コマンド無し"),
)


def _clean(text):
    for a, b in _SANITIZE:
        text = text.replace(a, b)
    return text


def _describe(exc):
    kind = "モジュール未実装" if isinstance(exc, ImportError) else \
        "属性未実装" if isinstance(exc, AttributeError) else \
        "シグネチャ未対応" if isinstance(exc, TypeError) else "例外"
    return _clean("未実装または実行失敗(%s): %s" % (kind, str(exc)[:300]))


def _convert(fn, *args):
    msg = None
    try:
        return fn(*args)
    except AssertionError as e:
        msg = _clean(str(e))
    except Exception as e:  # noqa: BLE001
        msg = _describe(e)
    raise AssertionError(msg) from None


class AccTestCase(unittest.TestCase):
    def __init_subclass__(cls, **kw):
        super().__init_subclass__(**kw)
        for name, fn in list(vars(cls).items()):
            if name.startswith("test_") and callable(fn):
                def make(f):
                    @functools.wraps(f)
                    def wrapper(self):
                        return _convert(f, self)
                    return wrapper
                setattr(cls, name, make(fn))

    def subTest(self, msg=unittest.case._subtest_msg_sentinel, **params):
        inner = super().subTest(msg, **params)
        import contextlib

        @contextlib.contextmanager
        def cm():
            with inner:
                msg2 = None
                try:
                    yield
                except AssertionError as e:
                    msg2 = _clean(str(e))
                except Exception as e:  # noqa: BLE001
                    msg2 = _describe(e)
                if msg2 is not None:
                    raise AssertionError(msg2) from None
        return cm()


def xsd_errors_flat(slide):
    """mc:AlternateContent を Fallback の子で置き換えた複製を XSD 検査する(分岐内容の適合確認用)。"""
    from lxml import etree
    el = etree.fromstring(etree.tostring(slide._element))
    el.attrib.pop("{%s}Ignorable" % MC_NS, None)
    for ac in list(el.iter("{%s}AlternateContent" % MC_NS)):
        parent = ac.getparent()
        pos = parent.index(ac)
        fb = ac.find("{%s}Fallback" % MC_NS)
        parent.remove(ac)
        for k, child in enumerate(list(fb) if fb is not None else []):
            parent.insert(pos + k, child)
    s = xsd()
    return None if s.validate(el) else str(s.error_log.last_error)
