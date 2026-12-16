"""Procedural scenery for the 3D collection. World Y is up, camera Z is near.

Coordinates on the film plane are 120 pixels per inch. Geometry is rasterized
at double resolution. Only the final lossless PNGs are retained between decks.
"""
import re
import unicodedata
from functools import lru_cache
from io import BytesIO
from math import cos, sin, pi, sqrt, hypot, isfinite, floor, log10
from random import Random

from PIL import Image, ImageDraw, ImageFilter

W, H = 1600, 900
S = 2
WHITE = (255, 255, 255)
BLACK = (0, 0, 0)
CENTERS = (318, 798, 1278)
# Preserve the original finish of the bundled sample (120%, 3倍, 85%).
SAMPLE_RATIOS = (1., .6, .85)


def parse_kpi_ratios(stats_items):
    """Normalize three [value, label] pairs, keeping unlike units independent.

    Percentages use a 100% scale. Other units share a 5, 10, 50, 100, ...
    scale within each group. Missing data gets a neutral half gauge.
    """
    values = []
    scales = {"%": 100.0}
    for item in (stats_items or [])[:3]:
        raw = item[0] if isinstance(item, (list, tuple)) and item else item
        text = unicodedata.normalize("NFKC", str(raw)).replace(",", "").replace("−", "-")
        match = re.search(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?", text)
        if not match or not isfinite(value := float(match[0])):
            values.append(None)
            continue
        unit = text[match.end():].strip().lower()
        if unit.startswith("%"):
            unit = "%"
        elif unit.startswith("倍") or re.match(r"[x×](?:$|[^a-z0-9])", unit):
            unit = "x"
        if unit != "%":
            scale = 5.0
            if value > 0:
                exp = max(0, floor(log10(value)))
                # Keep powers of ten at the top of their scale.
                while exp > 0 and value <= 10.0 ** exp:
                    exp -= 1
                while exp < 308 and value > 10.0 ** (exp + 1):
                    exp += 1
                scale = float(f"5e{exp}")
                if value > scale and exp < 308:
                    scale = 10.0 ** (exp + 1)
            if not isfinite(scale) or value > scale:
                scale = value
            scales[unit] = max(scales.get(unit, 0), scale)
        values.append((value, unit))

    ratios = [0.5, 0.5, 0.5]
    for i, entry in enumerate(values):
        if entry is not None:
            value, unit = entry
            ratio = value / scales[unit]
            if unit != "%":
                # Float division can leave a decimal ratio one ULP off.
                ratio = round(ratio, 15)
            ratios[i] = max(0.15, min(1.0, ratio))
    return tuple(ratios)


def mix(a, b, t):
    return tuple(round(x + (y - x) * t) for x, y in zip(a, b))


def dot(a, b):
    return sum(x * y for x, y in zip(a, b))


def unit(v):
    length = sqrt(dot(v, v))
    if not length:
        return (0.0, 0.0, 0.0)
    return tuple(x / length for x in v)


def pixels(points):
    return [(round(x * S), round(y * S)) for x, y in points]


def gradient(size, *colors):
    ramp = Image.new("RGB", (1, len(colors)))
    ramp.putdata(colors)
    return ramp.resize(size, Image.Resampling.BICUBIC)


@lru_cache(maxsize=32)
def falloff(strength):
    mask = Image.radial_gradient("L")
    return mask.point([round(strength * max(0, 1 - (i / 180) ** 2) ** 3) for i in range(256)])


class Camera:
    def __init__(self, x, y, scale=1, yaw=pi/4, pitch=0.61548, focal=None):
        c, s, u, v = cos(yaw), sin(yaw), cos(pitch), sin(pitch)
        self.matrix = ((c, 0, -s), (s*v, -u, c*v), (s*u, v, c*u))
        self.x, self.y, self.scale, self.focal = x, y, scale, focal

    def project(self, p):
        x, y, z = (dot(row, p) for row in self.matrix)
        k = self.scale
        if self.focal:
            k *= self.focal / (self.focal - z)
        return self.x + k*x, self.y + k*y, z


class Scene:
    def __init__(self, theme_id, index, bg, accent, secondary, ink):
        self.style = int(theme_id[:2]) if theme_id[:2].isdecimal() else 0
        self.rng = Random(theme_id + "/" + str(index))
        self.index = index
        self.bg, self.a, self.b, self.ink = bg, accent, secondary, ink
        self.image = gradient((W*S, H*S), bg, mix(bg, secondary, .12), bg)
        self.draw = ImageDraw.Draw(self.image, "RGBA")
        self.faces = []

    def line(self, points, color, width=1, alpha=255):
        self.draw.line(pixels(points), color + (alpha,), max(1, round(S*width)), joint="curve")

    def glow(self, x, y, rx, ry, color, alpha):
        size = (round(2*S*rx), round(2*S*ry))
        mask = falloff(alpha).resize(size, Image.Resampling.BILINEAR)
        self.image.paste(color, (round(S*(x-rx)), round(S*(y-ry)),
                                 round(S*(x-rx))+size[0], round(S*(y-ry))+size[1]), mask)

    def node(self, x, y, r, color):
        self.glow(x, y, r*6, r*6, color, 150)
        self.draw.ellipse(pixels([(x-r, y-r), (x+r, y+r)]), color, WHITE, S)
        self.glow(x-r*.25, y-r*.35, r, r, WHITE, 230)

    def face(self, cam, vertices, color, alpha, edge, wire=False):
        # Camera-space normal and centroid for flat-shaded convex facets.
        pts = [cam.project(p) for p in vertices]
        p, q, r = pts[:3]
        a, b, c = (i-j for i, j in zip(q, p))
        d, e, f = (i-j for i, j in zip(r, p))
        normal = unit((b*f-c*e, c*d-a*f, a*e-b*d))
        if normal[2] < 0:
            normal = tuple(-i for i in normal)
        light = unit((-.48, -.78, .56))
        lambert = max(0, dot(normal, light))
        specular = max(0, 2*lambert*normal[2] - light[2]) ** 16
        lit = mix(mix(BLACK, color, .49 + .51*lambert), WHITE, .65*specular)
        depth = sum(pt[2] for pt in pts)/len(pts)
        self.faces.append((depth, [pt[:2] for pt in pts], lit, alpha, edge, wire))

    def box(self, cam, center, dims, color, alpha=255, wire=False):
        x, y, z = center
        w, h, d = (i/2 for i in dims)
        vertices = [(x+i*w, y+j*h, z+k*d)
                    for j in (-1, 1) for i, k in ((-1,-1), (1,-1), (1,1), (-1,1))]
        for ids in ((0,1,2,3), (0,1,5,4), (3,0,4,7), (1,2,6,5), (2,3,7,6), (4,5,6,7)):
            edge = self.a if wire else mix(color, WHITE, .47)
            self.face(cam, [vertices[i] for i in ids], color, alpha, edge, wire)

    def flush(self):
        for depth, pts, color, alpha, edge, wire in sorted(self.faces, key=lambda face: face[0]):
            fog = min(.65, max(0, -depth/800))
            self.draw.polygon(pixels(pts), mix(color, self.bg, fog) + (alpha,))
            self.line(pts + pts[:1], mix(edge, self.bg, fog), 1.3, 175 if wire else 215)
            if wire:
                p, q, r, s = pts
                for i in range(1, 9):
                    self.line([mix(p, q, i/9), mix(s, r, i/9)], edge, .65, 83)
        self.faces.clear()

    def environment(self):
        a, b = self.a, self.b
        self.glow(1250, 366, 760, 680, b, 115)
        self.glow(1050, 610, 600, 450, a, 76)
        if self.style in (16, 19):
            for i in range(-30, 51):
                for slope in ((-.57735, .57735) if self.style == 16 else (0,)):
                    self.line([(0, i*48), (W, i*48+W*slope)], a, .8, 35 if i%5 else 65)
                if self.style == 19:
                    self.line([(i*48, 0), (i*48, H)], a, .8, 34 if i%5 else 60)
            for x in range(96, W, 240):
                for y in range(96, H, 240):
                    self.line([(x-5,y), (x+5,y)], a, 1, 155)
                    self.line([(x,y-5), (x,y+5)], a, 1, 155)
        elif self.style == 20:
            for _ in range(12500):
                x, y = self.rng.randrange(W), self.rng.randrange(H)
                self.line([(x,y), (x+self.rng.uniform(-13,13), y+self.rng.uniform(-5,5))],
                          self.ink, .5, self.rng.randint(5, 33))
        else:
            for _ in range(530):
                x, y = self.rng.randrange(W), self.rng.randrange(H)
                self.line([(x,y), (x+1,y)], WHITE, self.rng.choice((.5,1,2)), 126)

    def terrain(self):
        cam = Camera(1200, 490, yaw=0, pitch=.25, focal=1120)
        previous = None
        for j in range(52):
            z = -900 + 28*j
            row = []
            for i in range(71):
                x = (i-35)*30
                height = 79*sin(x/119+z/170) + 47*cos(z/88-x/220) - 97
                row.append(cam.project((x, height, z))[:2])
            color = mix(self.b, self.a, j/52)
            opacity = 24+3*j
            self.line(row, color, 1.1, opacity)
            if previous:
                for i, pt in enumerate(row):
                    self.line([pt, previous[i]], color, .75, opacity)
                    if (i*41+j*73) % 173 == 0 and 0 < pt[0] < W and 0 < pt[1] < H:
                        self.node(*pt, 3, color)
            previous = row

    def prism(self, x, y, size):
        cam = Camera(x, y, size, yaw=.24 + self.index*.15, pitch=.18, focal=1200)
        belt = [(202*cos(i*pi/3), 0, 202*sin(i*pi/3)) for i in range(6)]
        for i, pt in enumerate(belt):
            for sign in (-1, 1):
                tint = mix(self.a, self.b, (1+cos(i*pi/3+sign*.68))/2)
                self.face(cam, [pt, belt[(i+1)%6], (0, 284*sign, 0)], tint, 147, mix(tint, WHITE, .52))
        self.flush()
        for pt in belt + [(0,284,0), (0,-284,0)]:
            u, v, _ = cam.project(pt)
            self.node(u, v, 6*size, self.a if u < x else self.b)

    def studio(self, x, y, scale):
        cam = Camera(x, y, scale)
        for i, (offset, width, height, color) in enumerate([
                (-163, 353, 53, WHITE), (-92, 321, 53, self.a),
                (-24, 298, 46, WHITE), (79, 241, 106, self.b),
                (176, 202, 35, WHITE), (261, 126, 77, self.a)]):
            cy = y-scale*offset*.816
            self.glow(x, cy+scale*(height*.5+52), width*scale*1.28, scale*114, (14,40,74), 132)
            self.box(cam, (0, offset, 0), (width, height, width), color, 156 if i==3 else 248)
            self.flush()
        for p in ((-215, 108, 74), (215, 173, -68), (190, -44, -175)):
            self.box(cam, p, (56,56,56), self.b, 182)
        self.flush()

    def blueprint(self, x, y, scale):
        cam = Camera(x, y, scale, yaw=.64, pitch=.37, focal=1160)
        for level in range(10):
            height = -218 + level*48
            width = 360 if level < 3 else 220 if level < 8 else 154
            self.box(cam, (0,height,0), (width,7,width*.88), self.b, 25, True)
        for i in (-1,1):
            for j in (-1,1):
                self.box(cam, (i*68,-5,j*61), (8,446,8), self.a, 58, True)
        self.flush()
        for sign in (-1,1):
            u = x+sign*256*scale
            self.line([(u,y-293*scale),(u,y+293*scale)], self.ink, 1, 185)
            for i in range(-36,37):
                self.line([(u,y+i*8*scale), (u+(13 if i%6==0 else 5),y+i*8*scale)], self.a)
            t = y-sign*185*scale
            self.line([(x,t), (x+sign*135*scale,t), (u,t-sign*90*scale),
                       (u+sign*65*scale,t-sign*90*scale)], self.ink)
            self.node(x,t,4,self.a)

    def aurora(self):
        # Ruled surface, with the emitting edge carried by the wave crest.
        for k in range(3):
            for i in range(225):
                t = i/224
                points = []
                for u in range(0,W+16,16):
                    v = 355 + 203*sin(u/214 + .85*k + t*.94) + 82*cos(u/122-t*2)
                    points.append((u, v + k*115 - t*340))
                self.line(points, mix(self.a, self.b, (t+.36*k)%1), 4, round(95*(1-t)**3))

    def glass(self, x, y, scale):
        for i in range(3):
            w, h = round(341*S*scale), round(383*S*scale)
            left, top = round(S*(x+(i-1)*89*scale)-w/2), round(S*(y+i*63*scale)-h/2)
            mask = Image.new("L", (w,h))
            path = [(0,h*.26),(w-1,0),(w-1,h*.74),(0,h-1)]
            ImageDraw.Draw(mask).polygon(path, 255)
            pad = 38*S
            shadow = Image.new("L", (w+2*pad, h+2*pad))
            shadow.paste(152, (pad,pad,pad+w,pad+h), mask)
            sx, sy = left-pad+13*S, top-pad+17*S
            self.image.paste((4,5,30), (sx,sy,sx+shadow.width,sy+shadow.height),
                             shadow.filter(ImageFilter.GaussianBlur(12*S)))
            patch = self.image.crop((left,top,left+w,top+h)).filter(ImageFilter.GaussianBlur(14*S))
            tint = gradient((w,h), WHITE, self.b, self.bg, self.a)
            self.image.paste(Image.blend(patch, tint, .35), (left,top), mask)
            rim = [((left+u)/S,(top+v)/S) for u,v in path+path[:1]]
            self.line([(u+4,v+5) for u,v in rim[1:4]], self.a, 2, 201)
            self.line(rim, WHITE, 2, 249)
            self.glow(*rim[1], 49, 49, WHITE, 204)
            self.glow(left/S, (top+h*.26)/S, 78, 78, WHITE, 165)

    def vein(self, p, q, width, level=0, inlay=None):
        distance = hypot(q[0]-p[0], q[1]-p[1])
        if distance < 10:
            color = mix(self.b, self.a, self.rng.random())
            if inlay is not None:
                self.line([(u+width*.19,v+width*.31) for u,v in (p,q)],
                          BLACK, width*1.65, 187)
                inlay.append((p, q, width, mix(color, self.a, .45)))
                return
            self.line([p,q], color, width)
            self.line([(u,v-width*.25) for u,v in (p,q)], mix(color, WHITE, .72), width*.3)
            return
        mid = tuple((i+j)/2+self.rng.uniform(-.17,.17)*distance for i,j in zip(p,q))
        if level < 3 and distance > 48 and self.rng.random() < .48:
            tip = (mid[0]+(p[1]-q[1])*.58, mid[1]+(q[0]-p[0])*.58)
            self.vein(mid, tip, width*.42, level+1, inlay)
        self.vein(p, mid, width, level, inlay)
        self.vein(mid, q, width*.98, level, inlay)

    def kintsugi(self, x, y, scale):
        cam = Camera(x,y,scale, yaw=.61, pitch=.34, focal=1600)
        for i in range(4):
            width = 354-20*i
            self.box(cam, (0, -219+i*54, 0), (width, 35, width), (63,61,58))
            self.box(cam, (0, -200+i*54, 0), (width, 3, width), self.a)
            self.flush()
        radius = 181*scale
        cy = y - 151*scale
        self.glow(x, cy, radius*1.8, radius*1.8, self.a, 146)
        self.glow(x, y+28*scale, 196*scale, 45*scale, BLACK, 202)
        self.glow(x, y+31*scale, 104*scale, 14*scale, BLACK, 255)
        under = self.image.copy()
        bounds = pixels([(x-radius,cy-radius),(x+radius,cy+radius)])
        self.draw.ellipse(bounds, (14,14,17))
        self.glow(x-radius*.48, cy-radius*.63, radius*1.56, radius*1.56, (126,121,109), 230)
        # Cut all grooves before filling them so adjacent shadows cannot
        # interrupt the gold at segment joints.
        inlay = []
        for a in (.5, 2.3, 4.65):
            self.vein((x,cy), (x+radius*1.2*cos(a), cy+radius*1.2*sin(a)), 6*scale, inlay=inlay)
        for p, q, width, color in inlay:
            self.line([p,q], color, width)
            r = width/2
            self.draw.ellipse(pixels([(p[0]-r,p[1]-r),(p[0]+r,p[1]+r)]), color)
        for p, q, width, color in inlay:
            self.line([(u-width*.22,v-width*.26) for u,v in (p,q)],
                      mix(color, WHITE, .79), width*.24)
        mask = Image.new("L", self.image.size, 255)
        ImageDraw.Draw(mask).ellipse(bounds, 0)
        self.image.paste(under, mask=mask)
        self.draw.arc(bounds, 163, 306, self.a, S*2)

    def caustic(self, x, y, scale):
        # Project a split spectrum onto the mesh just below the lower tip.
        y += 305*scale
        self.glow(x, y, 287*scale, 83*scale, self.b, 119)
        self.glow(x, y, 165*scale, 39*scale, self.a, 183)
        for i in range(3):
            angle = i*2*pi/3
            points = [(x+scale*155*cos(t), y+scale*(19*sin(t)+6*sin(3*t)))
                      for t in (angle+j*pi/72 for j in range(49))]
            self.line(points, mix(self.a, self.b, i/2), 1.5, 163)
        self.glow(x, y, 79*scale, 9*scale, WHITE, 225)

    def glass_arcs(self, x, y, scale):
        self.glow(x, y, 330*scale, 310*scale, self.b, 145)
        self.glow(x-53*scale, y+46*scale, 230*scale, 230*scale, self.a, 110)
        # Tilted, tapered glass crescents with a polished outer lip.
        for i in range(3):
            angle = self.index*.32 + i*2*pi/3
            def point(t, radius):
                u, v = radius*cos(t), radius*.70*sin(t)
                return (x+scale*(u*cos(angle)-v*sin(angle)),
                        y+scale*(u*sin(angle)+v*cos(angle)))

            outer, inner = [], []
            for j in range(121):
                f = j/120
                t = -1.98 + f*3.21
                radius = 155+104*f
                outer.append(point(t, radius))
                inner.append(point(t, radius-82*sin(pi*f)**1.4))
                if j:
                    tint = mix(self.b, self.a, f)
                    tint = mix(tint, WHITE, .6*abs(cos(5*f))**12)
                    self.draw.polygon(pixels(outer[-2:]+inner[-2:][::-1]), tint+(155,))
            self.line(inner, self.a, 1.5, 210)
            self.line(outer, WHITE, 2, 242)
            self.glow(*outer[80], 46*scale, 46*scale, WHITE, 176)
            shard = [point(-.88, 257), point(-.58, 306), point(-.41, 235)]
            self.draw.polygon(pixels(shard), self.a+(90,))
            self.line(shard+shard[:1], WHITE, 1.5, 217)
            self.line([shard[1], point(-.65, 240)], self.b, 2)

    def drafting_reticle(self, x, y):
        for r, start, end in [(102, 0, 360), (114, 198, 337), (114, 18, 157)]:
            self.draw.arc(pixels([(x-r,y-r),(x+r,y+r)]), start, end, self.a, S)
        for i in range(48):
            t = i*pi/24
            r = 124 if i%12 == 0 else 111 if i%3 == 0 else 106
            self.line([(x+d*cos(t), y+d*sin(t)) for d in (94,r)], self.a, 1, 183)
        cam = Camera(x, y, yaw=.63, pitch=.46, focal=490)
        self.box(cam, (0,0,0), (104,104,104), self.b, 28, True)
        self.flush()

    def ripples(self):
        x, y = 1240, 420
        self.glow(x, y, 340, 300, self.b, 134)
        for i in range(26):
            radius = 36 + 4*i + .44*i*i
            cy = y + i*2
            bounds = pixels([(x-radius, cy-radius*.46), (x+radius, cy+radius*.46)])
            self.draw.ellipse(bounds, outline=self.a+(188-5*i,), width=S)
            start = 17*i + self.index*29
            self.draw.arc(bounds, start, start+79, self.a, S*(3 if i%6 == 0 else 1))
        # A brushed, leaf-gold disc suspended above the water.
        self.glow(x, y, 125, 20, self.a, 187)
        for dy in range(-84, 85):
            dx = sqrt(84**2-dy**2)
            tone = .48 + .35*cos(dy/26) + self.rng.uniform(-.12,.12)
            self.line([(x-dx,y-128+dy),(x+dx,y-128+dy)], mix(self.b,self.a,tone), 1)
        self.draw.arc(pixels([(x-84,y-212),(x+84,y-44)]), 113, 315, self.ink, 2*S)

    def portal(self):
        # Nested frames along the optical axis, rotated by chapter.
        cam = Camera(1240, 405, yaw=0, pitch=0, focal=730)
        previous = None
        for i in range(26):
            angle = self.index*.31 + i*.055
            points = [cam.project((240*cos(angle+k*pi/2), 240*sin(angle+k*pi/2),
                                   -1320+i*68))[:2] for k in range(4)]
            tint = mix(self.b, self.a, i/25)
            self.line(points+points[:1], tint, 1+i*.12, 45+i*8)
            if previous:
                for p, q in zip(previous, points):
                    self.line([p,q], self.a, 1.5, 133)
            previous = points
        self.glow(1240,405,204,204,self.a,219)
        if self.style == 16:
            self.studio(1240,405,.32)
        elif self.style == 19:
            self.blueprint(1240,405,.29)
        else:
            self.prism(1240,405,.29)

    def gauges(self, stats_values=None):
        for i, x in enumerate(CENTERS):
            y = 425
            ratio = stats_values[i] if stats_values is not None else None
            stop_angle = 277+i*18 if ratio is None else 127 + 286*ratio
            # Keep the moving highlight outside the 302 x 132 value textbox.
            radius = 177 if ratio is None else 187
            self.glow(x,y,248,248,self.a,25)
            for r, width, start, stop, tint in (
                    (192, 2, 0, 360, self.b), (radius, 9, 127, 413, self.b),
                    (radius, 9, 127, stop_angle, self.a), (207, 1, 235, 339, self.a)):
                self.draw.arc(pixels([(x-r,y-r),(x+r,y+r)]), start, stop, tint, S*width)
            for j in range(120):
                angle = j*pi/60
                point = (x+206*cos(angle), y+206*sin(angle))
                r = 192 if j%5==0 else 200
                self.line([point, (x+r*cos(angle), y+r*sin(angle))], self.a, 1.5, 205)
            angle = stop_angle*pi/180
            self.node(x+(radius-4)*cos(angle),y+(radius-4)*sin(angle), 7 if ratio is None else 4, self.a)
            if ratio is not None:
                self.metric_detail(x, y, ratio, stop_angle, stats_values != SAMPLE_RATIOS)
                continue
            for j in range(5):
                cam = Camera(x+19*(j-2), y+163, pitch=.24)
                h = 14 + ((i*2+j)%5)*9
                self.box(cam, (0,h/2,0), (11,h,11), mix(self.b,self.a,j/4))
                self.flush()

    def metric_detail(self, x, y, ratio, stop_angle, detailed):
        if detailed:
            # Calibrate the active band in 2% steps, with longer marks every 10%.
            for step in range(1, 50):
                angle = (127 + 286 * step / 50) * pi / 180
                inner = 179 if step % 5 == 0 else 183
                tint = WHITE if step / 50 <= ratio else self.ink
                self.line([(x + r*cos(angle), y + r*sin(angle)) for r in (inner, 186)],
                          tint, 1, 185 if step % 5 == 0 else 110)
            # A tapered reflection follows the moving edge of the raised rim.
            for span, width, light in ((14, 1, .35), (7, 2, .65), (3, 2, .95)):
                self.draw.arc(pixels([(x-187, y-187), (x+187, y+187)]),
                              stop_angle-span, stop_angle, mix(self.a, WHITE, light), S*width)

        if self.style in (18, 20):
            # Polished glass lip or stepped gold inlay along the active arc.
            for j in range(4):
                r = 177 - 2*j
                tint = mix(self.a, WHITE, .75) if self.style == 18 else mix(self.a, self.b, j/3)
                self.draw.arc(pixels([(x-r,y-r),(x+r,y+r)]), 127, stop_angle,
                              tint, S if self.style == 20 else S*2)
            return

        for j in range(5):
            u = x + 23*(j-2)
            height = (78 - 12*abs(j-2))*ratio
            cam = Camera(u, y+162, pitch=.36)
            color = mix(self.b, self.a, j/4)
            if self.style == 17:
                self.glow(u, y+162-height/2, 30, height, color, 148)
            wire = self.style == 19
            self.box(cam, (0,height/2,0), (14,height,14), color, 55 if wire else 255, wire)
            self.flush()
            if detailed:
                # Project the bevel and graduations onto the visible bar faces.
                corner = cam.project((7, height, 7))[:2]
                self.line([cam.project((-7, height, 7))[:2], corner,
                           cam.project((7, height*.68, 7))[:2]], WHITE, 1.5, 205)
                for level in range(10, int(height)-3, 10):
                    length = 6 if level % 20 == 0 else 3
                    self.line([cam.project((7, level, z))[:2] for z in (7, 7-length)],
                              WHITE, 1, 160)
            if self.style == 17:
                self.node(*cam.project((0,height,0))[:2], 3, color)

    def timeline(self):
        for j in range(17):
            self.line([(x,342 + (j-8)*sin((x-114)*pi/480)*2.7)
                       for x in range(114,1515,8)], mix(self.a,self.b,j/16), 1.5, 186)
        for x in (114,594,1074):
            for j in range(3):
                u = x+211+j*15
                self.line([(u,330),(u+12,342),(u,354)], self.a, 3, 120+60*j)
            self.glow(x,342,86,86,self.a,180)
            for r in (33,41):
                self.draw.ellipse(pixels([(x-r,342-r),(x+r,342+r)]), outline=self.a, width=S)
            self.prism(x,342,.096)

    def poly(self, points, color, alpha=255):
        self.draw.polygon(pixels(points), color + (alpha,))

    def bauhaus(self, x, y, scale):
        pitch = {2: .23, 4: .68, 7: .34}.get(self.index, .43)
        cam = Camera(x, y, scale, yaw=.46+.04*self.index, pitch=pitch)
        for z in (-205, 0, 205):
            self.line([cam.project((u,-190,z))[:2] for u in (-290,390)], self.ink, 1, 146)
        self.line([(x+195*scale,y+t*scale) for t in (-320,285)], self.ink, 2, 186)
        for i in range(12):
            u = x+(62+i*9)*scale
            self.line([(u,y-231*scale),(u,y-181*scale)], self.ink, 2*scale)
        # Plinth and a hard shadow on the ground plane.
        self.poly([cam.project((u,-190,v))[:2] for u,v in
                   ((-190,164),(190,164),(385,68),(385,-260),(-190,-164))], self.ink, 82)
        self.box(cam, (0,-158,0), (380,64,328), self.ink)
        self.flush()
        self.box(cam, (67,-68,-68), (221,116,155), self.b)
        self.flush()
        # A cylinder with a curved terminator and a lit top cap.
        u,v,_ = cam.project((-87,-126,29))
        h = scale*(180+61*cos(self.index))
        r = 92*scale
        for j in range(181):
            t = j/90-1
            dx = r*t
            dy = r*sin(pitch)*sqrt(max(0,1-t*t))
            tint = mix(self.ink, self.b, .22+.78*cos(1.22*t+.37)**2)
            self.line([(u+dx,v+dy),(u+dx,v+dy-h)], tint, 1+scale)
        self.draw.ellipse(pixels([(u-r,v-h-r*sin(pitch)),(u+r,v-h+r*sin(pitch))]),
                          mix(self.b, WHITE, .43))
        self.glow(u+14*scale,v-h,111*scale,32*scale,BLACK,205)
        cy = v-h-114*scale
        # Nested disks converge toward the light source, staying inside the limb.
        for j in range(181):
            t = j/180
            radius = 114*scale*(1-t)
            cx, top = u-47*scale*t, cy-57*scale*t
            tint = mix(mix(BLACK,self.a,.46+.54*sin(t*pi/2)), WHITE, .36*t**3)
            self.draw.ellipse(pixels([(cx-radius,top-radius),(cx+radius,top+radius)]), tint)
        self.box(cam, (101,-66,98), (119,120,117), mix(self.bg,WHITE,.8))
        self.flush()

    def fintech(self, x, y, scale):
        cam = Camera(x,y,scale,yaw=-.24,pitch=.31,focal=980)
        for i in range(9):
            u = (i-4)*56
            h = 176+31*i+57*sin(i*1.43+self.index)
            color = self.b if i in (2,7) else self.a
            self.box(cam, (u,h/2-180,-78), (36,h,40), color, 148)
            self.flush()
            for k in range(36):
                shine = .85*abs(cos(k*.1+.4))**22
                tint = mix(mix(BLACK,color,.19+.52*k/36),WHITE,shine)
                self.line([cam.project((u+k-18,v,-58))[:2] for v in (-180,h-180)],
                          tint, 1+scale)
            p = cam.project((u,h-180,-58))[:2]
            self.glow(*p,53*scale,21*scale,color,198)
        # Painter's order across a ruled data surface, with a gold leading edge.
        prev = None
        for j in range(54):
            row = []
            z = j*4-34
            for i in range(101):
                u = (i-50)*6
                v = 53*sin(u/64-z/76+self.index*.6)+u*.18-z*.32-75
                row.append(cam.project((u,v,z))[:2])
            if prev:
                self.poly(prev+row[::-1], mix(self.bg,self.a,.19), 220)
                for i in range(0,101,4):
                    self.line([prev[i],row[i]], self.a, .8, 144)
            tint = mix(self.a, WHITE, .83*cos(j/10)**18)
            self.line(row, self.b if j==53 else tint, (3 if j==53 else 1)*scale, 136+2*j)
            prev = row
        for pt in row[10::20]:
            self.node(*pt,4*scale,self.b)

    def monolith(self, x, y, scale):
        cam = Camera(x,y,scale,yaw=.38+.035*self.index,pitch=.26,focal=1500)
        slabs = []
        for i in range(5):
            u = (i-2)*99
            height = 341+148*cos(i*1.08+self.index*.64)
            color = (self.b,self.a,self.bg,self.a,self.b)[i]
            slabs.append((u,height,color))
            shadow = [(u-34,94),(u+34,94),(u+34+height*.71,-156),(u-34,-94)]
            self.poly([cam.project((a,-202,b))[:2] for a,b in shadow], self.ink, 88)
        for u,h,color in slabs:
            self.box(cam, (u,h/2-202,0), (68,h,188), color)
            self.flush()
            # Raking sunlight across the facade, textured with fine stone strata.
            for j in range(int(h)):
                t = j/h
                light = .32+.62*t+self.rng.uniform(-.038,.038)
                tint = mix(self.ink,color,light)
                self.line([cam.project((u+d,j-202,94))[:2] for d in (-34,34)], tint, 1.7*scale)
            cut = min(h-72,145+.26*u)
            face = [(u-34,cut),(u+34,cut+68),(u+34,h),(u-34,h)]
            self.poly([cam.project((a,b-202,94))[:2] for a,b in face], (255,222,171), 93)
            self.line([cam.project((u-34,v-202,94))[:2] for v in (0,h)], WHITE, 1, 200)
        for i in range(5):
            self.box(cam, (0,-206-9*i,122+i*29), (510,9,29), self.bg)
            self.flush()

    def crystal(self, x, y, scale):
        for i in range(18):
            r = (43+10*i+.66*i*i)*scale
            ring = [(x+r*cos(t),y+scale*184+r*(.25*sin(t)+.026*cos(3*t+self.index)))
                    for t in (j*pi/80 for j in range(161))]
            self.line(ring, self.b, 3 if i%4==0 else 1, 190-8*i)
            self.line([(u,v+2) for u,v in ring], WHITE, 1, 186)
        self.glow(x,y+178*scale,246*scale,53*scale,self.a,169)
        clusters = {
            2: ((0,-65,1.15),),
            4: ((-97,-46,.98),(109,18,.78)),
            7: ((-201,102,.31),(197,102,.34),(-116,26,.63),(118,22,.65),(0,-75,1)),
        }
        for dx,dy,size in clusters.get(self.index, ((-156,51,.52),(136,87,.42),(0,-44,1))):
            cam = Camera(x+dx*scale,y+dy*scale,size*scale,
                         yaw=.36*self.index+size,pitch=.16,focal=940)
            belt = [(154*cos(i*pi/4),34*sin(i*pi/2),154*sin(i*pi/4)) for i in range(8)]
            for i,p in enumerate(belt):
                q = belt[(i+1)%8]
                for sign in (-1,1):
                    apex = (sign*36,sign*223,0)
                    mid = (p[0]*.67,sign*115,p[2]*.67)
                    for k,tri in enumerate(((p,q,mid),(q,apex,mid),(mid,apex,p))):
                        tint = mix(self.a,self.b,(1+cos(i*2+k+sign))/2)
                        self.face(cam,tri,mix(tint,WHITE,.56 if k==1 else .1),129,WHITE)
            self.flush()
            self.glow(*cam.project((36,223,0))[:2],55*scale,55*scale,WHITE,235)

    def lattice(self, x, y, scale):
        pitch = {2: .82, 4: .12, 7: 1.38}.get(self.index, .35)
        cam = Camera(x,y+32*scale,scale,yaw=.17*self.index,pitch=pitch,focal=950)
        prev = None
        lights = []
        for j in range(25):
            angle = (j-9)*pi/32
            r = 254*cos(angle) * (1+.22*sin(5*angle) if self.index == 4 else 1)
            row = [cam.project((r*cos(t),260*sin(angle),r*sin(t)))
                   for t in ((i+j*.36)*pi/20 for i in range(40))]
            for i,p in enumerate(row):
                depth = (p[2]+270)/540
                hot = (i+2*j)%13==0
                color = self.a if hot else self.b
                for q in ([row[i-1]] + ([prev[i],prev[i-1]] if prev else [])):
                    self.line([p[:2],q[:2]],color,scale*(.55+1.18*depth),
                              round(17+169*depth**2))
                if hot or (i+j)%7==0:
                    lights.append((depth,p[:2],color,hot))
            prev = row
        for depth,p,color,hot in sorted(lights):
            if depth>.42:
                self.node(*p,scale*(5 if hot else 2)*depth,color)

    def collection_background(self):
        if self.style in (22,25):
            self.glow(1280,420,573,550,self.a,52)
            cam = Camera(1220,642,yaw=.32,pitch=.31,focal=1100)
            for i in range(-20,21):
                for axis in (0,1):
                    grid = [(i*57,0,z) if axis else (z,0,i*57) for z in (-1500,560)]
                    self.line([cam.project(p)[:2] for p in grid],self.b,1,52)
            for _ in range(430):
                u,v = self.rng.randrange(W),self.rng.randrange(H)
                self.line([(u,v),(u+2,v)],self.b,1,133)
        elif self.style == 23:
            for u,width in ((250,340),(688,54),(928,528)):
                self.poly([(u,900),(u+width,900),(u+width+622,0),(u+622,0)],WHITE,103)
            for _ in range(22000):
                u,v = self.rng.randrange(W),self.rng.randrange(H)
                self.line([(u,v),(u+2,v)],self.ink,1,self.rng.randrange(12,48))
        elif self.style == 24:
            self.glow(1350,365,670,535,self.b,97)
            for i in range(22):
                self.line([(u,650+9*i+87*sin(u/170+i*.08)) for u in range(0,W+8,8)],
                          self.a,1,58)
        else:
            for i in range(0,W,80):
                self.line([(i,0),(i,H)],self.ink,1,28)
            for i in range(0,H,80):
                self.line([(0,i),(W,i)],self.ink,1,28)
            for r in (272,278,324):
                self.draw.arc(pixels([(1250-r,416-r),(1250+r,416+r)]),
                              145,328,self.a,2*S)

    def compose(self, kind, stats_values=None):
        motif = {21: self.bauhaus, 22: self.fintech, 23: self.monolith,
                 24: self.crystal, 25: self.lattice}.get(self.style)
        if motif:
            self.collection_background()
        else:
            self.environment()
        if self.style == 17:
            self.terrain()
        elif self.style == 18:
            self.aurora()
        elif self.style == 20:
            if kind != "section":
                self.vein((836,900), (1620,93+self.index*9), 3.5)
        if kind not in ("cover", "overview", "section"):
            # The whole field under KPI labels, card gaps and flow captions
            # shares one exposure. Keep the illuminated instruments above it.
            self.image.paste(self.bg, (0,0,W*S,H*S), Image.new("L", self.image.size, 220))
        if motif and kind in ("cover", "overview", "agenda", "section"):
            if kind == "section":
                # Vary framing as well as geometry across the three chapters.
                for i in range(1, {2: 2, 4: 3, 7: 4}.get(self.index, 2)):
                    self.line([(1010,74+i*9),(1095,74+i*9)], self.a, 3)
                motif(1248,414, .82 + .025*self.index)
            else:
                motif(*{"cover": (1250,436,1.03), "overview": (1297,446,.81),
                        "agenda": (1356,132,.33)}[kind])
        elif kind in ("cover", "overview", "agenda"):
            x, y, scale = {"cover": (1220,466,1.08), "overview": (1300,454,.79),
                           "agenda": (1348,152,.42)}[kind]
            if self.style == 16:
                self.studio(x,y,scale)
            elif self.style == 17:
                if kind != "agenda":
                    self.caustic(x,y,scale)
                self.prism(x,y,scale)
                self.prism(x-246*scale,y-141*scale,.21*scale)
                self.prism(x+233*scale,y+123*scale,.33*scale)
            elif self.style == 18:
                self.glass(x,y-73*scale,scale)
            elif self.style == 19:
                self.blueprint(x,y,scale*.8 if kind == "agenda" else scale)
            else:
                self.kintsugi(x,y+54*scale,scale)
        elif kind == "section":
            if self.style == 18:
                self.glass_arcs(1240, 416, 1.12)
            elif self.style == 20:
                self.ripples()
            else:
                self.portal()
        elif kind == "stats":
            if motif:
                motif(1400,98,.24)
            self.gauges(stats_values)
        elif kind == "timeline":
            self.timeline()
            if motif:
                motif(1400,66,.16)
        elif kind == "cards":
            if motif:
                motif(1400,66,.16)
            for x in (84,810):
                for y in (348,570):
                    self.glow(x+360,y+196,597,29,BLACK,100)
                    self.line([(x+12,y+10),(x+716,y+10),(x+716,y+202),(x+12,y+202)],
                              self.a, 3, 191)
                    self.node(x+716,y+202,3,self.a)
        elif kind == "closing":
            for sign in (-1,1):
                y = 454+sign*312
                self.glow(800,y,310,105,self.a,47)
                for j in range(22):
                    self.line([(800+u,y+sign*(j*3+u*u/1950)) for u in range(-780,781,10)],
                              mix(self.a,self.b,j/22),1,154)
                if motif:
                    if sign < 0:
                        motif(829,154,.34)
                    continue
                if sign > 0 and self.style in (18, 19):
                    continue
                if self.style == 18:
                    self.glass_arcs(800, y, .42)
                elif self.style == 19:
                    self.drafting_reticle(800, y)
                else:
                    self.prism(800,y,.211)
        else:
            raise ValueError(f"Unknown slide kind {kind}")

    def finish(self, kind):
        """Feather into quiet paper around native text. Work after downsampling
        so a bright rim cannot bleed through the text-safe bounds via Lanczos.
        """
        image = self.image.resize((W,H), Image.Resampling.LANCZOS)
        if kind in ("cover", "overview", "section"):
            # A continuous horizontal exposure ramp avoids rectangular haloes.
            boundary = {"cover": 940, "overview": 984, "section": 900}[kind]
            mask = Image.new("L", (W, 1))
            mask.putdata([round(245 - 28*min(1,x/boundary)**2
                                - 217*min(1,max(0,(x-boundary)/140))**2)
                          for x in range(W)])
            image.paste(self.bg,(0,0,W,H),mask.resize((W,H)))
        footer = Image.new("L", (1,H))
        footer.putdata([round(228*min(1,max(0,(y-735)/97))**2) for y in range(H)])
        image.paste(self.bg,(0,0,W,H),footer.resize((W,H)))
        output = BytesIO()
        image.save(output, "PNG", compress_level=4)
        return output.getvalue()


@lru_cache(maxsize=80)
def _render(theme_id, palette, index, kind, stats_values=None):
    scene = Scene(theme_id, index, *palette)
    scene.compose(kind, stats_values)
    return scene.finish(kind)


@lru_cache(maxsize=64)
def _render_stats(theme_id, palette, index, kind, stats_values=None):
    scene = Scene(theme_id, index, *palette)
    scene.compose(kind, stats_values)
    return scene.finish(kind)


def render_slide_art(theme, slide_index, slide_kind, stats_values=None) -> bytes:
    """Render a background, optionally with three normalized KPI ratios."""
    if slide_kind != "stats":
        stats_values = None
    elif stats_values is not None:
        ratios = []
        for v in stats_values:
            f = float(v)
            if not isfinite(f):
                raise ValueError("Expected finite KPI ratios")
            ratios.append(round(max(.15, min(1., f)) * 200) / 200)
        if len(ratios) != 3:
            raise ValueError("Expected three KPI ratios")
        stats_values = tuple(ratios)
    palette = tuple(tuple(theme[k]) for k in ("bg", "accent", "accent2", "ink"))
    if stats_values is None:
        return _render(theme["id"], palette, slide_index, slide_kind, None)
    return _render_stats(theme["id"], palette, slide_index, slide_kind, stats_values)
