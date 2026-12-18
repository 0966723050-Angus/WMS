"""從 ATK_Logo.ai(PDF 相容向量)直接重繪 LOGO:透明底、無白邊、高解析度。
顏色沿用原網站 LOGO 取樣值(紅 215,33,54 / 藍 0,85,184)。"""
import re, sys, zlib
from PIL import Image, ImageChops, ImageDraw

SRC = r"E:\ATK\SEMICON\ATK_Logo.ai"
OUT = r"C:\ATK\Project\AI Agent\WMS-Web\icons\atk-logo.png"
ART = (30.6094, 21.1797, 218.508, 107.813)  # ArtBox: x0,y0,x1,y1(PDF 座標)
SCALE = 16           # 繪製倍率;最後縮到 OUT_W
OUT_W = 1200
RED, BLUE = (215, 33, 54), (0, 85, 184)

d = open(SRC, "rb").read()
m = re.search(rb"8 0 obj\r<</Filter/FlateDecode/Length (\d+)>>stream\r?\n", d)
txt = zlib.decompress(d[m.end():m.end() + int(m.group(1))]).decode("latin1")

W = round((ART[2] - ART[0]) * SCALE); H = round((ART[3] - ART[1]) * SCALE)
canvas = Image.new("RGBA", (W, H), (0, 0, 0, 0))

def pt(x, y):  # PDF 座標 -> 像素
    return ((x - ART[0]) * SCALE, (ART[3] - y) * SCALE)

def bez(p0, p1, p2, p3, n=40):
    out = []
    for i in range(1, n + 1):
        t = i / n; u = 1 - t
        out.append((u**3*p0[0]+3*u*u*t*p1[0]+3*u*t*t*p2[0]+t**3*p3[0],
                    u**3*p0[1]+3*u*u*t*p1[1]+3*u*t*t*p2[1]+t**3*p3[1]))
    return out

color = RED; tx = ty = 0; subs = []; cur = []; cp = (0, 0); n_fill = 0
def close():
    global cur
    if len(cur) > 2: subs.append(cur)
    cur = []
def fill():
    global subs, n_fill
    close()
    mask = Image.new("L", (W, H), 0)
    for s in subs:  # 子路徑以 XOR 疊合 = even-odd,孔洞正確
        mk = Image.new("L", (W, H), 0)
        ImageDraw.Draw(mk).polygon([pt(x, y) for x, y in s], fill=255)
        mask = ImageChops.logical_xor(mask.convert("1"), mk.convert("1")).convert("L")
    layer = Image.new("RGBA", (W, H), color + (255,)); layer.putalpha(mask)
    canvas.alpha_composite(layer); subs = []; n_fill += 1

for line in txt.splitlines():
    t = line.split(); 
    if not t: continue
    op = t[-1]
    if op == "scn": color = RED if t[-5] == "0.2" else BLUE
    elif op == "cm": tx, ty = float(t[-3]), float(t[-2])
    elif op == "m": close(); cp = (float(t[0]) + tx, float(t[1]) + ty); cur = [cp]
    elif op == "l": cp = (float(t[0]) + tx, float(t[1]) + ty); cur.append(cp)
    elif op == "c":
        v = [float(x) for x in t[:6]]
        p = [(v[i] + tx, v[i+1] + ty) for i in (0, 2, 4)]
        cur += bez(cp, p[0], p[1], p[2]); cp = p[2]
    elif op == "h": close()
    elif op == "f": fill()
    elif op == "Q": tx = ty = 0
assert n_fill == 10, n_fill  # 原檔共 10 個 f 填色

out = canvas.resize((OUT_W, round(H * OUT_W / W)), Image.LANCZOS)
out = out.crop(out.getbbox())
out.save(OUT, optimize=True)
print("saved", OUT, out.size)
