# Zeichnet das App-Symbol (nur beim Bauen gebraucht)
from PIL import Image, ImageDraw
S = 1024
g = Image.new("RGBA", (S, S))
px = g.load()
a, b = (168, 204, 58), (110, 154, 18)
for y in range(S):
    for x in range(S):
        t = (x + y) / (2 * S)
        px[x, y] = tuple(int(a[i] + (b[i] - a[i]) * t) for i in range(3)) + (255,)
im = Image.new("RGBA", (S, S), (0, 0, 0, 0))
m = Image.new("L", (S, S), 0)
ImageDraw.Draw(m).rounded_rectangle((100, 100, 924, 924), radius=190, fill=255)
im.paste(g, (0, 0), m)
d = ImageDraw.Draw(im)
d.rounded_rectangle((300, 230, 724, 800), radius=40, fill=(255, 255, 255, 255))
d.rounded_rectangle((300, 230, 724, 380), radius=40, fill=(61, 61, 63, 255))
d.rectangle((300, 330, 724, 380), fill=(61, 61, 63, 255))
d.rounded_rectangle((350, 280, 560, 318), radius=19, fill=(152, 188, 40, 255))
for y, w in ((470, 300), (540, 260), (610, 300), (680, 200)):
    d.rounded_rectangle((362, y, 362 + w, y + 26), radius=13, fill=(205, 210, 195, 255))
im.save("icon.png")
