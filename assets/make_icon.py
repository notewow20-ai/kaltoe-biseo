# 아이콘 만들기: python assets/make_icon.py assets/icon_source.webp assets 미리보기.png
#   원본 그림에서 위쪽 검은 띠·잘린 장식을 지우고, 바깥 흰 바탕을 투명하게 한 뒤 icon.png / icon.ico(16~256) 를 만들어요.
import sys
from PIL import Image, ImageDraw
src, outdir, prev = sys.argv[1], sys.argv[2], sys.argv[3]
im = Image.open(src).convert("RGBA")
px = im.load(); W, H = im.size
print("bar sample", px[1000, 10], "navy sample", px[750, 400])
# 1) stray black bar at top: neutral near-black pixels in the top band -> white
for y in range(0, 90):
    for x in range(760, 1210):
        r, g, b, a = px[x, y]
        if max(r, g, b) < 90 and (b - r) < 18:
            px[x, y] = (255, 255, 255, 255)
# anti-aliased fringe of the bar: greyish neutral pixels in that band
for y in range(0, 90):
    for x in range(760, 1210):
        r, g, b, a = px[x, y]
        if abs(r - g) < 10 and abs(g - b) < 10 and r < 250:
            px[x, y] = (255, 255, 255, 255)
for y in range(220, 380):
    for x in range(60, 215):
        px[x, y] = (255, 255, 255, 0)
# 2) crop to the character, square
L, T, R, B = 160, 30, 1305, 1120
side = max(R - L, B - T)
crop = im.crop((L, T, R, B))
sq = Image.new("RGBA", (side, side), (255, 255, 255, 255))
sq.paste(crop, ((side - crop.width) // 2, (side - crop.height) // 2))
# 3) outer white background -> transparent (flood from the corners)
mask_src = sq.convert("RGB")
for c in [(0, 0), (side - 1, 0), (0, side - 1), (side - 1, side - 1), (side // 2, 2), (side // 2, side - 3)]:
    ImageDraw.floodfill(mask_src, c, (255, 0, 255), thresh=40)
mp = mask_src.load(); sp = sq.load()
for y in range(side):
    for x in range(side):
        if mp[x, y] == (255, 0, 255) or sp[x, y][3] == 0:
            sp[x, y] = (255, 255, 255, 0)
sq.save(outdir + "/icon.png")
big = sq.resize((256, 256), Image.LANCZOS)
big.save(outdir + "/icon.ico", sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
# preview on grey to see transparency, plus small sizes
pv = Image.new("RGBA", (256 + 130, 256), (200, 205, 215, 255))
pv.alpha_composite(big, (0, 0)); x = 262
for s in (48, 32, 16):
    pv.alpha_composite(sq.resize((s, s), Image.LANCZOS), (x, 10)); x += s + 8
pv.save(prev)
print("ok", side)
