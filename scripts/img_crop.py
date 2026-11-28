# -*- coding: utf-8 -*-
"""裁剪放大手写数据表区域，便于精确抄录数字。

用法：
    python img_crop.py <image> x1 y1 x2 y2 [-o OUT.png] [-s SCALE]

示例：
    python img_crop.py table.jpg 100 90 1080 310 -s 2
    python img_crop.py table.jpg 420 480 780 650 -o ri_col.png -s 2

一次看不清就调整坐标重裁；抄录时原样照抄，不要用理论值反推补齐。
"""
import argparse
import os
from PIL import Image


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("image")
    ap.add_argument("x1", type=int)
    ap.add_argument("y1", type=int)
    ap.add_argument("x2", type=int)
    ap.add_argument("y2", type=int)
    ap.add_argument("-o", "--out", default=None)
    ap.add_argument("-s", "--scale", type=float, default=2.0)
    a = ap.parse_args()

    im = Image.open(a.image)
    print("原图尺寸：%d × %d" % im.size)
    w, h = im.size
    box = (max(0, a.x1), max(0, a.y1), min(w, a.x2), min(h, a.y2))
    if box[2] <= box[0] or box[3] <= box[1]:
        print("[error] 裁剪区域为空或超出原图，请检查坐标")
        return
    crop = im.crop(box)
    out = a.out or os.path.join(
        os.path.dirname(os.path.abspath(a.image)),
        os.path.splitext(os.path.basename(a.image))[0] + "_crop.png")
    size = (int(crop.width * a.scale), int(crop.height * a.scale))
    crop.resize(size, Image.LANCZOS).save(out)
    print("裁剪 %s → %s，输出 %d × %d：%s" % (str(box), str(size), size[0], size[1], out))


if __name__ == "__main__":
    main()
