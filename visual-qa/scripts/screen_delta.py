"""定位两张同尺寸 PNG 的像素变化，供人工或 AI 看图复核。"""
import argparse
import json
from pathlib import Path

from PIL import Image, ImageChops

BINARY = [0] + [255] * 255


def read_png(path):
    with Image.open(path) as image:
        if image.format != "PNG" or getattr(image, "is_animated", False):
            raise ValueError(f"{path.name} 需要静态 PNG 原图")
        if image.convert("RGBA").getchannel("A").getextrema() != (255, 255):
            raise ValueError(f"{path.name} 含透明区域，请使用包含页面背景的截图")
        return image.convert("RGB")


def changed(first, second):
    if first.size != second.size:
        raise ValueError(f"像素尺寸不同：{first.size} 与 {second.size}。请对齐视口和 DPR 后重新取证")
    red, green, blue = ImageChops.difference(first, second).split()
    return ImageChops.lighter(red, ImageChops.lighter(green, blue)).point(BINARY)


def describe(mask):
    return {"变化像素数": mask.histogram()[255], "外接框": mask.getbbox()}


def regions(mask, block=128):
    """按固定网格分别定位，避免相距较远的细小变化合成一个整屏大框。"""
    for top in range(0, mask.height, block):
        for left in range(0, mask.width, block):
            tile = mask.crop((left, top, min(mask.width, left + block), min(mask.height, top + block)))
            bounds = tile.getbbox()
            if bounds:
                x1, y1, x2, y2 = bounds
                yield [left + x1, top + y1, left + x2, top + y2]


def restrict(mask, region):
    left, top, right, bottom = region
    if not (0 <= left < right <= mask.width and 0 <= top < bottom <= mask.height):
        raise ValueError("局部范围必须在原图内且宽高为正")
    local = Image.new("L", mask.size)
    local.paste(mask.crop(region), (left, top))
    return local


def compare(before, after, before_repeat=None, after_repeat=None, region=None):
    first = read_png(before)
    second = read_png(after)
    delta = changed(first, second)
    result = {"图像尺寸": first.size, "前后对比": describe(delta)}
    if region is not None:
        delta = restrict(delta, region)
        result["复核范围"] = region
        result["局部对比"] = describe(delta)
    if before_repeat is not None or after_repeat is not None:
        if before_repeat is None or after_repeat is None:
            raise ValueError("前后状态的复拍图必须成对提供")
        first_motion = changed(first, read_png(before_repeat))
        second_motion = changed(second, read_png(after_repeat))
        if region is not None:
            first_motion = restrict(first_motion, region)
            second_motion = restrict(second_motion, region)
        motion = ImageChops.lighter(first_motion, second_motion)
        result["操作前复拍"] = describe(first_motion)
        result["操作后复拍"] = describe(second_motion)
        result["与复拍波动重合"] = describe(ImageChops.darker(delta, motion))
        delta = ImageChops.subtract(delta, motion)
        result["复拍时未波动的变化"] = describe(delta)
    result["优先复核分区"] = list(regions(delta))
    return result


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("before", type=Path)
    parser.add_argument("after", type=Path)
    parser.add_argument("--before-repeat", type=Path)
    parser.add_argument("--after-repeat", type=Path)
    parser.add_argument("--region", type=int, nargs=4, metavar=("左", "上", "右", "下"),
                        help="局部复核范围，使用原图像素坐标，不含右和下边界")
    args = parser.parse_args()
    try:
        result = compare(**vars(args))
    except (OSError, ValueError) as exc:
        parser.error(str(exc))
    print(json.dumps(result, ensure_ascii=False))


if __name__ == "__main__":
    main()
