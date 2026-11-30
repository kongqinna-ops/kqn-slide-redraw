"""Extract image-based slides, repair masked pixels, and rebuild editable text."""
import argparse
from io import BytesIO
import json
from pathlib import Path
from zipfile import ZipFile

from PIL import Image, ImageOps
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt


def png(path, image):
    with path.open("xb") as file:
        image.save(file, format="PNG")


def extract(paths, work):
    kind = paths[0].suffix.lower()
    if kind in (".pptx", ".pdf") and len(paths) != 1:
        raise ValueError("Use one presentation/PDF or an ordered list of images.")
    work.mkdir(parents=True, exist_ok=False)
    pages = []
    source = None

    def add_image(image, placement=None):
        name = f"page-{len(pages)+1:03d}.png"
        png(work / name, image)
        pages.append({"image": name, "pixels": list(image.size),
                      "placement": placement, "clean": None, "texts": []})

    if kind == ".pptx":
        source = str(paths[0].resolve())
        deck = Presentation(source)
        canvas = [deck.slide_width, deck.slide_height]
        for slide in deck.slides:
            if len(slide.shapes) == 1:
                picture = slide.shapes[0]
                if picture.shape_type == MSO_SHAPE_TYPE.PICTURE and qualifies(picture, canvas):
                    with Image.open(BytesIO(picture.image.blob)) as im:
                        add_image(im.convert("RGBA"), geometry(picture))
                    continue
            pages.append({"preserve": True})
    else:
        if kind == ".pdf":
            import fitz
            with fitz.open(paths[0]) as pdf:
                for page in pdf:
                    raster = page.get_pixmap(dpi=144)
                    add_image(Image.frombytes("RGB", (raster.width, raster.height), raster.samples))
        else:
            for path in paths:
                with Image.open(path) as im:
                    add_image(ImageOps.exif_transpose(im).convert("RGBA"))
        if not pages:
            raise ValueError("Input contains no pages.")
        first_width, first_height = pages[0]["pixels"]
        scale = Inches(13.333333) / max(first_width, first_height)
        canvas = [round(first_width * scale), round(first_height * scale)]
        for page in pages:
            width, height = page["pixels"]
            scale = min(canvas[0] / width, canvas[1] / height)
            w, h = round(width * scale), round(height * scale)
            page["placement"] = [(canvas[0] - w) // 2, (canvas[1] - h) // 2, w, h]

    layout = {"source_pptx": source, "canvas": canvas, "pages": pages}
    (work / "layout.json").write_text(json.dumps(layout, indent=2, ensure_ascii=False), encoding="utf-8")
    print(f"{len(pages)} pages, {sum('image' in p for p in pages)} image pages")


def geometry(shape):
    return [shape.left, shape.top, shape.width, shape.height]


def qualifies(picture, canvas):
    cropped = any((picture.crop_left, picture.crop_top, picture.crop_right, picture.crop_bottom))
    left, top, width, height = geometry(picture)
    cw, ch = canvas
    return (not cropped and not picture.rotation and left >= 0 and top >= 0
            and left + width <= cw + 1 and top + height <= ch + 1
            and width >= cw * 0.85 and height >= ch * 0.85
            and picture.image.ext.lower() in {"jpg", "jpeg", "png", "bmp", "tiff", "gif", "webp"})


def read_json(path):
    return json.loads(path.read_text(encoding="utf-8-sig"))


def clean(source, masks_path, out):
    import cv2
    import numpy as np

    with Image.open(source) as im:
        rgba = np.array(im.convert("RGBA"))
    original = np.ascontiguousarray(rgba[:, :, :3])
    result = original.copy()
    height, width = original.shape[:2]
    spec = read_json(masks_path)

    def bounds(box):
        x1, y1, x2, y2 = box
        if not (0 <= x1 < x2 <= width and 0 <= y1 < y2 <= height):
            raise ValueError(f"Mask lies outside the image: {box}")
        return x1, y1, x2, y2

    def interpolate(axis):
        vertical = axis == "vertical"
        src = original if vertical else original.transpose(1, 0, 2)
        dst = result if vertical else result.transpose(1, 0, 2)
        mask = np.zeros(src.shape[:2], dtype=np.uint8)
        for box in spec.get(axis, []):
            x1, y1, x2, y2 = bounds(box)
            if not vertical:
                x1, y1, x2, y2 = y1, x1, y2, x2
            mask[y1:y2, x1:x2] = 255
        for column in np.flatnonzero(mask.any(axis=0)):
            spans = np.flatnonzero(np.diff(np.r_[False, mask[:, column] > 0, False]))
            for top, bottom in zip(spans[::2], spans[1::2]):
                if top == 0 or bottom == src.shape[0]:
                    raise ValueError(f"{axis} interpolation needs an intact border on both sides.")
                weight = np.linspace(0, 1, bottom - top + 2)[1:-1, None]
                start, end = src[top - 1, column], src[bottom, column]
                dst[top:bottom, column] = np.rint(start * (1 - weight) + end * weight)

    interpolate("vertical")
    interpolate("horizontal")
    mask = np.zeros((height, width), dtype=np.uint8)
    for box in spec.get("inpaint", []):
        x1, y1, x2, y2 = bounds(box)
        mask[y1:y2, x1:x2] = 255
    for box in spec.get("ellipses", []):
        x1, y1, x2, y2 = bounds(box)
        region = mask[y1:y2, x1:x2].copy()
        cv2.ellipse(region, ((x2-x1)//2, (y2-y1)//2),
                    ((x2-x1)//2, (y2-y1)//2), 0, 0, 360, 255, -1)
        mask[y1:y2, x1:x2] = region
    if spec.get("mask_image"):
        with Image.open(masks_path.parent / spec["mask_image"]) as im:
            if im.size != (width, height):
                raise ValueError("Mask image dimensions differ from the source.")
            mask[np.array(im.convert("L")) > 127] = 255
    if mask.any():
        if mask.all():
            raise ValueError("Inpainting requires intact pixels outside the mask.")
        result = cv2.inpaint(result, mask, 4, cv2.INPAINT_NS)
    rgba[:, :, :3] = result
    png(out, Image.fromarray(rgba))


def add_text(slide, spec, page):
    left, top, width, height = page["placement"]
    pw, ph = page["pixels"]
    x, y, w, h = spec["box"]
    if w <= 0 or h <= 0:
        raise ValueError("Textbox width and height must be positive.")
    shape = slide.shapes.add_textbox(round(left + x * width / pw), round(top + y * height / ph),
                                     round(w * width / pw), round(h * height / ph))
    shape.rotation = spec.get("rotation", 0)
    frame = shape.text_frame
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.word_wrap = spec.get("wrap", False)
    frame.vertical_anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE}[spec.get("anchor", "middle")]
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
    align = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
    font_name = spec.get("font", "Microsoft YaHei")
    if not any(span["text"].strip() for para in spec["paragraphs"] for span in para):
        raise ValueError("A text box must contain visible text.")
    for index, line in enumerate(spec["paragraphs"]):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.alignment = align[spec.get("align", "left")]
        paragraph.line_spacing = spec.get("line_spacing", 1.0)
        paragraph.space_before = paragraph.space_after = Pt(0)
        for span in line:
            run = paragraph.add_run()
            run.text = span["text"]
            font = run.font
            font.name = span.get("font", font_name)
            font.size = Pt(span.get("size_pt", spec["size_pt"]))
            font.bold = span.get("bold", False)
            font.italic = span.get("italic", False)
            font.color.rgb = RGBColor.from_string(span.get("color", "FFFFFF").upper())
            properties = run._r.get_or_add_rPr()
            if "tracking_pt" in spec:
                properties.set("spc", str(round(spec["tracking_pt"] * 100)))
            east_asian = properties.makeelement(qn("a:ea"), {"typeface": font.name})
            properties.append(east_asian)
    shape.name = frame.text.splitlines()[0][:100]


def build(layout_path, out):
    layout = read_json(layout_path)
    source = layout.get("source_pptx")
    deck = Presentation(source) if source else Presentation()
    pages = layout["pages"]
    if source and (len(deck.slides) != len(pages) or
                   [deck.slide_width, deck.slide_height] != layout["canvas"]):
        raise ValueError("Source deck dimensions or page count changed after extraction.")
    deck.slide_width, deck.slide_height = layout["canvas"]
    base = layout_path.parent
    count = 0
    for index, page in enumerate(pages):
        slide = deck.slides[index] if source else deck.slides.add_slide(deck.slide_layouts[6])
        if page.get("preserve") or (source and not page.get("clean")):
            if page.get("texts") or page.get("clean"):
                raise ValueError(f"Page {index + 1} needs a valid replacement background.")
            continue
        if page.get("texts") and not page.get("clean"):
            raise ValueError(f"Page {index + 1} needs a clean background before adding text.")
        background = base / (page.get("clean") or page["image"])
        with Image.open(background) as im:
            if list(im.size) != page["pixels"]:
                raise ValueError(f"Page {index + 1}: replacement image dimensions changed.")
        if source:
            if len(slide.shapes) != 1 or slide.shapes[0].shape_type != MSO_SHAPE_TYPE.PICTURE:
                raise ValueError(f"Page {index + 1}: source shape changed.")
            picture = slide.shapes[0]
            if geometry(picture) != page["placement"] or not qualifies(picture, layout["canvas"]):
                raise ValueError(f"Page {index + 1}: source picture geometry changed.")
            blip = picture._element.xpath("./p:blipFill/a:blip")[0]
            old_id = blip.get(qn("r:embed"))
            _, new_id = slide.part.get_or_add_image_part(str(background))
            blip.set(qn("r:embed"), new_id)
            refs = slide._element.xpath("//@r:embed | //@r:link | //@r:id")
            if old_id != new_id and old_id not in refs:
                slide.part.drop_rel(old_id)
        else:
            slide.shapes.add_picture(str(background), *page["placement"])
        for spec in page["texts"]:
            add_text(slide, spec, page)
            count += 1

    package = BytesIO()
    deck.save(package)
    with ZipFile(package) as archive:
        if archive.testzip() is not None:
            raise ValueError("Failed to verify the generated PPTX.")
    with out.open("xb") as file:
        file.write(package.getbuffer())
    print(f"{len(pages)} pages, {count} new editable text boxes: {out}")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    command = commands.add_parser("extract")
    command.add_argument("paths", type=Path, nargs="+")
    command.add_argument("--work", type=Path, required=True)
    command = commands.add_parser("clean")
    command.add_argument("source", type=Path)
    command.add_argument("masks", type=Path)
    command.add_argument("out", type=Path)
    command = commands.add_parser("build")
    command.add_argument("layout", type=Path)
    command.add_argument("out", type=Path)
    args = parser.parse_args()
    if args.command == "extract":
        extract(args.paths, args.work)
    elif args.command == "clean":
        clean(args.source, args.masks, args.out)
    else:
        build(args.layout, args.out)


if __name__ == "__main__":
    main()
