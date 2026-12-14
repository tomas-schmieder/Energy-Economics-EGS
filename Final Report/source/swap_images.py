"""Refresh the figures and equations inside the report without rebuilding it.

build_final_report.js writes the whole document from scratch, which would discard any edits made
by hand in Word. This script instead opens the existing .docx, finds each embedded picture that
is one of our figures or equations, and replaces only the picture data with the current file
from model/figures, source/figures or source/equations. Where a vector copy (.svg) sits next to
the .png it is attached as well: Word draws the vector version, so the picture stays sharp at
any zoom and in a PDF exported from Word (which otherwise reduces every picture to 200 ppi),
and the .png remains as the fallback for viewers that cannot read SVG. Text, layout and picture sizes on the
page are left exactly as they are. Pictures that are not ours (for example a logo) are skipped.

It also switches off Word's "compress images on save" for this document, so that the pictures
keep their full resolution the next time the file is saved in Word.

Run (with the document closed in Word):   python swap_images.py
"""
import io
import pathlib
import re
import shutil
import sys
import zipfile

import numpy as np
from PIL import Image

Image.MAX_IMAGE_PIXELS = None
HERE = pathlib.Path(__file__).resolve().parent
ROOT = HERE.parent.parent
DOCX = pathlib.Path(sys.argv[1]) if len(sys.argv) > 1 else HERE.parent / "ENMGT 5200 - Final Report.docx"
SOURCES = sorted(
    list((ROOT / "model" / "figures").glob("*.png"))
    + list((HERE / "figures").glob("*.png"))
    + list((HERE / "equations").glob("*.png"))
)
THUMB = (256, 96)
NO_COMPRESS = "<w:doNotAutoCompressPictures/>"


def thumb(img):
    """Small greyscale copy on a white background, used to compare two pictures."""
    img = img.convert("RGBA")
    white = Image.new("RGBA", img.size, "white")
    return np.asarray(Image.alpha_composite(white, img).convert("L").resize(THUMB, Image.LANCZOS), float)


def best_match(data, sources):
    """Source file that shows the same picture as `data`, or None."""
    img = Image.open(io.BytesIO(data))
    aspect, t = img.width / img.height, thumb(img)
    best, best_err = None, 1e9
    for path, (s_aspect, s_thumb) in sources.items():
        if abs(s_aspect / aspect - 1) > 0.01:
            continue
        err = np.abs(s_thumb - t).mean()
        if err < best_err:
            best, best_err = path, err
    return (best, best_err) if best is not None and best_err < 6 else (None, best_err)


SVG_EXT = ('<a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip '
           'xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="%s"/></a:ext>')
REL = ('<Relationship Id="%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
       'Target="%s"/>')


def add_no_compress(text):
    if NO_COMPRESS in text:
        return text
    # schema order: must follow clrSchemeMapping / doNotIncludeSubdocsInStats
    for anchor in ("<w:doNotIncludeSubdocsInStats/>", "<w:clrSchemeMapping"):
        i = text.find(anchor)
        if i >= 0:
            j = text.index("/>", i) + 2
            return text[:j] + NO_COMPRESS + text[j:]
    raise SystemExit("could not place the no-compression setting in settings.xml")


def attach_svg(doc, rels, png_rid, svg_rid):
    """Point every picture that uses png_rid at the vector copy too. Returns the new document.xml.

    Word shows the SVG and keeps the PNG as the fallback for programs that cannot read SVG.
    """
    pattern = re.compile(r'<a:blip\b[^>]*r:embed="%s"[^>]*?(/>|>.*?</a:blip>)' % re.escape(png_rid), re.S)

    def fix(m):
        blip = m.group(0)
        if "svgBlip" in blip:                       # already vector: keep its relationship
            return blip
        ext = SVG_EXT % svg_rid
        if blip.endswith("/>"):
            return blip[:-2] + "><a:extLst>" + ext + "</a:extLst></a:blip>"
        if "</a:extLst>" in blip:
            return blip.replace("</a:extLst>", ext + "</a:extLst>")
        return blip.replace("</a:blip>", "<a:extLst>" + ext + "</a:extLst></a:blip>")

    return pattern.sub(fix, doc)


def main():
    sources = {}
    for p in SOURCES:
        im = Image.open(p)
        sources[p] = (im.width / im.height, thumb(im))

    with zipfile.ZipFile(DOCX) as zin:
        infos = zin.infolist()
        parts = {i.filename: zin.read(i.filename) for i in infos}
    order = [i.filename for i in infos]

    doc = parts["word/document.xml"].decode("utf-8")
    rels = parts["word/_rels/document.xml.rels"].decode("utf-8")
    types = parts["[Content_Types].xml"].decode("utf-8")
    parts["word/settings.xml"] = add_no_compress(parts["word/settings.xml"].decode("utf-8")).encode("utf-8")

    swapped, skipped = [], []
    for name in [n for n in order if n.startswith("word/media/") and n.lower().endswith(".png")]:
        match, _ = best_match(parts[name], sources)
        if match is None:
            skipped.append(name)
            continue
        old = Image.open(io.BytesIO(parts[name])).size
        parts[name] = match.read_bytes()
        note = f"{old[0]}x{old[1]} -> {Image.open(match).width}x{Image.open(match).height}"

        svg = match.with_suffix(".svg")
        target = name[len("word/"):]                                  # media/imageN.png
        rid = re.search(r'Id="([^"]+)"[^>]*Target="%s"' % re.escape(target), rels) or \
            re.search(r'Target="%s"[^>]*Id="([^"]+)"' % re.escape(target), rels)
        if svg.exists() and rid:
            svg_part = name[:-4] + ".svg"
            svg_rid = "rIdSvg" + re.sub(r"\D", "", pathlib.PurePosixPath(name).stem)
            if svg_part not in parts:
                order.append(svg_part)
            parts[svg_part] = svg.read_bytes()
            if 'Id="%s"' % svg_rid not in rels:
                rels = rels.replace("</Relationships>", REL % (svg_rid, svg_part[len("word/"):]) + "</Relationships>")
            doc = attach_svg(doc, rels, rid.group(1), svg_rid)
            note += " + vector"
        swapped.append((name, match.name, note))

    if 'Extension="svg"' not in types:
        types = types.replace("<Default ", '<Default Extension="svg" ContentType="image/svg+xml"/><Default ', 1)
    parts["word/document.xml"] = doc.encode("utf-8")
    parts["word/_rels/document.xml.rels"] = rels.encode("utf-8")
    parts["[Content_Types].xml"] = types.encode("utf-8")

    tmp = DOCX.with_suffix(".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for name in order:
            zout.writestr(name, parts[name])
    shutil.move(tmp, DOCX)

    for name, src, note in swapped:
        print(f"{name:24s} <- {src:28s} {note}")
    for name in skipped:
        print(f"{name:24s} left as it is (not one of our figures)")


if __name__ == "__main__":
    main()
