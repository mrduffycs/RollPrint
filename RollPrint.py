#!/usr/bin/env python3
"""
RollPrint - lay out PDFs and pictures on a printer roll as posters, with cut
marks, text, a logo and footer, then print through the normal Windows printer
driver (e.g. HP DesignJet T520) or save a print-ready PDF.

Needs: Python 3.9+, pymupdf, pillow; on Windows pywin32 (printing).
Optional: sv-ttk (theme), tkinterdnd2 (drag and drop).
"""
import hashlib
import json
import os
import sys
import csv
import math
import re
import subprocess
import tempfile
import urllib.error
import urllib.request
import time
import traceback
from collections import OrderedDict
from dataclasses import dataclass, asdict, astuple, fields, replace

try:
    import pymupdf as fitz
except ImportError:  # older PyMuPDF
    import fitz
from PIL import Image, ImageOps

MM_PER_IN = 25.4
IMAGE_EXT = {".jpg", ".jpeg", ".png", ".tif", ".tiff", ".bmp", ".gif", ".webp"}
SUPPORTED_EXT = IMAGE_EXT | {".pdf", ".svg"}
APP_NAME = "RollPrint"
APP_VERSION = "1.0.9"
JOB_EXT = ".rollprint"
UPDATE_REPO = "mrduffycs/RollPrint"     # GitHub "owner/name" where new versions are published (can also be set in the app)
Image.MAX_IMAGE_PIXELS = 400_000_000   # allow big poster scans without warnings


def mm2pt(mm):
    return mm * 72.0 / MM_PER_IN


def app_dir():
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    return os.path.join(base, APP_NAME)


def log_error(text):
    """Append an error to error.log in the settings folder (never raises)."""
    try:
        os.makedirs(app_dir(), exist_ok=True)
        with open(os.path.join(app_dir(), "error.log"), "a", encoding="utf-8") as f:
            f.write(f"\n--- {time.strftime('%Y-%m-%d %H:%M:%S')} v{APP_VERSION}\n{text}\n")
    except OSError:
        pass


def resource(name):
    """Path to a file shipped with the app (works inside the .exe too)."""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, name)


# --------------------------------------------------------------------------
# Data
# --------------------------------------------------------------------------
@dataclass(eq=False)          # compared by identity: two copies of one file are different items
class Item:
    path: str
    page: int      # PDF page index (0 for images)
    kind: str      # "pdf" or "image"
    w_mm: float
    h_mm: float
    copies: int = 1
    size: str = "original"   # "original", "fill" (roll width), "A0".."A4", "custom" or "banner"
    orient: str = "auto"     # "auto", "portrait" or "landscape"
    title: str = ""          # text printed on the poster
    subtitle: str = ""
    text_pos: str = "top"    # "top" or "bottom"
    text_color: str = "Black"
    text_band: bool = True   # band behind the text so it stays readable
    src: str = ""            # file actually drawn (an upright copy for rotated phone photos)
    px_w: int = 0            # picture size in pixels (0 for PDFs), for the blurriness check
    px_h: int = 0
    banner_w_mm: float = 2000.0   # finished width when printed as a banner
    custom_w_mm: float = 500.0    # size when "custom" is chosen
    custom_h_mm: float = 700.0
    include: bool = True     # False = left out of this print
    issues: str = ""         # problems found when the file was checked (shown as warnings)
    local: str = ""          # copy on this computer (files on USB sticks are read once, then from here)

    @property
    def name(self):
        base = os.path.basename(self.path)
        return f"{base} p{self.page + 1}" if self.kind == "pdf" and not base.lower().endswith(".svg") else base

    @property
    def read_path(self):
        return self.local if self.local and os.path.isfile(self.local) else self.path

    @property
    def render_path(self):
        return self.src or self.read_path

    @property
    def has_text(self):
        return bool(self.title.strip() or self.subtitle.strip())


@dataclass
class Settings:
    roll_width_mm: float = 609.6      # 24 in roll
    edge_mm: float = 5.0              # blank edge of the roll
    gap_mm: float = 5.0               # space between prints
    border_mm: float = 0.0            # white border kept inside the cut line
    scale_pct: float = 100.0
    nest: bool = True                 # several files across the roll
    auto_rotate: bool = True
    fit_to_roll: bool = True          # shrink anything wider than the roll
    crop_marks: bool = False
    mark_len_mm: float = 6.0
    mark_offset_mm: float = 2.0
    print_dpi: int = 300
    brand_on: bool = False            # charity logo / footer on every print
    logo_path: str = ""
    logo_corner: str = "bottom-right"
    logo_pct: float = 15.0            # logo width as % of the print width
    footer: str = ""
    bleed_mm: float = 0.0             # picture runs this far past the cut line
    overlap_mm: float = 10.0          # banner strips overlap by this much
    color_mode: str = "color"         # "color", "gray" or "bw"
    align: str = "left"               # where each row of prints sits: "left", "center", "right"
    paper: str = "roll"               # "roll" or "sheet"
    sheet_size: str = "A3"            # for sheet paper: A4, A3 or A2
    sheet_landscape: bool = False
    cut_each: bool = True             # roll: the printer cuts between prints (copies too)

    def clean(self):
        """Clamp values a user could type into something usable."""
        for f in ("edge_mm", "gap_mm", "border_mm", "mark_len_mm", "mark_offset_mm", "bleed_mm", "overlap_mm"):
            setattr(self, f, min(max(0.0, getattr(self, f)), 500.0))
        self.scale_pct = min(max(1.0, self.scale_pct), 2000.0)
        self.print_dpi = int(min(max(72, self.print_dpi), 1200))
        self.logo_pct = min(max(2.0, self.logo_pct), 60.0)
        if self.logo_corner not in CORNERS:
            self.logo_corner = "bottom-right"
        if self.color_mode not in ("color", "gray", "bw"):
            self.color_mode = "color"
        if self.align not in ("left", "center", "right"):
            self.align = "left"
        if self.paper not in ("roll", "sheet"):
            self.paper = "roll"
        if self.sheet_size not in SHEETS:
            self.sheet_size = "A3"
        return self

    @property
    def sheet(self):
        return self.paper == "sheet"

    def sheet_dims(self):
        a, b = SHEETS[self.sheet_size]
        return (b, a) if self.sheet_landscape else (a, b)

    @property
    def paper_width(self):
        return self.sheet_dims()[0] if self.sheet else self.roll_width_mm


@dataclass
class Placement:
    item: Item
    x: float   # content rectangle, mm from the roll's top-left corner
    y: float
    w: float
    h: float
    rotated: bool      # turned on the roll to save paper
    scale: float       # extra shrink applied to fit (1.0 = none)
    content_rot: int = 0   # image turned to match the chosen orientation
    clip: tuple = None     # banner strip: (x0, x1) in mm across the whole banner
    full: tuple = None     # banner strip: (width, height) of the whole banner in mm
    strip: tuple = None    # banner strip: (number, of how many)
    eff_dpi: float = None  # how sharp a picture will print
    page_no: int = 0       # which sheet (always 0 on a roll)

    @property
    def draw_rot(self):
        return ((90 if self.rotated else 0) + self.content_rot) % 360

    @property
    def upright(self):
        """Width and height of the print the right way up."""
        return (self.h, self.w) if self.rotated else (self.w, self.h)


ISO = {"A0": (841, 1189), "A1": (594, 841), "A2": (420, 594), "A3": (297, 420), "A4": (210, 297)}
SIZE_CHOICES = [("original", "Original size"), ("fill", "Fill roll width")] + \
    [(k, f"{k} poster ({a} \u00d7 {b} mm)") for k, (a, b) in ISO.items()] + \
    [("custom", "Custom size"), ("banner", "Banner (can be wider than the roll)")]
COLORS = {"Black": (0, 0, 0), "White": (1, 1, 1), "Dark blue": (0.05, 0.2, 0.5),
          "Red": (0.75, 0.1, 0.1), "Dark green": (0.05, 0.4, 0.2)}
CORNERS = ["top-left", "top-right", "bottom-left", "bottom-right"]
SHEETS = {"A4": (210, 297), "A3": (297, 420), "A2": (420, 594)}
DMPAPER = {"A4": 9, "A3": 8, "A2": 66}      # Windows paper size codes


# --------------------------------------------------------------------------
# Fonts for poster text (TrueType so dashes, quotes, euro signs etc. work)
# --------------------------------------------------------------------------
_FONT_CANDIDATES = {
    "regular": [r"C:\Windows\Fonts\segoeui.ttf", r"C:\Windows\Fonts\arial.ttf",
                "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
                "/System/Library/Fonts/Supplemental/Arial.ttf"],
    "bold": [r"C:\Windows\Fonts\segoeuib.ttf", r"C:\Windows\Fonts\arialbd.ttf",
             "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
             "/System/Library/Fonts/Supplemental/Arial Bold.ttf"],
}
_fonts = {}


def get_font(weight):
    """(fitz.Font, font bytes or None). Falls back to built-in Helvetica."""
    if weight not in _fonts:
        for path in _FONT_CANDIDATES[weight]:
            try:
                if os.path.isfile(path):
                    with open(path, "rb") as f:
                        buf = f.read()
                    _fonts[weight] = (fitz.Font(fontbuffer=buf), buf)
                    break
            except Exception:
                continue
        else:
            _fonts[weight] = (fitz.Font("hebo" if weight == "bold" else "helv"), None)
    return _fonts[weight]


_ASCII_SUBS = {"\u2013": "-", "\u2014": "-", "\u2018": "'", "\u2019": "'", "\u201c": '"',
               "\u201d": '"', "\u2026": "...", "\u20ac": "EUR", "\u2022": "-"}


def _text_for(font_buf, text):
    if font_buf is not None:
        return text
    text = "".join(_ASCII_SUBS.get(c, c) for c in text)
    return text.encode("latin-1", "replace").decode("latin-1")


def _put_text(pg, xy, text, weight, size, color):
    font, buf = get_font(weight)
    name = "RPb" if weight == "bold" else "RPr"
    if buf is not None:
        if name not in pg._rp_fonts:
            pg.insert_font(fontname=name, fontbuffer=buf)
            pg._rp_fonts.add(name)
        pg.insert_text(xy, text, fontname=name, fontsize=size, color=color)
    else:
        pg.insert_text(xy, _text_for(None, text), fontname="hebo" if weight == "bold" else "helv",
                       fontsize=size, color=color)


def _text_len(text, weight, size):
    font, buf = get_font(weight)
    return font.text_length(_text_for(buf, text), fontsize=size)


# --------------------------------------------------------------------------
# Text, logo and footer overlay
# --------------------------------------------------------------------------
def has_overlay(it, s):
    brand = s.brand_on and (s.footer.strip() or (s.logo_path and os.path.isfile(s.logo_path)))
    return bool(it.has_text or brand)


def overlay_key(it, s):
    if not has_overlay(it, s):
        return None
    brand = (s.footer, s.logo_path, s.logo_corner, s.logo_pct) if s.brand_on else None
    return (it.title, it.subtitle, it.text_pos, it.text_color, it.text_band, brand)


def _band(pg, rect, text_rgb):
    lum = 0.3 * text_rgb[0] + 0.59 * text_rgb[1] + 0.11 * text_rgb[2]
    fill = (0, 0, 0) if lum > 0.6 else (1, 1, 1)
    pg.draw_rect(rect, color=None, fill=fill, fill_opacity=0.8, overlay=True)


_logo_size_cache = {}


def _logo_size(path):
    try:
        key = (path, os.path.getmtime(path))
    except OSError:
        return None
    if key not in _logo_size_cache:
        with Image.open(path) as li:
            _logo_size_cache[key] = li.size
    return _logo_size_cache[key]


def overlay_doc(it, s, w_mm, h_mm):
    """One upright, poster-sized PDF page holding the text and logo for one print."""
    d = fitz.open()
    W, H = mm2pt(w_mm), mm2pt(h_mm)
    pg = d.new_page(width=W, height=H)
    pg._rp_fonts = set()
    short = min(W, H)
    m = short * 0.04
    col = COLORS.get(it.text_color, (0, 0, 0))
    bottom_used = top_used = 0.0

    if s.brand_on and s.footer.strip():
        text = s.footer.strip()
        fs = short * 0.022
        tl = _text_len(text, "regular", fs)
        if tl > W - 2 * m:
            fs *= (W - 2 * m) / tl
            tl = W - 2 * m
        y = H - m * 0.6
        if it.text_band:
            _band(pg, fitz.Rect(0, y - fs * 1.2, W, H), col)
        _put_text(pg, ((W - tl) / 2, y - fs * 0.2), text, "regular", fs, col)
        bottom_used = H - (y - fs * 1.2)

    lines = []
    if it.title.strip():
        lines.append((it.title.strip(), "bold", 0.075))
    if it.subtitle.strip():
        lines.append((it.subtitle.strip(), "regular", 0.04))
    if lines:
        sized = []
        for text, weight, frac in lines:
            fs = short * frac
            tl = _text_len(text, weight, fs)
            if tl > W - 2 * m:
                fs *= (W - 2 * m) / tl
                tl = W - 2 * m
            sized.append((text, weight, fs, tl))
        block = sum(fs * 1.3 for _, _, fs, _ in sized)
        if it.text_pos == "top":
            y = m
            band = fitz.Rect(0, 0, W, y + block + m * 0.4)
            top_used = band.y1
        else:
            y = H - bottom_used - m * 0.5 - block
            band = fitz.Rect(0, y - m * 0.5, W, H - bottom_used)
            bottom_used = H - band.y0
        if it.text_band:
            _band(pg, band, col)
        for text, weight, fs, tl in sized:
            _put_text(pg, ((W - tl) / 2, y + fs), text, weight, fs, col)
            y += fs * 1.3

    if s.brand_on and s.logo_path and os.path.isfile(s.logo_path):
        try:
            aw, ah = _logo_size(s.logo_path)
            lw = W * s.logo_pct / 100.0
            lh = lw * ah / aw
            if lh > H * 0.3:
                lh = H * 0.3
                lw = lh * aw / ah
            left = "left" in s.logo_corner
            x0 = m if left else W - m - lw
            y0 = (top_used + m * 0.5) if "top" in s.logo_corner else (H - bottom_used - m * 0.5 - lh)
            pg.insert_image(fitz.Rect(x0, y0, x0 + lw, y0 + lh), filename=s.logo_path,
                            keep_proportion=True, overlay=True)
        except Exception:
            log_error(traceback.format_exc())
    return d


# --------------------------------------------------------------------------
# Loading files
# --------------------------------------------------------------------------
def _cache_dir():
    d = os.path.join(tempfile.gettempdir(), "RollPrint-cache")
    os.makedirs(d, exist_ok=True)
    return d


def clean_cache(days=14):
    """Remove old copies from RollPrint's cache folder (never raises)."""
    try:
        d = _cache_dir()
        cutoff = time.time() - days * 86400
        for fn in os.listdir(d):
            fp = os.path.join(d, fn)
            try:
                if os.path.isfile(fp) and os.path.getmtime(fp) < cutoff:
                    os.remove(fp)
            except OSError:
                pass
    except OSError:
        pass


def local_copy(path, progress=None):
    """Copy a file into RollPrint's cache on this computer and return the copy's path.
    Reading straight from USB sticks and network drives is slow (and fails if the stick is
    pulled out), so the file is read from there once and everything else uses the copy."""
    try:
        st = os.stat(path)
    except OSError as e:
        raise ValueError(f"Couldn't open the file ({e.strerror or e}).") from None
    ext = os.path.splitext(path)[1].lower()
    key = hashlib.sha1(f"copy|{os.path.abspath(path)}|{st.st_size}|{st.st_mtime}".encode()).hexdigest()[:20]
    out = os.path.join(_cache_dir(), key + ext)
    try:
        if os.path.isfile(out) and os.path.getsize(out) == st.st_size:
            os.utime(out, None)          # keep it from being tidied away while in use
            return out
    except OSError:
        pass
    tmp = out + ".part"
    done = 0
    try:
        src = open(path, "rb")
    except OSError as e:
        raise ValueError(f"Couldn't read the file ({e.strerror or e}).") from None
    try:
        try:
            dst = open(tmp, "wb")
        except OSError:
            return path                  # can't write a copy (e.g. disk full): read the original instead
        with dst:
            while True:
                try:
                    chunk = src.read(4 * 1024 * 1024)
                except OSError as e:
                    raise ValueError("Couldn't finish reading the file - was the USB stick removed? "
                                     f"({e.strerror or e})") from None
                if not chunk:
                    break
                try:
                    dst.write(chunk)
                except OSError:
                    dst.close()
                    _remove_quietly(tmp)
                    return path
                done += len(chunk)
                if progress and st.st_size:
                    progress(done / st.st_size)
    except BaseException:
        _remove_quietly(tmp)
        raise
    finally:
        src.close()
    try:
        os.replace(tmp, out)
    except OSError:
        _remove_quietly(tmp)
        return path
    return out


def _remove_quietly(fp):
    try:
        os.remove(fp)
    except OSError:
        pass


def _skip_file(path):
    """Hidden and system files: Mac '._' files on USB sticks, Thumbs.db and the like."""
    name = os.path.basename(path)
    return name.startswith(".") or name.lower() in ("thumbs.db", "desktop.ini")


def _upright_copy(path, im):
    """Phone photos are often stored sideways with an EXIF 'rotate me' flag.
    Save an upright copy so the preview and the print agree."""
    st = os.stat(path)
    key = hashlib.sha1(f"{path}|{st.st_size}|{st.st_mtime}".encode()).hexdigest()[:16]
    ext = ".jpg" if im.format == "JPEG" else ".png"
    out = os.path.join(_cache_dir(), key + ext)
    if not os.path.isfile(out):
        fixed = ImageOps.exif_transpose(im)
        if ext == ".jpg":
            fixed.convert("RGB").save(out, quality=95, subsampling=0, dpi=im.info.get("dpi", (300, 300)))
        else:
            fixed.save(out, dpi=im.info.get("dpi", (300, 300)))
    return out


def svg_to_pdf(path, local):
    """Turn an SVG drawing into a one-page PDF (it stays sharp at any size).
    Reads the original first, so pictures it links to next to it are still found."""
    key = hashlib.sha1(f"svg|{local}|{os.path.getmtime(local)}".encode()).hexdigest()[:20]
    out = os.path.join(_cache_dir(), key + ".pdf")
    if os.path.isfile(out):
        return out
    last = None
    for src in (path, local):
        try:
            with fitz.open(src) as sd:
                if len(sd) == 0 or sd[0].rect.width < 2 or sd[0].rect.height < 2 or \
                        not sd[0].get_drawings() and not sd[0].get_text().strip() and not sd[0].get_images():
                    raise ValueError("This SVG has no size or is empty.")
                pdf = sd.convert_to_pdf()
            with fitz.open("pdf", pdf) as d:
                d.save(out, garbage=3, deflate=True)
            return out
        except ValueError:
            raise
        except Exception as e:
            last = e
    raise ValueError(f"Couldn't read this SVG ({last}).")


def load_items(path, default_dpi=300, progress=None):
    """Return the printable items in a file (one per PDF page)."""
    ext = os.path.splitext(path)[1].lower()
    items = []
    if ext not in SUPPORTED_EXT:
        raise ValueError(f"RollPrint can't print {ext or 'this kind of'} files.")
    local = local_copy(path, progress)
    if ext == ".svg":
        local = svg_to_pdf(path, local)
        ext = ".pdf"
    if ext == ".pdf":
        with fitz.open(local) as doc:
            if doc.needs_pass:
                raise ValueError("This PDF is password-protected.")
            for i, pg in enumerate(doc):
                r = pg.rect
                if r.width > 1 and r.height > 1:
                    items.append(Item(path, i, "pdf", r.width / 72 * MM_PER_IN, r.height / 72 * MM_PER_IN,
                                      local=local if local != path else ""))
        if not items:
            raise ValueError("This PDF has no pages to print.")
        problems = check_pdf(local)
        for it in items:
            it.issues = problems
    elif ext in IMAGE_EXT:
        try:
            return _load_picture(path, local, default_dpi)
        except ValueError:
            raise
        except (OSError, SyntaxError, Image.DecompressionBombError) as e:
            raise ValueError("This picture file is damaged or incomplete (it may not have finished downloading)."
                             if "truncated" in str(e) or isinstance(e, SyntaxError) else f"Couldn't read this picture ({e}).")
    else:
        raise ValueError(f"RollPrint can't print {ext or 'this kind of'} files.")
    return items


def _load_picture(path, local, default_dpi):
    ext = os.path.splitext(path)[1].lower()
    items = []
    if True:
        with Image.open(local) as im:
            dpi = im.info.get("dpi") or (default_dpi, default_dpi)
            try:
                dx, dy = float(dpi[0]), float(dpi[1])
            except Exception:
                dx = dy = default_dpi
            if dx < 30 or dy < 30:      # missing or nonsense resolution
                dx = dy = default_dpi
            src = ""
            w, h = im.size
            try:
                orientation = im.getexif().get(0x0112, 1)
            except Exception:
                orientation = 1
            if orientation in (2, 3, 4, 5, 6, 7, 8):
                src = _upright_copy(local, im)
                if orientation in (5, 6, 7, 8):
                    w, h, dx, dy = h, w, dy, dx
            if ext in (".gif", ".webp", ".bmp") and not src:
                # PDF engines handle these poorly - convert once to PNG
                key = hashlib.sha1(f"{local}|{os.path.getmtime(local)}".encode()).hexdigest()[:16]
                src = os.path.join(_cache_dir(), key + ".png")
                if not os.path.isfile(src):
                    im.convert("RGBA").save(src, dpi=(dx, dy))
            if w < 2 or h < 2:
                raise ValueError("This picture is empty.")
            items.append(Item(path, 0, "image", w / dx * MM_PER_IN, h / dy * MM_PER_IN, src=src,
                              px_w=w, px_h=h, issues=check_picture(local),
                              local=local if local != path else ""))
    return items


_BASE14 = {"helvetica", "helvetica-bold", "helvetica-oblique", "helvetica-boldoblique", "times-roman",
           "times-bold", "times-italic", "times-bolditalic", "courier", "courier-bold", "courier-oblique",
           "courier-boldoblique", "symbol", "zapfdingbats", "arial", "arial-bold", "arialmt", "arial-boldmt",
           "timesnewroman", "timesnewromanps-boldmt", "timesnewromanpsmt", "couriernew"}


def check_pdf(path):
    """Look for things that make a PDF print wrongly. Returns a short message or ''."""
    notes = []
    try:
        with fitz.open(path) as doc:
            if getattr(doc, "is_repaired", False):
                notes.append("the PDF is damaged and had to be repaired - check the preview carefully")
            missing = set()
            for pg in doc.pages(0, min(len(doc), 50)):
                for f in pg.get_fonts(full=False):
                    ext, base = f[1], str(f[3]).split("+")[-1]
                    if ext == "n/a" and base.lower().replace(",", "-").replace(" ", "") not in _BASE14 and base:
                        missing.add(base)
            if missing:
                names = ", ".join(sorted(missing)[:3]) + ("…" if len(missing) > 3 else "")
                notes.append(f"it uses fonts that aren't included ({names}), so text may print in a different font")
    except Exception as e:
        notes.append(f"it couldn't be fully checked ({e})")
    return "; ".join(notes)


def check_picture(path):
    """Catch damaged or half-downloaded pictures. Returns a short message or ''."""
    try:
        with Image.open(path) as im:
            im.verify()
        with Image.open(path) as im:
            im.draft("RGB", (256, 256))
            im.load()
        return ""
    except Exception:
        return "the picture file looks damaged or incomplete - parts may be missing when printed"


def parse_pages(text, n):
    """'1-3, 5' -> [0, 1, 2, 4] (page indexes). Empty or 'all' means every page."""
    text = (text or "").strip().lower()
    if text in ("", "all"):
        return list(range(n))
    out = []
    for part in re.split(r"[,\s;]+", text):
        if not part:
            continue
        m = re.fullmatch(r"(\d+)\s*-\s*(\d*)", part)
        if m:
            a = int(m.group(1))
            b = int(m.group(2)) if m.group(2) else n
            rng = range(a, b + 1) if a <= b else range(a, b - 1, -1)
        elif part.isdigit():
            rng = [int(part)]
        else:
            raise ValueError(f"'{part}' isn't a page number or range")
        out.extend(i - 1 for i in rng if 1 <= i <= n)
    if not out:
        raise ValueError("none of those pages exist")
    return list(dict.fromkeys(out))


def expand_paths(paths):
    """Files as given, plus supported files inside any dropped folders."""
    out = []
    for p in paths:
        if os.path.isdir(p):
            for root, dirs, files in os.walk(p):
                dirs[:] = sorted(d for d in dirs if not d.startswith((".", "$")))
                for fn in sorted(files):
                    if os.path.splitext(fn)[1].lower() in SUPPORTED_EXT and not _skip_file(fn):
                        out.append(os.path.join(root, fn))
        elif os.path.isfile(p) and not _skip_file(p):
            out.append(p)
    return out


def item_box(it, s, room):
    """Width, height and image rotation of one printed piece, before turning on the roll."""
    iw, ih = max(it.w_mm, 1.0), max(it.h_mm, 1.0)
    rot = 0
    if (it.orient == "portrait" and iw > ih) or (it.orient == "landscape" and ih > iw):
        rot, iw, ih = 90, ih, iw
    wide = (iw > ih) if it.orient == "auto" else it.orient == "landscape"
    if it.size in ISO:
        a, b = ISO[it.size]
        w, h = (b, a) if wide else (a, b)
    elif it.size == "fill":
        w, h = room, ih * room / iw
    elif it.size == "custom":
        w, h = min(max(20.0, it.custom_w_mm), 50000.0), min(max(20.0, it.custom_h_mm), 50000.0)
        if (it.orient == "portrait" and w > h) or (it.orient == "landscape" and h > w):
            w, h = h, w
    elif it.size == "banner":
        w = min(max(50.0, it.banner_w_mm), 50000.0)
        h = ih * w / iw
    else:
        w, h = iw * s.scale_pct / 100.0, ih * s.scale_pct / 100.0
    return w, h, rot


def describe(it, s=None, short=False):
    shape = {"auto": "", "portrait": " portrait", "landscape": " landscape"}[it.orient]
    if it.size in ISO:
        txt = it.size + ("" if short else shape)
    elif it.size == "fill":
        txt = "Roll width" if short else "roll width" + shape
    elif it.size == "custom":
        w, h = item_box(it, s or Settings(), 0)[:2]
        txt = f"{w:.0f}\u00d7{h:.0f}" if short else f"custom {w:.0f} \u00d7 {h:.0f} mm"
    elif it.size == "banner":
        txt = "Banner" if short else f"banner {it.banner_w_mm:.0f} mm wide" + shape
    else:
        w, h = it.w_mm, it.h_mm
        if s is not None:
            w, h = w * s.scale_pct / 100, h * s.scale_pct / 100
        if (it.orient == "portrait" and w > h) or (it.orient == "landscape" and h > w):
            w, h = h, w
        txt = f"{w:.0f}\u00d7{h:.0f}" if short else f"{w:.0f} \u00d7 {h:.0f} mm"
    return txt


# --------------------------------------------------------------------------
# Layout
# --------------------------------------------------------------------------
def _bleed(s):
    """Bleed only makes sense when there's no white border."""
    return s.bleed_mm if s.border_mm <= 0 else 0.0


def _mark_offset(s):
    """Cut marks must start outside the bleed or they'd be printed over."""
    return max(s.mark_offset_mm, _bleed(s) + 1.0) if _bleed(s) > 0 else s.mark_offset_mm


def _pad(s):
    marks = (_mark_offset(s) + s.mark_len_mm) if s.crop_marks else 0.0
    return s.border_mm + max(_bleed(s), marks)


def _pack(pieces, s):
    """Pack pieces (item, w, h, rotated, scale, content_rot, extra) in rows down the roll,
    or across as many sheets as needed. Returns (placements, length of roll or sheet)."""
    pad = _pad(s)
    W = s.paper_width
    usable = W - 2 * s.edge_mm
    sheet_h = s.sheet_dims()[1] if s.sheet else None
    cutting = s.cut_each and not s.sheet
    if cutting:                                        # keep each file together, in the order added
        order = {}
        for p in pieces:
            order.setdefault(id(p[0]), len(order))
        pieces = sorted(pieces, key=lambda p: (order[id(p[0])], -p[2]))
    elif s.nest:
        pieces = sorted(pieces, key=lambda p: p[2], reverse=True)
    out, row = [], []
    x, y, shelf_h, page = s.edge_mm, s.edge_mm, 0.0, 0

    def flush():
        if not row:
            return
        right = max(p.x + p.w + pad for p in row)
        spare = (s.edge_mm + usable) - right
        shift = spare * {"left": 0.0, "center": 0.5, "right": 1.0}[s.align] if spare > 0 else 0.0
        for p in row:
            p.x += shift
        out.extend(row)
        row.clear()

    for it, w, h, rot, sc, crot, extra in pieces:
        fw, fh = w + 2 * pad, h + 2 * pad
        new_file = cutting and bool(row)        # every print (and every copy) gets its own piece
        if x > s.edge_mm and (new_file or not s.nest or x + fw > s.edge_mm + usable + 1e-6):
            flush()
            y += shelf_h + (2 * s.edge_mm if new_file else s.gap_mm)   # a cut goes in the middle
            x, shelf_h = s.edge_mm, 0.0
        if sheet_h is not None and y + fh > sheet_h - s.edge_mm + 1e-6 and (y > s.edge_mm or x > s.edge_mm):
            flush()                                    # doesn't fit on this sheet: start the next one
            page += 1
            x, y, shelf_h = s.edge_mm, s.edge_mm, 0.0
        row.append(Placement(it, x + pad, y + pad, w, h, rot, sc, crot, page_no=page, **extra))
        x += fw + s.gap_mm
        shelf_h = max(shelf_h, fh)
    flush()
    if not out:
        return [], 0.0
    if sheet_h is not None:
        return out, sheet_h
    return out, y + shelf_h + s.edge_mm


def cut_pieces(placements, length, s):
    """Split a roll layout into pieces the printer cuts apart: [(placements, piece length)].
    Without cutting it's the whole layout as one piece."""
    if s.sheet or not s.cut_each or not placements:
        return [(placements, length)]
    pad = _pad(s)
    groups = []
    for p in sorted(placements, key=lambda q: q.y):
        groups.append([p.item, [p]])
    cuts = [0.0]
    for (_, a), (_, b) in zip(groups, groups[1:]):
        bottom = max(q.y + q.h + pad for q in a)
        top = min(q.y - pad for q in b)
        cuts.append((bottom + top) / 2)
    cuts.append(length)
    out = []
    for k, (_, pls) in enumerate(groups):
        y0, y1 = cuts[k], cuts[k + 1]
        out.append(([replace(q, y=q.y - y0) for q in pls], y1 - y0))
    return out


def cut_lines(placements, length, s):
    """Where the printer will cut the roll (mm from the top), for the preview."""
    pieces = cut_pieces(placements, length, s)
    ys, y = [], 0.0
    for _, h in pieces[:-1]:
        y += h
        ys.append(y)
    return ys


def build_job_pdf(placements, length, s, progress=None):
    """The whole job as a PDF: one page per piece the printer cuts (or per sheet)."""
    pieces = cut_pieces(placements, length, s)
    if len(pieces) == 1:
        return build_pdf(placements, length, s, progress)
    out = fitz.open()
    try:
        for k, (pls, h) in enumerate(pieces):
            d = build_pdf(pls, h, s, (lambda f, k=k: progress((k + f) / len(pieces))) if progress else None)
            out.insert_pdf(d)
            d.close()
    except Exception:
        out.close()
        raise
    return out


def page_count(placements):
    return (max(p.page_no for p in placements) + 1) if placements else 0


def effective_dpi(p):
    """Pixels per inch the picture will actually print at (None for PDFs)."""
    it = p.item
    if it.kind != "image" or not it.px_w or not it.px_h:
        return None
    pw, ph = (it.px_h, it.px_w) if p.content_rot else (it.px_w, it.px_h)
    bw, bh = p.full if p.full else p.upright
    aspect = pw / ph
    fit_w = bw if bw / max(bh, 1e-6) <= aspect else bh * aspect
    return pw / (max(fit_w, 1e-6) / MM_PER_IN)


def banner_strips(w, h, room, overlap):
    """Split a banner w wide into strips no wider than room, overlapping for joining."""
    ov = min(max(0.0, overlap), room * 0.4)
    n = max(1, math.ceil((w - ov) / (room - ov) - 1e-9))
    sw = (w + (n - 1) * ov) / n
    return [(k * (sw - ov), k * (sw - ov) + sw, k + 1, n) for k in range(n)]


def layout(items, s):
    """Return (placements, roll_length_mm, warnings)."""
    pad = _pad(s)
    usable = s.paper_width - 2 * s.edge_mm
    room = usable - 2 * pad
    room_h = (s.sheet_dims()[1] - 2 * s.edge_mm - 2 * pad) if s.sheet else float("inf")
    items = [i for i in items if i.include]
    if not items:
        return [], 0.0, []
    if room <= 20 or room_h <= 20:
        return [], 0.0, ["Margins and cut marks are bigger than the paper."]

    def fits(a):
        return a <= room + 1e-6

    def ok(w, h):
        return w <= room + 1e-6 and h <= room_h + 1e-6

    def orient(w, h, mode):
        rot = False
        if s.auto_rotate:
            if mode == "long_across" and h > w and ok(h, w):
                rot = True
            elif mode == "short_across" and w > h and ok(h, w):
                rot = True
            if not ok(*((h, w) if rot else (w, h))) and ok(*((w, h) if rot else (h, w))):
                rot = not rot
        return rot

    best = None
    modes = ["as_is", "long_across", "short_across"] if s.auto_rotate else ["as_is"]
    for mode in modes:
        pieces, warn = [], []
        for it in items:
            w, h, crot = item_box(it, s, room)
            copies = max(1, int(it.copies))
            if it.size == "banner" and not s.sheet and not fits(w) and not (s.auto_rotate and fits(h)):
                for x0, x1, k, n in banner_strips(w, h, room, s.overlap_mm):
                    extra = {"clip": (x0, x1), "full": (w, h), "strip": (k, n)}
                    pieces.extend([(it, x1 - x0, h, False, 1.0, crot, extra)] * copies)
                continue
            rot = orient(w, h, mode) if it.size != "fill" else False
            ww, hh = (h, w) if rot else (w, h)
            sc = 1.0
            if not ok(ww, hh):
                if s.fit_to_roll:
                    sc = min(room / ww, room_h / hh, 1.0)
                    ww, hh = ww * sc, hh * sc
                else:
                    warn.append(f"{it.name} is bigger than the {'sheet' if s.sheet else 'roll'} and will be cut off "
                                "(shown in yellow in the preview).")
            pieces.extend([(it, ww, hh, rot, sc, crot, {})] * copies)
        placed, length = _pack(pieces, s)
        if best is None or length < best[1] - 1e-6:
            best = (placed, length, warn)
    placed, length, warn = best
    warnings = list(dict.fromkeys(warn))
    for p in placed:
        p.eff_dpi = effective_dpi(p)
        if p.scale < 0.999:
            warnings.append(f"{p.item.name} shrunk to {p.scale * 100:.0f}% to fit the "
                            f"{'sheet' if s.sheet else 'roll'}.")
        if p.item.issues:
            warnings.append(f"{p.item.name}: {p.item.issues}.")
        if p.eff_dpi is not None and p.eff_dpi < 100:
            warnings.append(f"{p.item.name} will look blurry at this size (about {p.eff_dpi:.0f} dpi) - "
                            "use a bigger picture or a smaller size.")
        elif p.eff_dpi is not None and p.eff_dpi < 150:
            warnings.append(f"{p.item.name} may look a little soft close up ({p.eff_dpi:.0f} dpi).")
        if p.strip and p.strip[0] == 1:
            warnings.append(f"{p.item.name} prints as {p.strip[1]} strips - trim and join them "
                            f"using the {s.overlap_mm:g} mm overlap.")
    if s.sheet and placed:
        n = page_count(placed)
        if n > 1:
            warnings.append(f"This job needs {n} {s.sheet_size} sheets.")
    elif length > 20000:
        warnings.append(f"This job needs {length / 1000:.1f} m of roll - check there's enough paper.")
    return placed, length, list(dict.fromkeys(warnings))


def cut_marks(p, s):
    """Line segments (x0, y0, x1, y1) in mm for one placement's cut marks."""
    b, o, L = s.border_mm, _mark_offset(s), s.mark_len_mm
    x0, y0, x1, y1 = p.x - b, p.y - b, p.x + p.w + b, p.y + p.h + b
    segs = []
    for cx, sx in ((x0, -1), (x1, 1)):
        for cy, sy in ((y0, -1), (y1, 1)):
            segs.append((cx + sx * o, cy, cx + sx * (o + L), cy))   # horizontal
            segs.append((cx, cy + sy * o, cx, cy + sy * (o + L)))   # vertical
    return segs


# --------------------------------------------------------------------------
# Output
# --------------------------------------------------------------------------
def _draw_content(page, r, it, rot, sources, image_xrefs):
    if it.kind == "pdf":
        src = sources.get(it.read_path)
        if src is None:
            src = sources[it.read_path] = fitz.open(it.read_path)
        page.show_pdf_page(r, src, it.page, rotate=rot)
    else:
        # embed each picture once per document, however many copies are printed
        key = (id(page.parent), it.render_path)
        xref = image_xrefs.get(key, 0)
        try:
            xref = page.insert_image(r, filename=None if xref else it.render_path, xref=xref, rotate=rot)
        except Exception:
            fixed = _readable_copy(it.render_path)
            if fixed is None:              # nothing usable: mark the spot instead of failing the whole job
                page.draw_rect(r, color=(0.6, 0.6, 0.6), fill=(0.93, 0.93, 0.93))
                page.insert_textbox(r, f"Couldn't read {os.path.basename(it.path)}", fontname="helv",
                                    fontsize=10, align=1)
                return
            xref = page.insert_image(r, filename=fixed, rotate=rot)
        image_xrefs[key] = xref


def _readable_copy(path):
    """Save whatever part of a damaged picture can still be read. None if nothing can."""
    from PIL import ImageFile
    key = hashlib.sha1(f"fix|{path}|{os.path.getmtime(path)}".encode()).hexdigest()[:16]
    out = os.path.join(_cache_dir(), key + ".png")
    if os.path.isfile(out):
        return out
    old = ImageFile.LOAD_TRUNCATED_IMAGES
    ImageFile.LOAD_TRUNCATED_IMAGES = True
    try:
        with Image.open(path) as im:
            ImageOps.exif_transpose(im).convert("RGBA" if "A" in im.getbands() else "RGB").save(out)
        return out
    except Exception:
        return None
    finally:
        ImageFile.LOAD_TRUNCATED_IMAGES = old


def banner_doc(it, s, w_mm, h_mm, content_rot, sources, image_xrefs):
    """The whole banner as one page, so strips can be cut out of it."""
    d = fitz.open()
    pg = d.new_page(width=mm2pt(w_mm), height=mm2pt(h_mm))
    _draw_content(pg, pg.rect, it, content_rot, sources, image_xrefs)
    if has_overlay(it, s):
        ov = overlay_doc(it, s, w_mm, h_mm)
        pg.show_pdf_page(pg.rect, ov, 0)
        ov.close()
    return d


def build_pdf(placements, length_mm, s, progress=None):
    """One long page the width of the roll with every print, its text and cut marks."""
    out = fitz.open()
    for _ in range(max(1, page_count(placements))):
        out.new_page(width=mm2pt(s.paper_width), height=mm2pt(max(length_mm, 10)))
    pages = [out[k] for k in range(len(out))]       # load after creating, so none go stale
    sources, image_xrefs, overlays, banners = {}, {}, {}, {}
    bleed = _bleed(s)
    try:
        n = len(placements)
        for i, p in enumerate(placements):
            page = pages[p.page_no]
            r = fitz.Rect(mm2pt(p.x), mm2pt(p.y), mm2pt(p.x + p.w), mm2pt(p.y + p.h))
            if p.clip:
                fw, fh = p.full
                key = (id(p.item), overlay_key(p.item, s), round(fw, 2), round(fh, 2))
                if key not in banners:
                    banners[key] = banner_doc(p.item, s, fw, fh, p.content_rot, sources, image_xrefs)
                page.show_pdf_page(r, banners[key], 0,
                                   clip=fitz.Rect(mm2pt(p.clip[0]), 0, mm2pt(p.clip[1]), mm2pt(fh)))
                k, total = p.strip
                label = f"{p.item.name}  -  strip {k} of {total}" + \
                    (f"  -  overlaps the next strip by {s.overlap_mm:g} mm" if k < total else "")
                page.insert_text((r.x0 + mm2pt(12), r.y1 + mm2pt(4)), label, fontname="helv",
                                 fontsize=6, color=(0.35, 0.35, 0.35))
            else:
                ri = r + (-mm2pt(bleed), -mm2pt(bleed), mm2pt(bleed), mm2pt(bleed)) if bleed else r
                _draw_content(page, ri, p.item, p.draw_rot, sources, image_xrefs)
                if has_overlay(p.item, s):
                    uw, uh = p.upright
                    key = (overlay_key(p.item, s), round(uw, 2), round(uh, 2))
                    if key not in overlays:
                        overlays[key] = overlay_doc(p.item, s, uw, uh)
                    page.show_pdf_page(r, overlays[key], 0, rotate=90 if p.rotated else 0)
            if progress:
                progress((i + 1) / max(n, 1) * 0.9)
        if s.crop_marks and placements:
            for k, page in enumerate(pages):
                shape = page.new_shape()
                for p in placements:
                    if p.page_no == k:
                        for x0, y0, x1, y1 in cut_marks(p, s):
                            shape.draw_line((mm2pt(x0), mm2pt(y0)), (mm2pt(x1), mm2pt(y1)))
                shape.finish(color=(0, 0, 0), width=0.4)
                shape.commit()
        try:
            out.subset_fonts()
        except Exception:
            pass
    except Exception:
        out.close()
        raise
    finally:
        for d in list(sources.values()) + list(overlays.values()) + list(banners.values()):
            d.close()
    return out


def test_strip_doc(s):
    """A short strip with a ruler and a 100 x 30 mm box to check size and cut marks."""
    W, H = (s.roll_width_mm, 75.0) if not s.sheet else s.sheet_dims()
    d = fitz.open()
    pg = d.new_page(width=mm2pt(W), height=mm2pt(H))
    x0, x1 = s.edge_mm, W - s.edge_mm
    sh = pg.new_shape()
    sh.draw_line((mm2pt(x0), mm2pt(12)), (mm2pt(x1), mm2pt(12)))
    mm = 0
    while x0 + mm <= x1 + 1e-6:
        tick = 6 if mm % 50 == 0 else (4 if mm % 10 == 0 else 2)
        sh.draw_line((mm2pt(x0 + mm), mm2pt(12)), (mm2pt(x0 + mm), mm2pt(12 + tick)))
        mm += 5
    sh.finish(color=(0, 0, 0), width=0.5)
    for m in range(0, int(x1 - x0) + 1, 50):
        pg.insert_text((mm2pt(x0 + m + 0.8), mm2pt(10.5)), f"{m}", fontname="helv", fontsize=7)
    pg.insert_text((mm2pt(x0), mm2pt(5.5)), "mm from the left printable edge", fontname="helv", fontsize=6,
                   color=(0.4, 0.4, 0.4))
    bx, by = (W - 100) / 2, 28
    box = fitz.Rect(mm2pt(bx), mm2pt(by), mm2pt(bx + 100), mm2pt(by + 30))
    pg.draw_rect(box, color=(0, 0, 0), width=0.5)
    for cx, sx in ((bx, -1), (bx + 100, 1)):
        for cy, sy in ((by, -1), (by + 30, 1)):
            pg.draw_line((mm2pt(cx + sx * 2), mm2pt(cy)), (mm2pt(cx + sx * 8), mm2pt(cy)), width=0.4)
            pg.draw_line((mm2pt(cx), mm2pt(cy + sy * 2)), (mm2pt(cx), mm2pt(cy + sy * 8)), width=0.4)
    pg.insert_textbox(box + (0, mm2pt(9), 0, 0), "This box should measure exactly\n100 mm \u00d7 30 mm",
                      fontname="helv", fontsize=9, align=1)
    for k, (name, col) in enumerate((("C", (0, 1, 1)), ("M", (1, 0, 1)), ("Y", (1, 1, 0)), ("K", (0, 0, 0)))):
        r = fitz.Rect(mm2pt(x0 + k * 14), mm2pt(30), mm2pt(x0 + k * 14 + 11), mm2pt(41))
        pg.draw_rect(r, color=None, fill=col)
    info = f"RollPrint test strip  -  {W:g} mm roll  -  {s.print_dpi} dpi  -  " \
           f"{time.strftime('%d %b %Y %H:%M')}"
    pg.insert_text((mm2pt(x0), mm2pt(H - 8)), info, fontname="helv", fontsize=7, color=(0.3, 0.3, 0.3))
    return d, H


# --------------------------------------------------------------------------
# Jobs (save and reopen a whole layout)
# --------------------------------------------------------------------------
_JOB_FIELDS = ("copies", "size", "orient", "title", "subtitle", "text_pos", "text_color", "text_band",
               "banner_w_mm", "custom_w_mm", "custom_h_mm", "include")


def save_job(path, items, s):
    base = os.path.dirname(os.path.abspath(path))
    data = {"app": APP_NAME, "format": 1, "version": APP_VERSION, "settings": asdict(s), "items": []}
    for it in items:
        d = {"path": os.path.abspath(it.path), "page": it.page}
        try:
            d["rel"] = os.path.relpath(it.path, base)
        except ValueError:          # different drive on Windows
            pass
        d.update({k: getattr(it, k) for k in _JOB_FIELDS})
        data["items"].append(d)
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2)
    os.replace(tmp, path)


def load_job(path):
    """Return (settings, items, list of files that couldn't be found)."""
    with open(path, encoding="utf-8") as f:
        data = json.load(f)
    if not isinstance(data, dict) or data.get("app") != APP_NAME:
        raise ValueError("This isn't a RollPrint job file.")
    base = os.path.dirname(os.path.abspath(path))
    s = settings_from(data.get("settings") or {})
    items, missing, loaded = [], [], {}
    for d in data.get("items") or []:
        if not isinstance(d, dict):
            continue
        cands = [d.get("path") or ""]
        if d.get("rel"):
            cands.append(os.path.join(base, d["rel"]))
        found = next((c for c in cands if c and os.path.isfile(c)), None)
        if not found:
            missing.append(os.path.basename(d.get("path") or d.get("rel") or "?"))
            continue
        try:
            if found not in loaded:
                loaded[found] = load_items(found)
            pages = loaded[found]
            idx = int(d.get("page", 0))
            if idx >= len(pages):
                missing.append(f"{os.path.basename(found)} page {idx + 1}")
                continue
            attrs = {}
            for k in _JOB_FIELDS:
                if k in d:
                    want = type(getattr(pages[idx], k))
                    try:
                        attrs[k] = want(d[k])
                    except (TypeError, ValueError):
                        pass
            items.append(replace(pages[idx], **attrs))
        except Exception as e:
            missing.append(f"{os.path.basename(found)} ({e})")
    return s, items, missing


def list_printers():
    if sys.platform != "win32":
        return [], None
    try:
        import win32print
        flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
        names = [p[2] for p in win32print.EnumPrinters(flags)]
    except Exception:
        log_error(traceback.format_exc())
        return [], None
    try:
        default = win32print.GetDefaultPrinter()
    except Exception:
        default = None
    jets = [n for n in names if "designjet" in n.lower()]
    ready = [n for n in jets if not printer_problem(n)]
    last = load_state().get("printer")
    if last in names:
        default = last
    elif ready or jets:
        default = (ready or jets)[0]
    return names, default


def printer_problem(name):
    """Plain-English reason Windows thinks a printer can't print, or "" if it looks fine."""
    if sys.platform != "win32" or not name:
        return ""
    try:
        import win32print
        h = win32print.OpenPrinter(name)
        try:
            info = win32print.GetPrinter(h, 2)
        finally:
            win32print.ClosePrinter(h)
    except Exception:
        return "Windows can't open this printer"
    status, attrs = info.get("Status", 0) or 0, info.get("Attributes", 0) or 0
    if attrs & 0x400 or status & 0x80:
        return "Windows says this printer is offline"
    if status & 0x1000:
        return "Windows says this printer isn't available"
    if status & 0x2:
        return "Windows says this printer has an error"
    if status & 0x1:
        return "This printer is paused in Windows"
    return ""


def _blank(pix):
    """True if a rendered strip is plain white."""
    try:
        return bool(pix.is_unicolor) and all(v >= 254 for v in pix.pixel(0, 0))
    except Exception:
        return False


JOB_STATUS = [(0x2, "has an error"), (0x400, "needs attention at the printer"), (0x40, "is waiting for paper"),
              (0x20, "can't reach the printer (offline)"), (0x1, "is paused"), (0x200, "is blocked"),
              (0x4, "is being cancelled"), (0x10, "is printing"), (0x8, "is being prepared (spooling)"),
              (0x80, "has printed"), (0x1000, "has finished")]
PRINTER_STATUS = [(0x2, "has an error"), (0x8, "has a paper jam"), (0x10, "is out of paper"),
                  (0x40, "has a paper problem"), (0x20, "wants paper loading by hand"), (0x80, "is offline"),
                  (0x1, "is paused"), (0x100000, "needs attention"), (0x40000, "is out of memory"),
                  (0x80000, "has its door open"), (0x1000, "is not available")]
PROBLEM_JOB = 0x2 | 0x400 | 0x40 | 0x20 | 0x1 | 0x200
PROBLEM_PRINTER = 0x2 | 0x8 | 0x10 | 0x40 | 0x20 | 0x80 | 0x1 | 0x100000 | 0x40000 | 0x80000 | 0x1000


def queue_report(printer, job_id):
    """What Windows' print queue says about our job and the printer.
    Returns (in_queue, problem, text)."""
    import win32print
    try:
        import win32timezone  # noqa: F401  (pywin32 needs it to read job times; named so the .exe includes it)
    except ImportError:
        pass
    h = win32print.OpenPrinter(printer)
    try:
        pstat = win32print.GetPrinter(h, 2).get("Status", 0) or 0
        jobs = win32print.EnumJobs(h, 0, 200, 1)
    finally:
        win32print.ClosePrinter(h)
    job = next((j for j in jobs if j.get("JobId") == job_id), None)
    pwords = [w for bit, w in PRINTER_STATUS if pstat & bit]
    if job is None:
        if pstat & PROBLEM_PRINTER:
            return False, True, "The printer " + " and ".join(pwords[:2]) + "."
        return False, False, "Windows has passed the job to the printer."
    jstat = job.get("Status", 0) or 0
    jwords = [w for bit, w in JOB_STATUS if jstat & bit]
    ahead = sum(1 for j in jobs if j.get("Position", 0) < job.get("Position", 0))
    text = "The job " + (" and ".join(jwords[:2]) if jwords else "is waiting in the queue") + "."
    if ahead:
        text += f" {ahead} other job{'s are' if ahead != 1 else ' is'} ahead of it."
    if pwords:
        text += " The printer " + " and ".join(pwords[:2]) + "."
    return True, bool(jstat & PROBLEM_JOB or pstat & PROBLEM_PRINTER), text


def print_windows(doc, printer, s, length_mm, progress=None):
    """Send every page of doc to a Windows printer at the exact paper size."""
    import win32con
    import win32gui
    import win32print
    from PIL import ImageWin

    page_w = doc[0].rect.width / 72 * MM_PER_IN
    page_h = doc[0].rect.height / 72 * MM_PER_IN
    h = win32print.OpenPrinter(printer)
    try:
        dm = win32print.GetPrinter(h, 2)["pDevMode"]
        if dm is None:   # some drivers only give their defaults at other levels
            for level in (9, 8):
                try:
                    dm = win32print.GetPrinter(h, level)["pDevMode"]
                except Exception:
                    dm = None
                if dm is not None:
                    break
        if dm is None:
            raise RuntimeError("The printer driver didn't provide its settings.")
        if s.sheet and s.sheet_size in DMPAPER and not s.sheet_landscape:
            dm.PaperSize = DMPAPER[s.sheet_size]
        else:
            dm.PaperSize = 256                       # DMPAPER_USER (custom size)
        dm.PaperWidth = int(round(page_w * 10))      # tenths of a mm
        dm.PaperLength = int(round(page_h * 10))
        dm.Orientation = 1                           # portrait: we draw landscape pages ourselves
        dm.Fields = dm.Fields | 0x1 | 0x2 | 0x4 | 0x8
        if s.color_mode != "color":
            dm.Color = 1                             # DMCOLOR_MONOCHROME - lets the printer save colour ink
            dm.Fields = dm.Fields | 0x800
        win32print.DocumentProperties(0, h, printer, dm, dm,
                                      win32con.DM_IN_BUFFER | win32con.DM_OUT_BUFFER)
    finally:
        win32print.ClosePrinter(h)

    hdc = win32gui.CreateDC("WINSPOOL", printer, dm)
    caps = win32print.GetDeviceCaps
    started = False
    try:
        dpix, dpiy = caps(hdc, 88), caps(hdc, 90)                         # LOGPIXELSX/Y
        phys_h = caps(hdc, 111)                                           # PHYSICALHEIGHT
        offx, offy = caps(hdc, 112), caps(hdc, 113)                       # PHYSICALOFFSETX/Y
        want_h = page_h / MM_PER_IN * dpiy
        if phys_h < want_h * 0.98:
            raise RuntimeError(
                f"The printer driver set the paper length to {phys_h / dpiy * MM_PER_IN:.0f} mm "
                f"instead of {page_h:.0f} mm. Use 'Save PDF' and print the PDF instead, "
                "or check the driver's paper size settings.")
        zoom = s.print_dpi / 72.0
        cs = fitz.csGRAY if s.color_mode != "color" else fitz.csRGB
        # render in strips of at most ~12 million pixels, so even Best quality on a 36" roll stays light on memory
        px_mm = s.print_dpi / MM_PER_IN
        band = max(5.0, min(100.0, 12e6 / max(1.0, page_w * px_mm * px_mm)))
        total = len(doc) * page_h
        done = 0.0
        job_id = win32print.StartDoc(hdc, (f"{APP_NAME} job", None, None, 0))
        started = True
        for page in doc:
            dl = page.get_displaylist()          # parse the page once, render many bands
            win32print.StartPage(hdc)
            y = 0.0
            while y < page_h - 1e-6:
                y1 = min(page_h, y + band)
                clip = fitz.Rect(0, mm2pt(y), page.rect.width, mm2pt(y1))
                pix = dl.get_pixmap(matrix=fitz.Matrix(zoom, zoom), clip=clip, alpha=False, colorspace=cs)
                if _blank(pix):              # nothing but white paper here: send nothing (much smaller job)
                    done += y1 - y
                    y = y1
                    if progress:
                        progress(done / total)
                    continue
                img = Image.frombytes("L" if cs is fitz.csGRAY else "RGB", (pix.width, pix.height), pix.samples)
                if s.color_mode == "bw":
                    img = img.point(lambda v: 255 if v > 160 else 0)
                dst = (-offx,
                       int(round(y / MM_PER_IN * dpiy)) - offy,
                       int(round(page_w / MM_PER_IN * dpix)) - offx,
                       int(round(y1 / MM_PER_IN * dpiy)) - offy)
                ImageWin.Dib(img).draw(int(hdc), dst)
                done += y1 - y
                y = y1
                if progress:
                    progress(done / total)
            win32print.EndPage(hdc)
        win32print.EndDoc(hdc)
        started = False
        return job_id
    finally:
        if started:
            try:
                win32print.AbortDoc(hdc)
            except Exception:
                pass
        win32gui.DeleteDC(hdc)


# --------------------------------------------------------------------------
# Print history
# --------------------------------------------------------------------------
LOG_FIELDS = ["date", "job", "prints", "paper", "metres", "sheets", "colour", "files"]


def log_path():
    return os.path.join(app_dir(), "print_history.csv")


def log_print(job, placements, s, length_mm):
    """Add a line to the print history (a CSV file that opens in Excel)."""
    try:
        os.makedirs(app_dir(), exist_ok=True)
        new = not os.path.isfile(log_path())
        files = sorted({p.item.name for p in placements})
        with open(log_path(), "a", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, fieldnames=LOG_FIELDS)
            if new:
                w.writeheader()
            w.writerow({"date": time.strftime("%Y-%m-%d %H:%M"), "job": job, "prints": len(placements),
                        "paper": f"{s.sheet_size} sheets" if s.sheet else f"{s.roll_width_mm:g} mm roll",
                        "metres": "" if s.sheet else f"{length_mm / 1000:.2f}",
                        "sheets": page_count(placements) if s.sheet else "",
                        "colour": {"color": "colour", "gray": "greyscale", "bw": "black & white"}[s.color_mode],
                        "files": "; ".join(files)[:500]})
    except OSError:
        log_error(traceback.format_exc())


def read_print_log():
    try:
        with open(log_path(), newline="", encoding="utf-8-sig") as f:
            return list(csv.DictReader(f))
    except (OSError, csv.Error):
        return []


# --------------------------------------------------------------------------
# Presets and app state
# --------------------------------------------------------------------------
def presets_path():
    return os.path.join(app_dir(), "presets.json")


DEFAULT_PRESETS = {
    "24 in roll": asdict(Settings()),
    "36 in roll": asdict(Settings(roll_width_mm=914.4)),
    "24 in roll - with cut marks": asdict(Settings(crop_marks=True)),
    "24 in roll - tight, no cutting": asdict(Settings(gap_mm=3.0, cut_each=False)),
}


def load_presets():
    try:
        with open(presets_path(), encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict) and data:
            out = {k: v for k, v in data.items() if isinstance(v, dict)}
            if not load_state().get("marks_off_108"):      # 1.0.8: cut marks now start off
                renamed = {"24 in roll - cut marks": "24 in roll", "36 in roll - cut marks": "36 in roll",
                           "24 in roll - no marks, tight": "24 in roll - tight"}
                out = {renamed.get(k, k): v for k, v in out.items()}
                for v in out.values():
                    v["crop_marks"] = False
                st = load_state()
                save_state(marks_off_108=True, preset=renamed.get(st.get("preset"), st.get("preset")))
                try:
                    save_presets(out)
                except OSError:
                    pass
            return out
    except (OSError, ValueError):
        pass
    return dict(DEFAULT_PRESETS)


def save_presets(presets):
    path = presets_path()
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(presets, f, indent=2)
    os.replace(tmp, path)       # never leaves a half-written file


def settings_from(d):
    """Settings from a saved dict, ignoring unknown or broken values."""
    base = asdict(Settings())
    for f in fields(Settings):
        if f.name in d:
            try:
                base[f.name] = f.type(d[f.name]) if f.type is not bool else bool(d[f.name])
            except (TypeError, ValueError):
                pass
    return Settings(**base).clean()


def load_state():
    try:
        with open(os.path.join(app_dir(), "state.json"), encoding="utf-8") as f:
            d = json.load(f)
            return d if isinstance(d, dict) else {}
    except (OSError, ValueError):
        return {}


def save_state(**changes):
    d = load_state()
    d.update(changes)
    try:
        os.makedirs(app_dir(), exist_ok=True)
        with open(os.path.join(app_dir(), "state.json"), "w", encoding="utf-8") as f:
            json.dump(d, f, indent=2)
    except OSError:
        pass


# --------------------------------------------------------------------------
# Updates from GitHub releases
# --------------------------------------------------------------------------
def parse_version(v):
    nums = [int(n) for n in re.findall(r"\d+", str(v))[:3]]
    return tuple(nums + [0] * (3 - len(nums)))


def latest_release(repo, timeout=10):
    """Details of the newest published release of a GitHub project."""
    if not re.fullmatch(r"[\w.-]+/[\w.-]+", repo or ""):
        raise ValueError("The GitHub project should look like owner/name.")
    req = urllib.request.Request(f"https://api.github.com/repos/{repo}/releases/latest",
                                 headers={"Accept": "application/vnd.github+json",
                                          "User-Agent": f"{APP_NAME}/{APP_VERSION}"})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            data = json.load(r)
    except urllib.error.HTTPError as e:
        if e.code == 404:
            raise ValueError("No published versions were found for that GitHub project.") from None
        raise ValueError(f"GitHub answered with an error ({e.code}).") from None
    except urllib.error.URLError as e:
        raise ValueError(f"Couldn't reach GitHub - check the internet connection ({e.reason}).") from None
    asset = next((a for a in data.get("assets") or [] if str(a.get("name", "")).lower() == "rollprint.exe"), None)
    return {"version": str(data.get("tag_name") or "0").lstrip("vV"),
            "notes": data.get("body") or "",
            "page": data.get("html_url") or f"https://github.com/{repo}/releases",
            "asset_url": asset and asset.get("browser_download_url"),
            "asset_size": asset and asset.get("size"),
            "digest": asset and asset.get("digest")}


def download_update(rel, progress=None):
    """Download and check the new RollPrint.exe; returns its path in a temporary folder."""
    url = rel.get("asset_url") or ""
    if not url.startswith("https://github.com/"):
        raise ValueError("The download link doesn't point at GitHub.")
    dest = os.path.join(tempfile.mkdtemp(prefix="RollPrint-update-"), "RollPrint.exe")
    h = hashlib.sha256()
    size = int(rel.get("asset_size") or 0)
    got = 0
    req = urllib.request.Request(url, headers={"User-Agent": f"{APP_NAME}/{APP_VERSION}"})
    with urllib.request.urlopen(req, timeout=30) as r, open(dest, "wb") as f:
        while True:
            chunk = r.read(256 * 1024)
            if not chunk:
                break
            f.write(chunk)
            h.update(chunk)
            got += len(chunk)
            if progress and size:
                progress(min(got / size, 1.0))
    with open(dest, "rb") as f:
        if f.read(2) != b"MZ":
            raise ValueError("The downloaded file isn't a Windows program.")
    if size and got != size:
        raise ValueError("The download was incomplete.")
    digest = str(rel.get("digest") or "")
    if digest.startswith("sha256:") and digest[7:].lower() != h.hexdigest():
        raise ValueError("The download didn't match GitHub's checksum.")
    return dest


def fresh_env():
    """Settings for starting a new copy of RollPrint.exe. Without this the new copy reuses the
    old copy's temporary folder, which is deleted as the old copy closes ("Failed to load Python DLL")."""
    env = dict(os.environ)
    for k in list(env):
        if k.startswith("_PYI_") or k.startswith("_MEI") or k in ("TCL_LIBRARY", "TK_LIBRARY", "TKPATH"):
            env.pop(k, None)
    env["PYINSTALLER_RESET_ENVIRONMENT"] = "1"
    return env


def start_swap(new_exe, exe):
    """Replace exe with new_exe once RollPrint has closed, then start it again."""
    bat = os.path.join(os.path.dirname(new_exe), "finish-update.bat")
    with open(bat, "w", encoding="utf-8") as f:
        f.write("@echo off\r\nchcp 65001 >nul\r\n"
                f'set "NEW={new_exe}"\r\nset "EXE={exe}"\r\n'
                "for /l %%i in (1,1,60) do (\r\n"
                '  move /y "%NEW%" "%EXE%" >nul 2>nul && goto done\r\n'
                "  ping -n 2 127.0.0.1 >nul\r\n)\r\n"
                "echo RollPrint could not be updated - the old version is still in place.\r\npause\r\nexit /b 1\r\n"
                ':done\r\nstart "" "%EXE%"\r\n')
    subprocess.Popen(["cmd", "/c", bat], creationflags=0x08000000 | 0x00000200, close_fds=True, env=fresh_env())


# --------------------------------------------------------------------------
# Help text and tooltips
# --------------------------------------------------------------------------
HP_DRIVER_URL = "https://support.hp.com/gb-en/product/details/hp-designjet-t520-printer-series/5263079"

HELP_TOPICS = [
    ("start", "Start", """# Welcome to RollPrint
RollPrint lays out your PDFs and pictures on the printer roll as posters, adds cut marks, and prints them through the normal printer driver.

# The three steps
- 1. Add your files: drag them onto step 1, or click the box to choose. Each page of a PDF becomes its own print.
- 2. Choose the paper: pick the roll that's in the printer and switch the layout options on or off.
- 3. Print: check the printer and press Print. Or press Save PDF to keep a copy.

# The preview
The big picture on the right shows the roll exactly as it will print. The top of the roll comes out of the printer first, and the dashed lines are the edges of the roll. Use the - Fit + buttons (or Ctrl + mouse wheel) to zoom. Click a poster in the preview to select it.

# Tips
- Hover over any button or setting to see what it does.
- Right-click a file for quick options; double-click it to add text.
- The Light / Dark button in the top corner switches the colours.
- Press F1 at any time to open this guide."""),
    ("posters", "Posters", """# Choosing a poster size
Click a file, then pick a size under it:
- Original: prints at the size saved in the file.
- A4 to A0: the picture is fitted inside that paper size and centred. The cut marks sit at the exact poster size, so trimming gives a true A1, A2 and so on.
- Roll: makes the print as wide as the roll allows.
- Banner: for prints wider than the roll - see "Jobs & banners".

# Portrait or landscape
- Same as file: keeps the picture the way it is (best for most posters).
- Portrait or Landscape: forces the shape. If the picture doesn't match, it is turned to fit, so check the preview.

# Copies
Use the - and + on each file. Click the cross in the corner to remove a file.

# Adding text
Select a file and press Aa Text (or double-click the file). Type a title and an optional second line, such as the date, time and place. Choose top or bottom and a colour. The band behind the text keeps it readable on busy photos.

# Logo and footer
In step 2, Logo and footer puts your logo in a corner and a footer line (for example the charity name and number) on every print. Press Save under Saved settings so it's there next time.

# Several files at once
Hold Ctrl and click to pick several files (or Shift to pick a run of them), then change their size, shape or text together. Ctrl+A picks them all."""),
    ("paper", "Paper", """# Roll or sheets
Choose Roll to print on the roll, or Sheets to print on single A4, A3 or A2 sheets from the tray. With sheets, RollPrint fits as many prints on each sheet as it can and adds more sheets as needed.

# Line up
Left, Centre or Right sets where each row of prints sits across the paper.

# Roll width
Pick the roll that is loaded in the printer: 24 inch (609.6 mm) or 36 inch (914.4 mm). For anything else choose Other and type the width in millimetres.

# Layout switches
- Cut marks: small corner marks showing where to trim each print.
- Fit side by side: packs prints across the roll to save paper.
- Turn to save paper: may print some posters sideways on the roll. Once cut out, they are the same poster.
- Shrink if too wide: otherwise anything wider than the roll gets cut off.
- Logo and footer: adds your logo and footer line to every print.

# More settings
- Blank edge of roll: space left at the roll edges (the printer can't print right to the edge).
- Space between prints: room for your guillotine or scissors.
- White border inside cut line: a white frame kept around each print after cutting.
- Print size (%): makes original-size prints bigger or smaller.
- Print quality (dpi): 300 is right for most posters; 150 is faster for drafts.

# Saved settings
Set things up the way you like, press Save and give it a name such as "A1 posters". Next time, just pick it from the list."""),
    ("jobs", "Jobs & banners", """# Saving jobs
Save a whole job - the files, their sizes, text, copies and the paper settings - with File > Save job (Ctrl+S). Open it again next time with File > Open job or Open recent job, and just press Print. Great for posters you make every month. If you move the poster files, keep them next to the job file and RollPrint will still find them.

# Undo
Changed or removed the wrong thing? Press Ctrl+Z to undo and Ctrl+Y to redo, or use the Edit menu.

# Banners bigger than the roll
Pick Banner as the size and type the finished width. If it's wider than the roll, RollPrint prints it in strips. Each strip overlaps the next a little (10 mm, see More settings) and has a small label underneath saying which strip it is. Trim one strip along its cut line, lay it over the next using the overlap, and tape or glue them together.

# Blurry picture warnings
If a picture doesn't have enough detail for the size you chose, its tile shows an orange warning and the preview area explains. Use a bigger version of the picture, or print it smaller. Over 150 dpi looks sharp; under 100 dpi looks blurry.

# Choosing pages and their order
When you add a PDF with more than 4 pages, RollPrint asks which pages you want (for example 1-3, 5). Right-click a file to leave it out of this print without removing it, or to move it earlier or later. You can also drag a tile onto another tile to move it there. The order matters most when "Fit side by side" is off.

# Checking files
RollPrint checks each file as it's added. Damaged pictures, damaged PDFs and PDFs whose fonts aren't included get an orange warning, so you can fix them before wasting paper.

# Bleed
Set "Bleed past the cut line" in More settings (3 mm is usual) so pictures run slightly past the cut marks. Then a slightly crooked cut never leaves a thin white edge. Bleed is ignored when you use a white border.

# Paper left on the roll
Type how much paper is on the roll (or press New roll). RollPrint counts it down each time you print and warns you before a job that won't fit."""),
    ("print", "Printing", """# Test strip first
Press Test strip in step 3 to print a short strip with a ruler and a box. Measure the box: it should be exactly 100 x 30 mm. If it is, everything you print will be the right size.

# Printing
Check the printer in step 3 and press Print. RollPrint tells you how much roll the job will use before it starts.

# Colour and quality
Greyscale and Black & white save colour ink - handy for drafts and text-only notices. Fast prints quicker; Best shows the finest detail but takes longer.

# Areas in yellow
If part of a print is shaded yellow in the preview, it falls outside the area the printer can print and will be cut off. Switch on "Shrink if too wide", choose a smaller size or use wider paper.

# Print history
File > Print history shows what's been printed and how much paper it used this month. "Open in Excel" opens the full list.

# Save PDF
Saves the whole laid-out roll as one PDF (in colour, whatever the colour setting). Useful for keeping a copy, sending to someone else, or printing from Acrobat if the Print button has trouble.

# Cutting
Cut along the line between each pair of cut marks. If you set a white border, it is inside the cut line and stays on the poster.

# Saving paper
- Leave Fit side by side and Turn to save paper switched on.
- Use the 36 inch roll for A0 posters - they don't fit a 24 inch roll.
- The figures above the preview show how much roll each layout uses, so you can try options and compare."""),
    ("driver", "Driver", """# Why the driver matters
RollPrint prints through the printer's normal Windows driver, so the HP DesignJet T520 driver needs to be installed on this computer. HP doesn't allow its driver to be bundled with other programs, so it's installed separately - once.

# Installing it
- Easiest: plug the printer in (or connect it to the same network), then open Windows Settings, go to Printers & scanners and choose Add device. Windows often installs the driver by itself.
- Otherwise: press "Get the HP driver" in step 3 (or the button below). It opens HP's support page for the T520. Download the driver for your version of Windows and run it.
- When it's installed, press the refresh arrow next to the printer list in step 3.

# Still not showing?
Make sure the printer is switched on and connected, then restart RollPrint."""),
    ("trouble", "Problems", """# The Print button says the paper length was changed
The printer driver didn't accept the roll length. Press Save PDF and print that file from Acrobat with the printer driver instead.

# Nothing comes out of the printer
- Check the printer is on, has paper and is selected in step 3.
- Print a test page from the printer's own menu to check the printer and cartridges are working.

# A picture prints the wrong size
Pictures carry a resolution (dpi) that sets their size. Pictures without one are treated as 300 dpi. Use a poster size (A4 to A0) or Roll width instead, or change Print size (%) in More settings.

# A print is shrunk or cut off
Look for the orange message above the preview. The print is wider than the roll - choose a smaller size or a wider roll.

# Windows says "Windows protected your PC"
The app isn't signed. Click More info, then Run anyway.

# Updates
Help > Check for updates looks for a newer RollPrint. Set the GitHub project once in Settings > Updates; after that RollPrint checks by itself once a day and asks before installing anything. If RollPrint.exe is in a protected folder (like Program Files) it can't update itself - keep it in Documents or on the Desktop.

# Something went wrong
Details of any error are saved in error.log in the settings folder (Help > About shows where). Send that file to whoever looks after RollPrint."""),
    ("keys", "Shortcuts", """# Shortcuts
- Ctrl+O: add files
- Ctrl+T: text on the selected files
- Ctrl+Z / Ctrl+Y: undo / redo
- Ctrl+N: new job
- Ctrl+S: save job (Ctrl+Shift+S: save as)
- Ctrl+Shift+O: open job
- Ctrl+E: save as PDF
- Ctrl+P: print
- Ctrl+A: select all files
- Delete: remove the selected files
- Ctrl + mouse wheel over the preview: zoom
- Double-click a file: add or edit its text
- Right-click a file: quick options
- F1: open this guide

# Bigger text
View > Text size makes everything in RollPrint larger. RollPrint restarts to apply it."""),
]

TIPS = {
    "Save": "Save the current paper and layout settings under a name",
    "Delete": "Delete the selected saved settings",
    "⚙  More settings…": "Edges, gaps, borders, size and print quality",
    "★  Logo and footer…": "Your logo and a footer line on every print",
    "Save PDF": "Save the whole laid-out roll as one PDF file (Ctrl+E)",
    "New roll\u2026": "Loaded a new roll? Enter how many metres it holds",
    "Bleed past the cut line (mm)": "Pictures run this far past the cut marks so trimming never leaves a white edge",
    "Banner strip overlap (mm)": "How much banner strips overlap so you can join them",
    "Check now": "Look for a newer version on GitHub now",
    "Aa  Text…": "Add a title, date or place to the selected files (Ctrl+T)",
    "↻": "Look for printers again (e.g. after installing a driver)",
    "Get the HP driver": "Open HP's download page for the DesignJet T520 driver",
    "Remove text": "Take the text off the selected files",
    "Reset to defaults": "Put these settings back to how they started",
    "Choose…": "Pick a logo picture (PNG with a transparent background looks best)",
    "No logo": "Stop using a logo",
    "Top": "Put the text at the top of the print",
    "Bottom": "Put the text at the bottom of the print",
    "Band behind the text (easier to read on photos)": "A see-through strip behind the text",
    "Add to every print": "Turn the logo and footer on or off for all prints",
    "Blank edge of roll (mm)": "Space left at both edges of the roll",
    "Space between prints (mm)": "Room between prints for cutting",
    "White border inside cut line (mm)": "A white frame kept around each print after cutting",
    "Print size (%)": "Make original-size prints bigger or smaller",
    "Cut mark length (mm)": "How long each cut mark is",
    "Gap before cut marks (mm)": "Space between the print and its cut marks",
    "Print quality (dpi)": "300 suits most posters; 150 is quicker for drafts",
    "Title": "Big bold line, e.g. the event name",
    "Second line": "Smaller line, e.g. date, time and place",
    "Colour": "Text colour - the band behind it changes to suit",
    "Corner": "Which corner the logo goes in",
    "Logo size (% of width)": "How wide the logo is compared with the print",
    "Footer text": "Small line along the bottom of every print",
}


# --------------------------------------------------------------------------
# GUI
# --------------------------------------------------------------------------
LIGHT = dict(win="#e8ecf2", card="#fafafa", shadow="#d6dce6", line="#dde3ec", ink="#1d2433",
             muted="#6b7385", faint="#a7afbd", accent="#2563eb", accent_soft="#e4ecff",
             seg_bg="#eceff4", seg_on="#ffffff", stage="#eef1f6", roll_shadow="#c7cfdb",
             warn="#9a5b00", ok="#1a7f37", err="#c62828", tip_bg="#fffbe6", tip_fg="#222222",
             tile="#ffffff", tile_img="#eef1f6", dash="#9db7f5", help_bg="#ffffff", help_h="#1f3b6e",
             warn_soft="#fff1d6")
DARK = dict(win="#111316", card="#1c1c1c", shadow="#08090b", line="#30353d", ink="#e8ecf3",
            muted="#9aa3b4", faint="#5d6573", accent="#4f8cff", accent_soft="#1f2d47",
            seg_bg="#262a31", seg_on="#3a3f48", stage="#16191d", roll_shadow="#000000",
            warn="#f0b45a", ok="#5fd27a", err="#ff6b6b", tip_bg="#2b2f36", tip_fg="#eeeeee",
            tile="#24272d", tile_img="#1a1d22", dash="#4c6aa8", help_bg="#1e2126", help_h="#8fb5ff",
            warn_soft="#3a2c12")

SIZE_SEGMENTS = [("original", "Original"), ("A4", "A4"), ("A3", "A3"), ("A2", "A2"),
                 ("A1", "A1"), ("A0", "A0"), ("fill", "Roll"), ("custom", "Custom"), ("banner", "Banner")]
SHAPE_SEGMENTS = [("auto", "Same as file"), ("portrait", "Portrait"), ("landscape", "Landscape")]
ROLL_SEGMENTS = [("609.6", "24″ roll"), ("914.4", "36″ roll"), ("custom", "Other…")]
_SCALE = [1.0]       # screen scaling (1.0 = 100 %, 1.5 = 150 % ...)


def U(x):
    """Pixels at the current screen scaling, so the window stays crisp and in proportion."""
    return int(round(x * _SCALE[0]))


def LEFT_W():
    return U(480)


def TILE_W():
    return U(140)


def TILE_H():
    return U(178)


def round_rect(c, x1, y1, x2, y2, r, **kw):
    r = max(0, min(r, (x2 - x1) / 2, (y2 - y1) / 2))
    pts = [x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r, x2, y2,
           x2 - r, y2, x1 + r, y2, x1, y2, x1, y2 - r, x1, y1 + r, x1, y1]
    return c.create_polygon(pts, smooth=True, **kw)


def _make_dpi_aware():
    """Without this, Windows stretches the window on high-resolution screens and it looks blurry."""
    if sys.platform != "win32":
        return
    try:
        import ctypes
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)   # Windows 8.1+
        except Exception:
            ctypes.windll.user32.SetProcessDPIAware()      # older Windows
    except Exception:
        pass


def run_gui(initial_files=()):
    _make_dpi_aware()
    import queue
    import threading
    import tkinter as tk
    import tkinter.font as tkfont
    import webbrowser
    from tkinter import ttk, filedialog, messagebox, simpledialog
    from PIL import ImageTk

    try:  # optional: drag and drop
        from tkinterdnd2 import TkinterDnD, DND_FILES
        BaseTk = TkinterDnD.Tk
    except Exception:
        TkinterDnD, DND_FILES, BaseTk = None, None, tk.Tk
    try:
        import sv_ttk
    except Exception:
        sv_ttk = None

    # ------------------------------------------------------------------
    class Card(tk.Canvas):
        """Rounded card with a soft shadow; put widgets in .inner"""

        def __init__(self, master, app, width=None, pad=16, radius=14):
            width = width or LEFT_W()
            pad, radius = U(pad), U(radius)
            super().__init__(master, width=width, height=60, highlightthickness=0, bd=0)
            self.app, self.pad, self.r = app, pad, radius
            self.inner = ttk.Frame(self)
            self.win = self.create_window(pad, pad, window=self.inner, anchor="nw", width=width - 2 * pad)
            self.inner.bind("<Configure>", self._sync, add="+")
            self.bind("<Configure>", lambda e: self.redraw(), add="+")
            for w in (self, self.inner):
                w.bind("<Button-1>", lambda e: app.focus_set(), add="+")
            app.redrawers.append(self.redraw)

        def _sync(self, _e=None):
            h = self.inner.winfo_reqheight() + 2 * self.pad + U(3)
            if int(float(self.cget("height"))) != h:
                self.configure(height=h)
            self.redraw()

        def redraw(self):
            if not self.winfo_exists():
                return
            P = self.app.P
            self.configure(bg=P["win"])
            self.delete("bg")
            w, h = int(float(self.cget("width"))), int(float(self.cget("height")))
            round_rect(self, 1, U(3), w - 1, h - 1, self.r, fill=P["shadow"], outline="", tags="bg")
            round_rect(self, 1, 1, w - 1, h - U(3), self.r, fill=P["card"], outline=P["line"], tags="bg")
            self.tag_lower("bg")

    # ------------------------------------------------------------------
    class Segmented(tk.Canvas):
        """A strip of options where one is chosen, like a modern toggle bar."""

        def __init__(self, master, app, options, command, height=32, size=9):
            # start narrow and let pack/grid stretch it, so strips placed side by side share the space fairly
            super().__init__(master, height=U(height), width=U(60), highlightthickness=0, bd=0, cursor="hand2")
            self.app, self.options, self.command, self.size = app, options, command, size
            self.value, self.enabled, self.hover = None, True, None
            self.bind("<Configure>", lambda e: self.redraw())
            self.bind("<Button-1>", self._click)
            self.bind("<Motion>", self._motion)
            self.bind("<Leave>", lambda e: self._set_hover(None))
            app.redrawers.append(self.redraw)

        def set(self, value, enabled=True):
            if (value, enabled) != (self.value, self.enabled):
                self.value, self.enabled = value, enabled
                self.redraw()

        def _index(self, x):
            w = self.winfo_width()
            n = len(self.options)
            return max(0, min(n - 1, int((x - 3) / max(1, (w - 6) / n))))

        def _set_hover(self, i):
            if i != self.hover:
                self.hover = i
                self.redraw()

        def _motion(self, e):
            self._set_hover(self._index(e.x) if self.enabled else None)

        def _click(self, e):
            self.app.focus_set()
            if not self.enabled:
                return
            v = self.options[self._index(e.x)][0]
            self.value = v
            self.redraw()
            self.command(v)

        def redraw(self):
            if not self.winfo_exists():
                return
            P, fam = self.app.P, self.app.fam
            self.configure(bg=P["card"], cursor="hand2" if self.enabled else "arrow")
            self.delete("all")
            w, h = self.winfo_width(), self.winfo_height()
            if w < 10:
                return
            round_rect(self, 0, 0, w, h, U(9), fill=P["seg_bg"], outline="")
            n = len(self.options)
            sw = (w - 6) / n
            for i, (v, lbl) in enumerate(self.options):
                x0 = 3 + i * sw
                on = self.enabled and v == self.value
                if on:
                    round_rect(self, x0 + 1, 3, x0 + sw - 1, h - 3, U(7), fill=P["seg_on"], outline=P["line"])
                elif self.enabled and i == self.hover:
                    round_rect(self, x0 + 1, 3, x0 + sw - 1, h - 3, U(7), fill=P["line"], outline="")
                col = P["ink"] if on else (P["muted"] if self.enabled else P["faint"])
                self.create_text(x0 + sw / 2, h / 2, text=lbl, fill=col,
                                 font=(fam, self.size, "bold" if on else "normal"))

    # ------------------------------------------------------------------
    class Pill(tk.Label):
        """Small rounded-looking label, optionally clickable."""

        def __init__(self, master, app, text="", command=None):
            super().__init__(master, text=text, padx=U(12), pady=U(4), bd=0, highlightthickness=1,
                             font=(app.fam, 9), cursor="hand2" if command else "arrow")
            self.app = app
            if command:
                self.bind("<Button-1>", lambda e: command())
            app.theme_widget(self, bg="card", fg="ink", highlightbackground="line")

    # ------------------------------------------------------------------
    class Tile(tk.Canvas):
        """One file: thumbnail, name, size badge, copies stepper and remove cross."""

        def __init__(self, master, app, item):
            super().__init__(master, width=TILE_W(), height=TILE_H(), highlightthickness=0, bd=0, cursor="hand2")
            self.app, self.item, self.hover = app, item, False
            self.bind("<Button-1>", self._click)
            self.bind("<B1-Motion>", self._drag)
            self.bind("<ButtonRelease-1>", self._drop)
            self._press, self._dragging = None, False
            self.bind("<Double-Button-1>", lambda e: app.open_text())
            self.bind("<Button-3>", self._menu)
            self.bind("<Enter>", lambda e: self._hover(True))
            self.bind("<Leave>", lambda e: self._hover(False))
            self.tag_bind("minus", "<Button-1>", lambda e: app.bump(-1, [self.item]))
            self.tag_bind("plus", "<Button-1>", lambda e: app.bump(1, [self.item]))
            self.tag_bind("rm", "<Button-1>", lambda e: app.after_idle(lambda: app.remove_items([self.item])))
            app.add_drop_target(self)
            self.redraw()

        def _hover(self, on):
            if self.winfo_exists():
                self.hover = on
                self.redraw()

        def _click(self, e):
            self.app.focus_set()               # leave any text box, so Delete / Ctrl+Z act on the files
            hit = self.find_withtag("current")
            self._press, self._dragging = None, False
            if hit and set(self.gettags(hit[0])) & {"minus", "plus", "rm"}:
                return
            self._press = (e.x_root, e.y_root)
            self.app.select_click(self.item, ctrl=bool(e.state & 0x4), shift=bool(e.state & 0x1))

        def _drag(self, e):
            if self._press and not self._dragging and \
                    abs(e.x_root - self._press[0]) + abs(e.y_root - self._press[1]) > U(10):
                self._dragging = True
                self.app.configure(cursor="fleur")
                self.app.set_status("Drop the file on another tile to move it there.")

        def _drop(self, e):
            if not self._dragging:
                return
            self._dragging, self._press = False, None
            self.app.configure(cursor="")
            w = self.winfo_containing(e.x_root, e.y_root)
            while w is not None and not isinstance(w, (Tile, AddTile)):
                w = getattr(w, "master", None)
            if isinstance(w, Tile) and w is not self:
                self.app.move_item(self.item, before=w.item)
            elif isinstance(w, AddTile):
                self.app.move_item(self.item, before=None)
            self.app.set_status("")

        def _menu(self, e):
            if self.item not in self.app.sel:
                self.app.select_only([self.item])
            self.app.ctx.tk_popup(e.x_root, e.y_root)

        def redraw(self, force=False):
            if not self.winfo_exists():
                return
            P, fam, it = self.app.P, self.app.fam, self.item
            sel = it in self.app.sel
            sig = (sel, self.hover, it.copies, it.size, it.orient, it.include, it.has_text, it.issues,
                   round(self.app.dpi_by_item.get(id(it)) or 0), describe(it, self.app.cur_settings, short=True),
                   self.app.dark, it.banner_w_mm, it.custom_w_mm, it.custom_h_mm)
            if not force and sig == getattr(self, "_sig", None):
                return
            self._sig = sig
            self.configure(bg=P["card"])
            self.delete("all")
            w, h = TILE_W(), TILE_H()
            round_rect(self, 1, 1, w - 1, h - 1, U(12), fill=P["accent_soft"] if sel else P["tile"],
                       outline=P["accent"] if sel else (P["muted"] if self.hover else P["line"]),
                       width=2 if sel else 1)
            round_rect(self, U(8), U(8), w - U(8), U(112), U(8), fill=P["tile_img"], outline="")
            img = self.app.tile_image(it)
            if img is not None:
                self.create_image(w / 2, U(60), image=img)
            f = self.app.font_small_bold
            name = it.name
            if f.measure(name) > w - U(16):
                while name and f.measure(name + "…") > w - U(16):
                    name = name[:-1]
                name += "…"
            self.create_text(U(9), U(126), text=name, anchor="w", fill=P["ink"], font=f)
            # size badge (amber with a warning sign if the picture will print blurry)
            dpi = self.app.dpi_by_item.get(id(it))
            blurry = (dpi is not None and dpi < 100) or bool(it.issues)
            core = describe(it, self.app.cur_settings, short=True)
            room = w - U(84)
            badge = core
            for cand in (("\u26a0 " if blurry else "") + core + (" \u270e" if it.has_text else ""),
                         ("\u26a0 " if blurry else "") + core, core):
                if self.app.font_badge.measure(cand) + U(14) <= room:
                    badge = cand
                    break
            bw = min(self.app.font_badge.measure(badge) + U(14), room)
            round_rect(self, U(8), U(142), U(8) + bw, U(162), U(10),
                       fill=P["warn_soft"] if blurry else (P["accent_soft"] if not sel else P["card"]), outline="")
            self.create_text(U(8) + bw / 2, U(152), text=badge, fill=P["warn"] if blurry else P["accent"],
                             font=self.app.font_badge, width=bw)
            # copies stepper
            x2 = w - U(8)
            round_rect(self, x2 - U(62), U(141), x2, U(163), U(7), fill=P["card"], outline=P["line"])
            self.create_rectangle(x2 - U(62), U(141), x2 - U(42), U(163), fill=P["card"], outline="", tags="minus")
            self.create_text(x2 - U(52), U(152), text="−", fill=P["ink"], font=(fam, 10, "bold"), tags="minus")
            self.create_text(x2 - U(31), U(152), text=str(it.copies), fill=P["ink"], font=(fam, 9, "bold"))
            self.create_rectangle(x2 - U(20), U(142), x2 - 1, U(162), fill=P["card"], outline="", tags="plus")
            self.create_text(x2 - U(10), U(152), text="+", fill=P["ink"], font=(fam, 10, "bold"), tags="plus")
            if not it.include:            # left out of the print: fade it and say so
                self.create_rectangle(U(8), U(8), w - U(8), U(112), fill=P["tile"], outline="", stipple="gray75")
                round_rect(self, w / 2 - U(40), U(48), w / 2 + U(40), U(72), U(10), fill=P["ink"], outline="")
                self.create_text(w / 2, U(60), text="Left out", fill=P["card"], font=self.app.font_badge)
            if self.hover or sel:
                self.create_oval(w - U(27), U(5), w - U(7), U(25), fill=P["card"], outline=P["line"], tags="rm")
                self.create_text(w - U(17), U(15), text="✕", fill=P["muted"], font=(fam, 8), tags="rm")
            if it.issues:
                self.app.tip_text[self] = f"Check this file: {it.issues}."
            elif blurry:
                self.app.tip_text[self] = (f"This picture will print at about {dpi:.0f} dpi and look blurry. "
                                           "Use a bigger picture or a smaller size.")
            else:
                self.app.tip_text.pop(self, None)

    # ------------------------------------------------------------------
    class AddTile(tk.Canvas):
        def __init__(self, master, app, big=False):
            h = U(112) if big else TILE_H()
            w = LEFT_W() - U(32) if big else TILE_W()
            super().__init__(master, width=w, height=h, highlightthickness=0, bd=0, cursor="hand2")
            self.app, self.big = app, big
            self.bind("<Button-1>", lambda e: app.add_files())
            self.bind("<Configure>", lambda e: self.redraw())
            app.add_drop_target(self)
            self.redraw()

        def redraw(self):
            if not self.winfo_exists():
                return
            P, fam = self.app.P, self.app.fam
            self.configure(bg=P["card"])
            self.delete("all")
            w, h = int(float(self.cget("width"))), int(float(self.cget("height")))
            round_rect(self, 2, 2, w - 2, h - 2, U(12), fill=P["accent_soft"], outline=P["dash"],
                       dash=(5, 3), width=2)
            if self.big:
                dnd = "Drag PDFs or pictures here" if TkinterDnD else "Click to choose files"
                self.create_text(w / 2, h / 2 - U(10), text=dnd, fill=P["accent"], font=(fam, 11, "bold"))
                self.create_text(w / 2, h / 2 + U(14), text="or click to choose  ·  PDF, SVG, JPG, PNG, TIFF",
                                 fill=P["muted"], font=(fam, 9))
            else:
                self.create_text(w / 2, h / 2 - U(8), text="＋", fill=P["accent"], font=(fam, 18, "bold"))
                self.create_text(w / 2, h / 2 + U(18), text="Add files", fill=P["accent"], font=(fam, 10, "bold"))

    # ------------------------------------------------------------------
    class App(BaseTk):
        def __init__(self):
            super().__init__()
            self.withdraw()
            self.text_size = float(load_state().get("text_size", 1.0) or 1.0)
            if self.text_size != 1.0:                 # bigger text: scale every font and size together
                self.tk.call("tk", "scaling", float(self.tk.call("tk", "scaling")) * self.text_size)
            _SCALE[0] = max(1.0, min(4.0, self.winfo_fpixels("1i") / 96.0))
            self.title(f"RollPrint {APP_VERSION}")
            sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
            self.geometry(f"{min(U(1320), sw - 40)}x{min(U(880), sh - 90)}+20+10")
            g = re.fullmatch(r"(\d+)x(\d+)\+(-?\d+)\+(-?\d+)", str(load_state().get("geometry", "")))
            if g:
                gw, gh, gx, gy = map(int, g.groups())
                if 400 <= gw <= sw and 300 <= gh <= sh and -20 <= gx <= sw - 200 and -20 <= gy <= sh - 200:
                    self.geometry(f"{gw}x{gh}+{gx}+{gy}")      # where it was last time
            self.minsize(min(U(1000), sw - 40), min(U(560), sh - 90))
            self.report_callback_exception = self._on_error
            self.protocol("WM_DELETE_WINDOW", self._close)
            try:
                self._icon = ImageTk.PhotoImage(Image.open(resource("RollPrint.png")))
                self.iconphoto(True, self._icon)
            except Exception:
                self._icon = None

            state = load_state()
            self.dark = bool(state.get("dark"))
            self.themed, self.redrawers = [], []
            self.items, self.sel, self.anchor = [], [], None
            self.thumbs, self.tile_imgs = {}, {}
            self._pdf_cache = {}
            self.compose_cache = OrderedDict()
            self.tkimgs = []
            self.placements, self.length, self.warnings = [], 0.0, []
            self.cur_settings = Settings()
            self.zoom = 1.0
            self._pending = None
            self._busy = False
            self.text_win = self.brand_win = self.adv_win = self.help_win = self.upd_win = None
            self.history, self.future = [], []
            self._last_snap = self._saved_snap = None
            self.job_path = None
            self.dpi_by_item, self.tip_text = {}, {}
            self.roll_left_var = tk.StringVar(value=state.get("roll_left_m") or "")
            self.banner_var = tk.StringVar()
            self._update_q = queue.Queue()
            self.presets = load_presets()
            self.vars = {f.name: (tk.BooleanVar() if f.type is bool else tk.StringVar())
                         for f in fields(Settings)}
            self.roll_choice = tk.StringVar()

            self._fonts()
            self._apply_theme(initial=True)
            self._build()
            for v in self.vars.values():
                v.trace_add("write", lambda *a: self.schedule())
            name = state.get("preset") if state.get("preset") in self.presets else next(iter(self.presets), None)
            if name:
                self.preset_var.set(name)
                self.load_preset()
            else:
                self.apply_settings(Settings())
            self._menus()
            self._shortcuts()
            self._auto_tips(self)
            self.add_paths(initial_files)
            self.refresh_files()
            self.recolor()
            self.deiconify()
            self.schedule()
            self.roll_left_var.trace_add("write", lambda *a: (save_state(roll_left_m=self.roll_left_var.get().strip()),
                                                              self.schedule()))
            self.after(700, self.maybe_welcome)
            self.after(3000, clean_cache)
            self.after(4000, lambda: self.check_updates(manual=False))

        def _close(self):
            if self._busy:
                messagebox.showinfo("RollPrint", "Please wait until printing or saving has finished.")
                return
            if not self._ok_to_discard():
                return
            try:
                if self.state() == "normal":
                    save_state(geometry=self.geometry())
            except tk.TclError:
                pass
            self.destroy()

        def _dirty(self):
            return bool(self.items) and self._last_snap is not None and self._last_snap != self._saved_snap

        def _ok_to_discard(self):
            """Ask to save the job first if there are unsaved changes. False = cancel."""
            if not self._dirty():
                return True
            ans = messagebox.askyesnocancel("RollPrint", "Save this job before you go on?\n\n"
                                                         "You can open it again later from File > Open job.")
            if ans is None:
                return False
            if ans:
                return self.save_job()
            return True

        # ---------------- errors ----------------
        def _on_error(self, exc, val, tb):
            text = "".join(traceback.format_exception(exc, val, tb))
            log_error(text)
            messagebox.showerror("RollPrint", f"Something went wrong:\n\n{val}\n\n"
                                              f"The details were saved to error.log in\n{app_dir()}")

        # ---------------- theme ----------------
        def _fonts(self):
            fam = tkfont.nametofont("TkDefaultFont").actual("family")
            if sys.platform == "win32":
                fam = "Segoe UI"
            self.fam = fam
            self.font_small_bold = tkfont.Font(family=fam, size=9, weight="bold")
            self.font_badge = tkfont.Font(family=fam, size=8, weight="bold")

        def _apply_theme(self, initial=False):
            st = ttk.Style(self)
            self.sv = sv_ttk is not None
            if self.sv:
                sv_ttk.set_theme("dark" if self.dark else "light")
            elif initial:
                for t in ("vista", "clam"):
                    if t in st.theme_names():
                        st.theme_use(t)
                        break
            P = dict(DARK if self.dark else LIGHT)
            P["card"] = st.lookup("TFrame", "background") or P["card"]   # cards match the theme exactly
            self.P = P
            fam = self.fam
            st.configure("Title.TLabel", font=(fam, 17, "bold"))
            st.configure("Step.TLabel", font=(fam, 12, "bold"))
            st.configure("Hint.TLabel", font=(fam, 9), foreground=P["muted"])
            st.configure("Small.TLabel", font=(fam, 8, "bold"), foreground=P["muted"])
            st.configure("Big.Accent.TButton", font=(fam, 12, "bold"), padding=(10, 8))
            st.configure("Warn.TLabel", foreground=P["warn"], font=(fam, 9))
            if not self.sv:
                st.configure("Accent.TButton", foreground="white", background=P["accent"])
            self.configure(bg=P["win"])

        def theme_widget(self, w, **opts):
            """Register a plain Tk widget whose colours follow the theme (values are palette keys)."""
            self.themed.append((w, opts))
            w.configure(**{k: self.P[v] for k, v in opts.items()})
            return w

        def recolor(self):
            for w, opts in self.themed:
                try:
                    if w.winfo_exists():
                        w.configure(**{k: self.P[v] for k, v in opts.items()})
                except tk.TclError:
                    pass
            for fn in list(self.redrawers):
                try:
                    fn()
                except tk.TclError:
                    pass
            for t in self.tiles:
                t.redraw(force=True)
            for w in self.files_area.winfo_children():
                for c in [w] + list(w.winfo_children()):
                    if isinstance(c, AddTile):
                        c.redraw()
            self.theme_btn.configure(text="☀  Light" if self.dark else "☾  Dark")
            self.compose_cache.clear()
            self.schedule()

        def toggle_theme(self):
            self.dark = not self.dark
            save_state(dark=self.dark)
            for w in (self.help_win,):
                if w is not None and w.winfo_exists():
                    w.destroy()
            self._apply_theme()
            self.recolor()

        # ---------------- layout of the window ----------------
        def _build(self):
            root = self.theme_widget(tk.Frame(self), bg="win")
            root.pack(fill="both", expand=True, padx=18, pady=(10, 16))
            root.columnconfigure(1, weight=1)
            root.rowconfigure(1, weight=1)

            # header
            head = self.theme_widget(tk.Frame(root), bg="win")
            head.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 10))
            if self._icon is not None:
                self._head_icon = ImageTk.PhotoImage(Image.open(resource("RollPrint.png")).resize((34, 34)))
                self.theme_widget(tk.Label(head, image=self._head_icon), bg="win").pack(side="left")
            self.theme_widget(tk.Label(head, text="RollPrint", font=(self.fam, 17, "bold")),
                              bg="win", fg="ink").pack(side="left", padx=(10, 0))
            self.theme_widget(tk.Label(head, text="Posters on your roll printer, in three steps",
                                       font=(self.fam, 10)), bg="win", fg="muted").pack(side="left", padx=12, pady=(5, 0))
            hb = Pill(head, self, "?  Help", lambda: self.open_help("start"))
            hb.pack(side="right")
            self.tip(hb, "Open the help guide (F1)")
            self.theme_btn = Pill(head, self, "", self.toggle_theme)
            self.theme_btn.pack(side="right", padx=8)
            self.tip(self.theme_btn, "Switch between light and dark colours")

            # left column (scrolls on short screens)
            lwrap = self.lwrap = self.theme_widget(tk.Frame(root), bg="win")
            lwrap.grid(row=1, column=0, sticky="nsw", padx=(0, 16))
            lwrap.rowconfigure(0, weight=1)
            self.lcan = lcan = self.theme_widget(tk.Canvas(lwrap, highlightthickness=0, bd=0, width=LEFT_W() + U(6),
                                                           yscrollincrement=U(20)), bg="win")
            self.lsb = lsb = ttk.Scrollbar(lwrap, orient="vertical", command=lcan.yview)
            lcan.configure(yscrollcommand=lsb.set)
            lcan.grid(row=0, column=0, sticky="ns")
            left = self.theme_widget(tk.Frame(lcan), bg="win")
            lcan.create_window(0, 0, window=left, anchor="nw")

            def fit_left(_e=None):
                lcan.configure(scrollregion=(0, 0, left.winfo_reqwidth(), left.winfo_reqheight()))
                if left.winfo_reqheight() > lcan.winfo_height() + 2:
                    lsb.grid(row=0, column=1, sticky="ns")
                else:
                    lsb.grid_remove()
                    lcan.yview_moveto(0)
            left.bind("<Configure>", fit_left)
            lcan.bind("<Configure>", fit_left)

            self._build_files(left)
            self._build_paper(left)
            self._build_print(left)
            self._build_preview(root)

        def _step_head(self, parent, num, title, topic):
            head = ttk.Frame(parent)
            head.pack(fill="x", pady=(0, 10))
            badge = tk.Canvas(head, width=U(26), height=U(26), highlightthickness=0, bd=0)
            badge.pack(side="left")

            def draw_badge():
                badge.configure(bg=self.P["card"])
                badge.delete("all")
                badge.create_oval(1, 1, U(26) - 1, U(26) - 1, fill=self.P["accent"], outline="")
                badge.create_text(U(13), U(13), text=num, fill="white", font=(self.fam, 10, "bold"))
            draw_badge()
            self.redrawers.append(draw_badge)
            ttk.Label(head, text="  " + title, style="Step.TLabel").pack(side="left")
            q = Pill(head, self, "?", lambda: self.open_help(topic))
            q.configure(padx=7, pady=0)
            self.theme_widget(q, bg="card", fg="muted", highlightbackground="line")
            q.pack(side="right")
            self.tip(q, "Help with this step")
            return head

        def _build_files(self, left):
            card = Card(left, self)
            card.pack(pady=(0, 14))
            body = card.inner
            self._step_head(body, "1", "Add your files", "posters")
            self.files_area = ttk.Frame(body)
            self.files_area.pack(fill="x")
            self.tiles = []
            self.add_drop_target(body)

            self.sel_label = ttk.Label(body, text="", style="Small.TLabel")
            self.sel_label.pack(anchor="w", pady=(12, 6))
            self.size_seg = Segmented(body, self, SIZE_SEGMENTS, lambda v: self.set_item_opts(size=v))
            self.size_seg.pack(fill="x")
            self.tip(self.size_seg, "Print size for the selected files: original, an A4-A0 poster, or the roll width")
            row = ttk.Frame(body)
            row.pack(fill="x", pady=(6, 0))
            self.text_btn = ttk.Button(row, text="Aa  Text…", command=self.open_text)
            self.text_btn.pack(side="right", padx=(6, 0))
            self.shape_seg = Segmented(row, self, SHAPE_SEGMENTS, lambda v: self.set_item_opts(orient=v))
            self.shape_seg.pack(side="left", fill="x", expand=True)
            self.tip(self.shape_seg, "Same as file keeps the picture as it is; Portrait or Landscape turns it to fit")
            self.banner_row = ttk.Frame(body)
            ttk.Label(self.banner_row, text="Banner width").pack(side="left")
            bsp = ttk.Spinbox(self.banner_row, textvariable=self.banner_var, from_=100, to=50000, increment=100, width=8)
            bsp.pack(side="left", padx=(8, 4))
            ttk.Label(self.banner_row, text="mm", style="Hint.TLabel").pack(side="left")
            ttk.Label(self.banner_row, text="Wider than the roll? It prints in strips to join.",
                      style="Hint.TLabel").pack(side="right")
            self.tip(bsp, "Finished width of the banner. The height follows the picture's shape.")
            self.banner_var.trace_add("write", lambda *a: self._banner_changed())
            self.custom_row = ttk.Frame(body)
            self.custom_w_var, self.custom_h_var = tk.StringVar(), tk.StringVar()
            ttk.Label(self.custom_row, text="Width").pack(side="left")
            csw = ttk.Spinbox(self.custom_row, textvariable=self.custom_w_var, from_=20, to=50000, increment=10, width=7)
            csw.pack(side="left", padx=(6, 4))
            ttk.Label(self.custom_row, text="\u00d7  Height").pack(side="left")
            csh = ttk.Spinbox(self.custom_row, textvariable=self.custom_h_var, from_=20, to=50000, increment=10, width=7)
            csh.pack(side="left", padx=(6, 4))
            ttk.Label(self.custom_row, text="mm", style="Hint.TLabel").pack(side="left")
            self.tip(csw, "Finished width of the print in mm. The picture is fitted inside without stretching.")
            self.tip(csh, "Finished height of the print in mm. The picture is fitted inside without stretching.")
            for v in (self.custom_w_var, self.custom_h_var):
                v.trace_add("write", lambda *a: self._custom_changed())
            self._syncing = False

        def _build_paper(self, left):
            card = Card(left, self)
            card.pack(pady=(0, 14))
            body = card.inner
            self._step_head(body, "2", "Paper and layout", "paper")
            pr = ttk.Frame(body)
            pr.pack(fill="x", pady=(0, 8))
            ttk.Label(pr, text="Saved settings").pack(side="left")
            self.preset_var = tk.StringVar()
            self.preset_box = ttk.Combobox(pr, textvariable=self.preset_var, state="readonly",
                                           values=list(self.presets), width=14)
            self.preset_box.pack(side="left", padx=8, fill="x", expand=True)
            self.preset_box.bind("<<ComboboxSelected>>", lambda e: self.load_preset())
            self.tip(self.preset_box, "Settings you've saved - pick one to use it")
            ttk.Button(pr, text="Save", command=self.save_preset).pack(side="left")
            ttk.Button(pr, text="Delete", command=self.delete_preset).pack(side="left", padx=(4, 0))

            self.paper_seg = Segmented(body, self, [("roll", "Roll"), ("sheet", "Sheets (tray)")],
                                       lambda v: self.vars["paper"].set(v))
            self.paper_seg.pack(fill="x", pady=(0, 6))
            self.tip(self.paper_seg, "Print on the roll, or on single sheets (A4-A2) fed from the tray or by hand")
            self.sheet_row = ttk.Frame(body)
            self.sheet_seg = Segmented(self.sheet_row, self, [(k, k) for k in SHEETS],
                                       lambda v: self.vars["sheet_size"].set(v))
            self.sheet_seg.pack(side="left", fill="x", expand=True)
            self.sheet_or = Segmented(self.sheet_row, self, [("0", "Portrait"), ("1", "Landscape")],
                                      lambda v: self.vars["sheet_landscape"].set(v == "1"))
            self.sheet_or.pack(side="left", fill="x", expand=True, padx=(6, 0))
            self.tip(self.sheet_seg, "Sheet size. Several prints share a sheet when they fit; RollPrint adds sheets as needed.")
            rr = ttk.Frame(body)
            self.roll_row = rr
            rr.pack(fill="x", pady=(0, 4))
            self.roll_seg = Segmented(rr, self, ROLL_SEGMENTS, self._roll_changed)
            self.roll_seg.pack(side="left", fill="x", expand=True)
            self.tip(self.roll_seg, "The roll in the printer: 24 inch (609.6 mm), 36 inch (914.4 mm - needed for A0), "
                                    "or any width")
            self.custom_entry = ttk.Entry(rr, textvariable=self.vars["roll_width_mm"], width=7)
            self.custom_lbl = ttk.Label(rr, text="mm", style="Hint.TLabel")
            self.tip(self.custom_entry, "Roll or sheet width in millimetres")
            lr = ttk.Frame(body)
            self.left_row = lr
            lr.pack(fill="x", pady=(4, 4))
            ttk.Label(lr, text="Paper left on roll").pack(side="left")
            le = ttk.Entry(lr, textvariable=self.roll_left_var, width=6)
            le.pack(side="left", padx=(8, 4))
            ttk.Label(lr, text="m", style="Hint.TLabel").pack(side="left")
            ttk.Button(lr, text="New roll\u2026", command=self.new_roll).pack(side="right")
            self.tip(le, "How much paper is left. RollPrint counts it down as you print and warns you "
                         "before a job that won't fit. Leave empty to switch this off.")

            al = ttk.Frame(body)
            al.pack(fill="x", pady=(6, 4))
            ttk.Label(al, text="Line up").pack(side="left")
            self.align_seg = Segmented(al, self, [("left", "Left"), ("center", "Centre"), ("right", "Right")],
                                       lambda v: self.vars["align"].set(v), height=28)
            self.align_seg.pack(side="left", fill="x", expand=True, padx=(10, 0))
            self.tip(self.align_seg, "Where each row of prints sits across the paper")
            sw_style = "Switch.TCheckbutton" if self.sv else "TCheckbutton"
            for var, title, hint in (("cut_each", "Cut between prints", "The printer cuts after each print, copies too"),
                                     ("crop_marks", "Cut marks", "Corner marks showing where to trim"),
                                     ("nest", "Fit side by side", "Packs prints across the roll"),
                                     ("auto_rotate", "Turn to save paper", "Some prints may come out sideways"),
                                     ("fit_to_roll", "Shrink if too wide", "Instead of cutting prints off"),
                                     ("brand_on", "Logo and footer", None)):
                r = ttk.Frame(body)
                r.pack(fill="x", pady=3)
                txt = ttk.Frame(r)
                txt.pack(side="left", fill="x", expand=True)
                ttk.Label(txt, text=title).pack(anchor="w")
                h = ttk.Label(txt, text=hint or "", style="Hint.TLabel")
                h.pack(anchor="w")
                if var == "brand_on":
                    self.brand_hint = h
                cb = ttk.Checkbutton(r, variable=self.vars[var], style=sw_style)
                cb.pack(side="right")
                self.tip(r, {"cut_each": "Every print comes out as its own piece of paper, including each copy "
                                         "and each banner strip. Turn off to fit prints side by side and save paper. "
                                         "(Roll only; the printer's cutter must be on.)",
                             "crop_marks": "Small corner marks showing where to trim each print",
                             "nest": "Pack prints side by side across the roll to use less paper",
                             "auto_rotate": "Turn prints when it saves paper - they're the same once cut",
                             "fit_to_roll": "Shrink anything wider than the roll instead of cutting it off",
                             "brand_on": "Put your logo and footer line on every print"}[var])
            br = ttk.Frame(body)
            br.pack(fill="x", pady=(8, 0))
            ttk.Button(br, text="⚙  More settings…", command=self.open_adv).pack(side="left")
            ttk.Button(br, text="★  Logo and footer…", command=self.open_brand).pack(side="left", padx=(6, 0))

        def _build_print(self, left):
            card = Card(left, self)
            card.pack()
            body = card.inner
            self._step_head(body, "3", "Print", "print")
            self.driver_box = ttk.Frame(body)
            ttk.Label(self.driver_box, text="⚠  The HP DesignJet driver isn't installed on this computer.",
                      style="Warn.TLabel", wraplength=LEFT_W() - U(60), justify="left").pack(anchor="w")
            db = ttk.Frame(self.driver_box)
            db.pack(anchor="w", pady=(4, 8))
            ttk.Button(db, text="Get the HP driver", command=lambda: webbrowser.open(HP_DRIVER_URL)).pack(side="left")
            ttk.Button(db, text="How to install", command=lambda: self.open_help("driver")).pack(side="left", padx=6)
            pf = ttk.Frame(body)
            pf.pack(fill="x")
            ttk.Label(pf, text="Printer").pack(side="left")
            self._print_opts = []
            self.printer_var = tk.StringVar()
            self.printer_box = ttk.Combobox(pf, textvariable=self.printer_var, state="readonly")
            self.printer_box.pack(side="left", fill="x", expand=True, padx=8)
            self.tip(self.printer_box, "Your roll printer (e.g. the DesignJet). RollPrint remembers the one you pick.")
            self.printer_box.bind("<<ComboboxSelected>>", lambda e: self.printer_chosen())
            ttk.Button(pf, text="↻", width=3, command=self.refresh_printers).pack(side="left")
            self.pf = pf
            self.printer_note = ttk.Label(body, foreground="#b45309", wraplength=380, justify="left")
            for label, var, opts, tiptext in (
                    ("Colour", "color_mode", [("color", "Colour"), ("gray", "Greyscale"), ("bw", "Black & white")],
                     "Greyscale and black & white save colour ink - good for drafts and text-only notices"),
                    ("Quality", "print_dpi", [("150", "Fast"), ("300", "Normal"), ("600", "Best")],
                     "Fast is quicker for drafts; Best takes longer but shows fine detail")):
                r = ttk.Frame(body)
                r.pack(fill="x", pady=(8, 0))
                ttk.Label(r, text=label, width=8).pack(side="left")
                seg = Segmented(r, self, opts, lambda v, var=var: self.vars[var].set(v), height=28)
                seg.pack(side="left", fill="x", expand=True)
                self.tip(seg, tiptext)
                self._print_opts.append((var, seg))
            bf = ttk.Frame(body)
            bf.pack(fill="x", pady=(10, 0))
            self.print_btn = ttk.Button(bf, text="Print", style="Big.Accent.TButton", command=self.do_print)
            self.print_btn.pack(side="left", fill="x", expand=True)
            self.tip(self.print_btn, "Send the layout to the printer (Ctrl+P)")
            ttk.Button(bf, text="Save PDF", command=self.save_pdf).pack(side="left", padx=(8, 0), fill="y")
            tsb = ttk.Button(body, text="\u25a4  Test strip", command=self.test_strip)
            tsb.pack(anchor="w", pady=(8, 0))
            self.tip(tsb, "Print a short strip with a ruler and a 100 \u00d7 30 mm box to check size and cut marks")
            self.status = ttk.Label(body, text="", wraplength=LEFT_W() - U(40), justify="left")
            self.status.pack(fill="x", pady=(8, 0))
            self.refresh_printers()

        def _build_preview(self, root):
            right = self.theme_widget(tk.Frame(root), bg="win")
            right.grid(row=1, column=1, sticky="nsew")
            right.rowconfigure(2, weight=1)
            right.columnconfigure(0, weight=1)
            ph = self.theme_widget(tk.Frame(right), bg="win")
            ph.grid(row=0, column=0, sticky="ew")
            self.theme_widget(tk.Label(ph, text="Preview", font=(self.fam, 13, "bold")),
                              bg="win", fg="ink").pack(side="left", padx=(0, 12))
            self.pill_count = Pill(ph, self)
            self.pill_roll = Pill(ph, self)
            self.pill_width = Pill(ph, self)
            self.pill_left = Pill(ph, self)
            for p in (self.pill_count, self.pill_roll, self.pill_width):
                p.pack(side="left", padx=(0, 6))
            self.warn = self.theme_widget(tk.Label(ph, text="", font=(self.fam, 9), justify="left", anchor="w"),
                                          bg="win", fg="warn")
            self.warn.pack(side="left", padx=(8, 0), fill="x", expand=True)
            self.warn_full = self.theme_widget(tk.Label(right, text="", font=(self.fam, 9), justify="left", anchor="w"),
                                               bg="win", fg="warn")
            self.warn_full.grid(row=1, column=0, sticky="ew", pady=(4, 6))

            stage = self.stage = self.theme_widget(tk.Frame(right, highlightthickness=1, bd=0), bg="stage",
                                      highlightbackground="line")
            stage.grid(row=2, column=0, sticky="nsew")
            stage.rowconfigure(0, weight=1)
            stage.columnconfigure(0, weight=1)
            self.canvas = self.theme_widget(tk.Canvas(stage, highlightthickness=0, bd=0, yscrollincrement=U(20),
                                                      xscrollincrement=U(20)), bg="stage")
            self.canvas.grid(row=0, column=0, sticky="nsew")
            self.vs = ttk.Scrollbar(stage, orient="vertical", command=self.canvas.yview)
            self.hs = ttk.Scrollbar(stage, orient="horizontal", command=self.canvas.xview)
            self.canvas.configure(yscrollcommand=self.vs.set, xscrollcommand=self.hs.set)
            self.canvas.bind("<Configure>", lambda e: self.schedule(80))
            self.add_drop_target(self.canvas)
            zb = self.theme_widget(tk.Frame(stage), bg="stage")
            zb.place(relx=1.0, rely=1.0, x=-24, y=-14, anchor="se")
            for txt, fn, tiptext in (("−", lambda: self.set_zoom(self.zoom / 1.25), "Zoom out"),
                                     ("Fit", lambda: self.set_zoom(1.0), "Fit the whole roll"),
                                     ("+", lambda: self.set_zoom(self.zoom * 1.25), "Zoom in (or Ctrl + mouse wheel)")):
                b = Pill(zb, self, txt, fn)
                b.pack(side="left", padx=2)
                self.tip(b, tiptext)
            self.hover_tag = None

        # ---------------- drag and drop ----------------
        def add_drop_target(self, w):
            if TkinterDnD is None:
                return
            try:
                w.drop_target_register(DND_FILES)
                w.dnd_bind("<<Drop>>", self._on_drop)
            except Exception:
                pass

        def _on_drop(self, e):
            if self._busy:
                return e.action
            self.add_paths(self.tk.splitlist(e.data))
            self.refresh_files()
            self.schedule()
            return e.action

        # ---------------- tooltips ----------------
        def tip(self, widget, text):
            state = {"after": None}

            def show():
                state["after"] = None
                self._show_tip(widget, self.tip_text.get(widget, text))

            def enter(_e):
                if state["after"] is None:
                    state["after"] = widget.after(550, show)

            def leave(_e):
                if state["after"]:
                    try:
                        widget.after_cancel(state["after"])
                    except tk.TclError:
                        pass
                    state["after"] = None
                self._hide_tip()
            widget.bind("<Enter>", enter, add="+")
            widget.bind("<Leave>", leave, add="+")
            widget.bind("<ButtonPress>", leave, add="+")

        def _show_tip(self, widget, text):
            """Show a tooltip as a label inside the same window. (A separate tooltip window takes the
            focus away on Windows, and then the mouse wheel and touchpad stop scrolling.)"""
            try:
                if not widget.winfo_exists():
                    return
                top = widget.winfo_toplevel()
                px, py = top.winfo_pointerxy()
                if top.winfo_containing(px, py) is None:
                    return
            except (tk.TclError, KeyError):
                return
            self._hide_tip()
            lbl = tk.Label(top, text=text, bg=self.P["tip_bg"], fg=self.P["tip_fg"], relief="solid", bd=1,
                           font=(self.fam, 9), wraplength=U(320), justify="left", padx=U(8), pady=U(5))
            lbl.update_idletasks()
            w, h = lbl.winfo_reqwidth(), lbl.winfo_reqheight()
            x = px - top.winfo_rootx() + U(14)
            y = py - top.winfo_rooty() + U(18)
            tw, th = top.winfo_width(), top.winfo_height()
            if x + w > tw - 4:
                x = max(4, tw - w - 4)
            if y + h > th - 4:                      # no room below the pointer: show it above
                y = max(4, py - top.winfo_rooty() - h - U(12))
            lbl.place(x=x, y=y)
            lbl.lift()
            self._tip_lbl = lbl

        def _hide_tip(self):
            lbl = getattr(self, "_tip_lbl", None)
            self._tip_lbl = None
            if lbl is not None:
                try:
                    lbl.destroy()
                except tk.TclError:
                    pass

        def _auto_tips(self, root):
            stack = [root]
            while stack:
                w = stack.pop()
                stack.extend(w.winfo_children())
                try:
                    txt = str(w.cget("text")).strip()
                except Exception:
                    continue
                if txt in TIPS and not getattr(w, "_has_tip", False):
                    self.tip(w, TIPS[txt])
                    w._has_tip = True

        # ---------------- menus and shortcuts ----------------
        def _menus(self):
            mb = tk.Menu(self)
            fm = tk.Menu(mb, tearoff=0)
            fm.add_command(label="New job", accelerator="Ctrl+N", command=self.new_job)
            fm.add_command(label="Open job\u2026", accelerator="Ctrl+Shift+O", command=self.open_job)
            self.recent_menu = tk.Menu(fm, tearoff=0, postcommand=self._fill_recent)
            fm.add_cascade(label="Open recent job", menu=self.recent_menu)
            fm.add_command(label="Save job", accelerator="Ctrl+S", command=self.save_job)
            fm.add_command(label="Save job as\u2026", accelerator="Ctrl+Shift+S", command=lambda: self.save_job(True))
            fm.add_separator()
            fm.add_command(label="Add files\u2026", accelerator="Ctrl+O", command=self.add_files)
            fm.add_command(label="Save as PDF\u2026", accelerator="Ctrl+E", command=self.save_pdf)
            fm.add_command(label="Print\u2026", accelerator="Ctrl+P", command=self.do_print)
            fm.add_command(label="Print test strip\u2026", command=self.test_strip)
            fm.add_command(label="Print through PDF app\u2026", command=self.print_via_pdf_app)
            fm.add_command(label="Print history\u2026", command=self.open_history)
            fm.add_separator()
            fm.add_command(label="Exit", command=self._close)
            mb.add_cascade(label="File", menu=fm)
            em = tk.Menu(mb, tearoff=0)
            em.add_command(label="Undo", accelerator="Ctrl+Z", command=self.undo)
            em.add_command(label="Redo", accelerator="Ctrl+Y", command=self.redo)
            em.add_separator()
            em.add_command(label="Text on selected files\u2026", accelerator="Ctrl+T", command=self.open_text)
            em.add_command(label="Select all files", accelerator="Ctrl+A", command=self.select_all)
            em.add_command(label="Remove selected files", accelerator="Delete",
                           command=lambda: self.remove_items(list(self.sel)))
            em.add_command(label="Leave out of the print / put back", command=self.toggle_include)
            em.add_command(label="Move selected earlier", command=lambda: self.move_selected("up"))
            em.add_command(label="Move selected later", command=lambda: self.move_selected("down"))
            em.add_command(label="Clear all files", command=self.clear)
            mb.add_cascade(label="Edit", menu=em)
            vm = tk.Menu(mb, tearoff=0)
            ts = tk.Menu(vm, tearoff=0)
            self._ts_var = tk.DoubleVar(value=self.text_size)
            for lbl, f in (("Normal", 1.0), ("Large", 1.15), ("Extra large", 1.3)):
                ts.add_radiobutton(label=lbl, value=f, variable=self._ts_var, command=lambda f=f: self.set_text_size(f))
            vm.add_cascade(label="Text size", menu=ts)
            vm.add_separator()
            vm.add_command(label="Light / dark colours", command=self.toggle_theme)
            vm.add_command(label="Zoom in", command=lambda: self.set_zoom(self.zoom * 1.25))
            vm.add_command(label="Zoom out", command=lambda: self.set_zoom(self.zoom / 1.25))
            vm.add_command(label="Fit whole roll", command=lambda: self.set_zoom(1.0))
            mb.add_cascade(label="View", menu=vm)
            sm = tk.Menu(mb, tearoff=0)
            sm.add_command(label="More settings…", command=self.open_adv)
            sm.add_command(label="Logo and footer…", command=self.open_brand)
            sm.add_command(label="Save current settings…", command=self.save_preset)
            sm.add_command(label="Paper left: new roll\u2026", command=self.new_roll)
            sm.add_separator()
            sm.add_command(label="Look for printers again", command=self.refresh_printers)
            sm.add_command(label="Updates\u2026", command=self.open_updates)
            mb.add_cascade(label="Settings", menu=sm)
            hm = tk.Menu(mb, tearoff=0)
            hm.add_command(label="Help guide", accelerator="F1", command=lambda: self.open_help("start"))
            hm.add_separator()
            for key, title, _ in HELP_TOPICS:
                hm.add_command(label=title, command=lambda k=key: self.open_help(k))
            hm.add_separator()
            hm.add_command(label="Get the HP T520 driver", command=lambda: webbrowser.open(HP_DRIVER_URL))
            hm.add_command(label="Check for updates", command=lambda: self.check_updates(manual=True))
            hm.add_command(label="Show welcome screen", command=lambda: self.welcome(force=True))
            hm.add_command(label="About RollPrint", command=self.about)
            mb.add_cascade(label="Help", menu=hm)
            self.config(menu=mb)

            self.ctx = tk.Menu(self, tearoff=0)
            self.ctx.add_command(label="Text…", command=self.open_text)
            self.ctx.add_command(label="One more copy", command=lambda: self.bump(1))
            self.ctx.add_command(label="One fewer copy", command=lambda: self.bump(-1))
            size_m = tk.Menu(self.ctx, tearoff=0)
            for code, lbl in SIZE_CHOICES:
                size_m.add_command(label=lbl, command=lambda c=code: self.set_item_opts(size=c))
            self.ctx.add_cascade(label="Size", menu=size_m)
            shape_m = tk.Menu(self.ctx, tearoff=0)
            for val, lbl in SHAPE_SEGMENTS:
                shape_m.add_command(label=lbl, command=lambda v=val: self.set_item_opts(orient=v))
            self.ctx.add_cascade(label="Shape", menu=shape_m)
            self.ctx.add_separator()
            self.ctx.add_command(label="Leave out of the print / put back", command=self.toggle_include)
            self.ctx.add_command(label="Move earlier", command=lambda: self.move_selected("up"))
            self.ctx.add_command(label="Move later", command=lambda: self.move_selected("down"))
            self.ctx.add_command(label="Move to the start", command=lambda: self.move_selected("start"))
            self.ctx.add_command(label="Move to the end", command=lambda: self.move_selected("end"))
            self.ctx.add_separator()
            self.ctx.add_command(label="Remove", command=lambda: self.remove_items(list(self.sel)))

        def _typing(self):
            """True while the cursor is in a box you can type in (so shortcuts like Delete leave it alone)."""
            try:
                w = self.focus_get()
            except (tk.TclError, KeyError):
                return False
            if isinstance(w, ttk.Combobox):
                return str(w.cget("state")) != "readonly"
            return isinstance(w, (tk.Entry, ttk.Entry, ttk.Spinbox, tk.Text))

        def _shortcuts(self):
            def guard(fn):
                return lambda e: None if self._busy else fn()
            self.bind_all("<Control-o>", guard(self.add_files))
            self.bind_all("<Control-O>", lambda e: None if self._busy else (self.open_job() if e.state & 0x1 else self.add_files()))
            self.bind_all("<Control-n>", guard(self.new_job))
            self.bind_all("<Control-s>", guard(self.save_job))
            self.bind_all("<Control-S>", lambda e: None if self._busy else self.save_job(bool(e.state & 0x1)))
            self.bind_all("<Control-e>", guard(self.save_pdf))
            self.bind_all("<Control-z>", lambda e: None if self._typing() or self._busy else self.undo())
            self.bind_all("<Control-y>", lambda e: None if self._typing() or self._busy else self.redo())
            self.bind_all("<Control-Z>", lambda e: None if self._typing() or self._busy else (self.redo() if e.state & 0x1 else self.undo()))
            self.bind_all("<Control-p>", guard(self.do_print))
            self.bind_all("<Control-t>", guard(self.open_text))
            self.bind_all("<F1>", lambda e: self.open_help("start"))
            self.bind_all("<Control-a>", lambda e: None if self._typing() else (self.select_all(), "break")[1])
            self.bind_all("<Delete>", lambda e: None if self._typing() or self._busy
                          else self.remove_items(list(self.sel)))
            for cls in ("TCombobox", "TSpinbox"):
                for ev in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
                    self.bind_class(cls, ev, lambda e: None)
            self.bind_all("<MouseWheel>", self._wheel, add="+")
            self.bind_all("<Shift-MouseWheel>", lambda e: self._wheel(e, horizontal=True), add="+")
            self.bind_all("<Shift-Button-4>", lambda e: self._wheel(e, horizontal=True), add="+")
            self.bind_all("<Shift-Button-5>", lambda e: self._wheel(e, horizontal=True), add="+")
            self.bind_all("<Button-4>", self._wheel, add="+")
            self.bind_all("<Button-5>", self._wheel, add="+")

        def _scroll_target(self, w):
            """Which scrollable area is under the pointer: 'preview', 'left' or None."""
            while w is not None:
                if w in (self.canvas, self.vs, self.hs, self.stage):
                    return "preview"
                if w in (self.lcan, self.lsb, self.lwrap):
                    return "left"
                w = getattr(w, "master", None)
            return None

        def _wheel(self, e, horizontal=False):
            # Work out what's under the pointer ourselves: on Windows the wheel event goes to whichever
            # widget has the keyboard focus, not the one under the pointer.
            self._hide_tip()
            try:
                px, py = self.winfo_pointerxy()
                target = self._scroll_target(self.winfo_containing(px, py))
            except (tk.TclError, KeyError):
                return
            if target is None:
                return
            num = getattr(e, "num", 0)
            if num in (4, 5):                                   # Linux
                amount = -1.0 if num == 4 else 1.0
            else:
                d = getattr(e, "delta", 0) or 0
                amount = -float(d) if sys.platform == "darwin" else -d / 120.0
            # one mouse notch = 3 steps; touchpads send many small parts that add up smoothly
            self._wheel_acc = getattr(self, "_wheel_acc", 0.0) + amount * 3
            steps = int(self._wheel_acc)
            if steps == 0:
                return "break"
            self._wheel_acc -= steps
            if target == "preview":
                if horizontal:
                    self.canvas.xview_scroll(steps, "units")
                elif e.state & 0x4:
                    self.set_zoom(self.zoom * (1.15 if steps < 0 else 1 / 1.15))
                else:
                    self.canvas.yview_scroll(steps, "units")
            elif target == "left" and not horizontal and self.lsb.winfo_ismapped():
                self.lcan.yview_scroll(steps, "units")
            return "break"

        # ---------------- printers ----------------
        def refresh_printers(self):
            names, default = list_printers()
            self.printer_box.configure(values=names)
            if self.printer_var.get() not in names:
                self.printer_var.set(default or (names[0] if names else ""))
            self.check_printer()
            missing = sys.platform == "win32" and not any("designjet" in n.lower() for n in names)
            if missing:
                self.driver_box.pack(fill="x", before=self.pf)
            else:
                self.driver_box.pack_forget()
            if sys.platform != "win32":
                self.print_btn.state(["disabled"])

        def printer_chosen(self):
            save_state(printer=self.printer_var.get())
            self.check_printer()

        def check_printer(self):
            name = self.printer_var.get()
            problem = printer_problem(name)
            names = self.tk.splitlist(self.printer_box.cget("values") or ())
            others = [n for n in names if n != name and "designjet" in n.lower() and not printer_problem(n)]
            if problem:
                text = "\u26a0 " + problem + "."
                if others:
                    text += f" Try \u201c{others[0]}\u201d instead."
                self.printer_note.configure(text=text)
                self.printer_note.pack(fill="x", pady=(4, 0), after=self.pf)
            else:
                self.printer_note.pack_forget()

        # ---------------- settings ----------------
        def read_settings(self):
            vals = {}
            for f in fields(Settings):
                raw = self.vars[f.name].get()
                if f.type is bool:
                    vals[f.name] = bool(raw)
                elif f.type is str:
                    vals[f.name] = raw
                elif f.type is int:
                    vals[f.name] = int(float(raw))
                else:
                    vals[f.name] = float(raw)
            s = Settings(**vals)
            if s.roll_width_mm < 50 or s.roll_width_mm > 5000:
                raise ValueError("roll width")
            return s.clean()

        def apply_settings(self, s):
            for f in fields(Settings):
                v = getattr(s, f.name)
                self.vars[f.name].set(v if isinstance(v, (bool, str)) else f"{v:g}")
            match = [v for v, _ in ROLL_SEGMENTS[:2] if abs(float(v) - s.roll_width_mm) < 0.05]
            self._show_roll(match[0] if match else "custom")
            self._sync_segments(s)

        def _sync_segments(self, s):
            self.paper_seg.set(s.paper)
            self.sheet_seg.set(s.sheet_size)
            self.sheet_or.set("1" if s.sheet_landscape else "0")
            self.align_seg.set(s.align)
            for var, seg in self._print_opts:
                v = getattr(s, var)
                seg.set(str(v) if var == "color_mode" else
                        ("150" if v <= 200 else "300" if v <= 450 else "600"))
            if getattr(self, "_paper_shown", None) == s.paper:
                return
            self._paper_shown = s.paper
            if s.sheet:
                self.roll_row.pack_forget()
                self.left_row.pack_forget()
                self.sheet_row.pack(fill="x", pady=(0, 4), after=self.paper_seg)
            else:
                self.sheet_row.pack_forget()
                self.roll_row.pack(fill="x", pady=(0, 4), after=self.paper_seg)
                self.left_row.pack(fill="x", pady=(4, 4), after=self.roll_row)

        def _show_roll(self, choice):
            self.roll_choice.set(choice)
            self.roll_seg.set(choice)
            if choice == "custom":
                self.custom_entry.pack(side="left", padx=(8, 0))
                self.custom_lbl.pack(side="left", padx=(4, 0))
            else:
                self.custom_entry.pack_forget()
                self.custom_lbl.pack_forget()

        def _roll_changed(self, choice):
            self._show_roll(choice)
            if choice == "custom":
                self.custom_entry.focus_set()
                self.custom_entry.select_range(0, "end")
            else:
                self.vars["roll_width_mm"].set(choice)

        # ---------------- files ----------------
        def add_files(self):
            paths = filedialog.askopenfilenames(
                parent=self, initialdir=self._dir(), title="Choose files to print",
                filetypes=[("PDFs and pictures", "*.pdf *.svg *.jpg *.jpeg *.png *.tif *.tiff *.bmp *.gif *.webp"),
                           ("All files", "*.*")])
            if paths:
                self.add_paths(paths)
                self.refresh_files()
                self.schedule()

        def _dir(self):
            d = load_state().get("last_dir")
            return d if isinstance(d, str) and os.path.isdir(d) else os.path.expanduser("~")

        def _remember_dir(self, path):
            if path:
                save_state(last_dir=os.path.dirname(os.path.abspath(path)))

        def add_paths(self, paths):
            files = expand_paths(paths)
            if not files:
                return
            problems, loaded = [], []
            try:
                total = sum(os.path.getsize(f) for f in files)
            except OSError:
                total = 0
            # a progress window keeps RollPrint responsive while files are read (USB sticks can be slow)
            w = step = None
            if len(files) > 1 or total > 8_000_000:
                w, step = self._progress("Adding files")
            self.config(cursor="watch")
            self.update_idletasks()
            try:
                n = len(files)
                for k, p in enumerate(files):
                    name = os.path.basename(p)
                    prog = (lambda f, k=k, name=name: step((k + f * 0.8) / n, f"Reading {name}\u2026")) if step else None
                    if prog:
                        prog(0.0)
                    try:
                        loaded.append((p, load_items(p, progress=prog)))
                    except Exception as e:
                        log_error(f"{p}\n{traceback.format_exc()}")
                        problems.append(f"{name}: {e}")
            finally:
                self.config(cursor="")
                self._end_progress(w)
            added = []
            for p, new in loaded:
                if len(new) > 4:
                    new = self._choose_pages(p, new)
                added.extend(new)
            self.items.extend(added)
            if added:
                self._remember_dir(added[0].path)
                self.select_only(added[:1] if len(added) == 1 else added)
            if problems:
                messagebox.showwarning("RollPrint", "Some files couldn't be added:\n\n" + "\n".join(problems[:10]))

        def _choose_pages(self, path, items):
            """Ask which pages of a long PDF to add."""
            n = len(items)
            while True:
                ans = simpledialog.askstring(
                    "Which pages?", f"{os.path.basename(path)} has {n} pages.\n\n"
                                    "Which pages should be added? For example: 1-3, 5, 8-\n"
                                    "Leave it as it is to add them all.", initialvalue=f"1-{n}", parent=self)
                if ans is None:
                    return []
                try:
                    return [items[i] for i in parse_pages(ans, n)]
                except ValueError as e:
                    messagebox.showerror("RollPrint", f"Please check the pages: {e}.", parent=self)

        def move_item(self, item, before=None):
            """Move a file in the list (before another file, or to the end)."""
            if item not in self.items or item is before:
                return
            self.items.remove(item)
            idx = self.items.index(before) if before in self.items else len(self.items)
            self.items.insert(idx, item)
            self.refresh_files()
            self.schedule()

        def move_selected(self, where):
            t = [i for i in self.items if i in self._targets()]
            if not t:
                return
            rest = [i for i in self.items if i not in t]
            if where == "start":
                self.items = t + rest
            elif where == "end":
                self.items = rest + t
            else:
                first = self.items.index(t[0])
                pos = max(0, min(len(rest), first + (-1 if where == "up" else 1)))
                self.items = rest[:pos] + t + rest[pos:]
            self.refresh_files()
            self.schedule()

        def toggle_include(self):
            t = self._targets()
            if not t:
                return
            new = not all(i.include for i in t) if len(t) > 1 else not t[0].include
            for i in t:
                i.include = new
            self.redraw_tiles()
            self.schedule()

        def remove_items(self, items):
            if not items:
                return
            ids = {id(i) for i in items}
            self.items = [i for i in self.items if id(i) not in ids]
            self.sel = [i for i in self.sel if id(i) not in ids]
            if self.anchor is not None and id(self.anchor) in ids:
                self.anchor = None
            if self.text_win is not None and self.text_win.winfo_exists():
                self.text_win.destroy()
            self.refresh_files()
            self._relayout_now()       # never leave removed files on the preview, even briefly

        def _relayout_now(self):
            if self._pending:
                self.after_cancel(self._pending)
            self.relayout()

        def clear(self):
            if self.items and messagebox.askyesno("RollPrint", "Remove all files?", parent=self):
                self.items.clear()
                self.sel.clear()
                self.anchor = None
                self.refresh_files()
                self._relayout_now()

        def refresh_files(self):
            """Rebuild the tiles (only when files are added or removed)."""
            for w in self.files_area.winfo_children():
                w.destroy()
            self.tiles = []
            if not self.items:
                AddTile(self.files_area, self, big=True).pack(fill="x")
            else:
                grid = ttk.Frame(self.files_area)
                grid.pack(anchor="w")
                cols = 3
                for i, it in enumerate(self.items):
                    t = Tile(grid, self, it)
                    self.tip(t, "Click to select (Ctrl-click for several). Double-click for text, right-click for more.")
                    t.grid(row=i // cols, column=i % cols, padx=(0, 9), pady=(0, 9))
                    self.tiles.append(t)
                n = len(self.items)
                AddTile(grid, self).grid(row=n // cols, column=n % cols, padx=(0, 9), pady=(0, 9))
            self.sync_controls()

        def redraw_tiles(self):
            for t in self.tiles:
                t.redraw()

        def tile_image(self, it):
            key = (it.render_path, it.page, it.orient)
            if key not in self.tile_imgs:
                im = self.thumb(it)
                if im is None:
                    self.tile_imgs[key] = None
                else:
                    im = im.copy()
                    im.thumbnail((TILE_W() - U(26), U(96)))
                    self.tile_imgs[key] = ImageTk.PhotoImage(im)
            return self.tile_imgs[key]

        # ---------------- selection ----------------
        def select_only(self, items):
            self.sel = list(items)
            self.anchor = items[-1] if items else None
            self.redraw_tiles()
            self.sync_controls()

        def select_click(self, item, ctrl=False, shift=False):
            if item not in self.items:          # a file that was just removed
                return
            if shift and self.anchor in self.items:
                a, b = self.items.index(self.anchor), self.items.index(item)
                lo, hi = min(a, b), max(a, b)
                self.sel = self.items[lo:hi + 1]
            elif ctrl:
                if item in self.sel:
                    self.sel.remove(item)
                else:
                    self.sel.append(item)
                self.anchor = item
            else:
                self.sel = [item]
                self.anchor = item
            self.redraw_tiles()
            self.sync_controls()
            self.draw_preview_highlight()

        def select_all(self):
            self.select_only(list(self.items))
            self.draw_preview_highlight()

        def _targets(self):
            if self.sel:
                return list(self.sel)
            if len(self.items) == 1:
                return list(self.items)
            return []

        def sync_controls(self):
            t = self._targets()
            if t:
                first = t[0]
                self.size_seg.set(first.size)
                self.shape_seg.set(first.orient)
                label = f"SELECTED: {first.name}" if len(t) == 1 else f"SELECTED: {len(t)} FILES"
                self.sel_label.configure(text=label.upper())
                self.text_btn.state(["!disabled"])
                banner = [i for i in t if i.size == "banner"]
                if banner:
                    self._syncing = True
                    self.banner_var.set(f"{banner[0].banner_w_mm:g}")
                    self._syncing = False
                    self.banner_row.pack(fill="x", pady=(8, 0))
                else:
                    self.banner_row.pack_forget()
                custom = [i for i in t if i.size == "custom"]
                if custom:
                    self._syncing = True
                    self.custom_w_var.set(f"{custom[0].custom_w_mm:g}")
                    self.custom_h_var.set(f"{custom[0].custom_h_mm:g}")
                    self._syncing = False
                    self.custom_row.pack(fill="x", pady=(8, 0))
                else:
                    self.custom_row.pack_forget()
            else:
                self.size_seg.set(None, enabled=False)
                self.shape_seg.set(None, enabled=False)
                self.banner_row.pack_forget()
                self.custom_row.pack_forget()
                self.sel_label.configure(text="CLICK A FILE TO CHANGE ITS SIZE, SHAPE OR TEXT"
                                         if self.items else "SIZE AND SHAPE")
                self.text_btn.state(["disabled"])

        def set_item_opts(self, size=None, orient=None):
            t = self._targets()
            if not t:
                self.set_status("Click a file first (Ctrl-click to pick several).", "warn")
                return
            for it in t:
                if size is not None:
                    it.size = size
                if orient is not None:
                    it.orient = orient
            self.sync_controls()
            self.redraw_tiles()
            self.schedule()

        def _banner_changed(self):
            if self._syncing:
                return
            try:
                v = float(self.banner_var.get())
            except ValueError:
                return
            if v < 50:
                return
            for it in self._targets():
                if it.size == "banner":
                    it.banner_w_mm = v
            self.redraw_tiles()
            self.schedule(400)

        def _custom_changed(self):
            if self._syncing:
                return
            try:
                w, h = float(self.custom_w_var.get()), float(self.custom_h_var.get())
            except ValueError:
                return
            if w < 20 or h < 20 or w > 50000 or h > 50000:
                return
            for it in self._targets():
                if it.size == "custom":
                    it.custom_w_mm, it.custom_h_mm = w, h
            self.redraw_tiles()
            self.schedule(400)

        def bump(self, d, items=None):
            t = items if items is not None else self._targets()
            if not t:
                self.set_status("Click a file first, then change its copies.", "warn")
                return
            for it in t:
                it.copies = max(1, min(999, it.copies + d))
            self.redraw_tiles()
            self.schedule()

        # ---------------- presets ----------------
        def load_preset(self):
            name = self.preset_var.get()
            if name in self.presets:
                self.apply_settings(settings_from(self.presets[name]))
                save_state(preset=name)

        def save_preset(self):
            try:
                s = self.read_settings()
            except Exception:
                messagebox.showerror("RollPrint", "One of the settings isn't a valid number - please fix it first.")
                return
            name = simpledialog.askstring("Save settings", "Name these settings (e.g. 'A1 posters'):",
                                          initialvalue=self.preset_var.get(), parent=self)
            if not name or not name.strip():
                return
            name = name.strip()
            self.presets[name] = asdict(s)
            try:
                save_presets(self.presets)
            except OSError as e:
                messagebox.showerror("RollPrint", f"Couldn't save the settings:\n{e}")
                return
            self.preset_box.configure(values=list(self.presets))
            self.preset_var.set(name)
            save_state(preset=name)
            self.set_status(f"✔ Saved settings ‘{name}’.", "ok")

        def delete_preset(self):
            name = self.preset_var.get()
            if name in self.presets and messagebox.askyesno("RollPrint", f"Delete saved settings ‘{name}’?"):
                del self.presets[name]
                try:
                    save_presets(self.presets)
                except OSError as e:
                    messagebox.showerror("RollPrint", f"Couldn't save the change:\n{e}")
                self.preset_box.configure(values=list(self.presets))
                self.preset_var.set(next(iter(self.presets), ""))

        # ---------------- dialogs ----------------
        def _dialog(self, title, x=480, y=150):
            w = tk.Toplevel(self)
            w.title(title)
            w.transient(self)
            w.resizable(False, False)
            w.configure(bg=self.P["card"])
            if self._icon is not None:
                w.iconphoto(False, self._icon)
            f = ttk.Frame(w, padding=18)
            f.pack(fill="both", expand=True)
            w.geometry(f"+{self.winfo_rootx() + x}+{self.winfo_rooty() + y}")
            w.bind("<Escape>", lambda e: w.destroy())
            return w, f

        def open_adv(self):
            if self.adv_win is not None and self.adv_win.winfo_exists():
                self.adv_win.lift()
                return
            w, f = self._dialog("More settings")
            self.adv_win = w
            ttk.Label(f, text="Changes show in the preview straight away.",
                      style="Hint.TLabel").grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 8))
            rows = [("edge_mm", "Blank edge of roll (mm)"), ("gap_mm", "Space between prints (mm)"),
                    ("border_mm", "White border inside cut line (mm)"), ("scale_pct", "Print size (%)"),
                    ("mark_len_mm", "Cut mark length (mm)"), ("mark_offset_mm", "Gap before cut marks (mm)"),
                    ("bleed_mm", "Bleed past the cut line (mm)"), ("overlap_mm", "Banner strip overlap (mm)"),
                    ("print_dpi", "Print quality (dpi)")]
            for r, (name, label) in enumerate(rows, start=1):
                ttk.Label(f, text=label).grid(row=r, column=0, sticky="w", pady=2)
                if name == "print_dpi":
                    e = ttk.Combobox(f, textvariable=self.vars[name], width=8, values=("150", "300", "600"))
                else:
                    e = ttk.Spinbox(f, textvariable=self.vars[name], width=8, from_=0,
                                    to=2000 if name == "scale_pct" else 500, increment=1)
                e.grid(row=r, column=1, sticky="e", padx=(16, 0), pady=2)
            bf = ttk.Frame(f)
            bf.grid(row=len(rows) + 1, column=0, columnspan=2, sticky="ew", pady=(12, 0))

            def reset():
                d = Settings()
                for name, _ in rows:
                    self.vars[name].set(f"{getattr(d, name):g}")
            ttk.Button(bf, text="Reset to defaults", command=reset).pack(side="left")
            ttk.Button(bf, text="Done", style="Accent.TButton", command=w.destroy).pack(side="right")
            self._auto_tips(w)

        def open_text(self):
            items = self._targets()
            if not items:
                self.set_status("Click a file first, then press Text.", "warn")
                return
            if self.text_win is not None and self.text_win.winfo_exists():
                self.text_win.destroy()
            first = items[0]
            names = ", ".join(i.name for i in items[:3]) + ("…" if len(items) > 3 else "")
            w, f = self._dialog("Text on the print")
            self.text_win = w
            v = {"title": tk.StringVar(value=first.title), "subtitle": tk.StringVar(value=first.subtitle),
                 "text_pos": tk.StringVar(value=first.text_pos),
                 "text_color": tk.StringVar(value=first.text_color),
                 "text_band": tk.BooleanVar(value=first.text_band)}

            def push(*_):
                for it in items:            # the files chosen when the window opened
                    if it in self.items:
                        for k, var in v.items():
                            setattr(it, k, var.get())
                self.redraw_tiles()
                self.schedule()
            ttk.Label(f, text=f"For: {names}", style="Hint.TLabel").grid(row=0, column=0, columnspan=3, sticky="w")
            ttk.Label(f, text="Title").grid(row=1, column=0, sticky="w", pady=(10, 2))
            e = ttk.Entry(f, textvariable=v["title"], width=40)
            e.grid(row=1, column=1, columnspan=2, sticky="ew", pady=(10, 2))
            ttk.Label(f, text="Second line").grid(row=2, column=0, sticky="w", pady=2)
            ttk.Entry(f, textvariable=v["subtitle"], width=40).grid(row=2, column=1, columnspan=2, sticky="ew", pady=2)
            ttk.Label(f, text="e.g. date, time and place", style="Hint.TLabel").grid(row=3, column=1, sticky="w")
            ttk.Label(f, text="Position").grid(row=4, column=0, sticky="w", pady=(8, 2))
            pf = ttk.Frame(f)
            pf.grid(row=4, column=1, columnspan=2, sticky="w", pady=(8, 2))
            for val, lbl in (("top", "Top"), ("bottom", "Bottom")):
                ttk.Radiobutton(pf, text=lbl, value=val, variable=v["text_pos"]).pack(side="left", padx=(0, 12))
            ttk.Label(f, text="Colour").grid(row=5, column=0, sticky="w", pady=2)
            ttk.Combobox(f, textvariable=v["text_color"], values=list(COLORS), state="readonly",
                         width=14).grid(row=5, column=1, sticky="w", pady=2)
            ttk.Checkbutton(f, text="Band behind the text (easier to read on photos)",
                            variable=v["text_band"]).grid(row=6, column=0, columnspan=3, sticky="w", pady=(6, 0))
            bf = ttk.Frame(f)
            bf.grid(row=7, column=0, columnspan=3, sticky="ew", pady=(14, 0))
            ttk.Button(bf, text="Remove text",
                       command=lambda: (v["title"].set(""), v["subtitle"].set(""))).pack(side="left")
            ttk.Button(bf, text="Done", style="Accent.TButton", command=w.destroy).pack(side="right")
            w.bind("<Return>", lambda ev: w.destroy())
            for var in v.values():
                var.trace_add("write", push)
            self._auto_tips(w)
            e.focus_set()

        def open_brand(self):
            if self.brand_win is not None and self.brand_win.winfo_exists():
                self.brand_win.lift()
                return
            w, f = self._dialog("Logo and footer")
            self.brand_win = w
            ttk.Checkbutton(f, text="Add to every print", variable=self.vars["brand_on"],
                            style="Switch.TCheckbutton" if self.sv else "TCheckbutton").grid(
                row=0, column=0, columnspan=3, sticky="w")
            ttk.Label(f, text="Logo").grid(row=1, column=0, sticky="w", pady=(12, 2))
            lbl = ttk.Label(f, width=30)
            lbl.grid(row=1, column=1, sticky="w", pady=(12, 2))

            def show_logo(*_):
                if lbl.winfo_exists():
                    pth = self.vars["logo_path"].get()
                    lbl.configure(text=os.path.basename(pth) if pth else "(none)")
            tid = self.vars["logo_path"].trace_add("write", show_logo)
            w.bind("<Destroy>", lambda e: e.widget is w and self.vars["logo_path"].trace_remove("write", tid))
            show_logo()

            def choose():
                pth = filedialog.askopenfilename(parent=w, title="Choose a logo",
                                                 filetypes=[("Pictures", "*.png *.jpg *.jpeg"), ("All", "*.*")])
                if pth:
                    try:
                        with Image.open(pth) as im:
                            im.verify()
                    except Exception:
                        messagebox.showerror("RollPrint", "That file isn't a picture RollPrint can use.", parent=w)
                        return
                    self.vars["logo_path"].set(pth)
                    self.vars["brand_on"].set(True)
            lb = ttk.Frame(f)
            lb.grid(row=2, column=1, sticky="w")
            ttk.Button(lb, text="Choose…", command=choose).pack(side="left")
            ttk.Button(lb, text="No logo", command=lambda: self.vars["logo_path"].set("")).pack(side="left", padx=4)
            ttk.Label(f, text="PNG with a transparent background looks best", style="Hint.TLabel").grid(
                row=3, column=1, sticky="w")
            ttk.Label(f, text="Corner").grid(row=4, column=0, sticky="w", pady=(8, 2))
            ttk.Combobox(f, textvariable=self.vars["logo_corner"], values=CORNERS, state="readonly",
                         width=14).grid(row=4, column=1, sticky="w", pady=(8, 2))
            ttk.Label(f, text="Logo size (% of width)").grid(row=5, column=0, sticky="w", pady=2)
            ttk.Spinbox(f, textvariable=self.vars["logo_pct"], from_=2, to=60, increment=1,
                        width=6).grid(row=5, column=1, sticky="w", pady=2)
            ttk.Label(f, text="Footer text").grid(row=6, column=0, sticky="w", pady=(8, 2))
            ttk.Entry(f, textvariable=self.vars["footer"], width=40).grid(row=6, column=1, sticky="ew", pady=(8, 2))
            ttk.Label(f, text="e.g. charity name, registered number, website", style="Hint.TLabel").grid(
                row=7, column=1, sticky="w")
            ttk.Label(f, text="Tip: press Save under Saved settings to keep your logo and footer.",
                      style="Hint.TLabel").grid(row=8, column=0, columnspan=2, sticky="w", pady=(12, 0))
            ttk.Button(f, text="Done", style="Accent.TButton", command=w.destroy).grid(
                row=9, column=1, sticky="e", pady=(12, 0))
            self._auto_tips(w)

        # ---------------- help, welcome, about ----------------
        def open_help(self, topic="start"):
            keys = [k for k, _, _ in HELP_TOPICS]
            if self.help_win is not None and self.help_win.winfo_exists():
                self.help_nb.select(keys.index(topic) if topic in keys else 0)
                self.help_win.lift()
                return
            P = self.P
            w = self.help_win = tk.Toplevel(self)
            w.title("RollPrint help")
            w.configure(bg=P["card"])
            hh = min(U(640), self.winfo_screenheight() - U(120))
            w.geometry(f"{U(940)}x{hh}+{self.winfo_rootx() + 80}+{max(0, self.winfo_rooty() + 20)}")
            w.protocol("WM_DELETE_WINDOW", w.destroy)
            cb = ttk.Frame(w)
            cb.pack(side="bottom", fill="x", padx=10, pady=(0, 10))      # packed first so it's never squeezed out
            ttk.Label(cb, text="Press Esc or Close to go back to RollPrint.", style="Hint.TLabel").pack(side="left")
            ttk.Button(cb, text="Close", style="Accent.TButton", command=w.destroy).pack(side="right")
            w.bind("<Escape>", lambda e: w.destroy())
            nb = self.help_nb = ttk.Notebook(w)
            nb.pack(fill="both", expand=True, padx=10, pady=10)
            for key, title, body in HELP_TOPICS:
                fr = ttk.Frame(nb)
                txt = tk.Text(fr, wrap="word", relief="flat", padx=20, pady=14, bg=P["help_bg"], fg=P["ink"],
                              font=(self.fam, 11), spacing1=2, spacing3=4, cursor="arrow", highlightthickness=0)
                sb = ttk.Scrollbar(fr, orient="vertical", command=txt.yview)
                txt.configure(yscrollcommand=sb.set)
                sb.pack(side="right", fill="y")
                txt.pack(side="left", fill="both", expand=True)
                txt.tag_configure("h", font=(self.fam, 14, "bold"), foreground=P["help_h"], spacing1=12, spacing3=4)
                txt.tag_configure("li", lmargin1=12, lmargin2=30)
                for line in body.splitlines():
                    if line.startswith("# "):
                        txt.insert("end", line[2:] + "\n", "h")
                    elif line.startswith("- "):
                        txt.insert("end", "•  " + line[2:] + "\n", "li")
                    else:
                        txt.insert("end", line + "\n")
                if key == "driver":
                    txt.insert("end", "\n")
                    b = ttk.Button(txt, text="Get the HP driver", style="Accent.TButton",
                                   command=lambda: webbrowser.open(HP_DRIVER_URL))
                    txt.window_create("end", window=b)
                txt.configure(state="disabled")
                txt.bind("<Enter>", lambda e, t=txt: t.focus_set())     # so the wheel scrolls it
                nb.add(fr, text=title)
            if topic in keys:
                nb.select(keys.index(topic))

        def maybe_welcome(self):
            if not load_state().get("hide_welcome"):
                self.welcome()

        def welcome(self, force=False):
            w, f = self._dialog("Welcome to RollPrint", 330, 170)
            ttk.Label(f, text="Welcome to RollPrint", style="Title.TLabel").pack(anchor="w")
            ttk.Label(f, text="Print posters on your roll printer in three steps:",
                      style="Hint.TLabel").pack(anchor="w", pady=(2, 10))
            for num, text in (("1", "Add your files - drag them onto step 1"),
                              ("2", "Choose the paper and layout"),
                              ("3", "Check the preview, then press Print")):
                r = ttk.Frame(f)
                r.pack(anchor="w", pady=3)
                c = tk.Canvas(r, width=U(24), height=U(24), highlightthickness=0, bd=0, bg=self.P["card"])
                c.create_oval(1, 1, U(24) - 1, U(24) - 1, fill=self.P["accent"], outline="")
                c.create_text(U(12), U(12), text=num, fill="white", font=(self.fam, 10, "bold"))
                c.pack(side="left")
                ttk.Label(r, text="  " + text, font=(self.fam, 11)).pack(side="left")
            ttk.Label(f, text="Hover over anything to see what it does, or press F1 for the full guide.",
                      style="Hint.TLabel").pack(anchor="w", pady=(12, 0))
            hide = tk.BooleanVar(value=not force)
            ttk.Checkbutton(f, text="Don't show this again", variable=hide).pack(anchor="w", pady=(10, 0))

            def close(open_guide=False):
                save_state(hide_welcome=bool(hide.get()))
                w.destroy()
                if open_guide:
                    self.open_help("start")
            bf = ttk.Frame(f)
            bf.pack(fill="x", pady=(14, 0))
            ttk.Button(bf, text="Open the guide", command=lambda: close(True)).pack(side="left")
            ttk.Button(bf, text="Get started", style="Accent.TButton", command=close).pack(side="right")
            w.protocol("WM_DELETE_WINDOW", close)
            w.bind("<Escape>", lambda e: close())

        def about(self):
            w, f = self._dialog("About RollPrint", 420, 160)
            try:
                self._about_icon = ImageTk.PhotoImage(Image.open(resource("RollPrint.png")).resize((72, 72)))
                ttk.Label(f, image=self._about_icon).pack(pady=(0, 8))
            except Exception:
                pass
            ttk.Label(f, text=f"RollPrint {APP_VERSION}", style="Step.TLabel").pack()
            ttk.Label(f, text="Lay out and print posters on roll printers.", style="Hint.TLabel").pack(pady=(2, 10))
            ttk.Label(f, text="Built with Python, PyMuPDF, Pillow, sv-ttk and tkinterdnd2.",
                      style="Hint.TLabel").pack()
            ttk.Label(f, text=f"Settings and error log:\n{app_dir()}",
                      style="Hint.TLabel", justify="center").pack(pady=(8, 0))
            bf = ttk.Frame(f)
            bf.pack(pady=(14, 0))
            ttk.Button(bf, text="Open settings folder",
                       command=lambda: (os.makedirs(app_dir(), exist_ok=True), webbrowser.open(app_dir()))).pack(side="left")
            ttk.Button(bf, text="Close", style="Accent.TButton", command=w.destroy).pack(side="left", padx=(8, 0))

        # ---------------- preview ----------------
        def set_status(self, text, kind=""):
            self.status.configure(text=text, foreground=self.P.get(kind, "") if kind else "")

        def schedule(self, delay=200):
            if self._pending:
                self.after_cancel(self._pending)
            self._pending = self.after(delay, self.relayout)

        def relayout(self):
            self._pending = None
            try:
                s = self.read_settings()
            except Exception:
                self.warn_full.configure(text="⚠ One of the settings isn't a valid number - check the roll "
                                              "width and More settings.", fg=self.P["err"])
                return
            self.cur_settings = s
            self._record(s)
            self.placements, self.length, self.warnings = layout(self.items, s)
            self.dpi_by_item = {}
            for p in self.placements:
                if p.eff_dpi is not None:
                    k = id(p.item)
                    self.dpi_by_item[k] = min(p.eff_dpi, self.dpi_by_item.get(k, 1e9))
            left = self._roll_left() if not s.sheet else None
            if left is not None and self.length / 1000 > left:
                self.warnings.insert(0, f"This job needs {self.length / 1000:.2f} m but only {left:.2f} m "
                                        "is left on the roll.")
            self.draw_preview(s)
            self.warn_full.configure(text="\n".join("⚠ " + w for w in self.warnings[:4]), fg=self.P["warn"])
            n = len(self.placements)
            self._sync_segments(s)
            self.pill_count.configure(text=f"{n} print{'s' if n != 1 else ''}")
            if s.sheet:
                k = page_count(self.placements)
                self.pill_roll.configure(text=f"{k} sheet{'s' if k != 1 else ''}")
                self.pill_width.configure(text=f"{s.sheet_size} {'landscape' if s.sheet_landscape else 'portrait'}")
                left = None
            else:
                self.pill_roll.configure(text=f"{self.length / 1000:.2f} m of roll")
                inch = {609.6: "24\u2033 roll", 914.4: "36\u2033 roll"}.get(round(s.roll_width_mm, 1),
                                                                        f"{s.roll_width_mm:g} mm roll")
                self.pill_width.configure(text=inch)
            if left is None:
                self.pill_left.pack_forget()
            else:
                short = self.length / 1000 > left
                self.pill_left.configure(text=f"{left:.2f} m left", fg=self.P["err"] if short else self.P["ink"])
                self.pill_left.pack(side="left", padx=(0, 6), after=self.pill_width)
            job = os.path.splitext(os.path.basename(self.job_path))[0] if self.job_path else "Untitled job"
            dot = "\u2022 " if self._dirty() else ""
            self.title(f"{dot}{job} \u2013 RollPrint {APP_VERSION}")
            self.print_btn.configure(text=f"Print {n} poster{'s' if n != 1 else ''}" if n else "Print")
            hint = s.footer.strip() or ("logo only" if s.logo_path else "Set them up below")
            self.brand_hint.configure(text=hint[:48])
            self.redraw_tiles()     # badges show sizes that may depend on the settings

        def set_zoom(self, z):
            self.zoom = max(1.0, min(4.0, z))
            self.schedule(10)

        def thumb(self, it):
            key = (it.render_path, it.page)
            if key not in self.thumbs:
                try:
                    if it.kind == "pdf":
                        d = self._pdf_cache.get(it.read_path)
                        if d is None:
                            d = self._pdf_cache[it.read_path] = fitz.open(it.read_path)
                            while len(self._pdf_cache) > 4:
                                self._pdf_cache.pop(next(iter(self._pdf_cache))).close()
                        pg = d[it.page]
                        z = 600 / max(pg.rect.width, pg.rect.height)
                        pix = pg.get_pixmap(matrix=fitz.Matrix(z, z), alpha=False)
                        im = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
                    else:
                        with Image.open(it.render_path) as src:
                            src.draft("RGB", (600, 600))
                            src.thumbnail((600, 600))
                            if src.mode in ("RGBA", "LA", "P"):
                                rgba = src.convert("RGBA")
                                im = Image.new("RGB", rgba.size, "white")
                                im.paste(rgba, mask=rgba.split()[-1])   # transparent -> white, not black
                            else:
                                im = src.convert("RGB")
                    self.thumbs[key] = im
                except Exception:
                    log_error(traceback.format_exc())
                    self.thumbs[key] = None
                while len(self.thumbs) > 80:          # keep memory in check with many files
                    self.thumbs.pop(next(iter(self.thumbs)))
            return self.thumbs[key]

        def compose(self, p, s, wpx, hpx):
            """Preview picture of one print: image fitted in its box, plus text and logo (cached)."""
            key = (id(p.item), p.item.render_path, p.item.page, wpx, hpx, p.rotated, p.content_rot,
                   overlay_key(p.item, s), p.clip, s.color_mode)
            hit = self.compose_cache.get(key)
            if hit is not None:
                self.compose_cache.move_to_end(key)
                return hit
            if p.clip:                       # banner strip: draw the whole banner, then cut out this strip
                kx = wpx / max(p.w, 1e-6)
                fw, fh = p.full
                full = Placement(p.item, 0, 0, fw, fh, False, 1.0, p.content_rot)
                big = ImageTk.getimage(self.compose(full, s, max(1, int(fw * kx)), max(1, int(fh * kx))))
                x0 = int(p.clip[0] * kx)
                piece = big.crop((x0, 0, min(big.width, x0 + wpx), min(big.height, hpx))).convert("RGB")
                tkim = ImageTk.PhotoImage(piece)
                self.compose_cache[key] = tkim
                return tkim
            uw, uh = (hpx, wpx) if p.rotated else (wpx, hpx)
            out = Image.new("RGB", (uw, uh), "white")
            im = self.thumb(p.item)
            if im is not None:
                shown = im.rotate(p.content_rot, expand=True) if p.content_rot else im
                k = min(uw / shown.width, uh / shown.height)
                tw, th = max(1, int(shown.width * k)), max(1, int(shown.height * k))
                out.paste(shown.resize((tw, th), Image.BILINEAR), ((uw - tw) // 2, (uh - th) // 2))
            else:
                out.paste((230, 232, 236), (0, 0, uw, uh))
            if has_overlay(p.item, s):
                try:
                    pw, ph = p.upright
                    ov = overlay_doc(p.item, s, pw, ph)
                    r = ov[0].rect
                    pix = ov[0].get_pixmap(matrix=fitz.Matrix(uw / r.width, uh / r.height), alpha=True)
                    oim = Image.frombytes("RGBa", (pix.width, pix.height), pix.samples).convert("RGBA")
                    oim = oim.resize((uw, uh))
                    out.paste(oim, (0, 0), oim)
                    ov.close()
                except Exception:
                    log_error(traceback.format_exc())
            if p.rotated:
                out = out.rotate(90, expand=True)
            if s.color_mode != "color":
                out = out.convert("L")
                if s.color_mode == "bw":
                    out = out.point(lambda v: 255 if v > 160 else 0)
                out = out.convert("RGB")
            tkim = ImageTk.PhotoImage(out)
            self.compose_cache[key] = tkim
            budget = 40_000_000                       # about 160 MB of preview pictures at most
            while len(self.compose_cache) > 1 and \
                    sum(i.width() * i.height() for i in self.compose_cache.values()) > budget:
                self.compose_cache.popitem(last=False)
            return tkim

        def _py(self, p):
            """Top of a placement's page on the canvas (sheets are drawn one under another)."""
            ox, oy, z, step = self.preview_geom
            return oy + p.page_no * step

        def draw_preview(self, s):
            c = self.canvas
            c.delete("all")
            P = self.P
            cw, ch = max(c.winfo_width(), 200), max(c.winfo_height(), 200)
            if not self.placements:
                empty = bool(self.items)          # files exist but are all left out
                c.create_text(cw / 2, ch / 2 - 14, text="Every file is left out of this print" if empty
                              else "Your layout will appear here",
                              font=(self.fam, 14, "bold"), fill=P["muted"])
                c.create_text(cw / 2, ch / 2 + 14, text="Right-click a file and choose \u2018put back\u2019" if empty
                              else "Start by adding files in step 1",
                              font=(self.fam, 11), fill=P["muted"])
                c.configure(scrollregion=(0, 0, cw, ch))
                self.vs.grid_remove()
                self.hs.grid_remove()
                return
            pad = U(28)
            W = s.paper_width
            pages = page_count(self.placements) if s.sheet else 1
            gap = U(26)
            total_mm = self.length * pages
            label_room = U(56) if s.sheet else 0          # space for the "sheet 1" labels
            z_w = (cw - 2 * pad - label_room) / W
            z_h = (ch - 2 * pad - U(30) - gap * (pages - 1)) / max(total_mm, 1)
            z = max(min(z_w, z_h), z_w * (0.25 if s.sheet else 0.5)) * self.zoom
            rw, rl = W * z, self.length * z
            ox = max(pad, (cw - rw - label_room) / 2)
            oy = pad
            step = rl + gap
            self.preview_geom = (ox, oy, z, step)
            for k in range(pages):
                top = oy + k * step
                c.create_rectangle(ox + 4, top + 5, ox + rw + 4, top + rl + 5, fill=P["roll_shadow"], outline="")
                c.create_rectangle(ox, top, ox + rw, top + rl, fill="white", outline="")
                if s.sheet:
                    c.create_text(ox + rw + U(8), top + U(4), text=f"sheet {k + 1}", anchor="nw",
                                  fill=P["muted"], font=(self.fam, 8))
            if not s.sheet:
                for x in (ox, ox + rw):
                    c.create_line(x, oy - 12, x, oy + rl + 12, dash=(4, 3), fill=P["muted"])
            e = s.edge_mm
            for i, p in enumerate(self.placements):
                top = self._py(p)
                x0, y0 = ox + p.x * z, top + p.y * z
                x1, y1 = ox + (p.x + p.w) * z, top + (p.y + p.h) * z
                wpx, hpx = max(1, int(round(x1 - x0))), max(1, int(round(y1 - y0)))
                tag = f"p{i}"
                c.create_image(x0, y0, image=self.compose(p, s, wpx, hpx), anchor="nw", tags=(tag, "print"))
                c.create_rectangle(x0, y0, x1, y1, outline="#c9ced6", tags=(tag, "print", "frame"))
                # yellow where the print falls outside what the printer can print
                lim_x0, lim_x1 = ox + e * z, ox + (W - e) * z
                for a, b in ((x0, min(x1, lim_x0)), (max(x0, lim_x1), x1)):
                    if b > a + 0.5:
                        c.create_rectangle(a, y0, b, y1, fill="#ffd400", outline="#e0b400", stipple="gray50",
                                           tags=(tag, "print"))
                if s.sheet:
                    lim_y1 = top + (self.length - e) * z
                    if y1 > lim_y1 + 0.5:
                        c.create_rectangle(x0, max(y0, lim_y1), x1, y1, fill="#ffd400", outline="#e0b400",
                                           stipple="gray50", tags=(tag, "print"))
                if s.crop_marks:
                    for a, b, cc, d in cut_marks(p, s):
                        c.create_line(ox + a * z, top + b * z, ox + cc * z, top + d * z, fill="black")
                if p.strip:
                    c.create_text((x0 + x1) / 2, y1 + U(9), text=f"strip {p.strip[0]}/{p.strip[1]}",
                                  fill=P["muted"], font=(self.fam, 8))
                c.tag_bind(tag, "<Enter>", lambda ev, i=i: self._preview_hover(i))
                c.tag_bind(tag, "<Leave>", lambda ev: self._preview_hover(None))
                c.tag_bind(tag, "<Button-1>", lambda ev, i=i: self._preview_click(i, ev))
                c.tag_bind(tag, "<Double-Button-1>", lambda ev: self.open_text())
            if not s.sheet:
                for cy in cut_lines(self.placements, self.length, s):
                    yy = oy + cy * z
                    c.create_line(ox - U(10), yy, ox + rw + U(10), yy, dash=(6, 4), fill=P["accent"], width=1)
                    c.create_text(ox - U(12), yy, text="\u2702", anchor="e", fill=P["accent"], font=(self.fam, 11))
            bottom = oy + (pages - 1) * step + rl
            if not s.sheet:
                c.create_text(ox + rw / 2, bottom + 18, text=f"\u2195 {self.length:.0f} mm",
                              fill=P["muted"], font=(self.fam, 9))
            total_w, total_h = max(cw, ox + rw + pad + label_room), bottom + U(40)
            c.configure(scrollregion=(0, 0, total_w, total_h))
            (self.vs.grid if total_h > ch + 1 else self.vs.grid_remove)(**({"row": 0, "column": 1, "sticky": "ns"}
                                                                          if total_h > ch + 1 else {}))
            (self.hs.grid if total_w > cw + 1 else self.hs.grid_remove)(**({"row": 1, "column": 0, "sticky": "ew"}
                                                                           if total_w > cw + 1 else {}))
            self.draw_preview_highlight()

        def draw_preview_highlight(self):
            c = self.canvas
            c.delete("hl")
            if not self.placements or not hasattr(self, "preview_geom"):
                return
            ox, oy, z, _ = self.preview_geom
            for p in self.placements:
                if p.item in self.sel:
                    top = self._py(p)
                    c.create_rectangle(ox + p.x * z - 2, top + p.y * z - 2, ox + (p.x + p.w) * z + 2,
                                       top + (p.y + p.h) * z + 2, outline=self.P["accent"], width=2, tags="hl")

        def _preview_hover(self, i):
            c = self.canvas
            c.delete("hov")
            if i is None or i >= len(self.placements) or not hasattr(self, "preview_geom"):
                return
            p = self.placements[i]
            if p.item not in self.items:
                return
            ox, oy, z, _ = self.preview_geom
            label = f"{p.item.name}  \u00b7  {describe(p.item, self.cur_settings)}" + \
                ("  \u00b7  sideways" if p.rotated else "") + \
                (f"  \u00b7  strip {p.strip[0]} of {p.strip[1]}" if p.strip else "") + \
                (f"  \u00b7  {p.eff_dpi:.0f} dpi" if p.eff_dpi else "")
            t = c.create_text(ox + p.x * z + 8, self._py(p) + p.y * z + 8, text=label, anchor="nw",
                              fill="white", font=(self.fam, 9, "bold"), tags="hov")
            bx = c.bbox(t)
            r = c.create_rectangle(bx[0] - 6, bx[1] - 3, bx[2] + 6, bx[3] + 3, fill="#1d2433", outline="", tags="hov")
            c.tag_raise(t, r)

        def _preview_click(self, i, e):
            self.focus_set()
            if i < len(self.placements) and self.placements[i].item in self.items:
                self.select_click(self.placements[i].item, ctrl=bool(e.state & 0x4), shift=bool(e.state & 0x1))

        # ---------------- undo / redo ----------------
        def _snapshot(self, s):
            return (tuple(astuple(it) for it in self.items), tuple(sorted(asdict(s).items())))

        def _record(self, s):
            snap = self._snapshot(s)
            if self._last_snap is None:
                self._last_snap = self._saved_snap = snap
            elif snap != self._last_snap:
                self.history.append(self._last_snap)
                del self.history[:-60]
                self.future.clear()
                self._last_snap = snap

        def _close_item_windows(self):
            if self.text_win is not None and self.text_win.winfo_exists():
                self.text_win.destroy()

        def _restore(self, snap):
            self._close_item_windows()
            items_t, settings_t = snap
            self.items = [Item(*t) for t in items_t]
            self.sel = []
            self._last_snap = snap
            self.apply_settings(Settings(**dict(settings_t)))
            self.anchor = None
            self.refresh_files()
            self._relayout_now()

        def undo(self):
            if self._pending:                       # make sure the latest change is recorded first
                self.after_cancel(self._pending)
                self.relayout()
            if not self.history:
                self.set_status("Nothing to undo.")
                return
            self.future.append(self._last_snap)
            self._restore(self.history.pop())
            self.set_status("Undone.")

        def redo(self):
            if not self.future:
                self.set_status("Nothing to redo.")
                return
            self.history.append(self._last_snap)
            self._restore(self.future.pop())
            self.set_status("Redone.")

        # ---------------- jobs ----------------
        def new_job(self):
            if not self._ok_to_discard():
                return
            self._close_item_windows()
            self.items, self.sel = [], []
            self.job_path = None
            self.history.clear()
            self.future.clear()
            self._last_snap = self._saved_snap = None
            self.anchor = None
            self.refresh_files()
            self._relayout_now()

        def open_job(self, path=None):
            if not self._ok_to_discard():
                return
            if path is None:
                path = filedialog.askopenfilename(parent=self, initialdir=self._dir(), title="Open a RollPrint job",
                                                  filetypes=[("RollPrint jobs", "*" + JOB_EXT), ("All files", "*.*")])
            if not path:
                return
            try:
                self.config(cursor="watch")
                self.update_idletasks()
                s, items, missing = load_job(path)
            except Exception as e:
                messagebox.showerror("RollPrint", f"Couldn't open that job.\n\n{e}")
                return
            finally:
                self.config(cursor="")
            self._close_item_windows()
            self.items, self.sel = items, []
            self.job_path = path
            self.apply_settings(s)
            self.refresh_files()
            self.history.clear()
            self.future.clear()
            self._last_snap = self._saved_snap = self._snapshot(s.clean())
            self._remember_recent(path)
            self.schedule(10)
            if missing:
                messagebox.showwarning("RollPrint", "Some files in this job couldn't be found:\n\n" +
                                       "\n".join(missing[:12]) + "\n\nThey may have been moved or renamed.")

        def save_job(self, save_as=False):
            try:
                s = self.read_settings()
            except Exception:
                messagebox.showerror("RollPrint", "One of the settings isn't a valid number - please fix it first.")
                return False
            path = self.job_path
            if save_as or not path:
                path = filedialog.asksaveasfilename(parent=self, initialdir=self._dir(), defaultextension=JOB_EXT,
                                                    filetypes=[("RollPrint jobs", "*" + JOB_EXT)],
                                                    initialfile=os.path.basename(path or "poster job" + JOB_EXT))
                if not path:
                    return False
            try:
                save_job(path, self.items, s)
            except OSError as e:
                messagebox.showerror("RollPrint", f"Couldn't save the job.\n\n{e}")
                return False
            self.job_path = path
            self._record(s)
            self._saved_snap = self._last_snap
            self._remember_recent(path)
            self.set_status(f"✔ Saved job {os.path.basename(path)}", "ok")
            self.schedule(10)
            return True

        def _remember_recent(self, path):
            rec = [p for p in load_state().get("recent_jobs", []) if p != path]
            save_state(recent_jobs=[path] + rec[:7])

        def _fill_recent(self):
            m = self.recent_menu
            m.delete(0, "end")
            rec = [p for p in load_state().get("recent_jobs", []) if isinstance(p, str)]
            if not rec:
                m.add_command(label="(none yet)", state="disabled")
            for pth in rec:
                m.add_command(label=os.path.basename(pth), command=lambda x=pth: self.open_job(x))

        # ---------------- paper left on the roll ----------------
        def _roll_left(self):
            try:
                v = float(self.roll_left_var.get().replace(",", "."))
                return v if v >= 0 else None
            except ValueError:
                return None

        def new_roll(self):
            v = simpledialog.askfloat("New roll", "How many metres of paper are on the new roll?\n"
                                                  "(It's printed on the roll's label or box.)",
                                      parent=self, minvalue=0.1, maxvalue=1000,
                                      initialvalue=self._roll_left() or 45.7)
            if v:
                self.roll_left_var.set(f"{v:g}")

        def _use_paper(self, length_mm):
            left = self._roll_left()
            if left is not None:
                self.roll_left_var.set(f"{max(0.0, left - length_mm / 1000 - 0.05):.2f}")

        # ---------------- test strip ----------------
        def test_strip(self):
            if self._busy:
                return
            try:
                s = self.read_settings()
            except Exception:
                messagebox.showerror("RollPrint", "One of the settings isn't a valid number - please fix it first.")
                return
            doc, h = test_strip_doc(s)
            printer = self.printer_var.get()
            if sys.platform != "win32" or not printer:
                path = filedialog.asksaveasfilename(parent=self, initialdir=self._dir(), defaultextension=".pdf", filetypes=[("PDF", "*.pdf")],
                                                    initialfile="test strip.pdf")
                if path:
                    doc.save(path)
                    self.set_status(f"✔ Saved {os.path.basename(path)}", "ok")
                doc.close()
                return
            if not messagebox.askyesno("Print test strip?",
                                       f"Print a {h:.0f} mm test strip on {printer}?\n\n"
                                       "Measure the box afterwards: it should be exactly 100 × 30 mm."):
                doc.close()
                return
            self._busy = True
            w, step = self._progress("Printing test strip")
            try:
                print_windows(doc, printer, s, h, lambda f: step(f, "Sending to the printer…"))
                if not s.sheet:
                    self._use_paper(h)
                self.set_status("✔ Test strip sent. Measure the box: 100 × 30 mm.", "ok")
            except Exception as e:
                log_error(traceback.format_exc())
                self._end_progress(w)
                messagebox.showerror("RollPrint", f"The test strip didn't print.\n\n{e}")
            finally:
                doc.close()
                self._busy = False
                self._end_progress(w)

        # ---------------- print history ----------------
        def open_history(self):
            rows = read_print_log()
            w, f = self._dialog("Print history", 260, 90)
            w.resizable(True, True)
            ttk.Label(f, text="Print history", style="Step.TLabel").pack(anchor="w")
            month = time.strftime("%Y-%m")
            this = [r for r in rows if str(r.get("date", "")).startswith(month)]
            metres = sum(float(r.get("metres") or 0) for r in this)
            sheets = sum(int(r.get("sheets") or 0) for r in this)
            ttk.Label(f, text=f"This month: {len(this)} job(s), {sum(int(r.get('prints') or 0) for r in this)} "
                              f"print(s), {metres:.1f} m of roll" + (f", {sheets} sheet(s)" if sheets else ""),
                      style="Hint.TLabel").pack(anchor="w", pady=(2, 8))
            cols = ("date", "job", "prints", "paper", "metres", "colour", "files")
            tv = ttk.Treeview(f, columns=cols, show="headings", height=14)
            for c_, wd in zip(cols, (120, 120, 50, 110, 60, 90, 260)):
                tv.heading(c_, text=c_.capitalize())
                tv.column(c_, width=U(wd), anchor="w")
            for r in reversed(rows[-500:]):
                tv.insert("", "end", values=[r.get(c_, "") for c_ in cols])
            bf = ttk.Frame(f)
            bf.pack(side="bottom", fill="x", pady=(10, 0))
            tv.pack(fill="both", expand=True)
            tv.bind("<Enter>", lambda e: tv.focus_set())

            def open_csv():
                if os.path.isfile(log_path()):
                    webbrowser.open(log_path())
                else:
                    messagebox.showinfo("RollPrint", "Nothing has been printed yet.", parent=w)
            ttk.Button(bf, text="Open in Excel", command=open_csv).pack(side="left")
            ttk.Button(bf, text="Close", style="Accent.TButton", command=w.destroy).pack(side="right")
            if not rows:
                ttk.Label(f, text="Nothing has been printed with RollPrint yet.", style="Hint.TLabel").pack(anchor="w")

        # ---------------- text size ----------------
        def set_text_size(self, f):
            if abs(f - self.text_size) < 1e-6:
                return
            save_state(text_size=f)
            if messagebox.askyesno("Text size", "RollPrint needs to restart to change the text size.\n\nRestart now?"):
                self.restart()

        def restart(self):
            if self._busy or not self._ok_to_discard():
                return
            args = [sys.executable] if getattr(sys, "frozen", False) else [sys.executable, os.path.abspath(__file__)]
            try:
                subprocess.Popen(args, close_fds=True, env=fresh_env())
            except OSError as e:
                messagebox.showerror("RollPrint", f"Couldn't restart - please open RollPrint again.\n\n{e}")
                return
            self.destroy()

        # ---------------- updates ----------------
        def open_updates(self):
            if self.upd_win is not None and self.upd_win.winfo_exists():
                self.upd_win.lift()
                return
            st = load_state()
            w, f = self._dialog("Updates")
            self.upd_win = w
            repo = tk.StringVar(value=st.get("update_repo") or UPDATE_REPO)
            auto = tk.BooleanVar(value=st.get("auto_update", True))
            ttk.Label(f, text=f"You have RollPrint {APP_VERSION}.").grid(row=0, column=0, columnspan=2, sticky="w")
            ttk.Label(f, text="GitHub project").grid(row=1, column=0, sticky="w", pady=(12, 2))
            ttk.Entry(f, textvariable=repo, width=32).grid(row=1, column=1, sticky="ew", pady=(12, 2), padx=(8, 0))
            ttk.Label(f, text="e.g. your-name/RollPrint - where new versions are published",
                      style="Hint.TLabel").grid(row=2, column=1, sticky="w", padx=(8, 0))
            ttk.Checkbutton(f, text="Check for updates when RollPrint starts", variable=auto,
                            style="Switch.TCheckbutton" if self.sv else "TCheckbutton").grid(
                row=3, column=0, columnspan=2, sticky="w", pady=(12, 0))
            msg = ttk.Label(f, text="", style="Hint.TLabel", wraplength=U(380))
            msg.grid(row=4, column=0, columnspan=2, sticky="w", pady=(10, 0))

            def store():
                r = repo.get().strip().strip("/")
                r = re.sub(r"^https?://github\.com/", "", r)
                save_state(update_repo=r, auto_update=bool(auto.get()))
                return r

            def check():
                if not store():
                    msg.configure(text="Type the GitHub project first.")
                    return
                msg.configure(text="Checking…")
                self.check_updates(manual=True)
            bf = ttk.Frame(f)
            bf.grid(row=5, column=0, columnspan=2, sticky="ew", pady=(14, 0))
            ttk.Button(bf, text="Check now", command=check).pack(side="left")
            ttk.Button(bf, text="Done", style="Accent.TButton", command=lambda: (store(), w.destroy())).pack(side="right")
            w.protocol("WM_DELETE_WINDOW", lambda: (store(), w.destroy()))
            self._upd_msg = msg

        def check_updates(self, manual=False):
            st = load_state()
            repo = st.get("update_repo") or UPDATE_REPO
            if not repo:
                if manual:
                    if messagebox.askyesno("Updates", "RollPrint doesn't know where to look for updates yet.\n\n"
                                                      "Set the GitHub project now?"):
                        self.open_updates()
                return
            if not manual:
                if not st.get("auto_update", True) or time.time() - float(st.get("last_update_check", 0)) < 20 * 3600:
                    return
            save_state(last_update_check=time.time())

            def work():
                try:
                    self._update_q.put(("ok", latest_release(repo)))
                except Exception as e:
                    self._update_q.put(("err", e))
            threading.Thread(target=work, daemon=True).start()
            self.after(300, lambda: self._poll_update(manual))

        def _poll_update(self, manual):
            try:
                kind, val = self._update_q.get_nowait()
            except queue.Empty:
                self.after(300, lambda: self._poll_update(manual))
                return
            msg = getattr(self, "_upd_msg", None)
            if kind == "err":
                if msg is not None and msg.winfo_exists():
                    msg.configure(text=f"Couldn't check: {val}")
                elif manual:
                    messagebox.showwarning("Updates", f"Couldn't check for updates.\n\n{val}")
                return
            rel = val
            newer = parse_version(rel["version"]) > parse_version(APP_VERSION)
            if msg is not None and msg.winfo_exists():
                msg.configure(text=f"Latest version: {rel['version']}" + (" (new!)" if newer else " - you're up to date."))
            if not newer:
                if manual and (msg is None or not msg.winfo_exists()):
                    messagebox.showinfo("Updates", f"You have the latest version ({APP_VERSION}).")
                return
            if not manual and load_state().get("skip_version") == rel["version"]:
                return
            self._offer_update(rel)

        def _offer_update(self, rel):
            w, f = self._dialog("Update available", 380, 140)
            ttk.Label(f, text=f"RollPrint {rel['version']} is available", style="Step.TLabel").pack(anchor="w")
            ttk.Label(f, text=f"You have {APP_VERSION}.", style="Hint.TLabel").pack(anchor="w", pady=(2, 8))
            notes = (rel.get("notes") or "").strip()
            if notes:
                t = tk.Text(f, width=58, height=8, wrap="word", relief="flat", bg=self.P["help_bg"], fg=self.P["ink"],
                            font=(self.fam, 9), highlightthickness=0, padx=8, pady=6)
                t.insert("end", notes[:2000])
                t.configure(state="disabled")
                t.pack(fill="x")
            frozen = getattr(sys, "frozen", False) and sys.platform == "win32" and rel.get("asset_url")
            bf = ttk.Frame(f)
            bf.pack(fill="x", pady=(12, 0))

            def skip():
                save_state(skip_version=rel["version"])
                w.destroy()
            ttk.Button(bf, text="Skip this version", command=skip).pack(side="left")
            ttk.Button(bf, text="Later", command=w.destroy).pack(side="left", padx=6)
            if frozen:
                ttk.Button(bf, text="Update now", style="Accent.TButton",
                           command=lambda: (w.destroy(), self._install_update(rel))).pack(side="right")
            else:
                ttk.Button(bf, text="Open download page", style="Accent.TButton",
                           command=lambda: (webbrowser.open(rel["page"]), w.destroy())).pack(side="right")

        def _install_update(self, rel):
            exe = os.path.abspath(sys.executable)
            if not os.access(os.path.dirname(exe), os.W_OK):
                messagebox.showwarning("Updates", "RollPrint can't replace itself in this folder:\n" +
                                       os.path.dirname(exe) + "\n\nMove RollPrint.exe to your Documents or Desktop "
                                       "and try again, or download the new version from the page that opens.")
                webbrowser.open(rel["page"])
                return
            if not self._ok_to_discard():
                return
            self._busy = True
            w, step = self._progress("Downloading update")
            try:
                new = download_update(rel, lambda frac: step(frac, "Downloading the new version…"))
                step(1.0, "Restarting RollPrint…")
                start_swap(new, exe)
            except Exception as e:
                log_error(traceback.format_exc())
                self._end_progress(w)
                self._busy = False
                self._end_progress(w)
                messagebox.showerror("Updates", f"The update didn't work, so nothing was changed.\n\n{e}")
                return
            self._busy = False
            self.destroy()

        # ---------------- output ----------------
        def _ready(self):
            if self._busy:
                return None
            try:
                s = self.read_settings()
            except Exception:
                messagebox.showerror("RollPrint", "One of the settings isn't a valid number - please fix it first.")
                return None
            self.placements, self.length, self.warnings = layout(self.items, s)
            if not self.placements:
                messagebox.showinfo("RollPrint", "Every file is left out of this print - right-click a file to put "
                                                  "it back." if self.items else "Add some files in step 1 first.")
                return None
            return s

        def _progress(self, title):
            """Small modal window with a progress bar; blocks other clicks while working."""
            w = tk.Toplevel(self)
            w.title(title)
            w.transient(self)
            w.resizable(False, False)
            w.protocol("WM_DELETE_WINDOW", lambda: None)
            f = ttk.Frame(w, padding=18)
            f.pack(fill="both", expand=True)
            lbl = ttk.Label(f, text=title + "…", width=40)
            lbl.pack(anchor="w")
            bar = ttk.Progressbar(f, mode="determinate", maximum=100, length=320)
            bar.pack(pady=(10, 0))
            w.geometry(f"+{self.winfo_rootx() + 500}+{self.winfo_rooty() + 300}")
            w.update_idletasks()
            try:
                w.grab_set()
            except tk.TclError:
                pass

            def step(frac, text=None):
                bar["value"] = max(0, min(100, frac * 100))
                if text:
                    lbl.configure(text=text)
                w.update()
            return w, step

        def _end_progress(self, w):
            """Close a progress window (safe to call twice)."""
            try:
                if w is not None and w.winfo_exists():
                    w.grab_release()
                    w.destroy()
            except tk.TclError:
                pass

        def save_pdf(self):
            s = self._ready()
            if not s:
                return
            path = filedialog.asksaveasfilename(parent=self, initialdir=self._dir(), defaultextension=".pdf",
                                                filetypes=[("PDF", "*.pdf")], initialfile="roll layout.pdf")
            if not path:
                return
            self._busy = True
            w, step = self._progress("Saving PDF")
            try:
                doc = build_job_pdf(self.placements, self.length, s, progress=lambda f: step(f, "Laying out…"))
                step(0.95, "Writing the file…")
                doc.save(path, garbage=3, deflate=True)
                doc.close()
                self.set_status(f"✔ Saved {os.path.basename(path)}", "ok")
            except Exception as e:
                log_error(traceback.format_exc())
                self._end_progress(w)
                messagebox.showerror("RollPrint", f"Couldn't save the PDF.\n\n{e}")
            finally:
                self._busy = False
                self._end_progress(w)

        def do_print(self):
            s = self._ready()
            if not s:
                return
            if sys.platform != "win32":
                messagebox.showinfo("RollPrint", "Printing works on Windows. Use Save PDF here.")
                return
            printer = self.printer_var.get()
            if not printer:
                messagebox.showerror("RollPrint", "Choose your printer in step 3 first.\n\n"
                                                  "If it isn't listed, the printer driver may not be installed - "
                                                  "see Help > Printer driver.")
                return
            n = len(self.placements)
            left = self._roll_left() if not s.sheet else None
            extra = ""
            if left is not None and self.length / 1000 > left:
                extra = f"\n\n\u26a0 Only {left:.2f} m is left on the roll - the job may run out of paper."
            if not messagebox.askyesno(
                    "Ready to print?",
                    f"Print {n} poster{'s' if n != 1 else ''} on {printer}?\n\n" +
                    (f"This uses {page_count(self.placements)} {s.sheet_size} sheet(s) - load them in the tray "
                     "and choose sheet paper in the printer if it asks." if s.sheet else
                     f"This uses {self.length / 1000:.2f} m of the {s.roll_width_mm:g} mm roll.") + extra):
                return
            self._busy = True
            w, step = self._progress("Printing")
            try:
                pieces = cut_pieces(self.placements, self.length, s)
                n_p = len(pieces)
                job_id = None
                for k, (pls, h) in enumerate(pieces):
                    label = f" ({k + 1} of {n_p})" if n_p > 1 else ""
                    doc = build_pdf(pls, h, s, progress=lambda f, k=k: step((k + f * 0.3) / n_p, "Laying out" + label + "…"))
                    try:
                        job_id = print_windows(doc, printer, s, h,
                                               lambda f, k=k: step((k + 0.3 + f * 0.7) / n_p,
                                                                   "Sending to the printer" + label + "…"))
                    finally:
                        doc.close()
                if not s.sheet:
                    self._use_paper(self.length)
                log_print(os.path.splitext(os.path.basename(self.job_path))[0] if self.job_path else "",
                          self.placements, s, self.length)
                self.set_status("\u2714 Sent to Windows. Watching the print queue\u2026", "ok")
                self.after(1500, lambda: self._watch_job(printer, job_id, 0))
            except Exception as e:
                log_error(traceback.format_exc())
                self._end_progress(w)
                self.set_status("Printing didn't work - see the message.", "err")
                if messagebox.askyesno("RollPrint", f"Printing didn't work.\n\n{e}\n\n"
                                                    "Try printing through your PDF app instead?"):
                    self.print_via_pdf_app()
            finally:
                self._busy = False
                self._end_progress(w)

        def _watch_job(self, printer, job_id, n):
            """Follow the job in Windows' print queue for a while and say what's happening."""
            if not job_id:
                return
            try:
                in_queue, problem, text = queue_report(printer, job_id)
            except Exception:
                log_error(traceback.format_exc())
                return
            if problem:
                self.set_status("\u26a0 " + text, "warn")
                if not getattr(self, "_told_problem", None) == job_id:
                    self._told_problem = job_id
                    messagebox.showwarning(
                        "Printer needs attention", text + "\n\nCheck the printer's screen - it may be asking you to "
                        "load or confirm the paper. You can also open the print queue from Windows Settings > "
                        "Printers & scanners.")
            elif in_queue:
                self.set_status(text + (" Big posters can take a few minutes." if n >= 5 else ""))
            else:
                self.set_status("\u2714 " + text + " If nothing prints, check the printer's screen.", "ok")
                return
            if n < 90:                                  # keep watching for about 3 minutes
                self.after(2000, lambda: self._watch_job(printer, job_id, n + 1))
            elif in_queue:
                self.set_status("\u26a0 The job is still waiting in the Windows print queue. Check the printer's "
                                "screen, or try File > Print through PDF app.", "warn")

        def print_via_pdf_app(self):
            """Backup route: hand a PDF to the computer's PDF app to print."""
            s = self._ready()
            if not s:
                return
            self._busy = True
            w, step = self._progress("Preparing PDF")
            try:
                doc = build_job_pdf(self.placements, self.length, s, progress=lambda f: step(f, "Laying out\u2026"))
                path = os.path.join(_cache_dir(), f"RollPrint job {time.strftime('%Y-%m-%d %H-%M-%S')}.pdf")
                doc.save(path, garbage=3, deflate=True)
                doc.close()
            except Exception as e:
                log_error(traceback.format_exc())
                self._end_progress(w)
                messagebox.showerror("RollPrint", f"Couldn't prepare the PDF.\n\n{e}")
                return
            finally:
                self._busy = False
                self._end_progress(w)
            if sys.platform == "win32":
                try:
                    os.startfile(path)              # opens in the PDF app; print from there (Ctrl+P)
                except OSError as e:
                    messagebox.showerror("RollPrint", f"No app is set up to open PDFs.\n\n{e}")
                    return
                messagebox.showinfo("RollPrint", "The job has opened in your PDF app. Press Ctrl+P there, choose the "
                                                 "DesignJet and set the paper size to match "
                                                 f"({s.paper_width:g} mm wide).")
            else:
                webbrowser.open(path)

    App().mainloop()


if __name__ == "__main__":
    run_gui(sys.argv[1:])
