#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Convierte un export de "Publicaciones del perfil" de Facebook a .docx por nota,
embebiendo las imágenes desde un directorio 'media' local.

- Recorta SIEMPRE desde '/media/' (no depende de 'posts/media/').
- Si no encuentra la ruta, busca por NOMBRE de archivo en todo 'media/'.
- Convierte imágenes problemáticas a PNG en un caché antes de insertarlas.

Autor: prome-friendly :)
"""

import argparse
import os
import re
import sys
from html import unescape
from pathlib import Path
from urllib.parse import urlparse, unquote

from bs4 import BeautifulSoup
from docx import Document
from docx.shared import Inches
from PIL import Image, ImageFile
from unidecode import unidecode

# Soporta JPEGs truncados de algunos exports
ImageFile.LOAD_TRUNCATED_IMAGES = True

# Intenta soportar HEIC/HEIF si está instalado
try:
    import pillow_heif  # type: ignore
    pillow_heif.register_heif_opener()
except Exception:
    pass

# ---------- Config por defecto (tu ruta real) ----------
DEFAULT_MEDIA_ROOT = Path("/home/prome/Downloads/Archivo/media")

# Tipos soportados por python-docx sin conversión
DOCX_NATIVE_EXTS = {".jpg", ".jpeg", ".png", ".gif", ".bmp", ".tif", ".tiff"}
# Tipos que convertiremos a PNG si aparecen
CONVERT_EXTS = {".webp", ".heic", ".heif", ".avif"}


# ---------- Utilidades ----------

def slugify(text: str, maxlen: int = 80) -> str:
    text = unidecode(text or "").strip().lower()
    text = re.sub(r"[^\w\s-]", "", text)
    text = re.sub(r"[\s_-]+", "-", text)
    text = text.strip("-")
    return (text or "nota")[:maxlen]


def ensure_outdir(p: Path) -> None:
    p.mkdir(parents=True, exist_ok=True)


def build_media_index(media_root: Path, debug: bool = False) -> dict[str, list[Path]]:
    """
    Crea un índice: filename_lower -> [rutas posibles]
    """
    index: dict[str, list[Path]] = {}
    for root, _, files in os.walk(media_root):
        for fname in files:
            key = fname.lower()
            index.setdefault(key, []).append(Path(root) / fname)
    if debug:
        print(f"[index] Archivos indexados: {sum(len(v) for v in index.values())}")
    return index


def _extract_relative_from_media(src: str) -> str | None:
    """
    Devuelve la subruta que aparece DESPUÉS de 'media/', o None si no hay 'media/'.
    """
    s = unescape(src)
    parsed = urlparse(s)
    s = unquote(parsed.path if parsed.scheme else s).replace("\\", "/")

    lowers = s.lower()
    i = lowers.find("/media/")
    if i == -1:
        i = lowers.find("media/")
        if i == -1:
            return None
        return s[i + len("media/") :].lstrip("/")
    return s[i + len("/media/") :].lstrip("/")


def guess_media_path(
    src: str,
    media_root: Path,
    file_index: dict[str, list[Path]],
    debug: bool = False
) -> Path | None:
    """
    1) Intento directo: media_root / <subruta tras 'media/'>
    2) Si no existe: buscar por basename en file_index (case-insensitive).
       - Si hay varios candidatos, elegir el que tenga en su path
         alguna carpeta cuyo nombre también aparezca en el src (heurística).
    """
    if not src:
        return None

    # (1) Intento directo desde 'media/'
    rel = _extract_relative_from_media(src)
    if rel:
        cand = media_root / rel
        # proteger por doble 'media/' en algunos casos
        if not cand.exists() and rel.lower().startswith("media/"):
            cand = media_root / rel.split("media/", 1)[1]
        if cand.exists():
            if debug:
                print(f"[path] DIRECT -> {cand}")
            return cand

    # (2) Fallback por basename
    s = unescape(src)
    parsed = urlparse(s)
    s = unquote(parsed.path if parsed.scheme else s).replace("\\", "/")
    basename = os.path.basename(s).lower()
    if not basename:
        if debug:
            print(f"[path] NO BASENAME src='{src}'")
        return None

    candidates = file_index.get(basename, [])

    if not candidates:
        # prueba también sin extensión (algunos exports cambian extensión)
        name_no_ext = os.path.splitext(basename)[0]
        # recolecta candidatos con el mismo nombre base
        loose = []
        for k, lst in file_index.items():
            if os.path.splitext(k)[0] == name_no_ext:
                loose.extend(lst)
        candidates = loose

    if not candidates:
        if debug:
            print(f"[path] NO MATCH by name '{basename}'")
        return None

    # Si hay varios: prioriza los que coincidan por nombre de carpeta presente en src
    src_lower = s.lower()
    scored = []
    for p in candidates:
        score = 0
        # bonus si el nombre de la carpeta aparece en el src
        parts = [seg.lower() for seg in p.parts]
        for seg in parts[-4:]:  # miramos últimas carpetas
            if seg and seg in src_lower:
                score += 1
        # penalización por distancia de longitud
        score -= abs(len(str(p)) - len(s)) * 1e-4
        scored.append((score, p))
    scored.sort(reverse=True, key=lambda x: x[0])
    best = scored[0][1]
    if debug:
        reason = " ".join([f"{sc:.3f}:{pp}" for sc, pp in scored[:3]])
        print(f"[path] NAME-FALLBACK -> {best}  | {reason}")
    return best


def add_image(doc: Document, img_path: Path, cache_dir: Path, debug: bool = False):
    """
    Inserta la imagen. Si falla o el formato no es nativo de docx,
    la convierte a PNG en cache_dir y la inserta.
    """
    ext = img_path.suffix.lower()

    def _insert(p: Path):
        doc.add_picture(str(p), width=Inches(6.0))

    try:
        if ext in DOCX_NATIVE_EXTS:
            _insert(img_path)
            return
        # convertir por no-nativo
        cache_dir.mkdir(parents=True, exist_ok=True)
        out = cache_dir / (img_path.stem + ".png")
        Image.open(img_path).convert("RGB").save(out, format="PNG")
        if debug:
            print(f"[img] CONVERT -> {out}")
        _insert(out)
    except Exception as e1:
        # último intento: re-guardar a PNG aunque sea nativo (por archivos dañados)
        try:
            cache_dir.mkdir(parents=True, exist_ok=True)
            out = cache_dir / (img_path.stem + ".png")
            with Image.open(img_path) as im:
                im = im.convert("RGB")
                im.save(out, format="PNG")
            if debug:
                print(f"[img] RECOVER -> {out}")
            _insert(out)
        except Exception as e2:
            raise RuntimeError(f"no se pudo insertar ni convertir ({e1} / {e2})") from e2


def extract_note_text(section) -> str:
    """
    Extrae texto 'humano' de la sección, ignorando contenedores con <img>/<video>.
    """
    body_texts = []
    for pin in section.select("div._2pin"):
        for div in pin.find_all("div", recursive=True):
            if div.find(["img", "video"]):
                continue
            txt = div.get_text(separator="\n", strip=True)
            if txt:
                body_texts.append(txt)
    seen, result = set(), []
    for t in body_texts:
        if t not in seen:
            seen.add(t)
            result.append(t)
    return "\n\n".join(result).strip()


# ---------- Proceso principal ----------

def process(html_path: Path, media_root: Path, out_dir: Path, debug: bool = False):
    ensure_outdir(out_dir)
    html = html_path.read_text(encoding="utf-8", errors="ignore")
    soup = BeautifulSoup(html, "lxml")

    sections = soup.select("section._a6-g")
    if not sections:
        print("No se encontraron notas (<section._a6-g>) en el HTML.", file=sys.stderr)
        return

    # Índice de archivos por nombre para el fallback
    file_index = build_media_index(media_root, debug=debug)
    cache_dir = out_dir / "_cache_images"

    print(f"Notas encontradas: {len(sections)}")
    counter = 0

    for sec in sections:
        counter += 1

        title = (sec.find("h2").get_text(strip=True) if sec.find("h2") else "Publicación")
        footer = sec.select_one("footer ._a72d")
        date_txt = footer.get_text(strip=True) if footer else ""
        body = extract_note_text(sec)

        base = f"{counter:03d}-{slugify(date_txt or title)}"
        dest = out_dir / f"{base}.docx"

        doc = Document()
        doc.add_heading(title, level=1)
        if date_txt:
            doc.add_paragraph(date_txt)
        if body:
            doc.add_paragraph("")
            doc.add_paragraph(body)

        # Todas las <img>, sin filtrar por sufijo (porque a veces el src no trae extensión clara)
        imgs = sec.select("img[src]")
        if imgs:
            doc.add_paragraph("")
            doc.add_paragraph("Imágenes:")

        for img in imgs:
            src = img.get("src", "")
            try:
                p = guess_media_path(src, media_root, file_index, debug=debug)
                if p and p.exists():
                    add_image(doc, p, cache_dir, debug=debug)
                else:
                    doc.add_paragraph(f"[Imagen no localizada: {src}]")
            except Exception as e:
                # Reporta el nombre que *debería* ser y el error real
                name = os.path.basename(unquote(urlparse(unescape(src)).path or src))
                doc.add_paragraph(f"[No se pudo insertar imagen: {name}] ({e})")

        # Videos (solo referencia)
        for v in sec.select("video[src]"):
            vsrc = v.get("src", "")
            vp = guess_media_path(vsrc, media_root, file_index, debug=debug)
            if vp and vp.exists():
                doc.add_paragraph(f"[Video en archivo: {vp}]")
            else:
                doc.add_paragraph(f"[Video no localizado: {vsrc}]")

        doc.save(str(dest))
        print(f"✓ Guardado: {dest.name}")

    print(f"Listo. Archivos guardados en: {out_dir}")


# ---------- CLI ----------

def main():
    ap = argparse.ArgumentParser(description="Exportar notas de Facebook a .docx por nota.")
    ap.add_argument("--html", required=True, type=Path, help="Ruta al profile_posts_1.html")
    ap.add_argument("--media", type=Path, default=DEFAULT_MEDIA_ROOT,
                    help=f"Ruta al directorio 'media' (por defecto: {DEFAULT_MEDIA_ROOT})")
    ap.add_argument("--out", required=True, type=Path, help="Directorio de salida para los .docx")
    ap.add_argument("--debug", action="store_true", help="Imprime detalles de resolución de archivos")
    args = ap.parse_args()

    if not args.html.exists():
        ap.error(f"No existe HTML: {args.html}")
    if not args.media.exists():
        ap.error(f"No existe media/: {args.media}")

    process(args.html, args.media, args.out, debug=args.debug)


if __name__ == "__main__":
    main()
