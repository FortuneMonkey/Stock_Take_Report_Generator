"""TIF Converter — TIF/TIFF (incl. multi-page scans) to PDF, with optional merge and size-split ZIPs."""
import io, os, gc, zipfile, tempfile, shutil
from datetime import date

import pandas as pd
import streamlit as st
from PIL import Image, ImageSequence

import ui.theme as ui

Image.MAX_IMAGE_PIXELS = None   # scanned drawings can be very large
try:
    from pypdf import PdfWriter
    _HAS_PYPDF = True
except Exception:
    _HAS_PYPDF = False

TIF_ZIP_PART_LIMIT = 100 * 1024 * 1024   # keep each ZIP download under ~100 MB

def tif_prepare_frame(frame):
    """Return an RGB / L / 1-bit copy of a TIFF frame that PDF can embed."""
    if frame.mode in ("1", "L", "RGB"):
        return frame.copy()
    if frame.mode in ("RGBA", "LA", "PA"):
        rgba = frame.convert("RGBA")
        bg = Image.new("RGB", rgba.size, (255, 255, 255))
        bg.paste(rgba, mask=rgba.split()[3])
        return bg
    if frame.mode.startswith("I;16"):
        return frame.point(lambda x: x / 256).convert("L")
    if frame.mode in ("I", "F"):
        return frame.convert("L")
    return frame.convert("RGB")          # P, CMYK, YCbCr, etc.

def tif_save_pdf(pages, res=200.0, quality=85):
    """Write PIL pages to PDF bytes. Pure 1-bit scans keep lossless CCITT (no quality arg)."""
    buf = io.BytesIO()
    if all(p.mode == "1" for p in pages):
        pages[0].save(buf, format="PDF", save_all=True, append_images=pages[1:], resolution=res)
    else:
        pages = [p.convert("L") if p.mode == "1" else p for p in pages]
        pages[0].save(buf, format="PDF", save_all=True, append_images=pages[1:],
                      resolution=res, quality=quality)
    return buf.getvalue()

def tif_to_pdf_file(file_bytes: bytes, out_path: str, quality: int = 85, force_gray: bool = False) -> int:
    """Convert one TIFF to a PDF on disk, one page at a time so memory stays low.
    Returns the page count."""
    img = Image.open(io.BytesIO(file_bytes))
    dpi = img.info.get("dpi", (200, 200))
    try:    res = float(dpi[0])
    except Exception: res = 200.0
    if res < 50: res = 200.0

    n = 0
    if _HAS_PYPDF:
        writer = PdfWriter()
        for frame in ImageSequence.Iterator(img):
            pg = tif_prepare_frame(frame)
            if force_gray and pg.mode == "RGB": pg = pg.convert("L")
            writer.append(io.BytesIO(tif_save_pdf([pg], res, quality)))
            del pg; n += 1
        if n == 0: raise ValueError("No image data found in file.")
        with open(out_path, "wb") as fh: writer.write(fh)
        writer.close()
    else:   # fallback: needs all pages in memory
        pages = []
        for frame in ImageSequence.Iterator(img):
            pg = tif_prepare_frame(frame)
            if force_gray and pg.mode == "RGB": pg = pg.convert("L")
            pages.append(pg)
        if not pages: raise ValueError("No image data found in file.")
        n = len(pages)
        with open(out_path, "wb") as fh: fh.write(tif_save_pdf(pages, res, quality))
    img.close(); gc.collect()
    return n

def tif_merge_pdfs(paths, out_path):
    w = PdfWriter()
    for p in paths: w.append(p)
    with open(out_path, "wb") as fh: w.write(fh)
    w.close()

def tif_build_zip_parts(files, workdir, base_name):
    """files = [(name, path)]. Returns [(zip_name, zip_path)] each under TIF_ZIP_PART_LIMIT."""
    parts, cur, cur_size = [], [], 0
    for name, path in files:
        sz = os.path.getsize(path)
        if cur and cur_size + sz > TIF_ZIP_PART_LIMIT:
            parts.append(cur); cur, cur_size = [], 0
        cur.append((name, path)); cur_size += sz
    if cur: parts.append(cur)
    out = []
    for i, grp in enumerate(parts, 1):
        zname = f"{base_name}.zip" if len(parts) == 1 else f"{base_name}_part{i}of{len(parts)}.zip"
        zpath = os.path.join(workdir, zname)
        with zipfile.ZipFile(zpath, "w", zipfile.ZIP_STORED) as zf:   # PDFs are already compressed
            for name, path in grp: zf.write(path, arcname=name)
        out.append((zname, zpath))
    return out

def tif_cleanup():
    old = st.session_state.get("tif_out")
    if old and old.get("dir"): shutil.rmtree(old["dir"], ignore_errors=True)
    st.session_state.tif_out = None


# ══════════════════════════════════════════════════════════════════════════════
# PAGE
# ══════════════════════════════════════════════════════════════════════════════
def _convert(tif_files, quality, gray, merge):
    """Convert every upload to PDF in a temp folder; result kept in session state."""
    tif_cleanup()
    workdir = tempfile.mkdtemp(prefix="tif2pdf_")
    done, errors, used_names = [], [], set()       # done = (pdf_name, path, pages)
    bar = st.progress(0.0, text="Starting…")
    total = len(tif_files)
    for i, f in enumerate(tif_files, 1):
        bar.progress((i - 1) / total, text=f"Converting {i}/{total}: {f.name}")
        try:
            base = os.path.splitext(f.name)[0]
            name, k = base + ".pdf", 2
            while name.lower() in used_names:                 # avoid duplicate names overwriting
                name = f"{base}_{k}.pdf"; k += 1
            used_names.add(name.lower())
            path = os.path.join(workdir, name)
            done.append((name, path, tif_to_pdf_file(f.getvalue(), path, quality, gray)))
        except Exception as e:
            errors.append((f.name, f"{type(e).__name__}: {e}"))
        gc.collect()

    if done and merge and _HAS_PYPDF:
        bar.progress(1.0, text="Merging…")
        try:
            mname = f"Merged_{date.today():%d-%b-%Y}.pdf"
            mpath = os.path.join(workdir, mname)
            tif_merge_pdfs([p for _, p, _ in done], mpath)
            mpages = sum(n for _, _, n in done)
            for _, p, _ in done: os.remove(p)
            done = [(mname, mpath, mpages)]
        except Exception as e:
            errors.append(("Merge", f"{type(e).__name__}: {e}"))

    zips = []
    if len(done) > 1:
        bar.progress(1.0, text="Creating ZIP…")
        zips = tif_build_zip_parts([(n, p) for n, p, _ in done], workdir, f"TIF_to_PDF_{date.today():%d-%b-%Y}")
    bar.empty()
    st.session_state.tif_out = {"dir": workdir, "files": done, "zips": zips, "errors": errors}


def _show_results():
    out = st.session_state.get("tif_out")
    if not out: return
    for fname, err in out["errors"]:
        st.error(f"❌ {fname}: {err}")
    files = [x for x in out["files"] if os.path.exists(x[1])]
    if not files: return
    st.success(f"✅ {len(files)} PDF(s) created.")
    if len(files) == 1:
        fname, path, n = files[0]
        with open(path, "rb") as fh: data = fh.read()
        st.download_button(f"⬇️ Download {fname}", data=data, file_name=fname, mime="application/pdf",
                           use_container_width=True, type="primary")
        st.caption(f"{n} page(s) · {len(data)/1024:,.0f} KB")
        return
    for zname, zpath in out["zips"]:
        with open(zpath, "rb") as fh: zdata = fh.read()
        st.download_button(f"⬇️ Download {zname}  ({len(zdata)/1048576:,.1f} MB)", data=zdata, file_name=zname,
                           mime="application/zip", use_container_width=True, type="primary", key=f"tif_zip_{zname}")
    if len(out["zips"]) > 1:
        st.caption("Large batch — split into several ZIPs to stay within the download size limit.")
    with st.expander(f"📄 Converted files ({len(files)})"):
        st.dataframe(pd.DataFrame({"PDF": [x[0] for x in files], "Pages": [x[2] for x in files],
                                   "Size (KB)": [round(os.path.getsize(x[1]) / 1024) for x in files]}),
                     use_container_width=True, hide_index=True)


def render():
    if "tif_out" not in st.session_state: st.session_state.tif_out = None
    ui.page_header("🖼️", "TIF Converter", "TIF / TIFF scans (including multi-page) to PDF")

    with ui.card("tif_converter-1"):
        ui.section("Upload files")
        tif_files = st.file_uploader("Upload TIF / TIFF file(s)", type=["tif", "tiff"], accept_multiple_files=True,
                                     key="tif_upload", label_visibility="collapsed",
                                     help="Multi-page TIFFs become multi-page PDFs.")
        with st.expander("⚙️ Options", expanded=False):
            c1, c2 = st.columns(2)
            quality = c1.slider("Image quality (colour / greyscale)", 30, 100, 85,
                                help="Lower = smaller file. Black & white scans are unaffected.")
            gray = c2.checkbox("Convert colour pages to greyscale", value=False,
                               help="Smaller PDF if the scan doesn't need colour.")
            merge = st.checkbox("Merge all uploaded files into one PDF", value=False, disabled=not _HAS_PYPDF,
                                help="Requires the pypdf package." if not _HAS_PYPDF else None)

    if not tif_files:
        st.info("Upload one or more TIF files to get started.")
        return

    with ui.card("tif_converter-2"):
        total_mb = sum(f.size for f in tif_files) / 1048576
        ui.section(f"{len(tif_files)} file(s) · {total_mb:,.1f} MB")
        st.dataframe(pd.DataFrame({"File": [f.name for f in tif_files],
                                   "Size (MB)": [round(f.size / 1048576, 2) for f in tif_files]}),
                     use_container_width=True, hide_index=True, height=min(35 * len(tif_files) + 38, 300))
        if st.button("🔄 Convert to PDF", type="primary", use_container_width=True, key="tif_convert_btn"):
            _convert(tif_files, quality, gray, merge)
        _show_results()
