import asyncio
import json
import logging
import os
import re
import shutil
import sys
import uuid
from contextlib import asynccontextmanager
from typing import List, Optional

# Pastikan direktori backend masuk sys.path agar impor lokal selalu berhasil
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from converter import (
    compress_image,
    compress_image_to_target,
    compress_pdf,
    convert_excel_to_pdf,
    convert_images_to_pdf_with_options,
    convert_pdf_to_excel,
    convert_pdf_to_images,
    convert_pdf_to_markdown,
    convert_pdf_to_ppt,
    convert_pdf_to_word_auto,
    convert_pdf_to_word_ms_word,
    convert_pdf_to_word_ocr,
    convert_pdf_to_word_preserve,
    convert_ppt_to_pdf,
    convert_word_to_markdown,
    convert_word_to_pdf,
    get_document_boundary,
    merge_pdf_files,
    remove_camscanner_watermark,
    remove_watermark_auto,
    remove_watermark_inpaint,
    scan_document,
    split_pdf_by_ranges,
    split_pdf_every_n,
    zip_files,
)
from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse, PlainTextResponse, Response
from fastapi.staticfiles import StaticFiles
from security import (
    MAX_BATCH_FILES_COUNT,
    RateLimitMiddleware,
    SecurityHeadersMiddleware,
    sanitize_filename,
    secure_save_upload_file,
)
from starlette.background import BackgroundTask
from utils import cleanup_old_files

# ==============================================================================
# LOGGING & KONFIGURASI PATH
# ==============================================================================
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s"
)
logger = logging.getLogger("converter_app")

PROJECT_ROOT = os.path.dirname(BASE_DIR)
FRONTEND_DIR = os.path.abspath(os.path.join(BASE_DIR, "..", "frontend"))
UPLOAD_DIR = os.path.join(BASE_DIR, "uploads")
OUTPUT_DIR = os.path.join(BASE_DIR, "outputs")

# ==============================================================================
# PEMBERSIHAN FILE AMAN (Anti Path-Traversal Deletion)
# ==============================================================================
def _is_safe_to_delete(path: str) -> bool:
    """Verifikasi bahwa path yang akan dihapus benar-benar di dalam UPLOAD_DIR atau OUTPUT_DIR."""
    try:
        real_target = os.path.realpath(path)
        real_upload = os.path.realpath(UPLOAD_DIR)
        real_output = os.path.realpath(OUTPUT_DIR)
        return real_target.startswith(real_upload) or real_target.startswith(real_output)
    except Exception:
        return False

def _delete_path(path: str):
    """Hapus satu file atau folder sisa konversi."""
    if not path or not _is_safe_to_delete(path):
        logger.warning(f"Percobaan penghapusan di luar direktori aman dicegah: {path}")
        return
    try:
        if os.path.isdir(path):
            shutil.rmtree(path, ignore_errors=True)
        elif os.path.exists(path):
            os.remove(path)
    except Exception as e:
        logger.warning(f"Gagal menghapus file sementara {path}: {e}")

def _delete_paths(*paths: str):
    for p in paths:
        _delete_path(p)

async def _periodic_cleanup():
    while True:
        try:
            cleanup_old_files()
        except Exception as e:
            logger.error(f"Error pada cleanup_old_files: {e}")
        await asyncio.sleep(600)  # Setiap 10 menit

@asynccontextmanager
async def lifespan(app: FastAPI):
    os.makedirs(UPLOAD_DIR, exist_ok=True)
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    task = asyncio.create_task(_periodic_cleanup())
    yield
    task.cancel()
    try:
        await task
    except asyncio.CancelledError:
        pass

# Inisialisasi FastAPI
app = FastAPI(
    title="Converter App - Studio Dokumen & Gambar Modern",
    description="Aplikasi konversi dokumen dan manipulasi gambar dengan proteksi keamanan tinggi.",
    version="2.0.0",
    lifespan=lifespan,
    docs_url="/docs" if os.environ.get("ENABLE_DOCS", "false").lower() == "true" else None,
    redoc_url=None
)

# ==============================================================================
# MIDDLEWARE KEAMANAN
# ==============================================================================
# 1. Security Headers (CSP, Anti-Clickjacking, Anti-MIME sniffing)
app.add_middleware(SecurityHeadersMiddleware)

# 2. Rate Limiting (Anti-DoS / Request Flooding)
app.add_middleware(RateLimitMiddleware, max_requests_per_minute=120, heavy_limit_per_minute=40)

# 3. CORS Configuration yang Terkontrol
allowed_origins_env = os.environ.get("ALLOWED_ORIGINS", "*")
if allowed_origins_env.strip() == "*":
    origins = ["*"]
else:
    origins = [o.strip() for o in allowed_origins_env.split(",") if o.strip()]

app.add_middleware(
    CORSMiddleware,
    allow_origins=origins,
    allow_credentials=False if "*" in origins else True,
    allow_methods=["GET", "POST", "OPTIONS"],
    allow_headers=["*"],
    expose_headers=["Content-Disposition", "X-Original-Size", "X-Compressed-Size", "X-Compression-Ratio"],
    max_age=3600,
)

# Global Exception Handler untuk Mencegah Kebocoran Informasi Server (Information Disclosure)
@app.exception_handler(Exception)
async def global_exception_handler(request: Request, exc: Exception):
    if isinstance(exc, HTTPException):
        return JSONResponse(status_code=exc.status_code, content={"detail": exc.detail})
    logger.exception(f"Unhandled error processing {request.method} {request.url.path}: {exc}")
    return JSONResponse(
        status_code=500,
        content={"detail": "Terjadi kendala saat memproses dokumen. Pastikan file valid, tidak terenkripsi, dan tidak rusak."}
    )

# Static files untuk Frontend
app.mount("/static", StaticFiles(directory=FRONTEND_DIR), name="static")

@app.get("/")
async def root():
    return FileResponse(os.path.join(FRONTEND_DIR, "index.html"))


@app.get("/favicon.ico", include_in_schema=False)
async def favicon():
    return FileResponse(os.path.join(FRONTEND_DIR, "favicon.svg"), media_type="image/svg+xml")


@app.get("/robots.txt", include_in_schema=False)
async def robots_txt(request: Request):
    base_url = str(request.base_url).rstrip("/")
    content = f"User-agent: *\nAllow: /\nSitemap: {base_url}/sitemap.xml\n"
    return PlainTextResponse(content)


@app.get("/sitemap.xml", include_in_schema=False)
async def sitemap_xml(request: Request):
    base_url = str(request.base_url).rstrip("/")
    xml = (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n'
        f'  <url><loc>{base_url}/</loc><changefreq>weekly</changefreq><priority>1.0</priority></url>\n'
        '</urlset>\n'
    )
    return Response(content=xml, media_type="application/xml")

# ==============================================================================
# HELPER KONVERSI GAMBAR KE PDF
# ==============================================================================
async def _process_images_to_pdf(
    files: List[UploadFile],
    rotations: Optional[str] = '[]',
    page_size: Optional[str] = 'A4',
    fit: Optional[str] = 'inside',
    output_prefix: str = "converted_images"
) -> FileResponse:
    if not files:
        raise HTTPException(status_code=400, detail="Tidak ada gambar yang diunggah!")

    if len(files) > MAX_BATCH_FILES_COUNT:
        raise HTTPException(
            status_code=400,
            detail=f"Terlalu banyak file! Maksimal {MAX_BATCH_FILES_COUNT} gambar dalam satu proses."
        )

    allowed_extensions = ('.jpg', '.jpeg', '.png')
    image_paths = []

    try:
        rotation_angles = json.loads(rotations) if rotations else []
        if not isinstance(rotation_angles, list):
            rotation_angles = [0] * len(files)
        else:
            rotation_angles = [int(a) % 360 for a in rotation_angles]
    except Exception:
        rotation_angles = [0] * len(files)

    if len(rotation_angles) != len(files):
        rotation_angles = [0] * len(files)

    valid_page_sizes = ['A4', 'Letter', 'Legal', 'original']
    if page_size not in valid_page_sizes:
        page_size = 'A4'

    valid_fits = ['inside', 'fill', 'stretch']
    if fit not in valid_fits:
        fit = 'inside'

    try:
        for file in files:
            path = await secure_save_upload_file(file, UPLOAD_DIR, allowed_extensions)
            image_paths.append(path)
    except Exception:
        _delete_paths(*image_paths)
        raise

    output_filename = f"{uuid.uuid4()}.pdf"
    output_path = os.path.join(OUTPUT_DIR, output_filename)

    try:
        convert_images_to_pdf_with_options(
            image_paths,
            output_path,
            rotation_angles,
            page_size,
            fit
        )
    except Exception as e:
        _delete_paths(*image_paths)
        _delete_path(output_path)
        logger.error(f"Error in _process_images_to_pdf: {e}")
        raise HTTPException(500, "Konversi gambar ke PDF gagal diproses.")

    _delete_paths(*image_paths)

    safe_prefix = sanitize_filename(output_prefix, default_name="converted_images")
    return FileResponse(
        output_path,
        media_type='application/pdf',
        filename=f"{safe_prefix}.pdf",
        background=BackgroundTask(_delete_path, output_path)
    )

# ==============================================================================
# PDF TO WORD
# ==============================================================================
@app.post("/convert/pdf-to-word")
async def pdf_to_word(
    file: UploadFile = File(...),
    method: Optional[str] = Form('auto')
):
    valid_methods = ['auto', 'ms_word', 'pdf2docx', 'ocr']
    if method not in valid_methods:
        method = 'auto'

    input_path = await secure_save_upload_file(file, UPLOAD_DIR, ('.pdf',))
    output_filename = f"{uuid.uuid4()}.docx"
    output_path = os.path.join(OUTPUT_DIR, output_filename)

    try:
        if method == 'ms_word':
            convert_pdf_to_word_ms_word(input_path, output_path)
        elif method == 'pdf2docx':
            convert_pdf_to_word_preserve(input_path, output_path)
        elif method == 'ocr':
            convert_pdf_to_word_ocr(input_path, output_path)
        else:
            convert_pdf_to_word_auto(input_path, output_path)
    except Exception as e:
        _delete_path(input_path)
        _delete_path(output_path)
        logger.error(f"Error in pdf_to_word: {e}")
        raise HTTPException(500, "Gagal mengonversi PDF ke Word. Pastikan PDF tidak berpassword dan berisi konten yang valid.")

    _delete_path(input_path)

    base_name = sanitize_filename(os.path.splitext(file.filename or "doc")[0], default_name="doc")
    return FileResponse(
        output_path,
        media_type='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        filename=f"converted_{base_name}.docx",
        background=BackgroundTask(_delete_path, output_path)
    )

# ==============================================================================
# WORD TO PDF
# ==============================================================================
@app.post("/convert/word-to-pdf")
async def word_to_pdf(file: UploadFile = File(...)):
    input_path = await secure_save_upload_file(file, UPLOAD_DIR, ('.docx', '.doc'))
    output_filename = f"{uuid.uuid4()}.pdf"
    output_path = os.path.join(OUTPUT_DIR, output_filename)

    try:
        convert_word_to_pdf(input_path, output_path)
    except Exception as e:
        _delete_path(input_path)
        _delete_path(output_path)
        logger.error(f"Error in word_to_pdf: {e}")
        raise HTTPException(500, "Gagal mengonversi Word ke PDF. Pastikan Microsoft Word atau converter tersedia.")

    _delete_path(input_path)

    base_name = sanitize_filename(os.path.splitext(file.filename or "doc")[0], default_name="doc")
    return FileResponse(
        output_path,
        media_type='application/pdf',
        filename=f"converted_{base_name}.pdf",
        background=BackgroundTask(_delete_path, output_path)
    )

# ==============================================================================
# PDF TO MARKDOWN (AI / LLM OPTIMIZED)
# ==============================================================================
@app.post("/convert/pdf-to-markdown")
async def pdf_to_markdown_endpoint(file: UploadFile = File(...)):
    input_path = await secure_save_upload_file(file, UPLOAD_DIR, ('.pdf',))
    output_filename = f"{uuid.uuid4()}.md"
    output_path = os.path.join(OUTPUT_DIR, output_filename)

    try:
        convert_pdf_to_markdown(input_path, output_path)
    except Exception as e:
        _delete_path(input_path)
        _delete_path(output_path)
        logger.error(f"Error in pdf_to_markdown: {e}")
        raise HTTPException(500, "Gagal mengonversi PDF ke Markdown.")

    _delete_path(input_path)

    base_name = sanitize_filename(os.path.splitext(file.filename or "doc")[0], default_name="doc")
    return FileResponse(
        output_path,
        media_type='text/markdown; charset=utf-8',
        filename=f"{base_name}.md",
        background=BackgroundTask(_delete_path, output_path)
    )

# ==============================================================================
# WORD TO MARKDOWN (AI / LLM OPTIMIZED)
# ==============================================================================
@app.post("/convert/word-to-markdown")
async def word_to_markdown_endpoint(file: UploadFile = File(...)):
    input_path = await secure_save_upload_file(file, UPLOAD_DIR, ('.docx', '.doc'))
    output_filename = f"{uuid.uuid4()}.md"
    output_path = os.path.join(OUTPUT_DIR, output_filename)

    try:
        convert_word_to_markdown(input_path, output_path)
    except Exception as e:
        _delete_path(input_path)
        _delete_path(output_path)
        logger.error(f"Error in word_to_markdown: {e}")
        raise HTTPException(500, "Gagal mengonversi Word ke Markdown.")

    _delete_path(input_path)

    base_name = sanitize_filename(os.path.splitext(file.filename or "doc")[0], default_name="doc")
    return FileResponse(
        output_path,
        media_type='text/markdown; charset=utf-8',
        filename=f"{base_name}.md",
        background=BackgroundTask(_delete_path, output_path)
    )

# ==============================================================================
# POWERPOINT TO PDF
# ==============================================================================
@app.post("/convert/ppt-to-pdf")
async def ppt_to_pdf(file: UploadFile = File(...)):
    input_path = await secure_save_upload_file(file, UPLOAD_DIR, ('.pptx', '.ppt'))
    output_filename = f"{uuid.uuid4()}.pdf"
    output_path = os.path.join(OUTPUT_DIR, output_filename)

    try:
        convert_ppt_to_pdf(input_path, output_path)
    except Exception as e:
        _delete_path(input_path)
        _delete_path(output_path)
        logger.error(f"Error in ppt_to_pdf: {e}")
        raise HTTPException(500, "Gagal mengonversi PowerPoint ke PDF.")

    _delete_path(input_path)

    base_name = sanitize_filename(os.path.splitext(file.filename or "presentation")[0], default_name="presentation")
    return FileResponse(
        output_path,
        media_type='application/pdf',
        filename=f"converted_{base_name}.pdf",
        background=BackgroundTask(_delete_path, output_path)
    )

# ==============================================================================
# PDF TO POWERPOINT
# ==============================================================================
@app.post("/convert/pdf-to-ppt")
async def pdf_to_ppt(file: UploadFile = File(...)):
    input_path = await secure_save_upload_file(file, UPLOAD_DIR, ('.pdf',))
    output_filename = f"{uuid.uuid4()}.pptx"
    output_path = os.path.join(OUTPUT_DIR, output_filename)

    try:
        convert_pdf_to_ppt(input_path, output_path)
    except Exception as e:
        _delete_path(input_path)
        _delete_path(output_path)
        logger.error(f"Error in pdf_to_ppt: {e}")
        raise HTTPException(500, "Gagal mengonversi PDF ke PowerPoint.")

    _delete_path(input_path)

    base_name = sanitize_filename(os.path.splitext(file.filename or "presentation")[0], default_name="presentation")
    return FileResponse(
        output_path,
        media_type='application/vnd.openxmlformats-officedocument.presentationml.presentation',
        filename=f"converted_{base_name}.pptx",
        background=BackgroundTask(_delete_path, output_path)
    )

# ==============================================================================
# EXCEL TO PDF
# ==============================================================================
@app.post("/convert/excel-to-pdf")
async def excel_to_pdf(file: UploadFile = File(...)):
    input_path = await secure_save_upload_file(file, UPLOAD_DIR, ('.xlsx', '.xls'))
    output_filename = f"{uuid.uuid4()}.pdf"
    output_path = os.path.join(OUTPUT_DIR, output_filename)

    try:
        convert_excel_to_pdf(input_path, output_path)
    except Exception as e:
        _delete_path(input_path)
        _delete_path(output_path)
        logger.error(f"Error in excel_to_pdf: {e}")
        raise HTTPException(500, "Gagal mengonversi Excel ke PDF.")

    _delete_path(input_path)

    base_name = sanitize_filename(os.path.splitext(file.filename or "sheet")[0], default_name="sheet")
    return FileResponse(
        output_path,
        media_type='application/pdf',
        filename=f"converted_{base_name}.pdf",
        background=BackgroundTask(_delete_path, output_path)
    )

# ==============================================================================
# PDF TO EXCEL
# ==============================================================================
@app.post("/convert/pdf-to-excel")
async def pdf_to_excel(file: UploadFile = File(...)):
    input_path = await secure_save_upload_file(file, UPLOAD_DIR, ('.pdf',))
    output_filename = f"{uuid.uuid4()}.xlsx"
    output_path = os.path.join(OUTPUT_DIR, output_filename)

    try:
        convert_pdf_to_excel(input_path, output_path)
    except Exception as e:
        _delete_path(input_path)
        _delete_path(output_path)
        logger.error(f"Error in pdf_to_excel: {e}")
        raise HTTPException(500, "Gagal mengonversi PDF ke Excel. Pastikan terdapat tabel yang terdeteksi.")

    _delete_path(input_path)

    base_name = sanitize_filename(os.path.splitext(file.filename or "sheet")[0], default_name="sheet")
    return FileResponse(
        output_path,
        media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        filename=f"converted_{base_name}.xlsx",
        background=BackgroundTask(_delete_path, output_path)
    )

# ==============================================================================
# SPLIT PDF
# ==============================================================================
@app.post("/split/pdf")
async def split_pdf_endpoint(
    file: UploadFile = File(...),
    mode: Optional[str] = Form('range'),
    ranges: Optional[str] = Form(None),
    every_n: Optional[int] = Form(None)
):
    if mode not in ['range', 'every']:
        mode = 'range'

    # Validasi input parameter untuk mencegah ReDoS atau Resource Exhaustion
    if mode == 'range':
        if not ranges or not ranges.strip():
            raise HTTPException(400, "Range halaman tidak boleh kosong!")
        if len(ranges) > 500:
            raise HTTPException(400, "Format range halaman terlalu panjang.")
        # Hanya boleh angka, koma, spasi, dan minus
        if not re.match(r"^[0-9,\-\s]+$", ranges):
            raise HTTPException(400, "Karakter tidak valid pada range halaman. Gunakan format seperti: 1-3, 5, 7-9")
    else:
        if not every_n or every_n < 1 or every_n > 5000:
            raise HTTPException(400, "Jumlah halaman per file harus antara 1 dan 5000.")

    input_path = await secure_save_upload_file(file, UPLOAD_DIR, ('.pdf',))
    split_dir = os.path.join(OUTPUT_DIR, f"split_{uuid.uuid4()}")
    os.makedirs(split_dir, exist_ok=True)

    try:
        if mode == 'every':
            output_paths = split_pdf_every_n(input_path, split_dir, every_n)
        else:
            output_paths = split_pdf_by_ranges(input_path, split_dir, ranges)
    except HTTPException:
        _delete_path(input_path)
        _delete_path(split_dir)
        raise
    except ValueError as e:
        _delete_path(input_path)
        _delete_path(split_dir)
        raise HTTPException(400, str(e))
    except Exception as e:
        _delete_path(input_path)
        _delete_path(split_dir)
        logger.error(f"Error in split_pdf: {e}")
        raise HTTPException(500, f"Split gagal: {str(e)[:150]}")

    _delete_path(input_path)

    base_name = sanitize_filename(os.path.splitext(file.filename or "split")[0], default_name="split")

    if len(output_paths) == 1:
        result_path = output_paths[0]
        media_type = 'application/pdf'
        download_name = f"split_{base_name}.pdf"
        cleanup_after_send = [split_dir]
    else:
        zip_path = os.path.join(OUTPUT_DIR, f"{uuid.uuid4()}_split.zip")
        zip_files(output_paths, zip_path)
        _delete_path(split_dir)
        result_path = zip_path
        media_type = 'application/zip'
        download_name = f"split_{base_name}.zip"
        cleanup_after_send = [zip_path]

    return FileResponse(
        result_path,
        media_type=media_type,
        filename=download_name,
        background=BackgroundTask(_delete_paths, *cleanup_after_send)
    )

# ==============================================================================
# IMAGE TO PDF
# ==============================================================================
@app.post("/convert/image-to-pdf")
async def image_to_pdf(
    files: List[UploadFile] = File(...),
    rotations: Optional[str] = Form('[]'),
    page_size: Optional[str] = Form('A4'),
    fit: Optional[str] = Form('inside')
):
    return await _process_images_to_pdf(
        files, rotations, page_size, fit, output_prefix="converted_images"
    )

# ==============================================================================
# COMPRESS PDF
# ==============================================================================
@app.post("/compress/pdf")
async def compress_pdf_endpoint(
    file: UploadFile = File(...),
    compression_level: Optional[str] = Form('medium'),
    image_quality: Optional[int] = Form(None)
):
    valid_levels = ['low', 'medium', 'high', 'extreme']
    if compression_level not in valid_levels:
        compression_level = 'medium'

    if image_quality is not None and (image_quality < 10 or image_quality > 100):
        image_quality = None

    input_path = await secure_save_upload_file(file, UPLOAD_DIR, ('.pdf',))
    output_filename = f"{uuid.uuid4()}_compressed.pdf"
    output_path = os.path.join(OUTPUT_DIR, output_filename)

    try:
        result = compress_pdf(
            input_path,
            output_path,
            compression_level,
            image_quality,
            remove_metadata=True
        )
    except Exception as e:
        _delete_path(input_path)
        _delete_path(output_path)
        logger.error(f"Error in compress_pdf: {e}")
        raise HTTPException(500, "Kompresi PDF gagal diproses.")

    _delete_path(input_path)

    base_name = sanitize_filename(os.path.splitext(file.filename or "doc")[0], default_name="doc")
    response = FileResponse(
        output_path,
        media_type='application/pdf',
        filename=f"compressed_{base_name}.pdf",
        background=BackgroundTask(_delete_path, output_path)
    )
    response.headers['X-Original-Size'] = str(result.get('original_size', 0))
    response.headers['X-Compressed-Size'] = str(result.get('compressed_size', 0))
    response.headers['X-Compression-Ratio'] = str(result.get('ratio', 0))

    return response

# ==============================================================================
# COMPRESS IMAGE
# ==============================================================================
@app.post("/compress/image")
async def compress_image_endpoint(
    file: UploadFile = File(...),
    compression_level: Optional[str] = Form('medium'),
    quality: Optional[int] = Form(None)
):
    allowed_exts = ('.jpg', '.jpeg', '.png', '.webp')
    valid_levels = ['low', 'medium', 'high', 'extreme']
    if compression_level not in valid_levels:
        compression_level = 'medium'

    if quality is not None and (quality < 5 or quality > 100):
        quality = None

    input_path = await secure_save_upload_file(file, UPLOAD_DIR, allowed_exts)
    ext = os.path.splitext(input_path)[1].lower()
    output_filename = f"{uuid.uuid4()}_compressed{ext}"
    output_path = os.path.join(OUTPUT_DIR, output_filename)

    try:
        result = compress_image(
            input_path,
            output_path,
            compression_level=compression_level,
            quality=quality
        )
    except Exception as e:
        _delete_path(input_path)
        _delete_path(output_path)
        logger.error(f"Error in compress_image: {e}")
        raise HTTPException(500, "Kompresi gambar gagal diproses.")

    _delete_path(input_path)

    media_type_map = {
        '.jpg': 'image/jpeg',
        '.jpeg': 'image/jpeg',
        '.png': 'image/png',
        '.webp': 'image/webp'
    }
    media_type = media_type_map.get(ext, 'image/jpeg')
    base_name = sanitize_filename(os.path.splitext(file.filename or "image")[0], default_name="image")

    response = FileResponse(
        output_path,
        media_type=media_type,
        filename=f"compressed_{base_name}{ext}",
        background=BackgroundTask(_delete_path, output_path)
    )
    response.headers['X-Original-Size'] = str(result.get('original_size', 0))
    response.headers['X-Compressed-Size'] = str(result.get('compressed_size', 0))
    response.headers['X-Compression-Ratio'] = str(result.get('ratio', 0))

    return response

# ==============================================================================
# COMPRESS IMAGE TO TARGET SIZE (Standar Administrasi)
# ==============================================================================
@app.post("/compress/image-to-target")
async def compress_image_to_target_endpoint(
    file: UploadFile = File(...),
    target_kb: Optional[int] = Form(1000)
):
    if target_kb is None or target_kb < 50 or target_kb > 10000:
        raise HTTPException(400, "Target ukuran harus antara 50 KB dan 10.000 KB.")

    allowed_exts = ('.jpg', '.jpeg', '.png', '.webp')
    input_path = await secure_save_upload_file(file, UPLOAD_DIR, allowed_exts)

    output_filename = f"{uuid.uuid4()}_target.jpg"
    output_path = os.path.join(OUTPUT_DIR, output_filename)

    try:
        result = compress_image_to_target(
            input_path,
            output_path,
            target_kb=target_kb
        )
        actual_output = result.get('output_path', output_path)
    except Exception as e:
        _delete_path(input_path)
        _delete_path(output_path)
        logger.error(f"Error in compress_image_to_target: {e}")
        raise HTTPException(500, "Kompresi gambar ke target ukuran gagal diproses.")

    _delete_path(input_path)

    base_name = sanitize_filename(os.path.splitext(file.filename or "doc")[0], default_name="doc")
    response = FileResponse(
        actual_output,
        media_type='image/jpeg',
        filename=f"admin_{base_name}.jpg",
        background=BackgroundTask(_delete_path, actual_output)
    )
    response.headers['X-Original-Size'] = str(result.get('original_size', 0))
    response.headers['X-Compressed-Size'] = str(result.get('compressed_size', 0))
    response.headers['X-Compression-Ratio'] = str(result.get('ratio', 0))

    return response

# ==============================================================================
# MERGE PDF & MERGE IMAGES
# ==============================================================================
@app.post("/merge/pdf")
async def merge_pdf_endpoint(
    files: List[UploadFile] = File(...),
    remove_metadata: Optional[bool] = Form(True)
):
    if not files:
        raise HTTPException(400, "Tidak ada file PDF yang diunggah!")

    if len(files) > MAX_BATCH_FILES_COUNT:
        raise HTTPException(400, f"Maksimal {MAX_BATCH_FILES_COUNT} file PDF sekaligus.")

    pdf_paths = []
    try:
        for file in files:
            path = await secure_save_upload_file(file, UPLOAD_DIR, ('.pdf',))
            pdf_paths.append(path)
    except Exception:
        _delete_paths(*pdf_paths)
        raise

    output_filename = f"{uuid.uuid4()}_merged.pdf"
    output_path = os.path.join(OUTPUT_DIR, output_filename)

    try:
        merge_pdf_files(pdf_paths, output_path, remove_metadata)
    except Exception as e:
        _delete_paths(*pdf_paths)
        _delete_path(output_path)
        logger.error(f"Error in merge_pdf: {e}")
        raise HTTPException(500, "Penggabungan file PDF gagal diproses.")

    _delete_paths(*pdf_paths)

    return FileResponse(
        output_path,
        media_type='application/pdf',
        filename=f"merged_{len(files)}_files.pdf",
        background=BackgroundTask(_delete_path, output_path)
    )

@app.post("/merge/images")
async def merge_images_endpoint(
    files: List[UploadFile] = File(...),
    rotations: Optional[str] = Form('[]'),
    page_size: Optional[str] = Form('A4'),
    fit: Optional[str] = Form('inside')
):
    return await _process_images_to_pdf(
        files, rotations, page_size, fit, output_prefix=f"merged_{len(files)}_images"
    )

# ==============================================================================
# REMOVE WATERMARK
# ==============================================================================
@app.post("/remove-watermark")
async def remove_watermark_endpoint(
    file: UploadFile = File(...),
    mode: Optional[str] = Form('auto'),
    inpaint_radius: Optional[int] = Form(5)
):
    valid_modes = ['auto', 'camscanner', 'inpaint', 'bottom', 'top', 'corners', 'border']
    if mode not in valid_modes:
        mode = 'auto'

    if inpaint_radius is None or inpaint_radius < 1 or inpaint_radius > 50:
        inpaint_radius = 5

    allowed_exts = ('.pdf', '.jpg', '.jpeg', '.png')
    input_path = await secure_save_upload_file(file, UPLOAD_DIR, allowed_exts)
    ext = os.path.splitext(input_path)[1].lower()

    output_ext = '.pdf' if ext == '.pdf' else ('.jpg' if ext in ('.jpg', '.jpeg') else '.png')
    output_filename = f"{uuid.uuid4()}_clean{output_ext}"
    output_path = os.path.join(OUTPUT_DIR, output_filename)

    try:
        if mode == 'camscanner':
            remove_camscanner_watermark(input_path, output_path)
        elif mode == 'inpaint':
            remove_watermark_inpaint(input_path, output_path, inpaint_radius=inpaint_radius)
        elif mode in ['bottom', 'top', 'corners', 'border']:
            mode_map = {'corners': 'all_corners'}
            actual_mode = mode_map.get(mode, mode)
            remove_watermark_auto(input_path, output_path, mode=actual_mode)
        else:
            remove_camscanner_watermark(input_path, output_path)
    except Exception as e:
        _delete_path(input_path)
        _delete_path(output_path)
        logger.error(f"Error in remove_watermark: {e}")
        raise HTTPException(500, "Gagal membersihkan watermark.")

    _delete_path(input_path)

    media_type = 'application/pdf' if output_ext == '.pdf' else ('image/png' if output_ext == '.png' else 'image/jpeg')
    base_name = sanitize_filename(os.path.splitext(file.filename or "doc")[0], default_name="doc")

    return FileResponse(
        output_path,
        media_type=media_type,
        filename=f"clean_{base_name}{output_ext}",
        background=BackgroundTask(_delete_path, output_path)
    )

# ==============================================================================
# SCAN & DETECT DOCUMENT
# ==============================================================================
@app.post("/scan-document")
async def scan_document_endpoint(
    file: UploadFile = File(...),
    crop_x: Optional[int] = Form(0),
    crop_y: Optional[int] = Form(0),
    crop_w: Optional[int] = Form(0),
    crop_h: Optional[int] = Form(0),
    corners: Optional[str] = Form(None)
):
    # Validasi koordinat numerik
    crop_x = max(0, min(crop_x or 0, 50000))
    crop_y = max(0, min(crop_y or 0, 50000))
    crop_w = max(0, min(crop_w or 0, 50000))
    crop_h = max(0, min(crop_h or 0, 50000))

    # Parsing aman titik sudut (JSON string [[x,y], [x,y], ...])
    corners_list = None
    if corners and len(corners) < 1000:
        try:
            parsed = json.loads(corners)
            if isinstance(parsed, list) and len(parsed) == 4:
                valid_corners = True
                for p in parsed:
                    if not (isinstance(p, (list, tuple)) and len(p) == 2):
                        valid_corners = False
                        break
                    if not (isinstance(p[0], (int, float)) and isinstance(p[1], (int, float))):
                        valid_corners = False
                        break
                if valid_corners:
                    corners_list = [[float(p[0]), float(p[1])] for p in parsed]
        except Exception:
            corners_list = None

    allowed_exts = ('.jpg', '.jpeg', '.png')
    input_path = await secure_save_upload_file(file, UPLOAD_DIR, allowed_exts)

    output_filename = f"{uuid.uuid4()}_scanned.jpg"
    output_path = os.path.join(OUTPUT_DIR, output_filename)

    try:
        scan_document(
            input_path,
            output_path,
            crop_x, crop_y, crop_w, crop_h,
            corners=corners_list
        )
    except Exception as e:
        _delete_path(input_path)
        _delete_path(output_path)
        logger.error(f"Error in scan_document: {e}")
        raise HTTPException(500, "Scan dokumen gagal diproses.")

    _delete_path(input_path)

    base_name = sanitize_filename(os.path.splitext(file.filename or "scanned")[0], default_name="scanned")
    return FileResponse(
        output_path,
        media_type='image/jpeg',
        filename=f"scanned_{base_name}.jpg",
        background=BackgroundTask(_delete_path, output_path)
    )

# ==============================================================================
# PDF TO IMAGES
# ==============================================================================
@app.post("/convert/pdf-to-image")
async def pdf_to_image_endpoint(
    file: UploadFile = File(...),
    format: Optional[str] = Form('jpg'),
    dpi: Optional[int] = Form(150),
    pages: Optional[str] = Form('all')
):
    valid_formats = ['jpg', 'jpeg', 'png']
    if not format or format.lower() not in valid_formats:
        format = 'jpg'

    if dpi not in [72, 96, 150, 200, 300]:
        dpi = 150

    if not pages or len(pages) > 200:
        pages = 'all'
    elif pages not in ['all', 'first']:
        # Validasi format range
        if not re.match(r"^[0-9,\-\s]+$", pages):
            pages = 'all'

    input_path = await secure_save_upload_file(file, UPLOAD_DIR, ('.pdf',))

    output_subdir = os.path.join(OUTPUT_DIR, f"pdf_img_{uuid.uuid4()}")
    os.makedirs(output_subdir, exist_ok=True)

    try:
        output_paths = convert_pdf_to_images(
            input_path,
            output_subdir,
            image_format=format,
            dpi=dpi,
            pages=pages
        )
    except Exception as e:
        _delete_path(input_path)
        _delete_path(output_subdir)
        logger.error(f"Error in pdf_to_image: {e}")
        raise HTTPException(500, f"Konversi PDF ke gambar gagal: {str(e)[:150]}")

    _delete_path(input_path)

    base_name = sanitize_filename(os.path.splitext(file.filename or "doc")[0], default_name="doc")

    if len(output_paths) == 1:
        result_path = output_paths[0]
        ext = os.path.splitext(result_path)[1].lower()
        media_type = 'image/jpeg' if ext in ('.jpg', '.jpeg') else 'image/png'
        download_name = f"{base_name}_page1{ext}"
        cleanup_paths = [output_subdir]
        return FileResponse(
            result_path,
            media_type=media_type,
            filename=download_name,
            background=BackgroundTask(_delete_paths, *cleanup_paths)
        )
    else:
        zip_path = os.path.join(OUTPUT_DIR, f"{uuid.uuid4()}_{base_name}_images.zip")
        zip_files(output_paths, zip_path)
        _delete_path(output_subdir)
        return FileResponse(
            zip_path,
            media_type='application/zip',
            filename=f"{base_name}_images.zip",
            background=BackgroundTask(_delete_path, zip_path)
        )

# ==============================================================================
# DETECT BOUNDARY
# ==============================================================================
@app.post("/detect-boundary")
async def detect_boundary_endpoint(file: UploadFile = File(...)):
    allowed_exts = ('.jpg', '.jpeg', '.png')
    input_path = await secure_save_upload_file(file, UPLOAD_DIR, allowed_exts)

    try:
        boundary = get_document_boundary(input_path)
    except Exception as e:
        _delete_path(input_path)
        logger.error(f"Error in detect_boundary: {e}")
        raise HTTPException(500, "Deteksi batas dokumen gagal.")
    finally:
        import gc
        gc.collect()

    _delete_path(input_path)
    return boundary

if __name__ == "__main__":
    import uvicorn
    # Hindari reload=True pada mode server publik agar hemat memori dan aman
    reload_flag = os.environ.get("DEBUG", "false").lower() == "true"
    host = os.environ.get("HOST", "127.0.0.1")
    uvicorn.run("main:app", host=host, port=8000, reload=reload_flag)
