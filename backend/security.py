import logging
import os
import re
import time
import uuid
from typing import Dict, List, Optional, Tuple

from fastapi import HTTPException, Request, UploadFile, status
from starlette.middleware.base import BaseHTTPMiddleware
from starlette.responses import JSONResponse, Response

logger = logging.getLogger("security")
logger.setLevel(logging.INFO)

# ==============================================================================
# 1. FILE LIMITS & CONFIGURATION
# ==============================================================================
MAX_SINGLE_FILE_SIZE = 50 * 1024 * 1024      # 50 MB
MAX_BATCH_FILES_COUNT = 50                    # Maksimal 50 file per request
MAX_BATCH_TOTAL_SIZE = 150 * 1024 * 1024     # 150 MB total untuk multi-upload

# Magic bytes (file signature) untuk mencegah file palsu/berbahaya (.exe, .php, dll di-rename)
MAGIC_SIGNATURES: Dict[str, List[bytes]] = {
    ".pdf": [b"%PDF-"],
    ".docx": [b"PK\x03\x04"],
    ".doc": [b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"],
    ".pptx": [b"PK\x03\x04"],
    ".ppt": [b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"],
    ".xlsx": [b"PK\x03\x04"],
    ".xls": [b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"],
    ".jpg": [b"\xff\xd8\xff"],
    ".jpeg": [b"\xff\xd8\xff"],
    ".png": [b"\x89PNG\r\n\x1a\n"],
    ".webp": [b"RIFF"]  # WEBP juga mengecek bytes 8..12 == b"WEBP"
}

# ==============================================================================
# 2. SANITASI NAMA FILE & HEADER HTTP (Anti Path-Traversal & CRLF Injection)
# ==============================================================================
def sanitize_filename(filename: Optional[str], default_name: str = "document", max_length: int = 80) -> str:
    """
    Sanitasi nama file agar aman digunakan pada sistem operasi dan Content-Disposition header.
    Mencegah: Path Traversal (../), CRLF Injection (\r\n), dan karakter berbahaya.
    """
    if not filename:
        return default_name

    # Ambil hanya nama file dasar tanpa folder/path
    clean = os.path.basename(filename.replace("\\", "/"))

    # Hapus karakter kontrol (CRLF, tab, null-byte)
    clean = re.sub(r"[\r\n\x00-\x1f\x7f]", "", clean)

    # Pisahkan nama dan ekstensi
    name, ext = os.path.splitext(clean)

    # Ganti karakter non-alfanumerik aman dengan underscore
    safe_name = re.sub(r"[^a-zA-Z0-9_\-\. ]", "_", name).strip()
    safe_ext = re.sub(r"[^a-zA-Z0-9]", "", ext).lower()

    if not safe_name:
        safe_name = default_name

    # Potong jika terlalu panjang
    safe_name = safe_name[:max_length]

    if safe_ext:
        return f"{safe_name}.{safe_ext}"
    return safe_name

def validate_magic_bytes(header: bytes, ext: str) -> bool:
    """Validasi signature biner awal file untuk memastikan tipe konten asli."""
    ext = ext.lower()
    signatures = MAGIC_SIGNATURES.get(ext)
    if not signatures:
        return True  # Jika ekstensi tidak terdaftar dalam signature strict, izinkan lewat

    for sig in signatures:
        if header.startswith(sig):
            if ext == ".webp" and len(header) >= 12:
                return header[8:12] == b"WEBP"
            return True
    return False

# ==============================================================================
# 3. STREAMING FILE SAVE WITH STRICT SIZE & SIGNATURE CHECKS (Anti-DoS / OOM)
# ==============================================================================
async def secure_save_upload_file(
    upload_file: UploadFile,
    upload_dir: str,
    allowed_extensions: Tuple[str, ...],
    max_size: Optional[int] = None
) -> str:
    """
    Menyimpan file yang diunggah dengan aman:
    1. Validasi ekstensi
    2. Simpan menggunakan UUID acak di server (mencegah overwrite & path traversal)
    3. Baca bertahap (streaming chunk 64KB) untuk mencegah Out-Of-Memory (OOM DoS)
    4. Validasi Magic Bytes pada chunk pertama
    5. Batalkan dan bersihkan seketika jika melebihi ukuran maksimum
    """
    if max_size is None:
        max_size = MAX_SINGLE_FILE_SIZE

    raw_filename = upload_file.filename or ""
    _, ext = os.path.splitext(raw_filename.lower())

    if not ext or ext not in allowed_extensions:
        allowed_str = ", ".join(allowed_extensions)
        raise HTTPException(
            status_code=status.HTTP_400_BAD_REQUEST,
            detail=f"Format file '{raw_filename}' tidak diizinkan. Format yang didukung: {allowed_str}"
        )

    # Buat nama unik acak murni UUID (file asli klien tidak pernah dijadikan path disk)
    safe_disk_filename = f"{uuid.uuid4()}{ext}"
    dest_path = os.path.join(upload_dir, safe_disk_filename)

    total_bytes = 0
    first_chunk = True

    try:
        with open(dest_path, "wb") as buffer:
            while True:
                chunk = await upload_file.read(64 * 1024)  # 64 KB per chunk
                if not chunk:
                    break

                total_bytes += len(chunk)
                if total_bytes > max_size:
                    raise HTTPException(
                        status_code=status.HTTP_413_REQUEST_ENTITY_TOO_LARGE,
                        detail=f"File terlalu besar! Batas maksimal adalah {max_size // (1024 * 1024)} MB."
                    )

                if first_chunk:
                    if not validate_magic_bytes(chunk[:32], ext):
                        raise HTTPException(
                            status_code=status.HTTP_400_BAD_REQUEST,
                            detail=f"Konten file '{raw_filename}' tidak valid atau rusak (signature tidak sesuai ekstensi {ext})."
                        )
                    first_chunk = False

                buffer.write(chunk)

        if total_bytes == 0:
            raise HTTPException(
                status_code=status.HTTP_400_BAD_REQUEST,
                detail=f"File '{raw_filename}' kosong (0 byte)."
            )

        return dest_path

    except Exception:
        # Jika terjadi error atau pembatalan, hapus file sisa
        if os.path.exists(dest_path):
            try:
                os.remove(dest_path)
            except OSError:
                pass
        raise

# ==============================================================================
# 4. RATE LIMITING MIDDLEWARE (Anti-Brute Force & DoS Throttling)
# ==============================================================================
class RateLimitMiddleware(BaseHTTPMiddleware):
    """
    Rate Limiter berbasis Sliding Window per IP Address:
    - Membatasi jumlah request per menit untuk mencegah flooding & DDoS pada server CPU/GPU.
    - Otomatis membersihkan cache IP usang agar memori server tetap ringan.
    """
    _instances: List["RateLimitMiddleware"] = []

    def __init__(self, app, max_requests_per_minute: int = 120, heavy_limit_per_minute: int = 40):
        super().__init__(app)
        self.max_requests = max_requests_per_minute
        self.heavy_limit = heavy_limit_per_minute
        self.requests_log: Dict[str, List[float]] = {}
        self.heavy_log: Dict[str, List[float]] = {}
        self.last_cleanup = time.time()
        RateLimitMiddleware._instances.append(self)

    @classmethod
    def reset_all(cls):
        for instance in cls._instances:
            instance.requests_log.clear()
            instance.heavy_log.clear()

    def _get_client_ip(self, request: Request) -> str:
        # Hanya percaya header proxy bila diaktifkan secara eksplisit (mis. di balik Nginx/Cloudflare/HF Spaces)
        # Ambil hop paling kanan pada X-Forwarded-For karena hop tersebut ditambahkan oleh proxy tepercaya, bukan klien.
        trust_proxy = os.environ.get("TRUST_PROXY_HEADERS", "false").lower() == "true"
        if trust_proxy:
            real_ip = request.headers.get("x-real-ip")
            if real_ip:
                return real_ip.strip()
            forwarded_for = request.headers.get("x-forwarded-for")
            if forwarded_for:
                parts = [p.strip() for p in forwarded_for.split(",") if p.strip()]
                if parts:
                    return parts[-1]
        return request.client.host if request.client else "unknown"

    def _cleanup_old_entries(self, now: float):
        if now - self.last_cleanup < 60:
            return
        self.last_cleanup = now
        cutoff = now - 60

        for ip in list(self.requests_log.keys()):
            self.requests_log[ip] = [t for t in self.requests_log[ip] if t > cutoff]
            if not self.requests_log[ip]:
                del self.requests_log[ip]

        for ip in list(self.heavy_log.keys()):
            self.heavy_log[ip] = [t for t in self.heavy_log[ip] if t > cutoff]
            if not self.heavy_log[ip]:
                del self.heavy_log[ip]

    async def dispatch(self, request: Request, call_next) -> Response:
        # Abaikan aset statis dan homepage dari pembatasan ketat
        path = request.url.path
        if path.startswith("/static") or path == "/" or request.method == "OPTIONS":
            return await call_next(request)

        now = time.time()
        self._cleanup_old_entries(now)

        client_ip = self._get_client_ip(request)
        cutoff = now - 60

        # General API request rate limit
        ip_reqs = [t for t in self.requests_log.get(client_ip, []) if t > cutoff]
        if len(ip_reqs) >= self.max_requests:
            return JSONResponse(
                status_code=status.HTTP_429_TOO_MANY_REQUESTS,
                content={"detail": "Terlalu banyak permintaan (Rate limit exceeded). Silakan coba lagi dalam 1 menit."},
                headers={"Retry-After": "60"}
            )
        ip_reqs.append(now)
        self.requests_log[client_ip] = ip_reqs

        # Heavy processing endpoints (convert, merge, compress, scan, watermark)
        is_heavy_endpoint = any(path.startswith(prefix) for prefix in [
            "/convert", "/compress", "/merge", "/split", "/scan-document", "/remove-watermark", "/detect-boundary"
        ])

        if is_heavy_endpoint:
            heavy_reqs = [t for t in self.heavy_log.get(client_ip, []) if t > cutoff]
            if len(heavy_reqs) >= self.heavy_limit:
                return JSONResponse(
                    status_code=status.HTTP_429_TOO_MANY_REQUESTS,
                    content={"detail": "Batas komputasi server tercapai untuk sesi Anda. Mohon tunggu sebentar sebelum memproses dokumen berikutnya."},
                    headers={"Retry-After": "60"}
                )
            heavy_reqs.append(now)
            self.heavy_log[client_ip] = heavy_reqs

        return await call_next(request)

# ==============================================================================
# 5. SECURITY HEADERS MIDDLEWARE (Clickjacking, XSS, MIME-Sniffing protection)
# ==============================================================================
class SecurityHeadersMiddleware(BaseHTTPMiddleware):
    """
    Menambahkan HTTP Security Headers standar industri pada setiap respons:
    - X-Content-Type-Options: Mencegah browser menebak MIME type secara salah (MIME sniffing)
    - X-Frame-Options: Mencegah Clickjacking (embedding dalam iframe asing)
    - Referrer-Policy: Melindungi kebocoran data URL ke pihak ketiga
    - Content-Security-Policy (CSP): Mencegah XSS dan eksekusi skrip berbahaya
    """
    async def dispatch(self, request: Request, call_next) -> Response:
        response = await call_next(request)

        response.headers["X-Content-Type-Options"] = "nosniff"
        response.headers["X-Frame-Options"] = "SAMEORIGIN"
        response.headers["Referrer-Policy"] = "strict-origin-when-cross-origin"
        response.headers["X-XSS-Protection"] = "1; mode=block"
        response.headers["Permissions-Policy"] = "camera=(), microphone=(), geolocation=()"

        # CSP yang aman namun tetap mengizinkan aset lokal dan CDN terpercaya
        csp_policy = (
            "default-src 'self'; "
            "script-src 'self' 'unsafe-inline' https://cdnjs.cloudflare.com; "
            "style-src 'self' 'unsafe-inline' https://fonts.googleapis.com; "
            "font-src 'self' https://fonts.gstatic.com; "
            "img-src 'self' data: blob:; "
            "connect-src 'self' *; "
            "frame-ancestors 'self'; "
            "object-src 'none'; "
            "base-uri 'self';"
        )
        response.headers["Content-Security-Policy"] = csp_policy

        return response
