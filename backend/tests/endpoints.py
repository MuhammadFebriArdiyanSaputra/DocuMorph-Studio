"""
Pusat konfigurasi endpoint dan nama field form sesuai backend/main.py.
Jika suatu saat ada perubahan route atau nama parameter di main.py,
cukup perbarui di file ini.
"""

# Health / Root
HOME = "/"
STATIC_SCRIPT = "/static/script.js"

# Merge & Split
MERGE_PDF = "/merge/pdf"
MERGE_PDF_FILES_FIELD = "files"
MERGE_PDF_REMOVE_META_FIELD = "remove_metadata"

MERGE_IMAGES = "/merge/images"
MERGE_IMAGES_FILES_FIELD = "files"

SPLIT_PDF = "/split/pdf"
SPLIT_PDF_FILE_FIELD = "file"
SPLIT_PDF_MODE_FIELD = "mode"          # 'range' | 'every'
SPLIT_PDF_RANGES_FIELD = "ranges"      # contoh: "1-2, 3"
SPLIT_PDF_EVERY_N_FIELD = "every_n"    # integer

# Konversi Dasar
PDF_TO_WORD = "/convert/pdf-to-word"
WORD_TO_PDF = "/convert/word-to-pdf"
PDF_TO_MARKDOWN = "/convert/pdf-to-markdown"
WORD_TO_MARKDOWN = "/convert/word-to-markdown"
PPT_TO_PDF = "/convert/ppt-to-pdf"
PDF_TO_PPT = "/convert/pdf-to-ppt"
EXCEL_TO_PDF = "/convert/excel-to-pdf"
PDF_TO_EXCEL = "/convert/pdf-to-excel"
IMAGE_TO_PDF = "/convert/image-to-pdf"
PDF_TO_IMAGE = "/convert/pdf-to-image"

# Kompresi & Watermark
COMPRESS_PDF = "/compress/pdf"
COMPRESS_IMAGE = "/compress/image"
COMPRESS_IMAGE_TO_TARGET = "/compress/image-to-target"
REMOVE_WATERMARK = "/remove-watermark"

# Scanner & Deteksi Batas Dokumen
SCAN_DOCUMENT = "/scan-document"
DETECT_BOUNDARY = "/detect-boundary"
