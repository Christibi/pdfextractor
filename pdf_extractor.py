import io
from typing import List, Tuple, Optional

import pandas as pd
import pdfplumber
import fitz  # PyMuPDF
from PIL import Image
import pytesseract
import os


def _ensure_tesseract_available(ocr_lang: str) -> None:
	"""Try to ensure Tesseract is available by checking env and common Windows paths.
	If not found, raise a clear RuntimeError with instructions.
	"""
	# If already works, return quickly
	try:
		_ = pytesseract.get_tesseract_version()
		return
	except Exception:
		pass

	# Respect explicit env var if provided
	cmd_from_env = os.environ.get("TESSERACT_CMD")
	if cmd_from_env and os.path.isfile(cmd_from_env):
		pytesseract.pytesseract.tesseract_cmd = cmd_from_env
		try:
			_ = pytesseract.get_tesseract_version()
			return
		except Exception:
			pass

	# Try common Windows installation paths
	common_paths = [
		r"C:\\Program Files\\Tesseract-OCR\\tesseract.exe",
		r"C:\\Program Files (x86)\\Tesseract-OCR\\tesseract.exe",
	]
	for candidate in common_paths:
		if os.path.isfile(candidate):
			pytesseract.pytesseract.tesseract_cmd = candidate
			try:
				_ = pytesseract.get_tesseract_version()
				return
			except Exception:
				continue

	raise RuntimeError(
		"Tesseract introuvable. Installez-le (voir README) ou définissez TESSERACT_CMD vers tesseract.exe."
	)


def extract_text_from_pdf(
	file_bytes: bytes,
	use_ocr: bool = False,
	ocr_lang: str = "eng",
	ocr_on_empty_only: bool = True,
	min_text_chars_for_skip_ocr: int = 40,
) -> Tuple[str, List[str]]:
	"""Return (full_text, page_texts) for a PDF provided as bytes.

	Parameters
	- use_ocr: enable OCR for scanned PDFs
	- ocr_lang: tesseract language code(s), e.g. "eng", "fra", or "eng+fra"
	- ocr_on_empty_only: if True, run OCR only when extracted text is short/empty
	- min_text_chars_for_skip_ocr: threshold to decide if native text is sufficient
	"""
	page_texts: List[str] = []

	# First attempt native text via pdfplumber
	with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
		for page in pdf.pages:
			text = page.extract_text(x_tolerance=1, y_tolerance=1) or ""
			page_texts.append(text)

	if not use_ocr:
		full_text = "\n\n".join(page_texts)
		return full_text, page_texts

	# Ensure Tesseract is available before doing OCR
	_ensure_tesseract_available(ocr_lang)

	# Use PyMuPDF to rasterize pages and OCR where needed
	doc = fitz.open(stream=file_bytes, filetype="pdf")
	ocr_texts: List[str] = []
	for idx, page in enumerate(doc):
		native = page_texts[idx] if idx < len(page_texts) else ""
		need_ocr = True
		if ocr_on_empty_only:
			need_ocr = len((native or "").strip()) < min_text_chars_for_skip_ocr

		if not need_ocr:
			ocr_texts.append(native)
			continue

		# Render page to image (200-300 DPI balances speed/accuracy)
		zoom = 2.0  # ~144 DPI base -> ~288 DPI
		mat = fitz.Matrix(zoom, zoom)
		pix = page.get_pixmap(matrix=mat, alpha=False)
		img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)

		# OCR via pytesseract
		try:
			ocr_text = pytesseract.image_to_string(img, lang=ocr_lang) or ""
		except pytesseract.TesseractError:
			ocr_text = ""

		# Prefer OCR text if non-empty; otherwise keep native
		ocr_texts.append(ocr_text if ocr_text.strip() else native)

	# Combine results
	final_texts = ocr_texts if ocr_texts else page_texts
	full_text = "\n\n".join(final_texts)
	return full_text, final_texts


def extract_tables_from_pdf(file_bytes: bytes) -> List[Tuple[int, pd.DataFrame]]:
	"""Extract tables as list of (page_number, DataFrame). Page numbers are 1-based."""
	results: List[Tuple[int, pd.DataFrame]] = []
	with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
		for idx, page in enumerate(pdf.pages, start=1):
			# pdfplumber returns list of rows (list[list[str|None]])
			tables = page.extract_tables() or []
			for table in tables:
				# Ensure uniform row lengths by padding to max width
				max_len = max((len(r) for r in table), default=0)
				normalized = [r + [None] * (max_len - len(r)) for r in table]
				df = pd.DataFrame(normalized)
				results.append((idx, df))
	return results


def write_tables_to_excel(tables: List[Tuple[int, pd.DataFrame]]) -> bytes:
	"""Create an Excel workbook with one sheet per table and return bytes."""
	output = io.BytesIO()
	with pd.ExcelWriter(output, engine="openpyxl") as writer:
		if not tables:
			pd.DataFrame({"info": ["No tables found"]}).to_excel(writer, sheet_name="Summary", index=False)
		else:
			for i, (page_num, df) in enumerate(tables, start=1):
				sheet_name = f"table_p{page_num}_{i}"
				# Excel sheet names max length is 31
				sheet_name = sheet_name[:31]
				df.to_excel(writer, sheet_name=sheet_name, index=False, header=False)
	return output.getvalue()

