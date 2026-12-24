"""Read-only checks on regular files after the caller has validated the library path."""

from pathlib import Path
import re


def _parser():
    try:
        import pymupdf
        return pymupdf
    except ModuleNotFoundError:
        try:
            import fitz
            return fitz if hasattr(fitz, "Document") else None
        except (ImportError, OSError):
            return None
    except (ImportError, OSError):
        return None


def check_pdf(path: Path, *, try_open: bool = True) -> dict:
    """A successful first-page load says nothing about the paper's identity."""
    result = {"status": "UNREADABLE_PDF", "open_check": "UNVERIFIED",
              "content_match": "UNVERIFIED", "label_zh": "附件无法读取"}
    try:
        with path.open("rb") as stream:
            size = stream.seek(0, 2)
            result["bytes"] = size
            if not size:
                return dict(result, status="EMPTY_PDF", label_zh="空附件（0 字节）")
            stream.seek(0)
            header = stream.read(1024)
            if not re.search(rb"%PDF-[0-9]\.[0-9]\b", header):
                return dict(result, status="INVALID_PDF", label_zh="文件没有 PDF 文件头")
            stream.seek(max(0, size - 4096))
            tail = stream.read(4096)
            trailers = list(re.finditer(rb"startxref\s+(\d{1,20})\s+%%EOF", tail))
            if not trailers or not 0 < int(trailers[-1][1]) < size:
                return dict(result, status="SUSPECT_PDF", label_zh="PDF 尾部异常，可能未下载完整")
            stream.seek(int(trailers[-1][1]))
            if not re.match(rb"(?:xref\b|\d+\s+\d+\s+obj\b)", stream.read(64).lstrip()):
                return dict(result, status="SUSPECT_PDF", label_zh="PDF 索引异常，请核查文件")
    except OSError:
        return result

    parser = _parser() if try_open else None
    if parser is None:
        return dict(result, status="PRESENT", label_zh="找到 PDF，尚未验证能否打开")
    try:
        with parser.open(str(path)) as document:
            if not document.is_pdf:
                return dict(result, status="INVALID_PDF", open_check="FAIL", label_zh="内容并非 PDF")
            if document.needs_pass:
                return dict(result, status="LOCKED_PDF", open_check="PASSWORD_REQUIRED",
                            label_zh="PDF 需要密码，尚未读取")
            if document.page_count < 1:
                return dict(result, status="INVALID_PDF", open_check="FAIL", label_zh="PDF 没有可读页面")
            document.load_page(0)
            if document.is_repaired:
                return dict(result, status="SUSPECT_PDF", open_check="REPAIRED",
                            label_zh="PDF 需解析器修复才能读取，请核查")
            return dict(result, status="PRESENT", open_check="PASS", pages=document.page_count,
                        label_zh="PDF 首页可读取，尚未核对论文内容")
    except (RuntimeError, ValueError, OSError, IndexError):
        return dict(result, open_check="FAIL", label_zh="PDF 打开或读取首页失败")
