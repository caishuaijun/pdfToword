from __future__ import annotations

import io
from dataclasses import dataclass
from pathlib import Path


class DependencyMissingError(RuntimeError):
    """Raised when the conversion backend is not installed."""


@dataclass(slots=True)
class ConversionResult:
    source: Path
    output: Path
    success: bool
    message: str


def build_output_path(pdf_path: str | Path, output_dir: str | Path) -> Path:
    source = Path(pdf_path).expanduser().resolve()
    target_dir = Path(output_dir).expanduser().resolve()
    return target_dir / f"{source.stem}.docx"


def convert_pdf_to_docx(pdf_path: str | Path, output_dir: str | Path) -> ConversionResult:
    source = Path(pdf_path).expanduser().resolve()
    target_dir = Path(output_dir).expanduser().resolve()
    output_path = build_output_path(source, target_dir)

    if not source.exists():
        return ConversionResult(source, output_path, False, "PDF 文件不存在。")

    if source.suffix.lower() != ".pdf":
        return ConversionResult(source, output_path, False, "仅支持 .pdf 文件。")

    text_layer_issue = _detect_text_layer_issue(source)
    target_dir.mkdir(parents=True, exist_ok=True)

    try:
        if text_layer_issue:
            _convert_pdf_to_image_docx(source, output_path)
            return ConversionResult(
                source,
                output_path,
                True,
                "检测到原 PDF 文字层异常，已自动切换为保真模式导出 Word。",
            )

        from pdf2docx import Converter
    except ImportError as exc:
        raise DependencyMissingError(
            "缺少转换依赖，请先执行：python -m pip install -r requirements.txt"
        ) from exc
    except Exception as exc:  # noqa: BLE001
        return ConversionResult(source, output_path, False, f"转换失败：{exc}")

    converter = Converter(str(source))

    try:
        converter.convert(str(output_path))
    except Exception as exc:  # noqa: BLE001
        return ConversionResult(source, output_path, False, f"转换失败：{exc}")
    finally:
        converter.close()

    return ConversionResult(source, output_path, True, "转换完成。")


def _detect_text_layer_issue(pdf_path: Path) -> bool:
    try:
        import fitz
    except ImportError:
        return False

    document = None
    try:
        document = fitz.open(str(pdf_path))
        extracted = "".join(document[index].get_text("text") for index in range(min(2, len(document))))
    except Exception:
        return False
    finally:
        if document is not None:
            document.close()

    if not extracted.strip():
        return True

    suspicious_chars = "潏潐潑潒潓潔潖潘"
    hit_count = sum(extracted.count(char) for char in suspicious_chars)
    return hit_count >= 3


def _convert_pdf_to_image_docx(pdf_path: Path, output_path: Path) -> None:
    try:
        import fitz
        from docx import Document
        from docx.enum.section import WD_SECTION_START
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
    except ImportError as exc:
        raise DependencyMissingError(
            "保真模式缺少依赖，请先执行：python -m pip install -r requirements.txt"
        ) from exc

    pdf = fitz.open(str(pdf_path))
    try:
        document = Document()
        _configure_section(document.sections[0], pdf[0].rect.width, pdf[0].rect.height)

        for index, page in enumerate(pdf):
            if index > 0:
                section = document.add_section(WD_SECTION_START.NEW_PAGE)
                _configure_section(section, page.rect.width, page.rect.height)
            paragraph = document.add_paragraph()

            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.line_spacing = 1

            pixmap = page.get_pixmap(matrix=fitz.Matrix(2.5, 2.5), alpha=False)
            image_stream = io.BytesIO(pixmap.tobytes("png"))
            run = paragraph.add_run()
            run.add_picture(image_stream, width=Pt(page.rect.width))

        document.save(str(output_path))
    finally:
        pdf.close()


def _configure_section(section, page_width_pt: float, page_height_pt: float) -> None:
    from docx.shared import Pt

    section.page_width = Pt(page_width_pt)
    section.page_height = Pt(page_height_pt)
    section.left_margin = Pt(0)
    section.right_margin = Pt(0)
    section.top_margin = Pt(0)
    section.bottom_margin = Pt(0)
    section.header_distance = Pt(0)
    section.footer_distance = Pt(0)
