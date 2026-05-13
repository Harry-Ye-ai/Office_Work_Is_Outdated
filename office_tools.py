#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""Reusable business logic for Office Assistant tools."""

from __future__ import annotations

import csv
from dataclasses import dataclass
from html import escape
from html.parser import HTMLParser
from io import BytesIO
import json
from pathlib import Path
import shutil
import subprocess

try:
    from PyPDF2 import PdfMerger
except ImportError:  # pragma: no cover - depends on local environment
    PdfMerger = None


@dataclass(frozen=True)
class RenamePlanItem:
    source: Path
    target: Path
    action: str
    reason: str = ""


@dataclass(frozen=True)
class RenameSummary:
    renamed: int
    skipped: int
    errors: int
    messages: list[str]


@dataclass(frozen=True)
class ConversionResult:
    source: Path
    status: str
    targets: list[Path]
    message: str


IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".gif", ".tif", ".tiff", ".ico"}
TEXT_EXTENSIONS = {".txt", ".md", ".markdown", ".log", ".html", ".htm", ".xml"}
OFFICE_EXTENSIONS = {".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx", ".odt", ".ods", ".odp", ".rtf"}
CONVERSION_TARGET_FORMATS = [
    "pdf",
    "png",
    "jpg",
    "jpeg",
    "webp",
    "bmp",
    "gif",
    "tiff",
    "ico",
    "txt",
    "csv",
    "json",
    "xlsx",
    "docx",
    "html",
    "md",
    "xml",
]


class _TextExtractor(HTMLParser):
    def __init__(self) -> None:
        super().__init__()
        self.parts: list[str] = []

    def handle_data(self, data: str) -> None:
        if data.strip():
            self.parts.append(data.strip())

    def text(self) -> str:
        return "\n".join(self.parts)


def normalize_extension(extension: str) -> str:
    extension = extension.strip()
    if not extension:
        raise ValueError("请输入文件扩展名，例如 pdf、txt 或 jpg。")
    if extension == "*":
        return extension
    return extension if extension.startswith(".") else f".{extension}"


def collect_files(folder: Path, extension: str, recursive: bool) -> list[Path]:
    candidates = folder.rglob("*") if recursive else folder.iterdir()
    if extension == "*":
        return sorted((path for path in candidates if path.is_file()), key=lambda p: str(p).lower())
    ext = extension.lower()
    return sorted(
        (path for path in candidates if path.is_file() and path.suffix.lower() == ext),
        key=lambda p: str(p).lower(),
    )


def build_prefix_rename_plan(
    folder_path: str,
    file_extension: str,
    prefix: str,
    recursive: bool = False,
) -> list[RenamePlanItem]:
    folder_path = folder_path.strip()
    if not folder_path:
        raise ValueError("请选择要处理的文件夹。")

    folder = Path(folder_path).expanduser()
    if not folder.exists():
        raise FileNotFoundError(f"路径不存在：{folder}")
    if not folder.is_dir():
        raise NotADirectoryError(f"指定路径不是文件夹：{folder}")

    extension = normalize_extension(file_extension)
    prefix = prefix.strip()
    if not prefix:
        raise ValueError("请输入要添加的前缀。")

    plan: list[RenamePlanItem] = []
    for source in collect_files(folder, extension, recursive):
        target = source.with_name(prefix + source.name)
        if source.name.startswith(prefix):
            plan.append(RenamePlanItem(source, target, "skip", "已包含此前缀"))
        elif target.exists():
            plan.append(RenamePlanItem(source, target, "skip", "目标文件名已存在"))
        else:
            plan.append(RenamePlanItem(source, target, "rename"))

    return plan


def apply_rename_plan(plan: list[RenamePlanItem]) -> RenameSummary:
    renamed = 0
    skipped = 0
    errors = 0
    messages: list[str] = []

    for item in plan:
        if item.action != "rename":
            skipped += 1
            messages.append(f"跳过：{item.source.name}（{item.reason}）")
            continue

        try:
            item.source.rename(item.target)
            renamed += 1
            messages.append(f"已重命名：{item.source.name} -> {item.target.name}")
        except Exception as exc:  # pragma: no cover - depends on filesystem state
            errors += 1
            messages.append(f"失败：{item.source.name}（{exc}）")

    return RenameSummary(renamed=renamed, skipped=skipped, errors=errors, messages=messages)


def merge_pdf_files(pdf_files: list[str], output_path: str) -> None:
    if PdfMerger is None:
        raise RuntimeError("缺少 PyPDF2 依赖，请先运行：pip install PyPDF2")
    if len(pdf_files) < 2:
        raise ValueError("至少需要选择两个 PDF 文件。")

    output = Path(output_path)
    merger = PdfMerger()

    try:
        for pdf_file in pdf_files:
            path = Path(pdf_file)
            if not path.exists():
                raise FileNotFoundError(f"文件不存在：{path}")
            if path.suffix.lower() != ".pdf":
                raise ValueError(f"不是 PDF 文件：{path}")
            merger.append(str(path))

        merger.write(str(output))
    finally:
        merger.close()


def convert_file(source_path: str, target_format: str, output_folder: str) -> ConversionResult:
    source = Path(source_path)
    target_format = target_format.lower().strip().lstrip(".")
    output_dir = Path(output_folder).expanduser()

    if not source.exists() or not source.is_file():
        return ConversionResult(source, "error", [], "文件不存在或不是文件")
    if target_format not in CONVERSION_TARGET_FORMATS:
        return ConversionResult(source, "error", [], f"不支持的目标格式：{target_format}")
    if not output_dir.exists():
        output_dir.mkdir(parents=True, exist_ok=True)

    try:
        targets = _convert_existing_file(source, target_format, output_dir)
    except Exception as exc:
        return ConversionResult(source, "error", [], str(exc))

    return ConversionResult(source, "success", targets, "转换完成")


def _convert_existing_file(source: Path, target_format: str, output_dir: Path) -> list[Path]:
    suffix = source.suffix.lower()

    if suffix in IMAGE_EXTENSIONS:
        return [_convert_image(source, target_format, output_dir)]
    if suffix == ".pdf" and target_format in {"png", "jpg", "jpeg", "webp"}:
        return _convert_pdf_to_images(source, target_format, output_dir)
    if suffix == ".pdf" and target_format == "txt":
        return [_convert_pdf_to_txt(source, output_dir)]
    if suffix == ".csv" and target_format == "json":
        return [_convert_csv_to_json(source, output_dir)]
    if suffix == ".csv" and target_format == "xlsx":
        return [_convert_csv_to_xlsx(source, output_dir)]
    if suffix == ".json" and target_format == "csv":
        return [_convert_json_to_csv(source, output_dir)]
    if suffix == ".json" and target_format == "xlsx":
        return [_convert_json_to_xlsx(source, output_dir)]
    if suffix == ".xlsx" and target_format == "csv":
        return [_convert_xlsx_to_csv(source, output_dir)]
    if suffix == ".xlsx" and target_format == "json":
        return [_convert_xlsx_to_json(source, output_dir)]
    if suffix == ".docx" and target_format == "txt":
        return [_convert_docx_to_txt(source, output_dir)]
    if suffix in TEXT_EXTENSIONS and target_format in {"txt", "md", "html", "xml"}:
        return [_convert_text_file(source, target_format, output_dir)]
    if suffix in TEXT_EXTENSIONS and target_format == "docx":
        return [_convert_text_to_docx(source, output_dir)]
    if target_format == "pdf" and suffix in OFFICE_EXTENSIONS:
        return [_convert_office_to_pdf(source, output_dir)]

    raise ValueError(f"暂不支持 {suffix or '无扩展名'} 转换为 .{target_format}")


def _unique_output_path(output_dir: Path, stem: str, suffix: str) -> Path:
    suffix = suffix if suffix.startswith(".") else f".{suffix}"
    candidate = output_dir / f"{stem}{suffix}"
    if not candidate.exists():
        return candidate

    counter = 1
    while True:
        candidate = output_dir / f"{stem}_{counter}{suffix}"
        if not candidate.exists():
            return candidate
        counter += 1


def _convert_image(source: Path, target_format: str, output_dir: Path) -> Path:
    if target_format not in IMAGE_EXTENSIONS_AS_TARGETS() and target_format != "pdf":
        raise ValueError(f"图片暂不支持转换为 .{target_format}")

    try:
        from PIL import Image
    except ImportError as exc:  # pragma: no cover - depends on local environment
        raise RuntimeError("缺少 Pillow 依赖，请先运行：pip install Pillow") from exc

    suffix = ".jpg" if target_format == "jpeg" else f".{target_format}"
    output = _unique_output_path(output_dir, source.stem, suffix)

    with Image.open(source) as image:
        if target_format in {"jpg", "jpeg", "pdf"}:
            image = _flatten_image(image)
        elif image.mode == "P":
            image = image.convert("RGBA")

        save_format = "JPEG" if target_format in {"jpg", "jpeg"} else target_format.upper()
        if target_format == "ico":
            save_format = "ICO"
        if target_format == "tiff":
            save_format = "TIFF"

        image.save(output, save_format)

    return output


def IMAGE_EXTENSIONS_AS_TARGETS() -> set[str]:
    return {"png", "jpg", "jpeg", "webp", "bmp", "gif", "tiff", "ico"}


def _flatten_image(image):
    try:
        from PIL import Image
    except ImportError as exc:  # pragma: no cover - depends on local environment
        raise RuntimeError("缺少 Pillow 依赖，请先运行：pip install Pillow") from exc

    if image.mode in {"RGBA", "LA"}:
        background = Image.new("RGB", image.size, "white")
        background.paste(image, mask=image.getchannel("A"))
        return background
    return image.convert("RGB")


def _convert_pdf_to_images(source: Path, target_format: str, output_dir: Path) -> list[Path]:
    try:
        import fitz
    except ImportError as exc:  # pragma: no cover - depends on local environment
        raise RuntimeError("缺少 PyMuPDF 依赖，请先运行：pip install PyMuPDF") from exc
    try:
        from PIL import Image
    except ImportError as exc:  # pragma: no cover - depends on local environment
        raise RuntimeError("缺少 Pillow 依赖，请先运行：pip install Pillow") from exc

    suffix = ".jpg" if target_format == "jpeg" else f".{target_format}"
    outputs: list[Path] = []
    document = fitz.open(source)
    try:
        for page_index in range(document.page_count):
            page = document.load_page(page_index)
            pixmap = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
            output = _unique_output_path(output_dir, f"{source.stem}_page_{page_index + 1:03d}", suffix)
            with Image.open(BytesIO(pixmap.tobytes("png"))) as image:
                if target_format in {"jpg", "jpeg"}:
                    image = image.convert("RGB")
                save_format = "JPEG" if target_format in {"jpg", "jpeg"} else target_format.upper()
                image.save(output, save_format)
            outputs.append(output)
    finally:
        document.close()
    return outputs


def _convert_csv_to_json(source: Path, output_dir: Path) -> Path:
    output = _unique_output_path(output_dir, source.stem, ".json")
    with source.open("r", encoding="utf-8-sig", newline="") as input_file:
        rows = list(csv.DictReader(input_file))
    with output.open("w", encoding="utf-8") as output_file:
        json.dump(rows, output_file, ensure_ascii=False, indent=2)
    return output


def _convert_json_to_csv(source: Path, output_dir: Path) -> Path:
    output = _unique_output_path(output_dir, source.stem, ".csv")
    with source.open("r", encoding="utf-8") as input_file:
        data = json.load(input_file)

    normalized_rows = [_normalize_csv_row(row) for row in _json_data_to_rows(data)]
    fieldnames = sorted({key for row in normalized_rows for key in row.keys()})
    with output.open("w", encoding="utf-8-sig", newline="") as output_file:
        writer = csv.DictWriter(output_file, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(normalized_rows)
    return output


def _json_data_to_rows(data) -> list:
    if isinstance(data, dict):
        if all(isinstance(value, list) for value in data.values()):
            max_length = max((len(value) for value in data.values()), default=0)
            return [
                {key: values[index] if index < len(values) else "" for key, values in data.items()}
                for index in range(max_length)
            ]
        return [data]
    if isinstance(data, list):
        return data
    return [{"value": data}]


def _normalize_csv_row(row) -> dict[str, str]:
    if not isinstance(row, dict):
        return {"value": json.dumps(row, ensure_ascii=False)}
    return {
        str(key): value if isinstance(value, (str, int, float, bool)) or value is None else json.dumps(value, ensure_ascii=False)
        for key, value in row.items()
    }


def _convert_csv_to_xlsx(source: Path, output_dir: Path) -> Path:
    try:
        from openpyxl import Workbook
    except ImportError as exc:  # pragma: no cover - depends on local environment
        raise RuntimeError("缺少 openpyxl 依赖，请先运行：pip install openpyxl") from exc

    output = _unique_output_path(output_dir, source.stem, ".xlsx")
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sheet1"

    with source.open("r", encoding="utf-8-sig", newline="") as input_file:
        for row in csv.reader(input_file):
            sheet.append(row)

    workbook.save(output)
    return output


def _convert_xlsx_to_csv(source: Path, output_dir: Path) -> Path:
    try:
        from openpyxl import load_workbook
    except ImportError as exc:  # pragma: no cover - depends on local environment
        raise RuntimeError("缺少 openpyxl 依赖，请先运行：pip install openpyxl") from exc

    output = _unique_output_path(output_dir, source.stem, ".csv")
    workbook = load_workbook(source, read_only=True, data_only=True)
    sheet = workbook.active
    try:
        with output.open("w", encoding="utf-8-sig", newline="") as output_file:
            writer = csv.writer(output_file)
            for row in sheet.iter_rows(values_only=True):
                writer.writerow(["" if value is None else value for value in row])
    finally:
        workbook.close()
    return output


def _convert_json_to_xlsx(source: Path, output_dir: Path) -> Path:
    try:
        from openpyxl import Workbook
    except ImportError as exc:  # pragma: no cover - depends on local environment
        raise RuntimeError("缺少 openpyxl 依赖，请先运行：pip install openpyxl") from exc

    output = _unique_output_path(output_dir, source.stem, ".xlsx")
    with source.open("r", encoding="utf-8") as input_file:
        rows = [_normalize_csv_row(row) for row in _json_data_to_rows(json.load(input_file))]

    headers = sorted({key for row in rows for key in row.keys()})
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sheet1"
    sheet.append(headers)
    for row in rows:
        sheet.append([row.get(header, "") for header in headers])
    workbook.save(output)
    return output


def _convert_xlsx_to_json(source: Path, output_dir: Path) -> Path:
    try:
        from openpyxl import load_workbook
    except ImportError as exc:  # pragma: no cover - depends on local environment
        raise RuntimeError("缺少 openpyxl 依赖，请先运行：pip install openpyxl") from exc

    output = _unique_output_path(output_dir, source.stem, ".json")
    workbook = load_workbook(source, read_only=True, data_only=True)
    sheet = workbook.active
    try:
        rows = list(sheet.iter_rows(values_only=True))
    finally:
        workbook.close()

    if not rows:
        data = []
    else:
        headers = [str(value) if value is not None else f"column_{index + 1}" for index, value in enumerate(rows[0])]
        data = [
            {headers[index]: value for index, value in enumerate(row)}
            for row in rows[1:]
        ]

    with output.open("w", encoding="utf-8") as output_file:
        json.dump(data, output_file, ensure_ascii=False, indent=2)
    return output


def _convert_docx_to_txt(source: Path, output_dir: Path) -> Path:
    try:
        from docx import Document
    except ImportError as exc:  # pragma: no cover - depends on local environment
        raise RuntimeError("缺少 python-docx 依赖，请先运行：pip install python-docx") from exc

    output = _unique_output_path(output_dir, source.stem, ".txt")
    document = Document(source)
    text = "\n".join(paragraph.text for paragraph in document.paragraphs)
    output.write_text(text, encoding="utf-8")
    return output


def _convert_text_to_docx(source: Path, output_dir: Path) -> Path:
    try:
        from docx import Document
    except ImportError as exc:  # pragma: no cover - depends on local environment
        raise RuntimeError("缺少 python-docx 依赖，请先运行：pip install python-docx") from exc

    output = _unique_output_path(output_dir, source.stem, ".docx")
    text = source.read_text(encoding="utf-8", errors="replace")
    if source.suffix.lower() in {".html", ".htm"}:
        parser = _TextExtractor()
        parser.feed(text)
        text = parser.text()

    document = Document()
    for paragraph in text.splitlines():
        document.add_paragraph(paragraph)
    document.save(output)
    return output


def _convert_pdf_to_txt(source: Path, output_dir: Path) -> Path:
    try:
        import fitz
    except ImportError as exc:  # pragma: no cover - depends on local environment
        raise RuntimeError("缺少 PyMuPDF 依赖，请先运行：pip install PyMuPDF") from exc

    output = _unique_output_path(output_dir, source.stem, ".txt")
    document = fitz.open(source)
    try:
        text = "\n\n".join(page.get_text("text") for page in document)
    finally:
        document.close()
    output.write_text(text, encoding="utf-8")
    return output


def _convert_text_file(source: Path, target_format: str, output_dir: Path) -> Path:
    output = _unique_output_path(output_dir, source.stem, f".{target_format}")
    text = source.read_text(encoding="utf-8", errors="replace")

    if source.suffix.lower() in {".html", ".htm"} and target_format in {"txt", "md"}:
        parser = _TextExtractor()
        parser.feed(text)
        text = parser.text()
    elif target_format == "html":
        text = f"<!doctype html>\n<html>\n<body>\n<pre>{escape(text)}</pre>\n</body>\n</html>\n"
    elif target_format == "xml":
        text = f'<?xml version="1.0" encoding="UTF-8"?>\n<document><content>{escape(text)}</content></document>\n'

    output.write_text(text, encoding="utf-8")
    return output


def _convert_office_to_pdf(source: Path, output_dir: Path) -> Path:
    executable = shutil.which("soffice") or shutil.which("libreoffice")
    if executable is None:
        raise RuntimeError("Office 转 PDF 需要安装 LibreOffice，并确保 soffice/libreoffice 在 PATH 中")

    before = set(output_dir.glob(f"{source.stem}*.pdf"))
    command = [
        executable,
        "--headless",
        "--convert-to",
        "pdf",
        "--outdir",
        str(output_dir),
        str(source),
    ]
    completed = subprocess.run(command, capture_output=True, text=True, timeout=180)
    if completed.returncode != 0:
        detail = completed.stderr.strip() or completed.stdout.strip() or "LibreOffice 转换失败"
        raise RuntimeError(detail)

    after = set(output_dir.glob(f"{source.stem}*.pdf"))
    created = sorted(after - before, key=lambda path: path.stat().st_mtime, reverse=True)
    if created:
        return created[0]

    expected = output_dir / f"{source.stem}.pdf"
    if expected.exists():
        return expected
    raise RuntimeError("LibreOffice 未生成 PDF 文件")
