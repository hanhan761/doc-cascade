from __future__ import annotations

import argparse
import importlib.util
import os
import shutil
import subprocess
import sys
import time
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Sequence

try:
    import cv2
except ImportError:
    cv2 = None

try:
    import numpy as np
except ImportError:
    np = None

try:
    from PIL import Image, ImageDraw, ImageFilter
except ImportError:
    Image = None
    ImageDraw = None
    ImageFilter = None


WORD_EXTENSIONS = {".doc", ".docx"}
PDF_EXTENSIONS = {".pdf"}
SUPPORTED_EXTENSIONS = WORD_EXTENSIONS | PDF_EXTENSIONS

FINAL_PNG_NAME = "word_gallery.png"
FINAL_JPG_NAME = "word_gallery.jpg"
FINAL_PNG_SUFFIX = "_gallery.png"
FINAL_JPG_SUFFIX = "_gallery.jpg"


@dataclass
class OutputLayout:
    root: Path
    final_dir: Path
    temp_dir: Path
    pdf_dir: Path
    page_images_dir: Path
    page_cards_dir: Path
    logs_dir: Path
    log_path: Path


def parse_args() -> argparse.Namespace:
    script_dir = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(
        description="Render true Word pages into one final gallery illustration image.",
    )
    parser.add_argument(
        "--input-dir",
        type=Path,
        default=script_dir / "input_words",
        help="Folder containing .doc/.docx/.pdf files.",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=script_dir / "output",
        help="Folder for final image, temp files, and logs.",
    )
    parser.add_argument(
        "--max-pages",
        "--stack-pages",
        "--gallery-pages",
        dest="max_pages",
        type=int,
        default=0,
        help="Optional page limit for one document. Default 0 uses every page from first to last.",
    )
    parser.add_argument(
        "--dpi",
        type=int,
        default=300,
        help="PNG render DPI for each PDF page.",
    )
    parser.add_argument(
        "--theme",
        choices=("light", "slate"),
        default="light",
        help="Background style for the final illustration.",
    )
    parser.add_argument(
        "--soffice-path",
        type=Path,
        help="Optional explicit path to LibreOffice soffice.",
    )
    parser.add_argument(
        "--poppler-path",
        type=Path,
        help="Optional folder containing pdftoppm/pdfinfo.",
    )
    return parser.parse_args()


def require_python_module(module_name: str, install_hint: str) -> None:
    if importlib.util.find_spec(module_name) is None:
        raise RuntimeError(f"Missing Python dependency `{module_name}`. Install with: {install_hint}")


def safe_delete_path(path: Path, retries: int = 6, delay_seconds: float = 0.4) -> None:
    if not path.exists():
        return

    last_error: OSError | None = None
    for attempt in range(retries):
        try:
            if path.is_dir():
                shutil.rmtree(path)
            else:
                path.unlink()
            return
        except OSError as exc:
            last_error = exc
            if attempt < retries - 1:
                time.sleep(delay_seconds)

    raise RuntimeError(f"Unable to delete path: {path}") from last_error


def clear_directory_contents(directory: Path) -> list[Path]:
    skipped: list[Path] = []
    if not directory.exists():
        return skipped

    for child in list(directory.iterdir()):
        try:
            safe_delete_path(child)
        except RuntimeError:
            skipped.append(child)
    return skipped


def cleanup_output(output_dir: Path) -> tuple[OutputLayout, list[Path]]:
    output_dir.mkdir(parents=True, exist_ok=True)
    final_dir = output_dir / "final"
    temp_dir = output_dir / "temp"
    logs_dir = output_dir / "logs"
    pdf_dir = temp_dir / "pdf"
    page_images_dir = temp_dir / "page_images"
    page_cards_dir = temp_dir / "page_cards"

    for directory in (final_dir, pdf_dir, page_images_dir, page_cards_dir, logs_dir):
        directory.mkdir(parents=True, exist_ok=True)

    skipped: list[Path] = []
    managed_names = {final_dir.name, temp_dir.name, logs_dir.name}
    for child in list(output_dir.iterdir()):
        if child.name not in managed_names:
            try:
                safe_delete_path(child)
            except RuntimeError:
                skipped.append(child)

    for directory in (final_dir, pdf_dir, page_images_dir, page_cards_dir, logs_dir):
        skipped.extend(clear_directory_contents(directory))

    return (
        OutputLayout(
            root=output_dir,
            final_dir=final_dir,
            temp_dir=temp_dir,
            pdf_dir=pdf_dir,
            page_images_dir=page_images_dir,
            page_cards_dir=page_cards_dir,
            logs_dir=logs_dir,
            log_path=logs_dir / "run.log",
        ),
        skipped,
    )


def write_log(log_path: Path, message: str) -> None:
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{timestamp}] {message}"
    print(message)
    with log_path.open("a", encoding="utf-8") as handle:
        handle.write(line + "\n")


def scan_input_words(input_dir: Path) -> list[Path]:
    input_dir.mkdir(parents=True, exist_ok=True)
    return sorted(
        (path for path in input_dir.iterdir() if path.is_file() and path.suffix.lower() in SUPPORTED_EXTENSIONS),
        key=lambda path: path.name.lower(),
    )


def resolve_soffice_path(explicit_path: Path | None = None) -> Path | None:
    candidates: list[Path] = []
    if explicit_path:
        candidates.append(explicit_path)

    for raw in (
        os.environ.get("SOFFICE_PATH"),
        shutil.which("soffice"),
        shutil.which("libreoffice"),
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ):
        if raw:
            candidates.append(Path(raw))

    for candidate in candidates:
        if candidate.exists():
            return candidate
    return None


def has_word_com_support() -> bool:
    return importlib.util.find_spec("win32com") is not None and sys.platform.startswith("win")


def resolve_poppler_binary(binary_name: str, poppler_path: Path | None = None) -> Path | None:
    suffix = ".exe" if sys.platform.startswith("win") else ""
    if poppler_path:
        if poppler_path.is_file() and poppler_path.name.lower() == f"{binary_name}{suffix}".lower():
            return poppler_path
        candidate = poppler_path / f"{binary_name}{suffix}"
        if candidate.exists():
            return candidate

    env_path = os.environ.get("POPPLER_PATH")
    if env_path:
        candidate = Path(env_path) / f"{binary_name}{suffix}"
        if candidate.exists():
            return candidate

    found = shutil.which(binary_name)
    if found:
        return Path(found)
    return None


def check_runtime_dependencies(
    input_files: Sequence[Path],
    soffice_path: Path | None = None,
    poppler_path: Path | None = None,
) -> None:
    require_python_module("PIL", "pip install pillow")
    require_python_module("numpy", "pip install numpy")
    require_python_module("cv2", "pip install opencv-python")

    if resolve_poppler_binary("pdftoppm", poppler_path) is None:
        raise RuntimeError(
            "Missing `pdftoppm`. Install Poppler and add it to PATH, "
            "or on Windows run: winget install oschwartz10612.poppler"
        )

    needs_word_converter = any(path.suffix.lower() in WORD_EXTENSIONS for path in input_files)
    if needs_word_converter and resolve_soffice_path(soffice_path) is None and not has_word_com_support():
        raise RuntimeError(
            "Word files detected, but no Word->PDF converter is available. "
            "Install LibreOffice or Microsoft Word + pywin32."
        )


def run_command(command: Sequence[str], description: str) -> None:
    completed = subprocess.run(command, capture_output=True, text=True, check=False)
    if completed.returncode != 0:
        details = (completed.stderr or completed.stdout or "").strip()
        raise RuntimeError(f"{description} failed.\nCommand: {' '.join(command)}\n{details}")


def convert_word_to_pdf(
    input_path: Path,
    output_pdf_path: Path,
    soffice_path: Path | None = None,
) -> Path:
    output_pdf_path.parent.mkdir(parents=True, exist_ok=True)
    if output_pdf_path.exists():
        safe_delete_path(output_pdf_path)

    detected_soffice = resolve_soffice_path(soffice_path)
    if detected_soffice is not None:
        converted_path = output_pdf_path.parent / input_path.with_suffix(".pdf").name
        if converted_path.exists():
            safe_delete_path(converted_path)

        run_command(
            [
                str(detected_soffice),
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                str(output_pdf_path.parent),
                str(input_path),
            ],
            "LibreOffice PDF conversion",
        )

        if not converted_path.exists():
            raise RuntimeError(f"LibreOffice finished but PDF was not created: {converted_path}")

        if converted_path.resolve() != output_pdf_path.resolve():
            converted_path.replace(output_pdf_path)
        return output_pdf_path

    if has_word_com_support():
        return convert_word_to_pdf_via_word(input_path, output_pdf_path)

    raise RuntimeError("No available Word->PDF converter was found.")


def convert_word_to_pdf_via_word(input_path: Path, output_pdf_path: Path) -> Path:
    import pythoncom
    from win32com.client import DispatchEx

    word_app = None
    document = None
    pythoncom.CoInitialize()
    try:
        word_app = DispatchEx("Word.Application")
        word_app.Visible = False
        word_app.DisplayAlerts = 0
        document = word_app.Documents.Open(
            str(input_path.resolve()),
            ReadOnly=True,
            AddToRecentFiles=False,
        )
        document.ExportAsFixedFormat(
            OutputFileName=str(output_pdf_path.resolve()),
            ExportFormat=17,
        )
    except Exception as exc:
        raise RuntimeError(f"Microsoft Word PDF conversion failed: {exc}") from exc
    finally:
        if document is not None:
            try:
                document.Close(False)
            except Exception:
                pass
        if word_app is not None:
            try:
                word_app.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()

    if not output_pdf_path.exists():
        raise RuntimeError(f"Word conversion finished but PDF was not created: {output_pdf_path}")
    return output_pdf_path


def convert_pdf_to_images(
    pdf_path: Path,
    image_dir: Path,
    dpi: int = 240,
    poppler_path: Path | None = None,
) -> list[Path]:
    image_dir.mkdir(parents=True, exist_ok=True)
    for stale_png in image_dir.glob("*.png"):
        safe_delete_path(stale_png)

    pdftoppm_path = resolve_poppler_binary("pdftoppm", poppler_path)
    if pdftoppm_path is None:
        raise RuntimeError("Missing `pdftoppm` for PDF rasterization.")

    output_prefix = image_dir / "page"
    run_command(
        [
            str(pdftoppm_path),
            "-png",
            "-r",
            str(dpi),
            str(pdf_path),
            str(output_prefix),
        ],
        "PDF page rasterization",
    )

    png_files = sorted(image_dir.glob("page-*.png"), key=page_sort_key)
    if not png_files:
        raise RuntimeError(f"No PNG pages were rendered from PDF: {pdf_path}")
    return png_files


def page_sort_key(path: Path) -> tuple[int, str]:
    suffix = path.stem.rsplit("-", maxsplit=1)[-1]
    if suffix.isdigit():
        return int(suffix), path.name
    return sys.maxsize, path.name


def select_pages_for_waterfall(page_images: Sequence[Path], max_pages: int = 0) -> list[Path]:
    if max_pages <= 0 or len(page_images) <= max_pages:
        return list(page_images)
    return list(page_images[:max_pages])


def load_rgba_image(image_path: Path) -> Image.Image:
    return Image.open(image_path).convert("RGBA")


def resize_page(image: Image.Image, target_height: int) -> Image.Image:
    target_width = int(round(image.width * target_height / image.height))
    return image.resize((target_width, target_height), Image.Resampling.LANCZOS)


def warp_rgba_to_quad(image: Image.Image, quad: np.ndarray, canvas_size: tuple[int, int]) -> Image.Image:
    src = np.float32(
        [
            [0, 0],
            [image.width - 1, 0],
            [image.width - 1, image.height - 1],
            [0, image.height - 1],
        ]
    )
    matrix = cv2.getPerspectiveTransform(src, quad.astype(np.float32))
    warped = cv2.warpPerspective(
        np.array(image),
        matrix,
        canvas_size,
        flags=cv2.INTER_CUBIC,
        borderMode=cv2.BORDER_CONSTANT,
        borderValue=(0, 0, 0, 0),
    )
    return Image.fromarray(warped, "RGBA")


def crop_transparent_border(image: Image.Image, padding: int = 12) -> Image.Image:
    bbox = image.getbbox()
    if bbox is None:
        return image
    left = max(0, bbox[0] - padding)
    top = max(0, bbox[1] - padding)
    right = min(image.width, bbox[2] + padding)
    bottom = min(image.height, bbox[3] + padding)
    return image.crop((left, top, right, bottom))


def create_shadow_from_alpha(
    source_layer: Image.Image,
    dx: int,
    dy: int,
    blur_radius: int,
    opacity: float,
    color: tuple[int, int, int],
) -> Image.Image:
    alpha = source_layer.getchannel("A").point(lambda value: int(value * opacity))
    mask = Image.new("L", source_layer.size, 0)
    mask.paste(alpha, (dx, dy), alpha)
    shadow = Image.new("RGBA", source_layer.size, (*color, 0))
    shadow.putalpha(mask)
    return shadow.filter(ImageFilter.GaussianBlur(blur_radius))


def draw_thin_side_edge(base: Image.Image, front_quad: np.ndarray, thickness_px: int, opacity: float = 1.0) -> None:
    draw = ImageDraw.Draw(base, "RGBA")
    rt = tuple(int(round(value)) for value in front_quad[1])
    rb = tuple(int(round(value)) for value in front_quad[2])
    dx = thickness_px
    dy = max(1, thickness_px // 2)
    side_polygon = [
        rt,
        (rt[0] + dx, rt[1] + dy),
        (rb[0] + dx, rb[1] + dy),
        rb,
    ]
    fill_alpha = int(round(255 * opacity))
    line_alpha = int(round(160 * opacity))
    rim_alpha = int(round(135 * opacity))
    draw.polygon(side_polygon, fill=(208, 212, 218, fill_alpha))
    draw.line([rt, rb], fill=(156, 163, 173, line_alpha), width=1)
    draw.line([side_polygon[1], side_polygon[2]], fill=(179, 184, 193, rim_alpha), width=1)


def build_framed_page(page_image: Path, target_height: int = 1360) -> Image.Image:
    page = load_rgba_image(page_image)
    resized_page = resize_page(page, target_height=target_height)
    border_px = 4
    framed_page = Image.new(
        "RGBA",
        (resized_page.width + border_px * 2, resized_page.height + border_px * 2),
        (255, 255, 255, 255),
    )
    framed_page.paste(resized_page, (border_px, border_px))
    return framed_page


def pad_page_to_size(page: Image.Image, target_size: tuple[int, int]) -> Image.Image:
    if page.size == target_size:
        return page
    canvas = Image.new("RGBA", target_size, (255, 255, 255, 255))
    left = (target_size[0] - page.width) // 2
    top = (target_size[1] - page.height) // 2
    canvas.paste(page, (left, top))
    return canvas


def build_projection_geometry(page_size: tuple[int, int]) -> tuple[tuple[int, int], np.ndarray, int]:
    page_width, page_height = page_size
    inset_x = int(round(page_width * 0.145))
    tilt_y = max(13, int(round(page_height * 0.020)))
    thickness_px = max(2, min(4, int(round(page_width * 0.0045))))

    left_margin = 34
    top_margin = 28
    right_margin = inset_x + thickness_px + 40
    bottom_margin = 44
    canvas_size = (
        left_margin + page_width + right_margin,
        top_margin + page_height + bottom_margin,
    )

    front_quad = np.float32(
        [
            [left_margin, top_margin + tilt_y],
            [left_margin + page_width - inset_x, top_margin],
            [left_margin + page_width - inset_x, top_margin + page_height],
            [left_margin, top_margin + page_height - tilt_y],
        ]
    )
    return canvas_size, front_quad, thickness_px


def render_page_card(framed_page: Image.Image) -> Image.Image:
    canvas_size, front_quad, thickness_px = build_projection_geometry(framed_page.size)
    page_layer = warp_rgba_to_quad(framed_page, front_quad, canvas_size)
    shadow_layer = create_shadow_from_alpha(
        source_layer=page_layer,
        dx=18,
        dy=20,
        blur_radius=22,
        opacity=0.20,
        color=(38, 46, 58),
    )

    card = Image.new("RGBA", canvas_size, (0, 0, 0, 0))
    card.alpha_composite(shadow_layer)
    draw_thin_side_edge(card, front_quad, thickness_px)
    card.alpha_composite(page_layer)

    return crop_transparent_border(card, padding=18)


def build_page_cards(page_images: Sequence[Path], output_dir: Path) -> list[Path]:
    if not page_images:
        raise RuntimeError("Cannot build page cards without rendered pages.")

    output_dir.mkdir(parents=True, exist_ok=True)
    framed_pages = [build_framed_page(page_image) for page_image in page_images]
    target_size = (
        max(page.width for page in framed_pages),
        max(page.height for page in framed_pages),
    )
    normalized_pages = [pad_page_to_size(page, target_size) for page in framed_pages]

    card_paths: list[Path] = []
    for index, (page_image_path, framed_page) in enumerate(zip(page_images, normalized_pages), start=1):
        final_card = render_page_card(framed_page)
        card_path = output_dir / f"{index:03d}_{page_image_path.stem}_card.png"
        final_card.save(card_path)
        card_paths.append(card_path)
    return card_paths


def compose_document_waterfall(
    card_paths: Sequence[Path],
    output_png_path: Path,
    output_jpg_path: Path | None = None,
    theme: str = "light",
) -> Path:
    if not card_paths:
        raise RuntimeError("Cannot compose waterfall illustration with no page cards.")

    loaded_cards = [load_rgba_image(path) for path in card_paths]
    count = len(loaded_cards)

    if count <= 4:
        base_height = 1260
        step_ratio = 0.58
    elif count <= 8:
        base_height = 1200
        step_ratio = 0.53
    elif count <= 16:
        base_height = 1120
        step_ratio = 0.46
    elif count <= 28:
        base_height = 1020
        step_ratio = 0.39
    else:
        base_height = 940
        step_ratio = 0.33

    resized_cards: list[Image.Image] = []
    widths: list[int] = []
    heights: list[int] = []
    for image in loaded_cards:
        target_width = int(round(image.width * base_height / image.height))
        resized = image.resize((target_width, base_height), Image.Resampling.LANCZOS)
        resized_cards.append(resized)
        widths.append(resized.width)
        heights.append(resized.height)

    average_width = int(round(sum(widths) / len(widths)))
    step_x = max(120, int(round(average_width * step_ratio)))
    step_y = min(8, max(3, int(round(base_height * 0.0045))))
    left_padding = 110
    right_padding = 140
    top_padding = 110
    bottom_padding = 170

    canvas_width = left_padding + widths[0] + step_x * (count - 1) + right_padding
    canvas_height = top_padding + max(heights) + step_y * (count - 1) + bottom_padding

    max_canvas_width = 22000
    if canvas_width > max_canvas_width:
        scale = max_canvas_width / canvas_width
        resized_cards = [
            image.resize(
                (max(1, int(round(image.width * scale))), max(1, int(round(image.height * scale)))),
                Image.Resampling.LANCZOS,
            )
            for image in resized_cards
        ]
        widths = [image.width for image in resized_cards]
        heights = [image.height for image in resized_cards]
        step_x = max(72, int(round(step_x * scale)))
        step_y = max(2, int(round(step_y * scale)))
        left_padding = max(36, int(round(left_padding * scale)))
        right_padding = max(48, int(round(right_padding * scale)))
        top_padding = max(48, int(round(top_padding * scale)))
        bottom_padding = max(72, int(round(bottom_padding * scale)))
        canvas_width = left_padding + widths[0] + step_x * (count - 1) + right_padding
        canvas_height = top_padding + max(heights) + step_y * (count - 1) + bottom_padding

    background = create_background((canvas_width, canvas_height), theme)
    layout_items: list[tuple[int, int, int, Image.Image, int]] = []
    current_left = left_padding

    for index, (card_image, width, height) in enumerate(zip(resized_cards, widths, heights)):
        top = top_padding + index * step_y
        baseline_y = top + height
        layout_items.append((current_left, top, baseline_y, card_image, width))
        current_left += step_x

    for left, _top, baseline_y, _card_image, width in layout_items:
        draw_ground_shadow(background, left + width // 2, baseline_y + 14, width, theme)

    # Draw from the tail page back to the cover page so the front pages stay on top.
    for left, top, _baseline_y, card_image, _width in reversed(layout_items):
        background.alpha_composite(card_image, (left, top))

    output_png_path.parent.mkdir(parents=True, exist_ok=True)
    if output_png_path.exists():
        try:
            safe_delete_path(output_png_path)
        except RuntimeError:
            pass
    background.save(output_png_path)
    if output_jpg_path is not None:
        if output_jpg_path.exists():
            try:
                safe_delete_path(output_jpg_path)
            except RuntimeError:
                pass
        background.convert("RGB").save(output_jpg_path, quality=92)
    return output_png_path


def create_background(size: tuple[int, int], theme: str) -> Image.Image:
    width, height = size
    y = np.linspace(0.0, 1.0, height, dtype=np.float32)[:, None, None]
    x = np.linspace(-1.0, 1.0, width, dtype=np.float32)[None, :, None]

    if theme == "slate":
        top = np.array([28, 39, 57], dtype=np.float32)
        bottom = np.array([49, 65, 88], dtype=np.float32)
        glow = 0.08 * np.exp(-((x / 0.95) ** 2 + ((y - 0.42) / 0.85) ** 2))
        gradient = top * (1.0 - y) + bottom * y
        rgb = np.clip(gradient + glow * 255.0, 0, 255).astype(np.uint8)
    else:
        top = np.array([246, 247, 250], dtype=np.float32)
        bottom = np.array([229, 233, 240], dtype=np.float32)
        vignette = 1.0 - 0.04 * (x ** 2)
        gradient = top * (1.0 - y) + bottom * y
        rgb = np.clip(gradient * vignette, 0, 255).astype(np.uint8)

    alpha = np.full((height, width, 1), 255, dtype=np.uint8)
    return Image.fromarray(np.concatenate([rgb, alpha], axis=2), "RGBA")


def draw_ground_shadow(base: Image.Image, center_x: int, baseline_y: int, width: int, theme: str) -> None:
    shadow_layer = Image.new("RGBA", base.size, (0, 0, 0, 0))
    draw = ImageDraw.Draw(shadow_layer, "RGBA")
    shadow_width = int(width * 0.72)
    shadow_height = 40 if theme == "light" else 48
    color = (77, 88, 102, 28) if theme == "light" else (12, 18, 28, 80)
    left = center_x - shadow_width // 2
    top = baseline_y - shadow_height // 2
    right = center_x + shadow_width // 2
    bottom = baseline_y + shadow_height // 2
    draw.ellipse((left, top, right, bottom), fill=color)
    shadow_layer = shadow_layer.filter(ImageFilter.GaussianBlur(18))
    base.alpha_composite(shadow_layer)




def slugify_name(value: str) -> str:
    cleaned = []
    for char in value:
        if char.isalnum() or char in ("-", "_"):
            cleaned.append(char)
        elif char in (" ", "."):
            cleaned.append("_")
    result = "".join(cleaned).strip("_")
    return result or "document"


def copy_output_alias(source_path: Path, alias_path: Path) -> None:
    alias_path.parent.mkdir(parents=True, exist_ok=True)
    if alias_path.exists():
        try:
            safe_delete_path(alias_path)
        except RuntimeError:
            pass
    shutil.copy2(source_path, alias_path)


def process_document(
    document_path: Path,
    layout: OutputLayout,
    max_pages: int,
    dpi: int,
    theme: str,
    soffice_path: Path | None,
    poppler_path: Path | None,
    log_path: Path,
) -> tuple[Path, Path]:
    safe_name = slugify_name(document_path.stem)
    run_suffix = datetime.now().strftime("%Y%m%d_%H%M%S")
    run_name = f"{run_suffix}_{safe_name}"
    pdf_path = layout.pdf_dir / f"{run_name}.pdf"
    page_dir = layout.page_images_dir / run_name
    card_dir = layout.page_cards_dir / run_name

    if document_path.suffix.lower() in PDF_EXTENSIONS:
        shutil.copy2(document_path, pdf_path)
    else:
        convert_word_to_pdf(document_path, pdf_path, soffice_path=soffice_path)
    write_log(log_path, f"PDF ready: {pdf_path}")

    page_images = convert_pdf_to_images(
        pdf_path=pdf_path,
        image_dir=page_dir,
        dpi=dpi,
        poppler_path=poppler_path,
    )
    write_log(log_path, f"Rendered {len(page_images)} page images")

    selected_pages = select_pages_for_waterfall(page_images, max_pages=max_pages)
    write_log(
        log_path,
        f"Using {len(selected_pages)} page(s) for left-to-right waterfall layout: "
        + ", ".join(path.name for path in selected_pages),
    )

    card_dir.mkdir(parents=True, exist_ok=True)
    card_paths = build_page_cards(selected_pages, card_dir)
    write_log(log_path, f"Built {len(card_paths)} projected page card(s)")

    final_png_path = layout.final_dir / f"{safe_name}{FINAL_PNG_SUFFIX}"
    final_jpg_path = layout.final_dir / f"{safe_name}{FINAL_JPG_SUFFIX}"
    compose_document_waterfall(
        card_paths=card_paths,
        output_png_path=final_png_path,
        output_jpg_path=final_jpg_path,
        theme=theme,
    )
    write_log(log_path, f"Final PNG written: {final_png_path}")
    write_log(log_path, f"Final JPG written: {final_jpg_path}")
    return final_png_path, final_jpg_path


def main() -> int:
    args = parse_args()
    input_files = scan_input_words(args.input_dir)
    layout, skipped_paths = cleanup_output(args.output_dir)
    write_log(layout.log_path, f"Output directory reset: {layout.root}")
    if skipped_paths:
        write_log(
            layout.log_path,
            "Warning: some legacy output paths could not be removed: "
            + ", ".join(str(path) for path in skipped_paths),
        )

    if not input_files:
        write_log(layout.log_path, f"No supported files found in: {args.input_dir}")
        return 0

    check_runtime_dependencies(
        input_files=input_files,
        soffice_path=args.soffice_path,
        poppler_path=args.poppler_path,
    )

    write_log(
        layout.log_path,
        f"Found {len(input_files)} input file(s). Each file will be expanded separately from first page to last page.",
    )

    generated_outputs: list[tuple[Path, Path]] = []
    for document_path in input_files:
        write_log(layout.log_path, f"Processing document: {document_path.name}")
        generated_outputs.append(
            process_document(
                document_path=document_path,
                layout=layout,
                max_pages=args.max_pages,
                dpi=args.dpi,
                theme=args.theme,
                soffice_path=args.soffice_path,
                poppler_path=args.poppler_path,
                log_path=layout.log_path,
            )
        )

    if len(generated_outputs) == 1:
        source_png_path, source_jpg_path = generated_outputs[0]
        alias_png_path = layout.final_dir / FINAL_PNG_NAME
        alias_jpg_path = layout.final_dir / FINAL_JPG_NAME
        copy_output_alias(source_png_path, alias_png_path)
        copy_output_alias(source_jpg_path, alias_jpg_path)
        write_log(layout.log_path, f"Alias PNG written: {alias_png_path}")
        write_log(layout.log_path, f"Alias JPG written: {alias_jpg_path}")

    write_log(layout.log_path, "Illustration build completed.")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except RuntimeError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        raise SystemExit(1)
