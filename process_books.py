#!/usr/bin/env python3
"""
将 book-images 文件夹下的书籍封面图片处理为 Excel 表格。

两阶段：
  Phase 1 (--init-only)：创建 Excel，嵌入 id + 缩略图
  Phase 2 (--names-only)：通过视觉模型识别书名，填入 Excel

不带参数默认先 Phase 1 再 Phase 2。
支持断点续传：中断后重新运行会跳过已处理的行。
"""

import os
import sys
import json
import time
import base64
import io
import argparse
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor, as_completed

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font
from PIL import Image as PILImage
from openai import OpenAI

# --- HEIC 支持 ---
try:
    from pillow_heif import register_heif_opener

    register_heif_opener()
except ImportError:
    print("ERROR: pillow-heif 未安装，无法处理 HEIC 文件。")
    print("请运行: pip install pillow-heif")
    sys.exit(1)

# --- 配置 ---
BOOK_IMAGES_DIR = Path("book-images")
EXCEL_OUTPUT = Path("books.xlsx")
PROGRESS_FILE = Path("progress.json")

API_BASE_URL = "https://api.siliconflow.cn/v1"
DEFAULT_MODEL = "deepseek-ai/DeepSeek-OCR"
DEFAULT_TITLE_MODEL = "Qwen/Qwen2.5-7B-Instruct"

# DeepSeek-OCR: Free OCR 模式返回纯文本
OCR_PROMPT = "<image>\nFree OCR."

# 通用视觉模型 prompt（Qwen VL 等, 备用）
VL_PROMPT = (
    "这是一本书的封面照片。请识别并只输出这本书的书名。"
    "只需给出书名本身，不要加引号、解释、或任何其他文字。"
    "如果实在无法识别，输出'无法识别'。"
)

# 文本 LLM 书名提取 prompt
TITLE_EXTRACT_PROMPT = (
    "以下是书籍封面的OCR识别文字，可能包含系列名、丛书名、书名、作者、出版社等信息。"
    "请判断并只输出这本书的书名（主书名）。注意区分系列名和书名，不要输出系列名。"
    "如果封面上有副标题，书名和副标题一起输出。"
    "如果无法判断哪个是书名，输出'无法识别'。"
    "只输出书名本身，不要加任何解释或引号。\n\n"
    "OCR文字：\n{ocr_text}"
)

THUMB_WIDTH = 140
ROW_HEIGHT_MIN = 200
DEFAULT_WORKERS = 5


def get_image_files():
    """返回排序去重后的图片文件列表。"""
    extensions = {".jpg", ".jpeg", ".png", ".heic", ".heif", ".bmp", ".gif", ".webp"}
    files = []
    for ext in extensions:
        files.extend(BOOK_IMAGES_DIR.glob(f"*{ext}"))
        files.extend(BOOK_IMAGES_DIR.glob(f"*{ext.upper()}"))
    seen = set()
    unique = []
    for f in sorted(files):
        key = f.stem.lower()
        if key not in seen:
            seen.add(key)
            unique.append(f)
    return unique


def load_progress():
    """从 progress.json 加载已识别书名缓存。"""
    if PROGRESS_FILE.exists():
        with open(PROGRESS_FILE, "r") as f:
            return json.load(f)
    return {}


def save_progress(progress):
    """保存进度到 progress.json。"""
    with open(PROGRESS_FILE, "w") as f:
        json.dump(progress, f, ensure_ascii=False, indent=2)


THUMB_DIR = Path(".thumbnails")


def image_to_thumbnail_file(img_path):
    """读取图片（含 HEIC），缩放后保存为 PNG 文件，返回 (文件路径, 高度)。"""
    img = PILImage.open(img_path)
    if img.mode in ("RGBA", "P"):
        img = img.convert("RGB")
    w, h = img.size
    new_h = max(1, int(THUMB_WIDTH * h / w))
    img = img.resize((THUMB_WIDTH, new_h), PILImage.LANCZOS)

    THUMB_DIR.mkdir(exist_ok=True)
    thumb_path = THUMB_DIR / f"{img_path.stem}.png"
    img.save(thumb_path, format="PNG")
    return thumb_path, new_h


def image_to_base64_jpeg(img_path, max_dim=1024):
    """读取图片，缩放后返回 base64 JPEG data URL。"""
    img = PILImage.open(img_path)
    if img.mode in ("RGBA", "P"):
        img = img.convert("RGB")
    w, h = img.size
    if max(w, h) > max_dim:
        ratio = max_dim / max(w, h)
        img = img.resize((int(w * ratio), int(h * ratio)), PILImage.LANCZOS)
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=85)
    b64 = base64.b64encode(buf.getvalue()).decode("utf-8")
    return f"data:image/jpeg;base64,{b64}"


def init_excel(image_files, progress):
    """Phase 1: 创建 Excel，写入 id 和嵌入缩略图。"""
    print(f"\n{'=' * 50}")
    print("Phase 1: 创建 Excel 并嵌入图片")
    print(f"{'=' * 50}")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Books"

    # 表头
    for col, header in enumerate(["id", "书名", "图片"], 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True, size=11)
        cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 40
    ws.column_dimensions["C"].width = 22

    total = len(image_files)
    for idx, img_path in enumerate(image_files):
        row = idx + 2
        file_id = img_path.stem

        # id 列
        id_cell = ws.cell(row=row, column=1, value=file_id)
        id_cell.alignment = Alignment(vertical="center")

        # 书名列（从缓存恢复）
        name_cell = ws.cell(row=row, column=2)
        if file_id in progress:
            name_cell.value = progress[file_id]
        name_cell.alignment = Alignment(vertical="center", wrap_text=True)

        # 图片列
        try:
            thumb_path, thumb_h = image_to_thumbnail_file(img_path)
            xl_img = XLImage(str(thumb_path))
            xl_img.width = THUMB_WIDTH
            xl_img.height = thumb_h
            ws.add_image(xl_img, f"C{row}")
            ws.row_dimensions[row].height = max(ROW_HEIGHT_MIN, thumb_h + 12)
        except Exception as e:
            ws.cell(row=row, column=2, value=f"[图片加载失败: {e}]")

        if row % 50 == 0:
            print(f"  {row - 1}/{total} 张图片已嵌入...")

    ws.freeze_panes = "A2"
    wb.save(EXCEL_OUTPUT)
    print(f"完成: {total} 张图片已写入 {EXCEL_OUTPUT}")


def _call_api(client, ocr_model, title_model, img_path, is_ocr):
    """OCR 提取封面文字 + 文本 LLM 识别书名。在 worker 线程中执行。"""
    data_url = image_to_base64_jpeg(img_path)

    if is_ocr:
        # Step 1: DeepSeek-OCR 提取封面所有文字
        r = client.chat.completions.create(
            model=ocr_model,
            messages=[{
                "role": "user",
                "content": [
                    {"type": "image_url", "image_url": {"url": data_url}},
                    {"type": "text", "text": OCR_PROMPT},
                ],
            }],
            max_tokens=200,
            temperature=0.1,
        )
        ocr_text = r.choices[0].message.content.strip()
        if not ocr_text:
            return "无法识别"

        # Step 2: 文本 LLM 从 OCR 文字中挑出书名
        r2 = client.chat.completions.create(
            model=title_model,
            messages=[{
                "role": "user",
                "content": TITLE_EXTRACT_PROMPT.format(ocr_text=ocr_text),
            }],
            max_tokens=80,
            temperature=0.1,
        )
        name = r2.choices[0].message.content.strip()
        return name.strip("\"'""''《》 ")

    else:
        # 通用 VL 模型：直接从图片理解并输出书名
        r = client.chat.completions.create(
            model=ocr_model,
            messages=[{
                "role": "user",
                "content": [
                    {"type": "image_url", "image_url": {"url": data_url}},
                    {"type": "text", "text": VL_PROMPT},
                ],
            }],
            max_tokens=80,
            temperature=0.1,
        )
        name = r.choices[0].message.content.strip()
        return name.strip("\"'""''《》 ")


def fill_book_names(client, ocr_model, title_model, progress, workers=DEFAULT_WORKERS):
    """Phase 2: 并发调用 OCR + LLM 识别书名，结果写入 Excel。"""
    if not EXCEL_OUTPUT.exists():
        print(f"\n错误: {EXCEL_OUTPUT} 不存在，请先运行 --init-only。")
        return

    wb = openpyxl.load_workbook(EXCEL_OUTPUT)
    ws = wb.active
    total_rows = ws.max_row - 1

    if total_rows <= 0:
        print("Excel 中没有数据行。")
        return

    image_files = {f.stem: f for f in get_image_files()}
    is_ocr = "ocr" in ocr_model.lower()

    # 收集待处理行
    pending = []
    skipped = 0
    for row in range(2, ws.max_row + 1):
        file_id = ws.cell(row=row, column=1).value
        book_name = ws.cell(row=row, column=2).value
        if not file_id:
            continue
        if book_name and str(book_name).strip() \
                and not str(book_name).startswith("[Error") \
                and not str(book_name).startswith("[图片加载失败") \
                and "无法识别" not in str(book_name):
            skipped += 1
            continue
        if file_id not in image_files:
            print(f"  行 {row}: [{file_id}] 图片文件未找到，跳过")
            continue
        pending.append((row, file_id))

    if not pending:
        print("所有书名已识别完成，无需处理。")
        return

    print(f"\n{'=' * 50}")
    print(f"Phase 2: 识别书名（OCR: {ocr_model}, Title: {title_model}, 并发: {workers}）")
    print(f"总行数: {total_rows}, 已缓存: {skipped}, 待处理: {len(pending)}")
    print(f"{'=' * 50}")

    processed = 0
    errors = 0

    with ThreadPoolExecutor(max_workers=workers) as executor:
        future_map = {}
        for row, file_id in pending:
            future = executor.submit(_call_api, client, ocr_model, title_model, image_files[file_id], is_ocr)
            future_map[future] = (row, file_id)

        for future in as_completed(future_map):
            row, file_id = future_map[future]
            try:
                name = future.result()
                print(f"  [{processed + 1}/{len(pending)}] {file_id} \x1b[32m→ {name}\x1b[0m")

                ws.cell(row=row, column=2).value = name
                ws.cell(row=row, column=2).alignment = Alignment(vertical="center", wrap_text=True)
                progress[file_id] = name
                save_progress(progress)
                processed += 1

            except Exception as e:
                print(f"  [{processed + 1}/{len(pending)}] {file_id} \x1b[31m→ 错误: {e}\x1b[0m")
                ws.cell(row=row, column=2).value = f"[Error: {e}]"
                progress[file_id] = f"[Error: {e}]"
                save_progress(progress)
                errors += 1

    # 全部完成后一次性保存（避免 openpyxl 图片引用二次保存崩溃）
    wb.save(EXCEL_OUTPUT)

    print(f"\n{'=' * 50}")
    print(f"Phase 2 完成: {processed} 本新识别, {skipped} 本跳过, {errors} 个错误")
    print(f"Excel 已保存至 {EXCEL_OUTPUT}")
    print(f"{'=' * 50}")


def main():
    parser = argparse.ArgumentParser(description="将书籍封面图片处理为 Excel 表格")
    parser.add_argument("--input-dir", type=str, default="book-images", help="图片文件夹（默认: book-images）")
    parser.add_argument("--output", type=str, default="books.xlsx", help="输出 Excel 文件名（默认: books.xlsx）")
    parser.add_argument("--init-only", action="store_true", help="仅 Phase 1: 创建含图片的 Excel")
    parser.add_argument("--names-only", action="store_true", help="仅 Phase 2: 识别书名（需已有 Excel）")
    parser.add_argument("--api-key", type=str, default="", help="SiliconFlow API Key（或设环境变量 SILICONFLOW_API_KEY）")
    parser.add_argument("--model", type=str, default=DEFAULT_MODEL, help=f"视觉模型名称（默认: {DEFAULT_MODEL}）")
    parser.add_argument("--reset", action="store_true", help="清除进度缓存，重新识别所有书名")
    parser.add_argument("--workers", type=int, default=DEFAULT_WORKERS, help=f"并发数（默认: {DEFAULT_WORKERS}）")
    parser.add_argument("--title-model", type=str, default=DEFAULT_TITLE_MODEL,
                        help=f"提取书名的文本模型（默认: {DEFAULT_TITLE_MODEL}）")
    parser.add_argument("--retry-unrecognized", action="store_true",
                        help="用 VL 模型重新识别「无法识别」的书名（搭配 --model 指定 VL 模型）")
    args = parser.parse_args()

    # 根据参数覆盖全局配置
    global BOOK_IMAGES_DIR, EXCEL_OUTPUT, PROGRESS_FILE, THUMB_DIR
    BOOK_IMAGES_DIR = Path(args.input_dir)
    EXCEL_OUTPUT = Path(args.output)
    PROGRESS_FILE = Path(args.output).with_suffix(".progress.json")
    THUMB_DIR = Path(f".thumbnails_{Path(args.output).stem}")

    api_key = args.api_key or os.environ.get("SILICONFLOW_API_KEY", "")

    if args.reset and PROGRESS_FILE.exists():
        PROGRESS_FILE.unlink()
        print("已清除进度缓存。")

    image_files = get_image_files()
    if not image_files:
        print(f"在 {BOOK_IMAGES_DIR}/ 下未找到图片文件。")
        sys.exit(1)
    print(f"找到 {len(image_files)} 张图片")

    progress = load_progress()

    # Retry: 清除「无法识别」的缓存，用 VL 模型重新识别
    if args.retry_unrecognized:
        retry_ids = [k for k, v in progress.items() if "无法识别" in str(v)]
        if retry_ids:
            for k in retry_ids:
                del progress[k]
            save_progress(progress)
            print(f"已清除 {len(retry_ids)} 条「无法识别」的缓存，将用 VL 模型重新识别。")

    # Phase 1
    if not args.names_only:
        if EXCEL_OUTPUT.exists():
            print(f"{EXCEL_OUTPUT} 已存在，跳过 Phase 1。")
            print("如需重建请删除该文件，或使用 --init-only。")
        else:
            init_excel(image_files, progress)

    # Phase 2
    if not args.init_only:
        if not api_key:
            print("\n错误: 识别书名需要 API Key。")
            print("请设置环境变量 SILICONFLOW_API_KEY 或使用 --api-key 参数。")
            print("若只需嵌入图片，请使用 --init-only。")
            sys.exit(1)

        client = OpenAI(api_key=api_key, base_url=API_BASE_URL)
        fill_book_names(client, args.model, args.title_model, progress, args.workers)

    print("\n全部完成!")


if __name__ == "__main__":
    main()
