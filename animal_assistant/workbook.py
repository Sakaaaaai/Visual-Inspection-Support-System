from __future__ import annotations

import os
import re
import shutil
import tempfile
from copy import copy
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection


ANIMAL_OPTIONS = (
    "bear（クマ）",
    "boar（イノシシ）",
    "racoondog（タヌキ）",
    "man（ヒト）",
    "car（クルマ）",
    "maskedmusang（ハクビシン）",
    "dog（イヌ）",
    "cat（ネコ）",
    "deer（シカ）",
    "fox（キツネ）",
    "serow（カモシカ）",
    "rabbit（ウサギ）",
    "craw（カラス）",
    "monkey（サル）",
    "badger（アナグマ）",
    "racoon（アライグマ）",
    "?",
    "いない",
)

IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".bmp", ".gif", ".webp"}
SKIPPED_PREDICTED_ANIMALS = frozenset({"man"})

SUMMARY_DIRECT_CODES = {"bear", "boar", "deer", "monkey"}
SUMMARY_OTHER_BIRD_CODES = {"craw"}
SUMMARY_OTHER_ANIMAL_CODES = {
    "racoondog",
    "maskedmusang",
    "dog",
    "cat",
    "fox",
    "serow",
    "rabbit",
    "badger",
    "racoon",
}
LABEL_DEVICE_DETECTION = "検出（装置）"
LABEL_SERVER_DETECTION = "検出（サーバー）"


class WorkbookFormatError(ValueError):
    pass


@dataclass(frozen=True)
class ColumnMap:
    filename: int
    predicted_animal: int
    predicted_count: int
    device: int
    manual_animal: int
    manual_count: int


def _text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def _normalized(value: Any) -> str:
    return re.sub(r"[\s　:_：]+", "", _text(value)).lower()


def animal_code(value: Any) -> str:
    """Return the fixed folder code at the start of an animal label."""
    code = _safe_animal_code(value)
    if not code:
        raise WorkbookFormatError(f"動物名から英語コードを取得できません: {_text(value) or '（空欄）'}")
    return code


def _safe_animal_code(value: Any) -> str | None:
    match = re.match(r"\s*([A-Za-z]+)", _text(value))
    return match.group(1).lower() if match else None


def _normalize_label(value: Any) -> str:
    text = _text(value).replace("(", "（").replace(")", "）")
    return re.sub(r"[\s　]+", "", text)


def _create_timestamped_backup(path: Path) -> Path:
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup = path.with_name(f"{path.stem}_backup_{stamp}{path.suffix}")
    counter = 1
    while backup.exists():
        backup = path.with_name(f"{path.stem}_backup_{stamp}_{counter}{path.suffix}")
        counter += 1
    shutil.copy2(path, backup)
    return backup


def _write_workbook_atomic(workbook: Any, path: Path) -> None:
    fd, temporary_name = tempfile.mkstemp(
        prefix=f".{path.stem}_",
        suffix=path.suffix,
        dir=path.parent,
    )
    os.close(fd)
    temporary = Path(temporary_name)
    try:
        workbook.save(temporary)
        os.replace(temporary, path)
    finally:
        if temporary.exists():
            temporary.unlink()


def _copy_cell_style(src: Any, dst: Any) -> None:
    if src.has_style:
        dst.font = copy(src.font)
        dst.fill = copy(src.fill)
        dst.border = copy(src.border)
        dst.alignment = copy(src.alignment)
        dst.protection = copy(src.protection)
        dst.number_format = src.number_format


def _clear_cell(cell: Any) -> None:
    cell.value = None
    cell.font = Font()
    cell.fill = PatternFill()
    cell.border = Border()
    cell.alignment = Alignment()
    cell.protection = Protection()
    cell.number_format = "General"


def _has_border(cell: Any) -> bool:
    border = cell.border
    if border is None:
        return False
    return any(
        side is not None and side.style is not None
        for side in (border.left, border.right, border.top, border.bottom)
    )


def _is_blank_row(sheet: Any, row: int) -> bool:
    return all(_text(sheet.cell(row, col).value) == "" for col in range(1, sheet.max_column + 1))


def _is_empty_bordered_row(sheet: Any, row: int, start_col: int, end_col: int) -> bool:
    if row > sheet.max_row or not _is_blank_row(sheet, row):
        return False
    return any(_has_border(sheet.cell(row, col)) for col in range(start_col, end_col + 1))


def _shift_rows_down(sheet: Any, start_row: int, amount: int) -> None:
    if amount <= 0 or start_row > sheet.max_row:
        return
    max_row = sheet.max_row
    max_col = sheet.max_column

    shifted_merges: list[tuple[int, int, int, int]] = []
    for merged in list(sheet.merged_cells.ranges):
        if merged.min_row >= start_row:
            shifted_merges.append((
                merged.min_row + amount,
                merged.min_col,
                merged.max_row + amount,
                merged.max_col,
            ))
            sheet.unmerge_cells(str(merged))

    for row in range(max_row, start_row - 1, -1):
        dst_row = row + amount
        if row in sheet.row_dimensions:
            sheet.row_dimensions[dst_row].height = sheet.row_dimensions[row].height
            sheet.row_dimensions[row].height = None
        for col in range(1, max_col + 1):
            src = sheet.cell(row, col)
            dst = sheet.cell(dst_row, col)
            dst.value = src.value
            _copy_cell_style(src, dst)
            _clear_cell(src)

    for min_row, min_col, max_row_m, max_col_m in shifted_merges:
        sheet.merge_cells(
            start_row=min_row,
            start_column=min_col,
            end_row=max_row_m,
            end_column=max_col_m,
        )


def _find_table_label_row(sheet: Any, label: str, label_col: int = 2) -> int | None:
    target = _normalize_label(label)
    for row in range(1, sheet.max_row + 1):
        if _normalize_label(sheet.cell(row, label_col).value) == target:
            return row
    return None


def _table_headers(sheet: Any, header_row: int, start_col: int = 2) -> list[tuple[int, str]]:
    headers: list[tuple[int, str]] = []
    for col in range(start_col, sheet.max_column + 1):
        text = _text(sheet.cell(header_row, col).value)
        if not text:
            if headers:
                break
            continue
        headers.append((col, text))
    return headers


def _write_summary_table(
    sheet: Any,
    label_row: int,
    counts: dict[str, int],
    mode: str,
) -> dict[str, int | None]:
    header_row = label_row + 1
    value_row = label_row + 2
    headers = _table_headers(sheet, header_row)
    if not headers:
        raise WorkbookFormatError(f"集計表の見出し行が見つかりません（行 {header_row}）。")

    written: dict[str, int | None] = {}
    row_total = 0
    total_col: int | None = None
    total_header: str | None = None

    for col, header_text in headers:
        norm = _normalize_label(header_text)
        code = _safe_animal_code(header_text)
        if norm == "合計":
            total_col = col
            total_header = header_text
            continue

        value: int | None
        if mode == "all":
            if code == "man":
                value = None
            elif code is not None:
                value = counts.get(code, 0)
            elif norm in ("その他の鳥", "その他の動物"):
                value = None
            elif norm == "不明":
                value = counts.get("?", 0)
            else:
                continue
        elif mode == "summary":
            if code in SUMMARY_DIRECT_CODES:
                value = counts.get(code, 0)
            elif norm == "その他の鳥":
                value = sum(counts.get(c, 0) for c in SUMMARY_OTHER_BIRD_CODES)
            elif norm == "その他の動物":
                value = sum(counts.get(c, 0) for c in SUMMARY_OTHER_ANIMAL_CODES)
            elif norm == "不明":
                value = counts.get("?", 0)
            else:
                continue
        else:
            raise ValueError(f"不正な集計モードです: {mode}")

        sheet.cell(value_row, col).value = value
        written[header_text] = value
        if value is not None:
            row_total += value

    if total_col is not None and total_header is not None:
        sheet.cell(value_row, total_col).value = row_total
        written[total_header] = row_total

    return written


def _ensure_server_table_in_summary_sheet(sheet: Any, device_label_row: int) -> int:
    existing = _find_table_label_row(sheet, LABEL_SERVER_DETECTION)
    if existing is not None:
        return existing

    device_header_row = device_label_row + 1
    device_value_row = device_label_row + 2
    headers = _table_headers(sheet, device_header_row)
    if not headers:
        raise WorkbookFormatError("検出（装置）表の見出し行が見つかりません。")
    end_col = headers[-1][0]

    has_extra_row = _is_empty_bordered_row(sheet, device_value_row + 1, 2, end_col)
    device_end_row = device_value_row + 1 if has_extra_row else device_value_row
    table_height = device_end_row - device_label_row + 1

    has_blank_after_device = (
        device_end_row + 1 <= sheet.max_row and _is_blank_row(sheet, device_end_row + 1)
    )
    server_label_row = device_end_row + 2
    if has_blank_after_device:
        insert_at = server_label_row
        shift_amount = table_height + 1
    else:
        insert_at = device_end_row + 1
        shift_amount = table_height + 2

    if insert_at <= sheet.max_row:
        _shift_rows_down(sheet, insert_at, shift_amount)

    device_label_text = _text(sheet.cell(device_label_row, 2).value)
    server_label_text = (
        "検出(サーバー)"
        if "(" in device_label_text and "（" not in device_label_text
        else LABEL_SERVER_DETECTION
    )

    for offset in range(table_height):
        src_row = device_label_row + offset
        dst_row = server_label_row + offset
        if src_row in sheet.row_dimensions:
            sheet.row_dimensions[dst_row].height = sheet.row_dimensions[src_row].height
        for col in range(1, end_col + 1):
            src_cell = sheet.cell(src_row, col)
            dst_cell = sheet.cell(dst_row, col)
            _copy_cell_style(src_cell, dst_cell)
            if offset == 0:
                dst_cell.value = server_label_text if col == 2 else None
            elif offset == 1:
                dst_cell.value = src_cell.value
            else:
                dst_cell.value = None

    return server_label_row


def is_review_target(predicted_animal: Any) -> bool:
    """Return whether a row with the given AI-predicted animal requires manual review."""
    text = _text(predicted_animal)
    if not text:
        return True
    match = re.match(r"([A-Za-z]+)", text)
    if match and match.group(1).lower() in SKIPPED_PREDICTED_ANIMALS:
        return False
    return True


def device_folder(value: Any) -> str:
    normalized = _normalized(value)
    if "server" in normalized or "サーバ" in normalized:
        return "server"
    if "device" in normalized or "装置" in normalized:
        return "device"
    raise WorkbookFormatError(f"デバイスを server/device に変換できません: {_text(value) or '（空欄）'}")


def get_status(manual_animal: Any, manual_count: Any) -> str:
    text_animal = _text(manual_animal)
    if text_animal == "保留":
        return "hold"
    if text_animal == "いない" or manual_count not in (None, ""):
        return "reviewed"
    return "pending"


def sequence_key_and_frame(filename: Any) -> tuple[str, int] | None:
    """Split a capture filename like ``...1939_4.jpeg`` into its event and frame."""
    match = re.match(r"^(.*)_(\d+)$", Path(_text(filename)).stem)
    if not match:
        return None
    return match.group(1), int(match.group(2))


def capture_sort_key(filename: Any) -> tuple[datetime, int] | None:
    """Read capture time and frame from ``..._2026.06.12.1939_4.jpeg``."""
    stem = Path(_text(filename)).stem
    match = re.search(r"_(\d{4}\.\d{2}\.\d{2}\.\d{4})_(\d+)$", stem)
    if not match:
        return None
    try:
        captured_at = datetime.strptime(match.group(1), "%Y.%m.%d.%H%M")
    except ValueError:
        return None
    return captured_at, int(match.group(2))


def normalized_manual_values(predicted_animal: str, selected_animal: str, count: Any) -> tuple[str | None, int | None]:
    if selected_animal == "保留":
        return "保留", None
    if selected_animal not in ANIMAL_OPTIONS:
        raise ValueError("動物名は候補から選択してください。")
    if selected_animal == "いない":
        return "いない", None

    if isinstance(count, bool):
        raise ValueError("数は0以上の整数で入力してください。")
    try:
        parsed_count = int(str(count).strip())
    except (TypeError, ValueError):
        raise ValueError("数は0以上の整数で入力してください。") from None
    if str(parsed_count) != str(count).strip() or parsed_count < 0:
        raise ValueError("数は0以上の整数で入力してください。")

    manual_animal = None if selected_animal == predicted_animal else selected_animal
    return manual_animal, parsed_count


class AnimalWorkbook:
    def __init__(self, batch_dir: Path, workbook_path: Path):
        self.batch_dir = batch_dir.resolve()
        self.path = workbook_path.resolve()
        self.keep_vba = self.path.suffix.lower() == ".xlsm"
        self.workbook = load_workbook(self.path, keep_vba=self.keep_vba, data_only=False)
        self.sheet, self.header_row, self.columns = self._find_data_sheet()
        self.device_number, self.analysis_date = self._read_metadata()
        self.rows = self._find_image_rows()
        self._image_catalog = self._build_image_catalog()
        self.backup_path: Path | None = None

        if not self.rows:
            raise WorkbookFormatError("対象Excelに画像ファイルの行が見つかりません。")

    @classmethod
    def open_batch(cls, batch_dir: str | os.PathLike[str]) -> "AnimalWorkbook":
        root = Path(batch_dir).expanduser().resolve()
        if not root.is_dir():
            raise FileNotFoundError(f"解析結果フォルダが見つかりません: {root}")
        candidates = sorted(
            path for path in root.glob("result_*_all.xlsx")
            if not path.name.startswith("~$")
        )
        candidates += sorted(
            path for path in root.glob("result_*_all.xlsm")
            if not path.name.startswith("~$")
        )
        if len(candidates) != 1:
            raise WorkbookFormatError(
                f"result_*_all.xlsx が1つ必要です。見つかった数: {len(candidates)}"
            )
        return cls(root, candidates[0])

    def close(self) -> None:
        self.workbook.close()

    def _find_data_sheet(self):
        required = {
            "filename": ("ファイル名",),
            "predicted_animal": ("動物名",),
            "predicted_count": ("数",),
            "device": ("デバイス",),
            "manual_animal": ("目視による動物名", "目視動物名"),
            "manual_count": ("目視による数", "目視数"),
        }
        for sheet in self.workbook.worksheets:
            for row_number in range(1, min(sheet.max_row, 30) + 1):
                headers = {
                    _normalized(sheet.cell(row_number, column).value): column
                    for column in range(1, sheet.max_column + 1)
                    if _text(sheet.cell(row_number, column).value)
                }
                found: dict[str, int] = {}
                for key, aliases in required.items():
                    for alias in aliases:
                        column = headers.get(_normalized(alias))
                        if column:
                            found[key] = column
                            break
                if len(found) == len(required):
                    return sheet, row_number, ColumnMap(**found)
        raise WorkbookFormatError(
            "必要な列（ファイル名、動物名、数、デバイス、目視による動物名、目視による数）が見つかりません。"
        )

    def _read_metadata(self) -> tuple[str, str]:
        values = []
        for row in self.sheet.iter_rows(min_row=1, max_row=min(self.header_row, 10), values_only=True):
            values.extend(_text(value) for value in row if value is not None)
        joined = " | ".join(values)
        device_match = re.search(r"装置番号\s*[:：]\s*(\d+)", joined)
        date_match = re.search(r"解析日\s*[:：]\s*(\d{6,8})", joined)

        filename_match = re.match(r"result_(\d+)_(\d{6,8})_all\.(?:xlsx|xlsm)$", self.path.name, re.I)
        device = device_match.group(1) if device_match else (filename_match.group(1) if filename_match else "")
        analysis_date = date_match.group(1) if date_match else (filename_match.group(2) if filename_match else "")
        if not device or not analysis_date:
            raise WorkbookFormatError("装置番号または解析日を取得できません。")
        return device, analysis_date

    def _find_image_rows(self) -> list[int]:
        result = []
        for row in range(self.header_row + 1, self.sheet.max_row + 1):
            filename = _text(self.sheet.cell(row, self.columns.filename).value)
            if Path(filename).suffix.lower() in IMAGE_EXTENSIONS:
                result.append(row)
        return result

    def _build_image_catalog(self) -> dict[str, list[tuple[tuple[datetime, int], str, Path, bool]]]:
        """Index every image, including undetected files stored at the device root."""
        catalogs: dict[str, list[tuple[tuple[datetime, int], str, Path, bool]]] = {}
        extension_priority = {".jpg": 0, ".jpeg": 1, ".png": 2, ".bmp": 3, ".webp": 4, ".gif": 5}
        for device_name in ("server", "device"):
            device_root = self.batch_dir / device_name
            if not device_root.is_dir():
                catalogs[device_name] = []
                continue
            best_by_identity: dict[str, tuple[tuple[int, int, str], Path, tuple[datetime, int], bool]] = {}
            for path in device_root.rglob("*"):
                if not path.is_file() or path.suffix.lower() not in IMAGE_EXTENSIONS:
                    continue
                sort_key = capture_sort_key(path.name)
                if sort_key is None:
                    continue
                identity = path.stem
                parent_name = path.parent.name.lower()
                if "_inf_" in parent_name:
                    location_priority = 0
                    detected = True
                elif "_org_" in parent_name:
                    location_priority = 1
                    detected = True
                elif path.parent == device_root:
                    location_priority = 2
                    detected = False
                else:
                    location_priority = 3
                    detected = False
                priority = (
                    location_priority,
                    extension_priority.get(path.suffix.lower(), 9),
                    str(path).lower(),
                )
                existing = best_by_identity.get(identity)
                if existing is None or priority < existing[0]:
                    best_by_identity[identity] = (priority, path, sort_key, detected)
            catalogs[device_name] = sorted(
                (
                    (sort_key, identity, path, detected)
                    for identity, (_, path, sort_key, detected) in best_by_identity.items()
                ),
                key=lambda item: (*item[0], item[1]),
            )
        return catalogs

    def image_candidates_for_row(self, excel_row: int, variant: str | None = None) -> tuple[Path, ...]:
        filename = _text(self.sheet.cell(excel_row, self.columns.filename).value)
        animal = animal_code(self.sheet.cell(excel_row, self.columns.predicted_animal).value)
        device = device_folder(self.sheet.cell(excel_row, self.columns.device).value)
        base = self.batch_dir / device
        inf_folder = f"{self.device_number}_{self.analysis_date}_inf_{animal}"
        org_folder = f"{self.device_number}_{self.analysis_date}_org_{animal}"
        if variant in (None, "", "default"):
            folders: tuple[str, ...] = (inf_folder, org_folder)
        elif variant == "inf":
            folders = (inf_folder,)
        elif variant == "org":
            folders = (org_folder,)
        else:
            raise ValueError(f"不正な画像種別です: {variant}")
        source = Path(filename)
        alternate_suffixes = [suffix for suffix in (".jpg", ".jpeg", ".png") if suffix != source.suffix.lower()]
        names = [source.name, *(f"{source.stem}{suffix}" for suffix in alternate_suffixes)]
        return tuple(
            base / folder / name
            for folder in folders
            for name in names
        )

    def image_path_for_row(self, excel_row: int, variant: str | None = None) -> Path:
        candidates = self.image_candidates_for_row(excel_row, variant=variant)
        for candidate in candidates:
            if candidate.is_file():
                return candidate
        return candidates[0]

    def _context_entries(
        self, index: int, radius: int = 2
    ) -> list[tuple[tuple[datetime, int], str, Path, bool]]:
        excel_row = self.rows[index]
        current_filename = _text(self.sheet.cell(excel_row, self.columns.filename).value)
        current_sort_key = capture_sort_key(current_filename)
        if current_sort_key is None:
            return []
        current_identity = Path(current_filename).stem
        try:
            current_device = device_folder(
                self.sheet.cell(excel_row, self.columns.device).value
            )
        except WorkbookFormatError:
            return []
        catalog = self._image_catalog.get(current_device, [])
        current_position = next(
            (position for position, item in enumerate(catalog) if item[1] == current_identity),
            None,
        )
        if current_position is None:
            return []
        return catalog[max(0, current_position - radius): current_position + radius + 1]

    def context_images(self, index: int, radius: int = 2) -> list[dict[str, Any]]:
        """Return nearby detected and undetected images without changing the review row."""
        current_filename = _text(
            self.sheet.cell(self.rows[index], self.columns.filename).value
        )
        current_identity = Path(current_filename).stem
        entries = self._context_entries(index, radius)
        return [
            {
                "contextPosition": position,
                "frame": sort_key[1],
                "capturedAt": sort_key[0].strftime("%Y-%m-%d %H:%M"),
                "filename": path.name,
                "imagePath": str(path),
                "imageExists": path.is_file(),
                "isCurrent": identity == current_identity,
                "detected": detected,
            }
            for position, (sort_key, identity, path, detected) in enumerate(entries)
        ]

    def context_image_path(self, index: int, context_position: int) -> Path:
        entries = self._context_entries(index)
        if context_position < 0 or context_position >= len(entries):
            raise IndexError("参考画像が範囲外です。")
        return entries[context_position][2]

    def _resolve_row_images(self, excel_row: int, include_candidates: bool = True) -> dict[str, Any]:
        path_error = None
        inf_image_path = None
        org_image_path = None
        try:
            image_path = self.image_path_for_row(excel_row)
            inf_image_path = self.image_path_for_row(excel_row, variant="inf")
            org_image_path = self.image_path_for_row(excel_row, variant="org")
            if not image_path.is_file():
                if include_candidates:
                    candidates = self.image_candidates_for_row(excel_row)
                    path_error = "画像が見つかりません。確認先: " + " / ".join(map(str, candidates))
                else:
                    path_error = "画像が見つかりません"
        except WorkbookFormatError as exc:
            image_path = None
            path_error = str(exc)

        inf_exists = bool(inf_image_path and inf_image_path.is_file())
        org_exists = bool(org_image_path and org_image_path.is_file())
        return {
            "imageExists": bool(image_path and image_path.is_file()),
            "imagePath": str(image_path) if image_path else "",
            "infImageExists": inf_exists,
            "orgImageExists": org_exists,
            "orgImagePath": str(org_image_path) if org_exists else "",
            "pathError": path_error,
        }

    def row_status(self, index: int) -> str:
        excel_row = self.rows[index]
        return get_status(
            self.sheet.cell(excel_row, self.columns.manual_animal).value,
            self.sheet.cell(excel_row, self.columns.manual_count).value,
        )

    def row_data(self, index: int) -> dict[str, Any]:
        excel_row = self.rows[index]
        predicted_animal = _text(self.sheet.cell(excel_row, self.columns.predicted_animal).value)
        predicted_count = self.sheet.cell(excel_row, self.columns.predicted_count).value
        manual_animal = _text(self.sheet.cell(excel_row, self.columns.manual_animal).value)
        manual_count = self.sheet.cell(excel_row, self.columns.manual_count).value
        image_info = self._resolve_row_images(excel_row, include_candidates=True)
        status = get_status(manual_animal, manual_count)
        ui_selected_animal = predicted_animal if status == "hold" else (manual_animal or predicted_animal)
        displayed_count = "" if ui_selected_animal in ("いない", "保留") else (
            manual_count if manual_count not in (None, "") else predicted_count
        )
        targets = self.review_target_indices()
        try:
            review_position: int | None = targets.index(index) + 1
        except ValueError:
            review_position = None
        return {
            "index": index,
            "excelRow": excel_row,
            "prevIndex": self.adjacent_review_index(index, -1),
            "nextIndex": self.adjacent_review_index(index, 1),
            "reviewPosition": review_position,
            "filename": _text(self.sheet.cell(excel_row, self.columns.filename).value),
            "predictedAnimal": predicted_animal,
            "predictedCount": predicted_count,
            "device": _text(self.sheet.cell(excel_row, self.columns.device).value),
            "selectedAnimal": ui_selected_animal,
            "manualCount": displayed_count,
            "status": status,
            **image_info,
            "contextImages": self.context_images(index),
        }

    def is_review_target_row(self, index: int) -> bool:
        excel_row = self.rows[index]
        return is_review_target(self.sheet.cell(excel_row, self.columns.predicted_animal).value)

    def review_target_indices(self) -> list[int]:
        return [index for index in range(len(self.rows)) if self.is_review_target_row(index)]

    def review_target_count(self) -> int:
        return len(self.review_target_indices())

    def first_review_index(self) -> int | None:
        targets = self.review_target_indices()
        return targets[0] if targets else None

    def adjacent_review_index(self, current_index: int, step: int) -> int | None:
        if step == 0:
            if 0 <= current_index < len(self.rows) and self.is_review_target_row(current_index):
                return current_index
            return None
        indices = range(current_index + 1, len(self.rows)) if step > 0 else range(current_index - 1, -1, -1)
        for index in indices:
            if self.is_review_target_row(index):
                return index
        return None

    def completed_count(self) -> int:
        return sum(
            1 for index in self.review_target_indices()
            if get_status(
                self.sheet.cell(self.rows[index], self.columns.manual_animal).value,
                self.sheet.cell(self.rows[index], self.columns.manual_count).value,
            ) == "reviewed"
        )

    def next_with_status(self, current_index: int, target_statuses: list[str]) -> int | None:
        total = len(self.rows)
        for offset in range(1, total + 1):
            index = (current_index + offset) % total
            if not self.is_review_target_row(index):
                continue
            row = self.rows[index]
            status = get_status(
                self.sheet.cell(row, self.columns.manual_animal).value,
                self.sheet.cell(row, self.columns.manual_count).value,
            )
            if status in target_statuses:
                return index
        return None

    def rows_by_animal(self) -> dict[str, list[int]]:
        """Group review-target row indices by predicted animal name."""
        groups: dict[str, list[int]] = {}
        for index in self.review_target_indices():
            excel_row = self.rows[index]
            animal = _text(self.sheet.cell(excel_row, self.columns.predicted_animal).value)
            if animal not in groups:
                groups[animal] = []
            groups[animal].append(index)
        return groups

    def grid_row_data(self, index: int) -> dict[str, Any]:
        """Return minimal row data for grid display (no context images)."""
        excel_row = self.rows[index]
        predicted_animal = _text(self.sheet.cell(excel_row, self.columns.predicted_animal).value)
        predicted_count = self.sheet.cell(excel_row, self.columns.predicted_count).value
        manual_animal = _text(self.sheet.cell(excel_row, self.columns.manual_animal).value)
        manual_count = self.sheet.cell(excel_row, self.columns.manual_count).value
        image_info = self._resolve_row_images(excel_row, include_candidates=False)
        status = get_status(manual_animal, manual_count)
        return {
            "index": index,
            "filename": _text(self.sheet.cell(excel_row, self.columns.filename).value),
            "predictedAnimal": predicted_animal,
            "predictedCount": predicted_count,
            "status": status,
            **image_info,
        }

    def confirm_prediction(self, index: int) -> None:
        """Save the AI prediction as the manual review result (prediction is correct)."""
        if index < 0 or index >= len(self.rows):
            raise IndexError("対象行が範囲外です。")
        row = self.rows[index]
        predicted_animal = _text(self.sheet.cell(row, self.columns.predicted_animal).value)
        predicted_count = self.sheet.cell(row, self.columns.predicted_count).value
        if predicted_animal == "いない":
            self.sheet.cell(row, self.columns.manual_animal).value = "いない"
            self.sheet.cell(row, self.columns.manual_count).value = None
        else:
            # When manual matches predicted, manual_animal stays None
            self.sheet.cell(row, self.columns.manual_animal).value = None
            try:
                self.sheet.cell(row, self.columns.manual_count).value = int(predicted_count)
            except (TypeError, ValueError):
                self.sheet.cell(row, self.columns.manual_count).value = predicted_count

    def confirm_predictions_bulk(self, indices: list[int]) -> int:
        """Confirm multiple predictions at once, saving atomically. Returns count confirmed."""
        previous_values: list[tuple[int, Any, Any]] = []
        for index in indices:
            if index < 0 or index >= len(self.rows):
                continue
            row = self.rows[index]
            animal_cell = self.sheet.cell(row, self.columns.manual_animal)
            count_cell = self.sheet.cell(row, self.columns.manual_count)
            previous_values.append((row, animal_cell.value, count_cell.value))
            self.confirm_prediction(index)
        try:
            self._save_atomic()
        except Exception:
            for row, old_animal, old_count in previous_values:
                self.sheet.cell(row, self.columns.manual_animal).value = old_animal
                self.sheet.cell(row, self.columns.manual_count).value = old_count
            raise
        return len(previous_values)

    def save_review_bulk(self, indices: list[int], selected_animal: str, count: Any) -> int:
        """Override multiple predictions at once with the specified animal and count."""
        previous_values: list[tuple[int, Any, Any]] = []
        for index in indices:
            if index < 0 or index >= len(self.rows):
                continue
            row = self.rows[index]
            predicted = _text(self.sheet.cell(row, self.columns.predicted_animal).value)
            manual_animal, manual_count = normalized_manual_values(predicted, selected_animal, count)
            
            animal_cell = self.sheet.cell(row, self.columns.manual_animal)
            count_cell = self.sheet.cell(row, self.columns.manual_count)
            previous_values.append((row, animal_cell.value, count_cell.value))
            
            animal_cell.value = manual_animal
            count_cell.value = manual_count

        try:
            self._save_atomic()
        except Exception:
            for row, old_animal, old_count in previous_values:
                self.sheet.cell(row, self.columns.manual_animal).value = old_animal
                self.sheet.cell(row, self.columns.manual_count).value = old_count
            raise
        return len(previous_values)

    def save_review(self, index: int, selected_animal: str, count: Any) -> dict[str, Any]:
        if index < 0 or index >= len(self.rows):
            raise IndexError("対象行が範囲外です。")
        row = self.rows[index]
        predicted = _text(self.sheet.cell(row, self.columns.predicted_animal).value)
        manual_animal, manual_count = normalized_manual_values(predicted, selected_animal, count)

        animal_cell = self.sheet.cell(row, self.columns.manual_animal)
        count_cell = self.sheet.cell(row, self.columns.manual_count)
        previous = (animal_cell.value, count_cell.value)
        animal_cell.value = manual_animal
        count_cell.value = manual_count
        try:
            self._save_atomic()
        except Exception:
            animal_cell.value, count_cell.value = previous
            raise
        return self.row_data(index)

    def summary_workbook_path(self) -> Path | None:
        stem = re.sub(r"_all$", "", self.path.stem, flags=re.I)
        if stem == self.path.stem:
            return None
        return self.path.with_name(f"{stem}{self.path.suffix}")

    def aggregate_counts(self) -> dict[str, dict[str, int]]:
        totals: dict[str, dict[str, int]] = {"device": {}, "server": {}}
        for row in self.rows:
            predicted_animal = _text(self.sheet.cell(row, self.columns.predicted_animal).value)
            manual_animal = _text(self.sheet.cell(row, self.columns.manual_animal).value)
            final_animal = manual_animal or predicted_animal

            if final_animal in ("", "いない", "保留"):
                continue
            if _safe_animal_code(predicted_animal) == "man" or _safe_animal_code(final_animal) == "man":
                continue

            if final_animal in ("?", "？"):
                key = "?"
            else:
                code = _safe_animal_code(final_animal)
                if not code:
                    continue
                key = code

            manual_count = self.sheet.cell(row, self.columns.manual_count).value
            predicted_count = self.sheet.cell(row, self.columns.predicted_count).value
            raw_count = manual_count if manual_count not in (None, "") else predicted_count
            if raw_count in (None, ""):
                count_val = 0
            elif isinstance(raw_count, (int, float)) and not isinstance(raw_count, bool):
                count_val = int(raw_count)
            else:
                count_val = int(str(raw_count).strip())

            device_key = device_folder(self.sheet.cell(row, self.columns.device).value)
            totals[device_key][key] = totals[device_key].get(key, 0) + count_val
        return totals

    def finalize_summaries(self) -> dict[str, Any]:
        counts = self.aggregate_counts()

        all_device_row = _find_table_label_row(self.sheet, LABEL_DEVICE_DETECTION)
        all_server_row = _find_table_label_row(self.sheet, LABEL_SERVER_DETECTION)
        if all_device_row is None or all_server_row is None:
            raise WorkbookFormatError(
                f"{self.path.name} に「{LABEL_DEVICE_DETECTION}」または「{LABEL_SERVER_DETECTION}」の集計表が見つかりません。"
            )

        summary_path = self.summary_workbook_path()
        summary_wb = None
        summary_sheet = None
        summary_device_row = None
        try:
            if summary_path is not None and summary_path.is_file():
                summary_wb = load_workbook(
                    summary_path,
                    keep_vba=summary_path.suffix.lower() == ".xlsm",
                    data_only=False,
                )
                summary_sheet = (
                    summary_wb[self.sheet.title]
                    if self.sheet.title in summary_wb.sheetnames
                    else summary_wb.active
                )
                summary_device_row = _find_table_label_row(summary_sheet, LABEL_DEVICE_DETECTION)
                if summary_device_row is None:
                    raise WorkbookFormatError(
                        f"{summary_path.name} に「{LABEL_DEVICE_DETECTION}」の集計表が見つかりません。"
                    )

            # Snapshot _all.xlsx value rows for rollback on save error
            snapshot: list[tuple[int, int, Any]] = []
            for label_row in (all_device_row, all_server_row):
                val_row = label_row + 2
                for col, _ in _table_headers(self.sheet, label_row + 1):
                    snapshot.append((val_row, col, self.sheet.cell(val_row, col).value))

            written_files: list[str] = []
            backups: list[str] = []
            written_tables: dict[str, dict[str, dict[str, int | None]]] = {}

            try:
                all_device_written = _write_summary_table(
                    self.sheet, all_device_row, counts["device"], mode="all"
                )
                all_server_written = _write_summary_table(
                    self.sheet, all_server_row, counts["server"], mode="all"
                )
                all_backup = _create_timestamped_backup(self.path)
                if self.backup_path is None:
                    self.backup_path = all_backup
                _write_workbook_atomic(self.workbook, self.path)
            except Exception:
                for r, c, old_val in snapshot:
                    self.sheet.cell(r, c).value = old_val
                raise

            written_files.append(self.path.name)
            backups.append(str(all_backup))
            written_tables[self.path.name] = {
                "device": all_device_written,
                "server": all_server_written,
            }

            if summary_wb is not None and summary_sheet is not None and summary_path is not None and summary_device_row is not None:
                try:
                    summary_device_written = _write_summary_table(
                        summary_sheet, summary_device_row, counts["device"], mode="summary"
                    )
                    summary_server_row = _ensure_server_table_in_summary_sheet(
                        summary_sheet, summary_device_row
                    )
                    summary_server_written = _write_summary_table(
                        summary_sheet, summary_server_row, counts["server"], mode="summary"
                    )
                    summary_backup = _create_timestamped_backup(summary_path)
                    _write_workbook_atomic(summary_wb, summary_path)
                except Exception:
                    # 集計ファイルだけ書けなかったとき（Excel で開いている等）、_all.xlsx も元に戻して片方だけ確定済みの状態を残さない
                    for r, c, old_val in snapshot:
                        self.sheet.cell(r, c).value = old_val
                    shutil.copy2(all_backup, self.path)
                    raise
                written_files.append(summary_path.name)
                backups.append(str(summary_backup))
                written_tables[summary_path.name] = {
                    "device": summary_device_written,
                    "server": summary_server_written,
                }

            return {
                "writtenFiles": written_files,
                "backups": backups,
                "counts": counts,
                "tables": written_tables,
            }
        finally:
            if summary_wb is not None:
                summary_wb.close()

    def _save_atomic(self) -> None:
        if self.backup_path is None:
            self.backup_path = _create_timestamped_backup(self.path)
        _write_workbook_atomic(self.workbook, self.path)
