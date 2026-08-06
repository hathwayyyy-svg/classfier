from __future__ import annotations

import re
from collections import defaultdict
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
from typing import Hashable, Iterable

from openpyxl import load_workbook


DEFAULT_SUFFIXES = ("Indirect Retailer", "BRA", "HSC", "CN")
LEGAL_SUFFIXES = ("股份有限公司", "有限责任公司", "有限公司")

# These fragments are common descriptions, not a distinctive channel identity.
GENERIC_TERMS = (
    "股份有限公司",
    "有限责任公司",
    "有限公司",
    "分公司",
    "营业部",
    "经营部",
    "体验店",
    "手机店",
    "门市部",
    "门市",
    "通讯器材",
    "通信设备",
    "通讯设备",
    "电子科技",
    "信息科技",
    "网络科技",
    "电子商务",
    "商贸",
    "贸易",
    "科技",
    "信息",
    "通讯",
    "通信",
    "电子",
    "设备",
    "数码",
    "电讯",
    "电器",
    "商业",
    "实业",
    "服务",
    "有限公",
    "有限",
    "公司",
    "股份",
    "分公",
    "营业",
)

GEO_TERMS = (
    "广东省",
    "广东",
    "广州市",
    "广州",
    "深圳市",
    "深圳",
    "东莞市",
    "东莞",
    "佛山市",
    "佛山",
    "惠州市",
    "惠州",
    "珠海市",
    "珠海",
    "中山市",
    "中山",
    "江门市",
    "江门",
    "肇庆市",
    "肇庆",
    "湛江市",
    "湛江",
    "茂名市",
    "茂名",
    "潮州市",
    "潮州",
    "汕头市",
    "汕头",
    "揭阳市",
    "揭阳",
    "韶关市",
    "韶关",
    "河源市",
    "河源",
    "清远市",
    "清远",
    "梅州市",
    "梅州",
    "云浮市",
    "云浮",
    "阳江市",
    "阳江",
)


@dataclass(frozen=True)
class ClassificationStats:
    rows: int
    non_empty_rows: int
    unique_names: int
    category_count: int
    merged_unique_names: int


def _clean_text(value: object) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", "", str(value).strip())


def normalize_channel_name(
    value: object,
    suffixes: Iterable[str] = DEFAULT_SUFFIXES,
) -> str:
    """Remove outlet-type suffixes and keep a stable legal-entity prefix."""
    name = _clean_text(value)
    if not name:
        return ""

    suffix_list = [re.escape(_clean_text(item)) for item in suffixes if _clean_text(item)]
    if suffix_list:
        name = re.sub(rf"_(?:{'|'.join(suffix_list)})$", "", name, flags=re.I)

    # Brackets at the end usually contain a mall/outlet label or registration note.
    name = re.sub(r"[（(][^（）()]*[）)]$", "", name).strip()

    legal_pattern = "|".join(re.escape(item) for item in LEGAL_SUFFIXES)
    legal_match = re.match(rf"^(.*?(?:{legal_pattern}))", name)
    if legal_match:
        return legal_match.group(1).strip()
    return name


def _meaningful_fragment(fragment: str) -> str:
    # Remove one or more leading administrative divisions such as
    # “潮州市潮安区” or “东莞市”.
    result = re.sub(
        r"^(?:(?:[\u4e00-\u9fff]{1,8}?)(?:省|市|自治州|地区|县|区|旗|镇|乡|街道))+",
        "",
        fragment,
    )
    for term in (*GENERIC_TERMS, *GEO_TERMS):
        result = result.replace(term, "")
    result = re.sub(r"[省市县区镇街道路号第\d一二三四五六七八九十百零]+", "", result)
    return result


def _best_common_fragment(left: str, right: str, min_chars: int) -> str:
    """Return the longest identity-bearing contiguous fragment."""
    previous = [0] * (len(right) + 1)
    candidates: set[str] = set()
    for left_index, left_char in enumerate(left, start=1):
        current = [0] * (len(right) + 1)
        for right_index, right_char in enumerate(right, start=1):
            if left_char != right_char:
                continue
            current[right_index] = previous[right_index - 1] + 1
            if current[right_index] >= min_chars:
                candidates.add(
                    left[left_index - current[right_index] : left_index]
                )
        previous = current

    meaningful = [
        fragment
        for fragment in candidates
        if len(_meaningful_fragment(fragment)) >= 2
    ]
    return max(meaningful, key=lambda item: (len(item), item), default="")


def _is_match(left: str, right: str, min_chars: int) -> tuple[bool, int]:
    if left == right:
        return True, len(left)

    fragment = _best_common_fragment(left, right, min_chars)
    if len(fragment) < min_chars:
        return False, 0

    shorter = min(len(left), len(right))
    coverage = len(fragment) / max(1, shorter)
    containment = left in right or right in left
    return (containment or coverage >= 0.40), len(fragment)


def _ngrams(text: str, size: int) -> set[str]:
    if len(text) <= size:
        return {text}
    return {text[index : index + size] for index in range(len(text) - size + 1)}


def build_category_map(
    values: Iterable[object],
    *,
    suffixes: Iterable[str] = DEFAULT_SUFFIXES,
    fuzzy_match: bool = True,
    min_chars: int = 4,
) -> dict[str, str]:
    """Map each cleaned raw value to a stable category label."""
    cleaned_values = {_clean_text(value) for value in values if _clean_text(value)}
    normalized_by_raw = {
        raw: normalize_channel_name(raw, suffixes=suffixes) for raw in cleaned_values
    }
    normalized_names = sorted(set(normalized_by_raw.values()), key=lambda item: (len(item), item))

    if not fuzzy_match or len(normalized_names) < 2:
        return {raw: normalized for raw, normalized in normalized_by_raw.items()}

    # Greedy representative matching avoids unstable transitive chains. Shorter
    # normalized names become readable canonical representatives.
    representatives: list[str] = []
    inverted_index: dict[str, set[int]] = defaultdict(set)
    category_by_normalized: dict[str, str] = {}

    for name in normalized_names:
        grams = _ngrams(name, min_chars)
        candidate_ids: set[int] = set()
        for gram in grams:
            candidate_ids.update(inverted_index.get(gram, set()))

        best: tuple[int, int] | None = None
        for candidate_id in candidate_ids:
            representative = representatives[candidate_id]
            matched, score = _is_match(name, representative, min_chars)
            if matched and (best is None or score > best[0]):
                best = (score, candidate_id)

        if best is None:
            candidate_id = len(representatives)
            representatives.append(name)
            category_by_normalized[name] = name
            for gram in grams:
                inverted_index[gram].add(candidate_id)
        else:
            category_by_normalized[name] = representatives[best[1]]

    return {
        raw: category_by_normalized[normalized]
        for raw, normalized in normalized_by_raw.items()
    }


def classify_values(
    values: list[object],
    *,
    suffixes: Iterable[str] = DEFAULT_SUFFIXES,
    fuzzy_match: bool = True,
    min_chars: int = 4,
) -> tuple[list[str], ClassificationStats]:
    category_map = build_category_map(
        values,
        suffixes=suffixes,
        fuzzy_match=fuzzy_match,
        min_chars=min_chars,
    )
    output: list[str] = []
    for value in values:
        raw = _clean_text(value)
        output.append(category_map.get(raw, ""))

    non_empty = [_clean_text(value) for value in values if _clean_text(value)]
    unique = set(non_empty)
    categories = {category_map[item] for item in unique}
    stats = ClassificationStats(
        rows=len(values),
        non_empty_rows=len(non_empty),
        unique_names=len(unique),
        category_count=len(categories),
        merged_unique_names=len(unique) - len(categories),
    )
    return output, stats


def workbook_metadata(file_bytes: bytes) -> dict[str, list[str]]:
    workbook = load_workbook(BytesIO(file_bytes), read_only=True, data_only=False)
    result: dict[str, list[str]] = {}
    for worksheet in workbook.worksheets:
        headers = [
            str(cell.value).strip() if cell.value is not None else f"未命名列 {cell.column}"
            for cell in worksheet[1]
        ]
        result[worksheet.title] = headers
    workbook.close()
    return result


def process_workbook(
    file_bytes: bytes,
    *,
    sheet_name: str,
    source_column_index: int,
    output_column_name: str,
    suffixes: Iterable[str] = DEFAULT_SUFFIXES,
    fuzzy_match: bool = True,
    min_chars: int = 4,
    keep_vba: bool = False,
) -> tuple[bytes, list[dict[str, object]], ClassificationStats]:
    workbook = load_workbook(
        BytesIO(file_bytes),
        data_only=False,
        keep_vba=keep_vba,
    )
    worksheet = workbook[sheet_name]
    values = [
        worksheet.cell(row=row, column=source_column_index).value
        for row in range(2, worksheet.max_row + 1)
    ]
    categories, stats = classify_values(
        values,
        suffixes=suffixes,
        fuzzy_match=fuzzy_match,
        min_chars=min_chars,
    )

    output_column_index = worksheet.max_column + 1
    worksheet.cell(row=1, column=output_column_index, value=output_column_name)
    for row, category in enumerate(categories, start=2):
        worksheet.cell(row=row, column=output_column_index, value=category)

    preview: list[dict[str, object]] = []
    source_header = worksheet.cell(row=1, column=source_column_index).value or "原渠道名称"
    for source, category in zip(values[:100], categories[:100]):
        preview.append({str(source_header): source, output_column_name: category})

    output = BytesIO()
    workbook.save(output)
    workbook.close()
    return output.getvalue(), preview, stats


def make_output_filename(input_name: str) -> str:
    path = Path(input_name)
    suffix = path.suffix.lower() if path.suffix.lower() in {".xlsx", ".xlsm"} else ".xlsx"
    return f"{path.stem}_已归类{suffix}"
