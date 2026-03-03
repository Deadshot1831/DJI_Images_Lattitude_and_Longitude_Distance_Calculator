#!/usr/bin/env python3
from __future__ import annotations

import argparse
import math
from html import escape
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from PIL import Image


BASE_DIR = Path(__file__).resolve().parent.parent
DEFAULT_INPUT_DIR_NAME = "drive-download-20260303T071537Z-1-001"
DEFAULT_ORIGIN_IMAGE = "DJI_0001.JPG"
DEFAULT_OUTPUT_XLSX = BASE_DIR / "image_distances.xlsx"


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Generate image GPS + cumulative distance report in XLSX."
    )
    parser.add_argument(
        "--input-dir",
        default="",
        help=(
            "Folder containing JPG images with GPS metadata. "
            "Relative paths are resolved from the project root."
        ),
    )
    parser.add_argument(
        "--origin-image",
        default=DEFAULT_ORIGIN_IMAGE,
        help="Image name to use as origin/start point (default: DJI_0001.JPG).",
    )
    parser.add_argument(
        "--output",
        default=str(DEFAULT_OUTPUT_XLSX),
        help="Output XLSX file path (default: <project>/image_distances.xlsx).",
    )
    return parser.parse_args()


def resolve_input_dir(input_dir_arg: str) -> Path:
    if input_dir_arg:
        candidate = Path(input_dir_arg).expanduser()
        if not candidate.is_absolute():
            candidate = (BASE_DIR / candidate).resolve()
        return candidate

    preferred = BASE_DIR / DEFAULT_INPUT_DIR_NAME
    if preferred.is_dir():
        return preferred

    fallback_candidates = sorted(
        [
            p
            for p in BASE_DIR.glob("drive-download-*")
            if p.is_dir() and any(p.glob("*.JPG"))
        ]
    )
    if fallback_candidates:
        return fallback_candidates[-1]

    raise FileNotFoundError(
        f"No image folder found under {BASE_DIR} matching drive-download-* with JPG files."
    )


def resolve_output_path(output_arg: str) -> Path:
    output_path = Path(output_arg).expanduser()
    if not output_path.is_absolute():
        output_path = (BASE_DIR / output_path).resolve()
    return output_path


def image_sort_key(path: Path) -> tuple[int, str]:
    stem = path.stem
    digits = "".join(ch for ch in stem if ch.isdigit())
    return (int(digits) if digits else -1, path.name)


def dms_to_decimal(dms: tuple[float, float, float], ref: str) -> float:
    degrees, minutes, seconds = (float(v) for v in dms)
    decimal = degrees + minutes / 60.0 + seconds / 3600.0
    if ref in {"S", "W"}:
        decimal *= -1
    return decimal


def read_lat_lon(image_path: Path) -> tuple[float, float]:
    with Image.open(image_path) as img:
        exif = img.getexif()
        if 34853 not in exif:
            raise ValueError(f"GPS metadata missing in {image_path.name}")
        gps_ifd = exif.get_ifd(34853)

    lat_ref = gps_ifd.get(1)
    lat_dms = gps_ifd.get(2)
    lon_ref = gps_ifd.get(3)
    lon_dms = gps_ifd.get(4)
    if not all([lat_ref, lat_dms, lon_ref, lon_dms]):
        raise ValueError(f"Incomplete GPS metadata in {image_path.name}")

    lat = dms_to_decimal(lat_dms, str(lat_ref))
    lon = dms_to_decimal(lon_dms, str(lon_ref))
    return lat, lon


def haversine_meters(
    lat1: float, lon1: float, lat2: float, lon2: float
) -> float:
    radius_m = 6_371_000.0
    phi1, phi2 = math.radians(lat1), math.radians(lat2)
    d_phi = math.radians(lat2 - lat1)
    d_lambda = math.radians(lon2 - lon1)

    a = (
        math.sin(d_phi / 2) ** 2
        + math.cos(phi1) * math.cos(phi2) * math.sin(d_lambda / 2) ** 2
    )
    c = 2 * math.atan2(math.sqrt(a), math.sqrt(1 - a))
    return radius_m * c


def write_xlsx(rows: list[tuple[str, float, float, float]], output_path: Path) -> None:
    headers = ["Image_name", "Lat", "Long", "Cum_distance"]
    sheet_rows: list[str] = []

    header_cells = []
    for col, header in zip(("A", "B", "C", "D"), headers):
        header_cells.append(
            f'<c r="{col}1" t="inlineStr"><is><t>{escape(header)}</t></is></c>'
        )
    sheet_rows.append(f'<row r="1">{"".join(header_cells)}</row>')

    for row_idx, (name, lat, lon, cum_distance) in enumerate(rows, start=2):
        row_xml = [
            f'<c r="A{row_idx}" t="inlineStr"><is><t>{escape(name)}</t></is></c>',
            f'<c r="B{row_idx}" t="n"><v>{lat:.8f}</v></c>',
            f'<c r="C{row_idx}" t="n"><v>{lon:.8f}</v></c>',
            f'<c r="D{row_idx}" t="n"><v>{cum_distance:.3f}</v></c>',
        ]
        sheet_rows.append(f'<row r="{row_idx}">{"".join(row_xml)}</row>')

    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f"<sheetData>{''.join(sheet_rows)}</sheetData>"
        "</worksheet>"
    )

    content_types_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>
"""

    rels_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
"""

    workbook_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Distances" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>
"""

    workbook_rels_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>
"""

    styles_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1">
    <font><sz val="11"/><name val="Calibri"/><family val="2"/></font>
  </fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
  </fills>
  <borders count="1">
    <border><left/><right/><top/><bottom/><diagonal/></border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
</styleSheet>
"""

    output_path.parent.mkdir(parents=True, exist_ok=True)
    with ZipFile(output_path, "w", compression=ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml)
        zf.writestr("_rels/.rels", rels_xml)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)
        zf.writestr("xl/styles.xml", styles_xml)


def main() -> None:
    args = parse_args()
    input_dir = resolve_input_dir(args.input_dir)
    output_xlsx = resolve_output_path(args.output)
    origin_image = args.origin_image

    images = sorted(input_dir.glob("*.JPG"), key=image_sort_key)
    if not images:
        raise FileNotFoundError(f"No JPG files found in {input_dir}")

    names = [p.name for p in images]
    if origin_image not in names:
        raise FileNotFoundError(f"Origin image not found: {input_dir / origin_image}")

    start_idx = names.index(origin_image)
    images = images[start_idx:]

    rows: list[tuple[str, float, float, float]] = []
    cumulative_distance = 0.0
    prev_lat_lon: tuple[float, float] | None = None

    for image_path in images:
        lat, lon = read_lat_lon(image_path)
        if prev_lat_lon is not None:
            cumulative_distance += haversine_meters(
                prev_lat_lon[0], prev_lat_lon[1], lat, lon
            )
        rows.append((image_path.name, lat, lon, cumulative_distance))
        prev_lat_lon = (lat, lon)

    write_xlsx(rows, output_xlsx)
    print(f"Wrote {len(rows)} rows to {output_xlsx}")


if __name__ == "__main__":
    main()
