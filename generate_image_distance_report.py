#!/usr/bin/env python3
from __future__ import annotations

import math
from html import escape
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from PIL import Image


INPUT_DIR = Path("drive-download-20260302T063123Z-1-001")
ORIGIN_IMAGE = "DJI_0001.JPG"
OUTPUT_XLSX = Path("image_distances.xlsx")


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
    images = sorted(INPUT_DIR.glob("*.JPG"), key=image_sort_key)
    if not images:
        raise FileNotFoundError(f"No JPG files found in {INPUT_DIR}")

    names = [p.name for p in images]
    if ORIGIN_IMAGE not in names:
        raise FileNotFoundError(f"Origin image not found: {INPUT_DIR / ORIGIN_IMAGE}")

    start_idx = names.index(ORIGIN_IMAGE)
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

    write_xlsx(rows, OUTPUT_XLSX)
    print(f"Wrote {len(rows)} rows to {OUTPUT_XLSX}")


if __name__ == "__main__":
    main()
