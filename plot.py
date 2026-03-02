#!/usr/bin/env python3
from __future__ import annotations

import json
import re
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import ZipFile

BASE_DIR = Path(__file__).resolve().parent.parent
XLSX_PATH = BASE_DIR / "image_distances.xlsx"
OUTPUT_HTML = BASE_DIR / "path_map.html"


def col_letters(cell_ref: str) -> str:
    match = re.match(r"([A-Z]+)", cell_ref)
    if not match:
        raise ValueError(f"Invalid cell reference: {cell_ref}")
    return match.group(1)


def read_xlsx_rows(xlsx_path: Path) -> list[dict[str, str]]:
    ns = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with ZipFile(xlsx_path, "r") as zf:
        sheet_xml = zf.read("xl/worksheets/sheet1.xml")

    root = ET.fromstring(sheet_xml)
    data_rows = root.findall(".//x:sheetData/x:row", ns)
    if not data_rows:
        return []

    header_map: dict[str, str] = {}
    records: list[dict[str, str]] = []

    for row_idx, row in enumerate(data_rows):
        row_cells: dict[str, str] = {}
        for cell in row.findall("x:c", ns):
            ref = cell.attrib.get("r", "")
            col = col_letters(ref)
            value = ""
            inline = cell.find("x:is/x:t", ns)
            number = cell.find("x:v", ns)
            if inline is not None and inline.text is not None:
                value = inline.text
            elif number is not None and number.text is not None:
                value = number.text
            row_cells[col] = value

        if row_idx == 0:
            header_map = row_cells
            continue

        record: dict[str, str] = {}
        for col, header in header_map.items():
            if header:
                record[header.strip()] = row_cells.get(col, "").strip()
        if record:
            records.append(record)
    return records


def normalize_key(name: str) -> str:
    return "".join(ch for ch in name.lower() if ch.isalnum())


def find_column(columns: list[str], candidates: list[str]) -> str:
    normalized = {normalize_key(c): c for c in columns}
    for candidate in candidates:
        key = normalize_key(candidate)
        if key in normalized:
            return normalized[key]
    raise KeyError(f"Could not find any of columns: {candidates}")


def generate_map_html(points: list[dict[str, object]]) -> str:
    center_lat = points[0]["lat"]
    center_lon = points[0]["lon"]
    points_json = json.dumps(points)
    return f"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Image GPS Path</title>
  <link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css" />
  <style>
    html, body {{
      margin: 0;
      height: 100%;
      font-family: Arial, sans-serif;
    }}
    #map {{
      height: 100%;
      width: 100%;
    }}
    .map-info {{
      background: rgba(255, 255, 255, 0.95);
      padding: 10px 12px;
      border-radius: 8px;
      box-shadow: 0 2px 8px rgba(0, 0, 0, 0.2);
      font-size: 13px;
      line-height: 1.4;
      max-width: 320px;
    }}
    .point-label {{
      background: #ffffff;
      border: 1px solid #333;
      border-radius: 4px;
      padding: 2px 6px;
      font-size: 11px;
      font-weight: 700;
      color: #111;
    }}
  </style>
</head>
<body>
  <div id="map"></div>
  <script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>
  <script>
    const points = {points_json};
    const startPoint = points[0];
    const endPoint = points[points.length - 1];
    const map = L.map('map').setView([{center_lat}, {center_lon}], 18);

    L.tileLayer('https://{{s}}.tile.openstreetmap.org/{{z}}/{{x}}/{{y}}.png', {{
      maxZoom: 22,
      attribution: '&copy; OpenStreetMap contributors'
    }}).addTo(map);

    const latlngs = points.map(p => [p.lat, p.lon]);
    const path = L.polyline(latlngs, {{ color: '#0066cc', weight: 3 }}).addTo(map);
    map.fitBounds(path.getBounds(), {{ padding: [20, 20] }});

    points.forEach((p, idx) => {{
      const marker = L.circleMarker([p.lat, p.lon], {{
        radius: 4,
        color: '#1f77b4',
        fillOpacity: 0.9
      }}).addTo(map);
      marker.bindPopup(
        `<b>${{p.image_name}}</b><br>Lat: ${{p.lat}}<br>Long: ${{p.lon}}<br>Cum distance: ${{p.cum_distance}} m`
      );
    }});

    const startMarker = L.circleMarker([startPoint.lat, startPoint.lon], {{
      radius: 8,
      color: '#d73a49',
      fillColor: '#d73a49',
      fillOpacity: 1
    }}).addTo(map);
    startMarker.bindTooltip('START', {{
      permanent: true,
      direction: 'top',
      offset: [0, -10],
      className: 'point-label'
    }});
    startMarker.bindPopup(
      `<b>START</b><br><b>${{startPoint.image_name}}</b><br>Lat: ${{startPoint.lat}}<br>Long: ${{startPoint.lon}}`
    );

    if (points.length > 1) {{
      const endMarker = L.circleMarker([endPoint.lat, endPoint.lon], {{
        radius: 8,
        color: '#2ca02c',
        fillColor: '#2ca02c',
        fillOpacity: 1
      }}).addTo(map);
      endMarker.bindTooltip('END', {{
        permanent: true,
        direction: 'top',
        offset: [0, -10],
        className: 'point-label'
      }});
      endMarker.bindPopup(
        `<b>END</b><br><b>${{endPoint.image_name}}</b><br>Lat: ${{endPoint.lat}}<br>Long: ${{endPoint.lon}}<br>Total distance: ${{endPoint.cum_distance}} m`
      );
    }}

    const info = L.control({{ position: 'topright' }});
    info.onAdd = function() {{
      const div = L.DomUtil.create('div', 'map-info');
      div.innerHTML = `
        <div><b>Start:</b> ${{startPoint.image_name}}</div>
        <div>Lat: ${{startPoint.lat}}, Long: ${{startPoint.lon}}</div>
        <hr style="margin:8px 0;border:none;border-top:1px solid #ddd;">
        <div><b>End:</b> ${{endPoint.image_name}}</div>
        <div>Lat: ${{endPoint.lat}}, Long: ${{endPoint.lon}}</div>
      `;
      return div;
    }};
    info.addTo(map);
  </script>
</body>
</html>
"""


def main() -> None:
    rows = read_xlsx_rows(XLSX_PATH)
    if not rows:
        raise ValueError(f"No rows found in {XLSX_PATH}")

    columns = list(rows[0].keys())
    image_col = find_column(columns, ["Image_name", "Image", "ImageName"])
    lat_col = find_column(columns, ["Lat", "Latitude"])
    lon_col = find_column(columns, ["Long", "Longitude", "Lon"])
    dist_col = find_column(columns, ["Cum_distance", "Cumulative Distance"])

    points: list[dict[str, object]] = []
    for row in rows:
        points.append(
            {
                "image_name": row[image_col],
                "lat": float(row[lat_col]),
                "lon": float(row[lon_col]),
                "cum_distance": float(row[dist_col]),
            }
        )

    OUTPUT_HTML.write_text(generate_map_html(points), encoding="utf-8")
    print(f"Wrote map with {len(points)} points to {OUTPUT_HTML}")


if __name__ == "__main__":
    main()
