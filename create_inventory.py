from pathlib import Path
from urllib.parse import quote_plus

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


OUT = Path("lamp_bulbs_inventory.xlsx")

items = [
    (5, "F32T8 / TL935", "Deluxe, white; neutral", "Image 1"),
    (11, "F28T5 / 841", "", "Image 1"),
    (37, "25 W / 3500K", "F025 / F835 / eco", "Image 1"),
    (49, "F25T8 / TL835", "", "Image 1"),
    (113, "F36T12 / CW / R135 / ALTO", "", "Image 1"),
    (25, "T8-101958", "Model T804505E / unclear", "Image 1"),

    (8, "LL-UVP 40", "", "Image 2"),
    (2, "F85T8 / CW", "", "Image 2"),
    (2, "F18T5 / CW / 24", "", "Image 2"),
    (9, "F13T8 / CW", "", "Image 2"),
    (5, "F15T8 / CW", "Crossed out in source", "Image 2"),
    (11, "G 1078 UVC", "", "Image 2"),
    (25, "F15T8 / CW", "", "Image 2"),
    (12, "PL-L 24 W / 180", "2G11 / 4-pin", "Image 2"),
    (6, "PL-L 36 W", "", "Image 2"),
    (11, "PL-L 40 W / G35", "4-pin", "Image 2"),
    (6, "CF36DF / 830", "", "Image 2"),
    (22, "SYLVANIA 26 W", "2-pin", "Image 2"),
    (12, "Philips 13 W", "2-pin / 827 / 26 / A", "Image 2"),
    (8, "SYLVANIA 26 W", "2-pin / D26W / 835 / ECO", "Image 2"),
    (14, "SYLVANIA 13 W", "2-pin / D13W / 835", "Image 2"),
    (25, "Philips 26 W", "4-pin / PL-C", "Image 2"),
    (10, "Philips 13 W", "2-pin / Alto", "Image 2"),
    (17, "SYLVANIA 13 W", "4-pin / O / unclear", "Image 2"),
    (22, "SYLVANIA 18 W", "2-pin / 835", "Image 2"),
    (12, "Philips 13 W", "827 / 26 / Alto", "Image 2"),
    (9, "Philips PL-C 26 W", "2-pin", "Image 2"),
    (12, "Philips PL-C 13 W", "4-pin", "Image 2"),
    (7, "SYLVANIA 18 W", "4-pin / 835", "Image 2"),

    (29, "SYLVANIA 26 W", "4-pin", "Image 3"),
    (19, "SYLVANIA 32 W", "4-pin", "Image 3"),
    (1, "SYLVANIA 26 W", "4-pin", "Image 3"),
    (2, "SYLVANIA 7 W", "2-pin", "Image 3"),
    (1, "Sunlite 8 W", "4-pin", "Image 3"),
    (21, "SYLVANIA 26 W", "4-pin", "Image 3"),
    (6, "SATCO 9 W", "4-pin / LED", "Image 3"),
    (8, "Philips 32 W", "4-pin / 841 / A / Alto", "Image 3"),
    (4, "ProLume 22 W", "2-pin / 0 unclear", "Image 3"),
    (10, "Philips 13 W", "2-pin / 827 / 26 / Alto", "Image 3"),
    (7, "Philips 32 W", "4-pin / 835 / A / Alto", "Image 3"),
    (25, "Philips 15 W", "Candelabra / 120 V / A / OL150", "Image 3"),
    (16, "SATCO S3274", "25 W / clear / flat / 120 V; S3274/S33274 unclear", "Image 3"),
    (24, "Sunlite 25 W", "ETC / E26 / clear / 120 V", "Image 3"),
    (30, "4 W LED", "Dimmable / candelabra / filament; 71L? unclear", "Image 3"),
    (20, "Sunlite 15 W", "Caning filament / 32? PC; 15 W", "Image 3"),
    (4, "SATCO S3155", "60 W / A19 / 127 V? / E26", "Image 3"),
    (5, "Camino 00G15", "Globe / G16.5 / 25 W? unclear", "Image 3"),
    (12, "Sunlite 5 L/M14", "T10 / 2700 K / 667T? unclear", "Image 3"),
    (18, "Sunlite CF2 / LED", "550 W? / E26? unclear", "Image 3"),
    (9, "Energy Wiser Decolamps", "220 lumens / 25 W / 120 V", "Image 3"),
    (11, "SATCO S3323", "T10 / 25 W / clear / 120 V", "Image 3"),
    (46, "SATCO S3281", "Decorative torpedo / 15 W", "Image 3"),
    (36, "DLT LED 25 W", "Candle / 5000 K / 120 V / dimmable", "Image 3"),
    (5, "Feit Electric 60 W", "Chandelier / E12? unclear", "Image 3"),
    (2, "Westinghouse 15 W", "B9 / 60 W replacement / clear?", "Image 3"),
    (1, "Sunlite filament style", "LED / chandelier / 5.5 W / warm white", "Image 3"),
    (1, "Bulbrite 25 W", "Satin", "Image 3"),

    (9, "TCP LED 5 W", "60 W-equivalent / 9 row? unclear", "Image 4"),
    (147, "Feit Electric", "BPC / 5000 K / E12 / 147? unclear", "Image 4"),
    (8, "Enhance / vivid natural light", "60 W / 55 W / 15 W / E?", "Image 4"),
    (3, "SYLVANIA 21 W", "", "Image 4"),
    (6, "SYLVANIA 15 W", "4-pin / F18T8 / CW", "Image 4"),
    (20, "GE Lighting 4A", "GE P1375C&G / 13 W", "Image 4"),
]


def search_url(text):
    return "https://www.google.com/search?q=" + quote_plus(text)


def brand_url(text):
    low = text.lower()
    if "philips" in low:
        return "https://www.usa.lighting.philips.com/search?q=" + quote_plus(text)
    if "sylvania" in low:
        return "https://www.usa.sylvania.com/en-us/search/Pages/results.aspx?k=" + quote_plus(text)
    if "satco" in low:
        return "https://satco.com/search?q=" + quote_plus(text)
    if "sunlite" in low:
        return "https://www.sunlite.com/search?q=" + quote_plus(text)
    if "ge " in low or low.startswith("ge"):
        return "https://gelighting.com/search-results"
    if "feit" in low:
        return "https://www.feit.com/search-results/?keyword=" + quote_plus(text)
    return search_url(text)


wb = Workbook()
ws = wb.active
ws.title = "Inventory"
headers = ["Quantity", "Product / Part", "Details / Wattage / Type", "Source Image", "Notes", "Search Link"]
ws.append(headers)

for qty, product, details, source in items:
    combined = " ".join(x for x in (product, details) if x)
    ws.append([qty, product, details, source, "", search_url(combined)])

for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
    for cell in row:
        cell.alignment = Alignment(vertical="top", wrap_text=True)

for cell in ws[1]:
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor="1F4E78")

ws.freeze_panes = "A2"
ws.auto_filter.ref = ws.dimensions
widths = [12, 30, 38, 14, 24, 70]
for i, width in enumerate(widths, 1):
    ws.column_dimensions[get_column_letter(i)].width = width

for row in range(2, ws.max_row + 1):
    ws.cell(row, 6).hyperlink = ws.cell(row, 6).value
    ws.cell(row, 6).style = "Hyperlink"

summary = wb.create_sheet("Summary")
summary.append(["Metric", "Value"])
summary.append(["Transcribed line items", len(items)])
summary.append(["Total listed quantity", sum(item[0] for item in items)])
summary.append(["Source images", "4 inventory sheets + 1 image with handwritten reference numbers"])
summary.append(["Link type", "Google search links based on the handwritten text"])
summary.append(["Confidence", "Unclear or crossed-out entries are marked in the Details / Notes columns"])
for cell in summary[1]:
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor="1F4E78")
summary.column_dimensions["A"].width = 28
summary.column_dimensions["B"].width = 75
summary.freeze_panes = "A2"

references = wb.create_sheet("Reference Numbers")
references.append(["Reference", "Value", "Source", "Interpretation"])
references.append(["Phone / account / inventory number", "5103639675773176", "Image 5", "Unclear in source"])
references.append(["Date", "01/28", "Image 5", "Unclear whether MM/YY or MM/DD"])
references.append(["Number", "482", "Image 5", "Unclear in source"])
for cell in references[1]:
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor="1F4E78")
for row in references.iter_rows():
    for cell in row:
        cell.alignment = Alignment(vertical="top", wrap_text=True)
references.column_dimensions["A"].width = 32
references.column_dimensions["B"].width = 28
references.column_dimensions["C"].width = 14
references.column_dimensions["D"].width = 45
references.freeze_panes = "A2"

wb.save(OUT)

check = load_workbook(OUT)
assert check["Inventory"].max_row == len(items) + 1
print(f"Created {OUT} with {len(items)} rows")
