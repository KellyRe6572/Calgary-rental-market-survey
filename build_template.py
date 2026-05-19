"""Build the Calgary Rental Market Survey Excel template."""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
SECTION_FILL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
NOTE_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
SECTION_FONT = Font(name="Calibri", size=11, bold=True, color="1F4E78")
TITLE_FONT = Font(name="Calibri", size=16, bold=True, color="1F4E78")
THIN = Side(border_style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def style_header_row(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER


def autosize(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def add_table(ws, name, ref):
    tbl = Table(displayName=name, ref=ref)
    tbl.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(tbl)


wb = Workbook()

# ---------------- README ----------------
ws = wb.active
ws.title = "README"
ws["A1"] = "Calgary Rental Market Survey"
ws["A1"].font = TITLE_FONT
ws.merge_cells("A1:F1")

readme_lines = [
    "",
    "Purpose:",
    "Track real-time market data for your Calgary rental properties and direct competitors.",
    "Compare asking rents, unit mix, amenities, concessions, and neighborhood retail/restaurants/services.",
    "",
    "How to use:",
    "1. My Properties — list each of your buildings/houses and their unit-level asking rents.",
    "2. Comp Properties — list each competitor property you want to survey.",
    "3. Comp Unit Pricing — log unit-level asking rent for each comp; one row per unit type per survey date.",
    "4. Amenities Comparison — side-by-side amenity checklist (yours vs comps).",
    "5. Concessions Log — track current promos (free month, parking included, etc.) per property over time.",
    "6. Neighborhood Profile — retail, restaurants, services, transit notes for each area.",
    "7. Rent Comparison Summary — pivot-style summary; fill in or use Excel formulas to compare $/sqft, gaps to market.",
    "8. Survey Sources — websites, contacts, dates surveyed for audit trail.",
    "",
    "Conventions:",
    "- Use CAD for all rents.",
    "- Dates: YYYY-MM-DD.",
    "- Survey Date = the day you collected the data point (not the listing date).",
    "- Leave cells blank when unknown; do not guess.",
    "",
    "Tip:",
    "Each data sheet is an Excel Table — you can sort/filter from the header row and add rows by tabbing past the last row.",
]
for i, line in enumerate(readme_lines, start=2):
    ws.cell(row=i, column=1, value=line)
    if line.endswith(":") and not line.startswith(" "):
        ws.cell(row=i, column=1).font = SECTION_FONT
ws.column_dimensions["A"].width = 110


# ---------------- My Properties ----------------
ws = wb.create_sheet("My Properties")
cols = [
    "Property ID", "Property Name", "Street Address", "Neighborhood", "Quadrant",
    "Property Type", "Year Built", "# of Units", "Owner Notes",
]
ws.append(cols)
style_header_row(ws, 1, len(cols))
sample = [
    ["MP-001", "", "", "", "NW / NE / SW / SE", "House / Duplex / Fourplex / Apt", "", "", ""],
]
for r in sample:
    ws.append(r)
autosize(ws, [12, 24, 32, 22, 14, 22, 12, 10, 40])
add_table(ws, "MyProperties", f"A1:{get_column_letter(len(cols))}{ws.max_row}")


# ---------------- My Unit Pricing ----------------
ws = wb.create_sheet("My Unit Pricing")
cols = [
    "Property ID", "Unit #", "Bedrooms", "Bathrooms", "Sqft",
    "Current Asking Rent (CAD)", "$/Sqft", "Parking Included?", "Utilities Included",
    "Available Date", "Status (Occupied/Vacant/Notice)", "Last Updated",
]
ws.append(cols)
style_header_row(ws, 1, len(cols))
ws.append(["MP-001", "", "", "", "", "", "=IFERROR(F2/E2,\"\")", "", "", "", "", ""])
autosize(ws, [12, 10, 10, 10, 8, 18, 10, 16, 22, 14, 22, 14])
add_table(ws, "MyUnitPricing", f"A1:{get_column_letter(len(cols))}{ws.max_row}")


# ---------------- Comp Properties ----------------
ws = wb.create_sheet("Comp Properties")
cols = [
    "Comp ID", "Property Name", "Street Address", "Neighborhood", "Quadrant",
    "Distance to My Property (km)", "Property Type", "Year Built", "# of Units",
    "Management Company", "Website / Listing URL", "Phone", "Notes",
]
ws.append(cols)
style_header_row(ws, 1, len(cols))
ws.append(["C-001", "", "", "", "", "", "", "", "", "", "", "", ""])
autosize(ws, [10, 26, 32, 22, 12, 18, 22, 12, 10, 24, 36, 16, 40])
add_table(ws, "CompProperties", f"A1:{get_column_letter(len(cols))}{ws.max_row}")


# ---------------- Comp Unit Pricing ----------------
ws = wb.create_sheet("Comp Unit Pricing")
cols = [
    "Survey Date", "Comp ID", "Unit Type / Floorplan", "Bedrooms", "Bathrooms",
    "Sqft", "Asking Rent (CAD)", "$/Sqft", "Available Date", "Floor / View",
    "Parking ($)", "Utilities Included", "Source URL", "Notes",
]
ws.append(cols)
style_header_row(ws, 1, len(cols))
ws.append(["", "C-001", "", "", "", "", "", "=IFERROR(G2/F2,\"\")", "", "", "", "", "", ""])
autosize(ws, [12, 10, 22, 10, 10, 8, 16, 10, 14, 14, 12, 22, 36, 30])
add_table(ws, "CompUnitPricing", f"A1:{get_column_letter(len(cols))}{ws.max_row}")


# ---------------- Amenities Comparison ----------------
ws = wb.create_sheet("Amenities Comparison")
amenity_rows = [
    "In-Suite Laundry", "Shared Laundry", "Dishwasher", "Air Conditioning",
    "Balcony / Patio", "Storage Locker", "Heated Underground Parking",
    "Surface Parking", "EV Charging", "Bike Storage", "Elevator",
    "Fitness Centre / Gym", "Pool / Hot Tub", "Sauna", "Party / Social Room",
    "Rooftop / Outdoor Common Area", "Concierge / On-site Management",
    "Secure Entry / Fob Access", "Security Cameras", "Pet Friendly (Cats)",
    "Pet Friendly (Dogs)", "Pet Fee / Deposit", "Smoke-Free Building",
    "Furnished Option", "High-Speed Internet Included", "Stainless Appliances",
    "Quartz / Granite Counters", "Vinyl Plank / Hardwood Floors",
    "Window Coverings Provided",
]
header = ["Amenity", "My Property (MP-001)", "Comp C-001", "Comp C-002", "Comp C-003", "Comp C-004", "Notes"]
ws.append(header)
style_header_row(ws, 1, len(header))
for a in amenity_rows:
    ws.append([a, "", "", "", "", "", ""])
autosize(ws, [34, 22, 16, 16, 16, 16, 36])
# light section fill for amenity column
for r in range(2, ws.max_row + 1):
    ws.cell(row=r, column=1).fill = SECTION_FILL
    ws.cell(row=r, column=1).font = SECTION_FONT


# ---------------- Concessions Log ----------------
ws = wb.create_sheet("Concessions Log")
cols = [
    "Survey Date", "Property (Mine or Comp ID)", "Concession Type",
    "Details", "Value ($ or months)", "Eligible Unit Types",
    "Lease Term Required", "Start Date", "End Date", "Source", "Notes",
]
ws.append(cols)
style_header_row(ws, 1, len(cols))
ws.append(["", "", "Free Month / Reduced Rent / Parking / Gift Card / Other",
           "", "", "", "", "", "", "", ""])
autosize(ws, [12, 22, 30, 36, 18, 22, 18, 14, 14, 28, 30])
add_table(ws, "ConcessionsLog", f"A1:{get_column_letter(len(cols))}{ws.max_row}")


# ---------------- Neighborhood Profile ----------------
ws = wb.create_sheet("Neighborhood Profile")
cols = [
    "Neighborhood", "Quadrant", "Walk Score", "Transit Score", "Bike Score",
    "Nearest LRT/BRT Station", "Distance to Downtown (km)",
    "Grocery (names within 1km)", "Restaurants / Cafes (names)",
    "Retail / Shopping (names)", "Services (banks, clinics, gyms)",
    "Schools (names + level)", "Parks / Recreation", "Notable Highlights",
    "Concerns / Drawbacks",
]
ws.append(cols)
style_header_row(ws, 1, len(cols))
ws.append([""] * len(cols))
autosize(ws, [22, 12, 12, 14, 12, 24, 18, 30, 36, 30, 30, 28, 28, 36, 30])
add_table(ws, "NeighborhoodProfile", f"A1:{get_column_letter(len(cols))}{ws.max_row}")


# ---------------- Rent Comparison Summary ----------------
ws = wb.create_sheet("Rent Comparison Summary")
cols = [
    "Survey Date", "Unit Type (e.g., 1BR/1BA)", "My Asking Rent",
    "My $/Sqft", "Comp Avg Rent", "Comp Avg $/Sqft",
    "Comp Min", "Comp Max", "Gap to Market ($)", "Gap to Market (%)",
    "Recommended Action", "Notes",
]
ws.append(cols)
style_header_row(ws, 1, len(cols))
ws.append(["", "", "", "", "", "", "", "", "=IFERROR(E2-C2,\"\")",
           "=IFERROR((E2-C2)/C2,\"\")", "", ""])
ws.cell(row=2, column=10).number_format = "0.0%"
autosize(ws, [12, 22, 16, 12, 14, 14, 12, 12, 16, 16, 26, 30])
add_table(ws, "RentSummary", f"A1:{get_column_letter(len(cols))}{ws.max_row}")


# ---------------- Survey Sources ----------------
ws = wb.create_sheet("Survey Sources")
cols = [
    "Survey Date", "Source Type", "Source Name", "URL", "Contact Person",
    "Phone / Email", "Comp ID(s) Covered", "Notes",
]
ws.append(cols)
style_header_row(ws, 1, len(cols))
ws.append(["", "Listing site / Property mgmt / Drive-by / Phone call / Other",
           "", "", "", "", "", ""])
autosize(ws, [12, 28, 24, 36, 20, 24, 22, 30])
add_table(ws, "SurveySources", f"A1:{get_column_letter(len(cols))}{ws.max_row}")


# put README first
wb.move_sheet("README", offset=-wb.sheetnames.index("README"))

out = "/home/user/Calgary-rental-market-survey/Calgary_Rental_Market_Survey_Template.xlsx"
wb.save(out)
print(f"Saved: {out}")
