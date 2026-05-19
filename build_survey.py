"""Build a populated Calgary Rental Market Survey workbook from the 2026-05-19 research pass.

Sources are tracked in the 'Survey Sources' sheet. All "unknown" values mean a
field could not be verified from public listings and should be confirmed by
phoning the leasing office before pricing decisions.
"""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

SURVEY_DATE = "2026-05-19"

HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
MY_FILL = PatternFill(start_color="C6E0B4", end_color="C6E0B4", fill_type="solid")
SECTION_FILL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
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
        name="TableStyleMedium2", showRowStripes=True,
    )
    ws.add_table(tbl)


wb = Workbook()

# ============================================================
# README
# ============================================================
ws = wb.active
ws.title = "README"
ws["A1"] = "Calgary Rental Market Survey"
ws["A1"].font = TITLE_FONT
ws.merge_cells("A1:F1")

readme_lines = [
    "",
    f"Survey date: {SURVEY_DATE}",
    "",
    "Subject properties (yours):",
    "  • Fourth Street Lofts (4SL) — 510 15 Ave SW, Beltline",
    "  • The Underwood — 202 14 Ave SW, Beltline",
    "  • Lynnbrooke — 829 Royal Ave SW, Lower Mount Royal",
    "  • UXBorough Living — 30 Uxborough Pl NW, Foothills / University Heights",
    "",
    "Comp pools mapped to each property:",
    "  • 4SL & Underwood → Beltline comps",
    "  • Lynnbrooke → Beltline + Lower Mount Royal / Mission-area comps",
    "  • UXBorough → University District + Brentwood + Banff Trail + Varsity comps",
    "",
    "Sheets:",
    "  1. My Properties — your 4 buildings",
    "  2. My Unit Pricing — your asking rents by floorplan (from public listings)",
    "  3. Comp Properties — every comp building surveyed",
    "  4. Comp Unit Pricing — unit-type rent observations per comp",
    "  5. Amenities Comparison — your properties side-by-side with the closest comps",
    "  6. Concessions Log — every active promo found this survey",
    "  7. Neighborhood Profile — retail / restaurants / services / transit notes",
    "  8. Rent Comparison Summary — your rents vs comp medians, gap to market",
    "  9. Survey Sources — every URL cited",
    "",
    "Data quality caveats:",
    "  • All public listing aggregators (rentals.ca, rentfaster.ca, apartments.com,",
    "    zumper.com, padmapper.com, rentcafe.com, point2homes.com) return HTTP 403 to",
    "    automated fetches. Unit-level data was reconstructed from indexed search-result",
    "    snippets that quote those pages directly. Phone-verify with each leasing office",
    "    before publishing your own rents.",
    "  • 'unknown' = the field could not be verified from public data this survey.",
    "  • Calgary CMHC vacancy (Oct 2025): 5.0% overall, NW Zone 6.0% (highest in city).",
    "    Concessions are widespread on new-build inner-city stock.",
]
for i, line in enumerate(readme_lines, start=2):
    ws.cell(row=i, column=1, value=line)
    if line.endswith(":") and not line.startswith(" "):
        ws.cell(row=i, column=1).font = SECTION_FONT
ws.column_dimensions["A"].width = 110


# ============================================================
# My Properties
# ============================================================
ws = wb.create_sheet("My Properties")
cols = ["Property ID", "Property Name", "Street Address", "Neighborhood", "Quadrant",
        "Property Type", "Year Built", "# of Units", "Website", "Notes"]
ws.append(cols)
style_header_row(ws, 1, len(cols))

my_properties = [
    ["MP-001", "Fourth Street Lofts (4SL)", "510 15 Avenue SW", "Beltline", "SW",
     "Concrete high-rise (29 storeys) with street-level retail",
     "unknown", "unknown", "https://www.liveat4sl.com/",
     "Adjacent to 4th St SW & 17 Ave SW; 29th-floor rooftop lounge + city/mountain views"],
    ["MP-002", "The Underwood", "202 14 Avenue SW", "Beltline", "SW",
     "Concrete high-rise (30 storeys)", "2019", "~200–225",
     "https://www.liveatunderwood.com/",
     "Owner Western Securities; A/C in all suites; 14 floorplans incl. up to 1,491 sqft townhomes"],
    ["MP-003", "Lynnbrooke", "829 Royal Avenue SW", "Lower Mount Royal", "SW",
     "Luxury low/mid-rise rental", "unknown", "unknown",
     "https://www.liveatlynnbrooke.com/",
     "Steps from 17 Ave SW; 1BR/2BR/3BR product; brand markets 'luxury'"],
    ["MP-004", "UXBorough Living", "30 Uxborough Place NW", "Foothills / University Heights", "NW",
     "Purpose-built rental midrise", "2024", "unknown",
     "https://www.liveatuxborough.com/",
     "Corner of Uxbridge Dr NW & 16 Ave NW; adjacent to Foothills Medical Centre & University District; on-site daycare, pharmacy, dental, radiology"],
]
for r in my_properties:
    ws.append(r)
for r in range(2, ws.max_row + 1):
    for c in range(1, len(cols) + 1):
        ws.cell(row=r, column=c).fill = MY_FILL
autosize(ws, [10, 28, 28, 28, 8, 38, 10, 12, 32, 60])


# ============================================================
# My Unit Pricing
# ============================================================
ws = wb.create_sheet("My Unit Pricing")
cols = ["Property ID", "Property Name", "Unit Type / Floorplan", "Bedrooms", "Bathrooms",
        "Sqft", "Asking Rent (CAD)", "$/Sqft", "Parking", "Utilities Included",
        "Available", "Source", "Notes"]
ws.append(cols)
style_header_row(ws, 1, len(cols))

# Format: [PID, Name, FP, BR, BA, sqft, rent, parking, utils, avail, source, notes]
my_units = [
    # 4SL
    ["MP-001", "4SL", "1BR (entry)", 1, 1, 500, 1737, "extra", "none included",
     "rolling", "apartments.com / liveat4sl.com",
     "1BR range $1,737–$1,950; 500–555 sqft"],
    ["MP-001", "4SL", "1BR (upper)", 1, 1, 555, 2025, "extra", "none included",
     "rolling", "apartments.com",
     "Same plan tier; higher floors"],
    ["MP-001", "4SL", "Loft 1BA", 1, 1, 799, None, "extra", "none included",
     "rolling", "apartments.com", "Loft sqft tiers: 799 / 874 / 926"],
    ["MP-001", "4SL", "1BR + Den Loft", 1, 1, 948, None, "extra", "none included",
     "rolling", "apartments.com", "1BR+den loft also 1,084 sqft"],
    ["MP-001", "4SL", "2BR + Study", 2, 2, 925, 2950, "extra", "none included",
     "rolling", "apartments.com", "2BR pricing tier $2,730–$3,700"],
    # Underwood
    ["MP-002", "Underwood", "Studio", 0, 1, None, 1458, "extra (3 mo free promo)",
     "water/electricity/cable/internet included (select utilities)",
     "May–Jun 2026", "liveatunderwood.com / Point2Homes",
     "Studio median rent"],
    ["MP-002", "Underwood", "1BR", 1, 1, None, 1699, "extra (3 mo free promo)",
     "water/electricity/cable/internet included (select utilities)",
     "May–Jun 2026", "liveatunderwood.com",
     "1BR range $1,600–$2,370; median $1,699"],
    ["MP-002", "Underwood", "2BR", 2, 2, None, 2243, "extra (3 mo free promo)",
     "water/electricity/cable/internet included (select utilities)",
     "May–Jun 2026", "liveatunderwood.com",
     "2BR median $2,243; up to ~$3,750 penthouse"],
    ["MP-002", "Underwood", "2BR Townhome (largest)", 2, 2, 1491, None,
     "extra", "select utilities included", "rolling", "liveatunderwood.com",
     "Townhome-style; max 1,491 sqft"],
    # Lynnbrooke
    ["MP-003", "Lynnbrooke", "1BR", 1, 1, None, None, "unknown", "unknown",
     "rolling", "liveatlynnbrooke.com",
     "1BR marketed; entry rent not indexed — confirm with leasing"],
    ["MP-003", "Lynnbrooke", "2BR (2.0SW)", 2, 2, 815, 2495, "unknown", "unknown",
     "rolling", "apartments.com / liveatlynnbrooke.com",
     "2BR from $2,495; sqft range 815–969"],
    ["MP-003", "Lynnbrooke", "2BR (2.1W)", 2, 2, 969, None, "unknown", "unknown",
     "rolling", "liveatlynnbrooke.com", "Upper 2BR plan"],
    ["MP-003", "Lynnbrooke", "3BR", 3, None, None, None, "unknown", "unknown",
     "rolling", "liveatlynnbrooke.com",
     "3BR marketed but pricing not indexed publicly"],
    # Uxborough
    ["MP-004", "UXBorough", "1BR (entry / 1BT1a-SW)", 1, 1, 605, 1805, "extra (3 mo free promo)",
     "waste valet incl.; heat/water TBD", "rolling",
     "rentcafe.com / liveatuxborough.com",
     "1BR median ~$1,600 per Zumper Mar 2026; current ask from $1,805; 1BR floorplan @ $1,876 per REW"],
    ["MP-004", "UXBorough", "2BR (2BT1-NW)", 2, 2, None, 1880, "extra (3 mo free promo)",
     "waste valet incl.", "rolling", "liveatuxborough.com",
     "2BR median $1,880 per Zumper Mar 2026"],
    ["MP-004", "UXBorough", "2BR (2BT2-SE)", 2, 2, None, None, "extra", "waste valet incl.",
     "rolling", "liveatuxborough.com", "Alt 2BR floorplan"],
    ["MP-004", "UXBorough", "3BR", 3, 2, 1033, 2250, "extra (3 mo free promo)",
     "waste valet incl.", "rolling", "liveatuxborough.com",
     "3BR median $2,250; up to 1,033 sqft; overall building range $1,805–$3,370"],
]
for r in my_units:
    ws.append(r)
# add $/sqft formula in column H
for r in range(2, ws.max_row + 1):
    ws.cell(row=r, column=8, value=f"=IFERROR(G{r}/F{r},\"\")")
    ws.cell(row=r, column=8).number_format = "0.00"
for r in range(2, ws.max_row + 1):
    for c in range(1, len(cols) + 1):
        ws.cell(row=r, column=c).fill = MY_FILL
autosize(ws, [10, 16, 24, 8, 8, 8, 14, 8, 24, 36, 14, 30, 50])


# ============================================================
# Comp Properties
# ============================================================
ws = wb.create_sheet("Comp Properties")
cols = ["Comp ID", "Property Name", "Street Address", "Neighborhood", "Quadrant",
        "Maps To", "Property Type", "Year Built", "# of Units", "Management / Owner",
        "Website / Listing URL", "Notes"]
ws.append(cols)
style_header_row(ws, 1, len(cols))

# Comp property records
comps = [
    # ---- BELTLINE / DOWNTOWN (serve 4SL, Underwood, Lynnbrooke) ----
    ["C-B01", "One Park Central", "510 12 Ave SW", "Beltline", "SW", "4SL, Underwood, Lynnbrooke",
     "Luxury concrete high-rise (PBR)", "2020", "462", "Hines",
     "https://www.oneparkcentral.com/",
     "Class-A; SkyLounge rooftop, pool, golf sim, pet spa"],
    ["C-B02", "Two Park Central", "1111 4 St SW", "Beltline", "SW", "4SL, Underwood, Lynnbrooke",
     "40-storey luxury PBR", "2024–2025", "531", "Hines",
     "https://www.twoparkcentral.com/",
     "40th-floor SkyLounge; rooftop pool & dining"],
    ["C-B03", "UPTEN", "201 10 Ave SE", "Beltline (Vic Park edge)", "SE", "4SL, Underwood",
     "38-storey PBR", "recent", "379", "operator unknown",
     "https://www.liveupten.com/",
     "Smart-home individual HVAC; soundproofing; ~95% leased"],
    ["C-B04", "BLVD Beltline", "1229 Macleod Trail SE", "Beltline (east)", "SE", "4SL, Underwood",
     "PBR", "recent", "unknown", "Curtis Block / RENTCafé",
     "https://www.blvdbeltline.com/",
     "540–1,337 sqft floorplans"],
    ["C-B05", "The Metropolitan (The Met)", "1235 11 Ave SW", "Beltline", "SW", "4SL, Underwood, Lynnbrooke",
     "PBR mid-rise", "unknown", "unknown", "Realstar",
     "https://www.liveatthemet.com/",
     "14 floorplans; 2 indoor pickleball courts; gas/water/heat/trash/sewer included"],
    ["C-B06", "The Arch (Boardwalk)", "1115 9 St SW", "Beltline", "SW", "4SL, Underwood",
     "PBR high-rise", "recent", "unknown", "Boardwalk",
     "https://www.bwalk.com/en-ca/apartments-for-rent-in-calgary/beltline/the-arch",
     "Granite counters; 3BR available"],
    ["C-B07", "Broadway Centre (Boardwalk)", "343 14 Ave SW", "Beltline", "SW", "4SL, Underwood",
     "Mid-rise PBR (older concrete)", "older", "unknown", "Boardwalk",
     "https://www.bwalk.com/en-ca/apartments-for-rent-in-calgary/beltline/broadway-centre",
     "Underground parking via Indigo $95–$150/mo"],
    ["C-B08", "Skygate Tower (Boardwalk)", "1030 16 Ave SW", "Beltline (17 Ave edge)", "SW", "4SL, Lynnbrooke",
     "High-rise PBR", "older", "unknown", "Boardwalk",
     "https://www.bwalk.com/en-ca/apartments-for-rent-in-calgary/beltline/skygate-tower",
     "1BR 600 sqft & 800 sqft tiers"],
    ["C-B09", "714 on 15th (Petwin)", "714 15 Ave SW", "Beltline", "SW", "4SL, Underwood",
     "Older walk-up / mid-rise", "older", "unknown", "Petwin Properties",
     "https://www.apartments.com/714-on-15th-calgary-ab/18f3le7/",
     "No pets; no in-suite laundry; legacy stock; lowest-end Beltline"],
    ["C-B10", "Boardwalk Apartments", "330 14 Ave SW", "Beltline", "SW", "4SL, Underwood",
     "Older mid-rise PBR", "older", "unknown", "Boardwalk",
     "https://www.apartments.com/the-boardwalk-calgary-ab/nns7erm/",
     "500–900 sqft; from $1,400"],
    ["C-B11", "Mainstreet Beltline portfolio", "1214/1216 14 St SW + 1231 15 Ave SW + 1224 14 Ave SW",
     "Beltline", "SW", "4SL, Underwood, Lynnbrooke",
     "Renovated walk-up cluster", "older", "unknown", "Mainstreet Equity",
     "https://www.mainst.biz/apartments/calgary",
     "Heat & water included; smoke-free; pet-friendly"],
    ["C-B12", "The Smith", "6 St SW & 15 Ave SW", "Beltline", "SW", "4SL, Underwood, Lynnbrooke",
     "Boutique concrete condo (18-storey)", "~2017", "129", "Grosvenor (developer); rented by owners",
     "https://www.rentfaster.ca/ab/calgary/buildings/smith-calgary-ab/",
     "Walk Score 98; concierge; rooftop"],
    ["C-B13", "Mark on 10th", "901 10 Ave SW", "Beltline", "SW", "4SL, Underwood, Lynnbrooke",
     "35-storey concrete condo", "recent", "274", "individual condo rentals",
     "https://www.rentfaster.ca/ab/calgary/buildings/mark-on-10th-calgary-ab/",
     "Rooftop hot tub; gym; steam/sauna; car share; dog wash"],
    ["C-B14", "6th and Tenth", "1010 6 St SW", "Beltline", "SW", "4SL, Underwood",
     "31-storey concrete condo", "2017", "224", "Lamb Dev Corp (developer); rented by owners",
     "http://www.6thandtenth.com/",
     "Rooftop pool; concierge"],
    ["C-B15", "Park Point", "310 12 Ave SW", "Beltline", "SW", "4SL, Underwood, Lynnbrooke",
     "Concrete condo high-rise", "2018", "unknown", "Qualex-Landmark (developer); rented by owners",
     "https://liv.rent/building/17318/park-point-apartment-building-310-12-ave-sw-calgary-ab",
     "9,000 sqft amenity floor; infrared sauna, steam, yoga, terrace"],
    ["C-B16", "Nude by Battistella", "1319 14 Ave SW", "Beltline", "SW", "4SL, Underwood, Lynnbrooke",
     "18-storey concrete condo", "2024", "177", "Battistella (rentals via in-house + owners)",
     "https://www.battistella.ca/rent/",
     "Linear kitchens; minimal parking; rooftop common"],
    ["C-B17", "West Village Towers A & B", "850 11 St SW + 887 10 St SW", "Downtown West End", "SW", "4SL, Underwood",
     "Twin concrete high-rises with retail podium", "recent", "unknown", "operator unknown",
     "https://westvillagetowers.com/",
     "On-site No Frills; 40th-fl fitness; Bow River + mtn views"],
    ["C-B18", "INK by Battistella", "624 8 Ave SE", "Downtown East Village", "SE", "Underwood",
     "Concrete mid-rise condo", "recent", "119", "Battistella (sold; rentals by owners)",
     "https://battistella.ca/ink/",
     "Rooftop glass lounge; dog wash; bike storage"],
    ["C-B19", "Verve", "615 6 Ave SE", "Downtown East Village", "SE", "Underwood",
     "25-storey concrete condo", "recent", "288", "Slokker/FRAM (developer); rented by owners",
     "https://www.rentfaster.ca/ab/calgary/buildings/verve-condominiums-calgary-ab/",
     "Concierge; 25th-fl rooftop terrace"],
    ["C-B20", "N3", "235 9 Ave SE", "Downtown East Village", "SE", "Underwood",
     "First 'car-less' high-rise", "2017", "unknown", "Knightsbridge",
     "https://n3condo.ca/",
     "No parking included — pricing reflects that"],
    # ---- MISSION / LOWER MOUNT ROYAL (serve Lynnbrooke) ----
    ["C-M01", "MISSAO (Strategic Group)", "1800 4 Street SW", "Mission", "SW", "Lynnbrooke",
     "Mid-rise commercial-to-resi conversion", "2024", "24", "Strategic Group",
     "https://www.missao.ca/",
     "Studio + 1BR focus; 7 floorplans; on 4 St & 17 Ave corner"],
    ["C-M02", "Mission 17", "1716 Centre Street S", "Mission / Vic Park edge", "S", "Lynnbrooke",
     "6-storey PBR", "post-2018", "unknown", "operator unknown",
     "https://www.mission17.ca/",
     "Heat & water included; ground-level dog run"],
    ["C-M03", "Rouleau (QuadReal)", "124 26 Avenue SW", "Mission", "SW", "Lynnbrooke",
     "Concrete mid/high-rise PBR", "2018–2019", "unknown", "QuadReal",
     "https://quadrealresidential.com/calgary/rouleau/",
     "Pool; A/C; fireplaces in 2BRs; EV charging"],
    ["C-M04", "Elva", "320 25 Avenue SW", "Mission", "SW", "Lynnbrooke",
     "Boutique concrete mid-rise PBR", "recent", "61", "operator unknown",
     "https://www.elvayyc.com/",
     "Concrete soundproofing; keyless entry"],
    ["C-M05", "Mission Landing", "8 Mission Road SW", "Erlton / Mission", "SW", "Lynnbrooke",
     "6-storey PBR", "post-2020", "70", "operator unknown",
     "https://livemission.ca/",
     "Glass exterior; rooftop sunroom; dog run"],
    ["C-M06", "Mission Riverside (Mainstreet)", "234 21 Avenue SW", "Mission", "SW", "Lynnbrooke",
     "Renovated walk-up", "older", "unknown", "Mainstreet Equity",
     "https://www.mainst.biz/all-apartments/mission-riverside-apartments",
     "Heat & water paid; next to Repsol Sport Centre"],
    ["C-M07", "Mission Apartments (Mainstreet)", "306 21 Avenue SW", "Mission", "SW", "Lynnbrooke",
     "Renovated walk-up", "older", "unknown", "Mainstreet Equity",
     "https://www.mainst.biz/apartments/calgary/mission-apartments",
     "Walk 84 / Bike 98"],
    ["C-M08", "Avenue Tower (Mainstreet)", "333 17 Avenue SW", "Mission / 17 Ave SW", "SW", "Lynnbrooke",
     "6-storey elevator loft conversion", "older", "unknown", "Mainstreet Equity",
     "https://www.mainst.biz/apartments/calgary/avenue-tower",
     "Loft suites 350–570 sqft; LED, secured entry"],
    ["C-M09", "Royal Mission (Mainstreet)", "1722 5A Street SW", "Cliff Bungalow", "SW", "Lynnbrooke",
     "Renovated walk-up", "older", "unknown", "Mainstreet Equity",
     "https://www.mainst.biz/apartments/calgary/royal-mission-apartments",
     "Heat & water included"],
    ["C-M10", "Elbow Mission (Mainstreet)", "111 24 Avenue SW", "Mission", "SW", "Lynnbrooke",
     "Walk-up", "older", "unknown", "Mainstreet Equity",
     "https://www.mainst.biz/apartments/calgary/elbow-mission-apartments",
     "Overlooks Elbow River; Bike Score 97"],
    ["C-M11", "Avenue Houses (Mainstreet)", "326–328 18 Avenue SW", "Mission", "SW", "Lynnbrooke",
     "Heritage converted houses", "heritage", "unknown", "Mainstreet Equity",
     "https://www.mainst.biz/apartments/calgary/avenue-houses",
     "Lowest-rent Mission stock"],
    ["C-M12", "Mission on 2nd (Mainstreet)", "303 23 Avenue SW", "Mission", "SW", "Lynnbrooke",
     "Walk-up", "older", "unknown", "Mainstreet Equity",
     "https://www.mainst.biz/apartments/calgary/mission-on-2nd-apartments",
     "On bike path; shared yard"],
    ["C-M13", "Vetro", "210 15 Avenue SE", "Victoria Park", "SE", "Lynnbrooke",
     "34-storey concrete condo (18+)", "~2014", "302", "individual condo rentals",
     "https://www.rentfaster.ca/ab/calgary/buildings/vetro-calgary-ab/",
     "Hot tub; pool; A/C; rooftop garden"],
    # ---- UNIVERSITY DISTRICT / FOOTHILLS / NW (serve UXBorough) ----
    ["C-U01", "Aria at University District", "4135 University Avenue NW", "University District", "NW", "UXBorough",
     "5-storey concrete PBR over retail", "2021", "288", "operator unknown",
     "https://www.ariacalgary.ca/",
     "Save-On-Foods on podium; pickleball; bocce; fenced dog area"],
    ["C-U02", "Argyle at University District", "3834 / 3932 University Avenue NW",
     "University District", "NW", "UXBorough",
     "Concrete condo (rented by owners)", "2022–2023", "151–162",
     "Homes by Avi (developer); rented by owners",
     "https://assetwest.com/properties/the-argyle-at-university-district/",
     "6th-floor gym; gas BBQ hookups"],
    ["C-U03", "Esquire (Truman Rentals)", "380 Smith Street NW", "University District", "NW", "UXBorough",
     "PBR (converted from condo sell-out)", "~2022", "unknown", "Truman",
     "https://liveatesquire.com/rentals/",
     "Caesarstone; gas range; pet spa; bike workshop"],
    ["C-U04", "Encore at University District", "4055 Kovitz Avenue NW", "University District", "NW", "UXBorough",
     "PBR (student + general)", "2024", "unknown", "operator unknown",
     "https://rentencoreud.ca/",
     "Fully furnished option; all utilities + internet included; A/C"],
    ["C-U05", "Capella at University District", "University Avenue NW area", "University District", "NW", "UXBorough",
     "Concrete condo (rented by owners)", "2022–2023", "92",
     "Brookfield Residential (developer)",
     "https://capella.brookfieldresidential.com/",
     "Up to 2 underground stalls included on premium units"],
    ["C-U06", "BRIO (Boardwalk / RioCan)", "50 Brentwood Common NW", "Brentwood", "NW", "UXBorough",
     "12-storey concrete tower", "2022–2023", "160+", "Boardwalk / RioCan Living",
     "https://www.rentbrio.com/",
     "2024 CRRA Building of the Year; steps to Brentwood LRT"],
    ["C-U07", "Plaza Apartments (Northland)", "5055 Northland Drive NW", "Brentwood", "NW", "UXBorough",
     "PBR", "2023–2024", "unknown", "operator unknown",
     "https://www.rentcanada.com/calgary-ab/5055-northland-drive/62001",
     "34 floorplans; quartz; LVP; SS"],
    ["C-U08", "Brentview Tower (Boardwalk)", "3524 31 Street NW", "Brentwood", "NW", "UXBorough",
     "Older high-rise", "1970s", "unknown", "Boardwalk",
     "https://www.bwalk.com/en-ca/apartments-for-rent-in-calgary/brentwood/brentview-tower",
     "Water/heat/cable included; retirement-floor option"],
    ["C-U09", "The Hub Calgary", "2416 16 Avenue NW", "Banff Trail", "NW", "UXBorough",
     "Student/general PBR", "~2022", "unknown", "Centurion / Bayswater",
     "https://campussuites.com/projects/the-hub/",
     "All utilities + internet incl.; academic-year focused"],
    ["C-U10", "Varsity Square Apartments", "4515 Varsity Drive NW", "Varsity", "NW", "UXBorough",
     "Established walk-up / mid-rise", "pre-2000", "unknown", "operator unknown",
     "https://rentals.ca/calgary/varsity-square-apartments",
     "Pool + sauna; water/electricity/heat incl.; across from Market Mall"],
    ["C-U11", "Varsity Place / Holly Acres", "Multiple Varsity-area", "Varsity", "NW", "UXBorough",
     "Older walk-ups", "older", "unknown", "various landlords",
     "https://www.apartmenthomeliving.com/apartment-finder/Varsity-Place-Apartments-Calgary-AB-20102960",
     "Median 1BR ~$1,724 (Feb 2026)"],
    ["C-U12", "Academy by Truman (PIPELINE)", "Kovitz Ave & McLaurin St NW corner",
     "University District", "NW", "UXBorough",
     "PBR — under construction", "early 2027", "222", "Truman",
     "https://renttruman.com/academy/",
     "1/2/3BR 650–900 sqft; pet spa; bike storage; not yet leasing"],
    ["C-U13", "Scholar (UCPG + Truman JV) (PIPELINE)", "SE University Ave & McCaig St NW",
     "University District", "NW", "UXBorough",
     "PBR — under construction", "~2027", "203", "UCPG + Truman",
     "https://renttruman.com/scholar/",
     "1BR & 2BR; 226 parking; 13,000 sqft retail"],
]
for r in comps:
    ws.append(r)
autosize(ws, [10, 28, 36, 22, 8, 28, 32, 12, 12, 24, 50, 56])


# ============================================================
# Comp Unit Pricing
# ============================================================
ws = wb.create_sheet("Comp Unit Pricing")
cols = ["Survey Date", "Comp ID", "Property Name", "Unit Type", "Bedrooms",
        "Sqft", "Asking Rent (CAD)", "$/Sqft", "Parking", "Utilities Included",
        "Source", "Notes"]
ws.append(cols)
style_header_row(ws, 1, len(cols))

# Each row: [comp_id, name, unit_type, br, sqft, rent, parking, utils, source, notes]
def U(cid, name, ut, br, sqft, rent, parking="extra", utils="unknown", src="", notes=""):
    return [SURVEY_DATE, cid, name, ut, br, sqft, rent, parking, utils, src, notes]

cu = [
    # Beltline
    U("C-B01", "One Park Central", "Studio", 0, None, 1499, "extra", "unknown",
      "oneparkcentral.com / hines.com", "Class-A PBR"),
    U("C-B01", "One Park Central", "1BR", 1, None, 1700, "extra", "unknown",
      "oneparkcentral.com", "From $1,700; some up to $2,125"),
    U("C-B01", "One Park Central", "2BR", 2, None, 2233, "extra", "unknown",
      "oneparkcentral.com", ""),
    U("C-B01", "One Park Central", "3BR", 3, None, 2550, "extra", "unknown",
      "oneparkcentral.com", "3BR available"),
    U("C-B02", "Two Park Central", "Studio", 0, None, 1458, "extra", "unknown",
      "twoparkcentral.com", ""),
    U("C-B02", "Two Park Central", "1BR", 1, None, 1699, "extra", "unknown",
      "twoparkcentral.com", ""),
    U("C-B02", "Two Park Central", "2BR", 2, None, 2243, "extra", "unknown",
      "twoparkcentral.com", ""),
    U("C-B02", "Two Park Central", "3BR", 3, None, 2550, "extra", "unknown",
      "twoparkcentral.com", "Penthouses available"),
    U("C-B03", "UPTEN", "1BR", 1, None, 1865, "extra", "tenant-paid (smart HVAC)",
      "liveupten.com", "Building ~95% leased"),
    U("C-B03", "UPTEN", "2BR", 2, None, 2640, "extra", "tenant-paid",
      "liveupten.com", ""),
    U("C-B04", "BLVD Beltline", "1BR", 1, 540, 1800, "extra", "unknown",
      "blvdbeltline.com", "540 sqft floor of range"),
    U("C-B04", "BLVD Beltline", "2BR", 2, 1337, 3100, "extra", "unknown",
      "blvdbeltline.com", "1,337 sqft top of range"),
    U("C-B05", "The Met", "1BR", 1, None, 1660, "underground heated (extra)",
      "gas/water/heat/trash/sewer included", "liveatthemet.com",
      "Range 1BR/2BR $1,580–$2,450"),
    U("C-B05", "The Met", "2BR", 2, None, 2450, "underground heated (extra)",
      "gas/water/heat/trash/sewer included", "liveatthemet.com", ""),
    U("C-B06", "The Arch", "Studio", 0, None, 1479, "underground (extra)", "unknown",
      "bwalk.com", ""),
    U("C-B06", "The Arch", "1BR", 1, None, 1685, "underground (extra)", "unknown",
      "bwalk.com", ""),
    U("C-B06", "The Arch", "2BR", 2, None, 2263, "underground (extra)", "unknown",
      "bwalk.com", ""),
    U("C-B06", "The Arch", "3BR", 3, None, 2550, "underground (extra)", "unknown",
      "bwalk.com", "3BR + 2BR+Den"),
    U("C-B08", "Skygate Tower", "1BR (600sf)", 1, 600, 1339, "extra", "unknown",
      "bwalk.com", "Range $1,339–$1,429"),
    U("C-B08", "Skygate Tower", "1BR (800sf)", 1, 800, 1359, "extra", "unknown",
      "bwalk.com", "Range $1,359–$1,449"),
    U("C-B09", "714 on 15th", "Studio", 0, None, 850, "surface (extra)",
      "water/heat/trash/sewer included", "rentcafe.com",
      "No in-suite laundry; no pets"),
    U("C-B09", "714 on 15th", "1BR", 1, None, 1100, "surface (extra)",
      "water/heat/trash/sewer included", "rentcafe.com",
      "Range $1,100–$1,275"),
    U("C-B10", "Boardwalk Apts (330 14)", "1BR/2BR", None, None, 1400, "extra",
      "select utilities included", "apartments.com", "500–900 sqft from $1,400"),
    U("C-B11", "Mainstreet Beltline portfolio", "1BR (typical)", 1, None, 1300,
      "surface (extra)", "heat & water included", "mainst.biz",
      "Estimated market range $1,150–$1,500"),
    U("C-B11", "Mainstreet Beltline portfolio", "2BR (typical)", 2, None, 1600,
      "surface (extra)", "heat & water included", "mainst.biz",
      "Estimated market range $1,400–$1,800"),
    U("C-B13", "Mark on 10th", "1BR+Den", 1, None, 2350, "titled incl.", "tenant-paid",
      "rentfaster.ca / craigslist", "Verified individual condo listing"),
    U("C-B15", "Park Point", "1BR", 1, None, 1950, "underground incl.",
      "heat + central A/C included", "rentfaster.ca / liv.rent",
      "Verified listing; very limited inventory"),
    U("C-B17", "West Village Towers", "1BR", 1, 628, 1980, "extra", "unknown",
      "westvillagetowers.com", "Sqft range 628–2,162; total range $1,819–$5,000+"),
    U("C-B17", "West Village Towers", "2BR", 2, None, 2649, "extra", "unknown",
      "westvillagetowers.com", ""),
    U("C-B17", "West Village Towers", "3BR", 3, None, 3229, "extra", "unknown",
      "westvillagetowers.com", ""),
    U("C-B19", "Verve", "1BR+Den furnished", 1, 620, 2300, "titled incl.",
      "heat/water incl. via condo fee", "rentfaster.ca 360752",
      "19th-floor verified listing"),
    # Mission / LMR
    U("C-M01", "MISSAO", "Studio", 0, 460, 1575, "covered (free per marketing)",
      "unknown", "missao.ca", ""),
    U("C-M01", "MISSAO", "1BR", 1, None, 1700, "covered", "unknown",
      "missao.ca", "Range $1,700–$1,935"),
    U("C-M02", "Mission 17", "Studio", 0, None, 1375, "unknown",
      "heat + water included", "mission17.ca", "Some entry units $1,379–$1,399"),
    U("C-M02", "Mission 17", "1BR", 1, None, 1795, "unknown",
      "heat + water included", "mission17.ca", "560–700 sqft"),
    U("C-M02", "Mission 17", "2BR", 2, 837, 2360, "unknown",
      "heat + water included", "mission17.ca", ""),
    U("C-M03", "Rouleau", "1BR", 1, None, 1855, "underground (extra)",
      "water + heat included", "quadrealresidential.com", "Range $1,855–$1,890"),
    U("C-M03", "Rouleau", "1BR+Den", 1, None, None, "underground", "water+heat",
      "quadrealresidential.com", "Within ~$1,890–$2,200 band"),
    U("C-M03", "Rouleau", "2BR/2BA", 2, None, 2340, "underground (extra)",
      "water + heat included", "quadrealresidential.com", "Range $2,340–$2,475"),
    U("C-M04", "Elva", "Studio", 0, None, 1530, "unknown", "unknown",
      "elvayyc.com", ""),
    U("C-M04", "Elva", "1BR", 1, None, 1600, "unknown", "unknown",
      "elvayyc.com", "Range $1,600–$1,720"),
    U("C-M04", "Elva", "2BR", 2, None, 2190, "unknown", "unknown",
      "elvayyc.com", "Range $2,190–$2,580"),
    U("C-M05", "Mission Landing", "1BR", 1, 496, 1699, "unknown", "unknown",
      "livemission.ca", ""),
    U("C-M05", "Mission Landing", "2BR", 2, 956, None, "unknown", "unknown",
      "livemission.ca", "2BR sqft top; promo of 2mo free"),
    U("C-M06", "Mission Riverside", "1BR", 1, None, 1499, "unknown",
      "heat + water paid", "mainst.biz", "Median 1BR $1,795 (Apr 2026)"),
    U("C-M07", "Mission Apartments", "Studio", 0, None, 1375, "unknown",
      "heat + water paid", "mainst.biz", ""),
    U("C-M07", "Mission Apartments", "1BR", 1, None, 1795, "unknown",
      "heat + water paid", "mainst.biz", ""),
    U("C-M07", "Mission Apartments", "2BR", 2, None, 2360, "unknown",
      "heat + water paid", "mainst.biz", ""),
    U("C-M08", "Avenue Tower", "Studio/1BR loft", 1, 350, 1149, "unknown",
      "heat + water paid", "mainst.biz", "Small lofts; up to $1,258"),
    U("C-M08", "Avenue Tower", "1BR loft (larger)", 1, 570, 1299, "unknown",
      "heat + water paid", "mainst.biz", "Range $1,299–$1,499"),
    U("C-M09", "Royal Mission", "Studio", 0, 350, 1350, "unknown",
      "heat + water included", "mainst.biz", ""),
    U("C-M09", "Royal Mission", "1BR", 1, 450, 1249, "unknown",
      "heat + water included", "mainst.biz", ""),
    U("C-M11", "Avenue Houses", "1BR", 1, None, 1125, "unknown",
      "heat + water paid", "mainst.biz", "Heritage converted house"),
    U("C-M11", "Avenue Houses", "2BR", 2, None, 1450, "unknown",
      "heat + water paid", "mainst.biz", ""),
    U("C-M12", "Mission on 2nd", "1BR", 1, None, 1474, "unknown",
      "heat + water paid", "mainst.biz", ""),
    # University / Foothills / NW
    U("C-U01", "Aria", "1BR", 1, 532, 1775, "garage (extra)",
      "gas/water/heat/trash/sewer/cable/internet included",
      "ariacalgary.ca", "Range across 1/2/3BR $1,775–$2,550"),
    U("C-U01", "Aria", "2BR", 2, None, None, "garage (extra)",
      "all incl.", "ariacalgary.ca", ""),
    U("C-U01", "Aria", "3BR", 3, 1149, None, "garage (extra)",
      "all incl.", "ariacalgary.ca", ""),
    U("C-U02", "Argyle UD", "1BR/1BA", 1, 545, 1800, "heated underground incl.",
      "heat + water + electricity (often)", "assetwest.com",
      "Unfurnished; range $1,800–$1,875"),
    U("C-U02", "Argyle UD", "1BR furnished", 1, None, 2450, "heated underground incl.",
      "heat + water", "assetwest.com", ""),
    U("C-U02", "Argyle UD", "2BR/1BA furnished", 2, 900, 3100, "heated underground incl.",
      "heat + water", "assetwest.com", ""),
    U("C-U03", "Esquire", "1BR", 1, 650, 2000, "FREE heated underground (current promo)",
      "unknown", "renttruman.com/esquire", "Range up to $2,861"),
    U("C-U03", "Esquire", "2BR/2BA", 2, None, None, "FREE underground (promo)",
      "unknown", "renttruman.com/esquire", ""),
    U("C-U03", "Esquire", "3BR/2BA", 3, 1224, None, "FREE underground (promo)",
      "unknown", "renttruman.com/esquire", ""),
    U("C-U04", "Encore UD", "1BR/1BA", 1, 515, 1775, "extra",
      "heat/water/electricity/internet/furniture incl.",
      "rentencoreud.ca", "Fully furnished option"),
    U("C-U04", "Encore UD", "2BR/2BA", 2, 800, None, "extra",
      "all incl.", "rentencoreud.ca", ""),
    U("C-U04", "Encore UD", "3BR/2BA", 3, 1112, 3400, "extra",
      "all incl.", "rentencoreud.ca", "Up to ~$3,400"),
    U("C-U05", "Capella UD", "2BR/1BA", 2, None, 3100, "underground incl.",
      "heat + water typical", "capella.brookfieldresidential.com",
      "Individual condo listing"),
    U("C-U06", "BRIO", "1BR", 1, 637, 1699, "underground (extra)",
      "select utilities incl.", "rentbrio.com",
      "Range $1,699–$2,199"),
    U("C-U06", "BRIO", "2BR", 2, 1053, 2200, "underground (extra)",
      "select utilities incl.", "rentbrio.com", ""),
    U("C-U07", "Plaza Brentwood", "1BR", 1, None, 1630, "extra", "unknown",
      "rentcanada.com", "Range $1,630–$1,955"),
    U("C-U07", "Plaza Brentwood", "2BR", 2, None, 2410, "extra", "unknown",
      "rentcanada.com", "Range $2,410–$2,855"),
    U("C-U07", "Plaza Brentwood", "3BR", 3, None, 2751, "extra", "unknown",
      "rentcanada.com", ""),
    U("C-U08", "Brentview Tower", "1BR", 1, 527, 1395, "extra",
      "water/heat/cable included", "bwalk.com",
      "Older 1970s Boardwalk stock"),
    U("C-U08", "Brentview Tower", "2BR", 2, 657, 1499, "extra",
      "water/heat/cable included", "bwalk.com", "Range $1,499–$1,649"),
    U("C-U09", "The Hub Calgary", "Studio", 0, None, 1142, "extra (limited)",
      "heat/A/C/internet/laundry included", "campussuites.com",
      "Range $1,142–$1,370 May 2026"),
    U("C-U09", "The Hub Calgary", "Shared room in 2BR", 2, None, 896, "extra",
      "all incl.", "campussuites.com", "Range $896–$1,075 May 2026"),
    U("C-U10", "Varsity Square", "1BR", 1, 580, 1449, "underground + surface",
      "water/electricity/heat included", "rentals.ca",
      "Range $1,449–$1,899"),
    U("C-U10", "Varsity Square", "2BR", 2, 700, 1699, "underground + surface",
      "water/electricity/heat included", "rentals.ca", ""),
    U("C-U10", "Varsity Square", "3BR", 3, None, 2229, "underground + surface",
      "water/electricity/heat included", "rentals.ca", ""),
    U("C-U11", "Varsity Place", "1BR", 1, None, 1299, "surface", "heat+water typical",
      "apartmenthomeliving.com", ""),
    U("C-U11", "Holly Acres", "1BR", 1, None, 1435, "surface", "heat+water typical",
      "apartmenthomeliving.com", ""),
]
# $/sqft formula
for row in cu:
    ws.append(row)
for r in range(2, ws.max_row + 1):
    ws.cell(row=r, column=8, value=f"=IFERROR(G{r}/F{r},\"\")")
    ws.cell(row=r, column=8).number_format = "0.00"
autosize(ws, [12, 10, 22, 22, 8, 8, 14, 8, 28, 36, 28, 40])


# ============================================================
# Amenities Comparison
# ============================================================
ws = wb.create_sheet("Amenities Comparison")
amenities = [
    "In-Suite Laundry", "A/C / Central Cooling", "Dishwasher", "Stainless Appliances",
    "Quartz / Granite Counters", "Vinyl Plank / Hardwood Floors", "Balcony / Patio",
    "Gas BBQ Hookup", "9'+ Ceilings",
    "Heated Underground Parking", "Surface Parking", "EV Charging",
    "Storage Locker", "Bike Storage", "Elevator",
    "Fitness Centre / Gym", "Yoga / Pilates Studio", "Pool", "Hot Tub", "Sauna / Steam",
    "Rooftop Patio / Lounge", "BBQ Area / Outdoor Kitchen",
    "Concierge / On-site Mgmt", "Secure Fob Entry", "Security Cameras",
    "Pet Friendly", "Pet Spa / Dog Wash", "Smoke-Free Building",
    "Furnished Option", "Internet Included", "Heat/Water Included",
]
header = ["Amenity",
          "4SL (MP-001)", "Underwood (MP-002)", "Lynnbrooke (MP-003)", "UXBorough (MP-004)",
          "One Park Central", "Two Park Central", "UPTEN", "The Met",
          "MISSAO", "Mission 17", "Rouleau", "Elva",
          "Aria UD", "Esquire UD", "BRIO Brentwood", "Varsity Square"]
ws.append(header)
style_header_row(ws, 1, len(header))

# Each row: [amenity, 4sl, underwood, lynn, uxb, 1pc, 2pc, upten, met, missao, m17, rouleau, elva, aria, esquire, brio, varsity]
am = {
    "In-Suite Laundry":              ["Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","shared"],
    "A/C / Central Cooling":         ["?","Y","?","Y","?","?","?","?","?","?","Y","?","?","?","?","?"],
    "Dishwasher":                    ["Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","?"],
    "Stainless Appliances":          ["Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","?"],
    "Quartz / Granite Counters":     ["Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","?"],
    "Vinyl Plank / Hardwood Floors": ["Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","?"],
    "Balcony / Patio":               ["Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","?","Y","Y","Y","Y"],
    "Gas BBQ Hookup":                ["?","?","?","Y","?","?","?","?","?","?","?","?","?","?","?","?"],
    "9'+ Ceilings":                  ["Y","Y","?","Y","?","?","Y","?","?","?","?","?","?","Y","?","?"],
    "Heated Underground Parking":    ["Y","Y","?","Y","Y","Y","Y","Y","Y","?","?","Y","?","Y","Y","Y","Y"],
    "Surface Parking":               ["?","?","?","?","?","?","?","?","?","?","?","?","?","?","?","Y"],
    "EV Charging":                   ["?","?","?","Y","?","?","?","?","?","?","Y","?","?","?","?","?"],
    "Storage Locker":                ["?","?","?","?","?","?","?","?","Y","?","Y","?","Y","Y","?","?"],
    "Bike Storage":                  ["?","Y","?","Y","Y","Y","Y","Y","?","?","Y","?","Y","Y","Y","?"],
    "Elevator":                      ["Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y"],
    "Fitness Centre / Gym":          ["Y","Y","?","?","Y","Y","Y","Y","?","?","Y","?","Y","Y","Y","Y"],
    "Yoga / Pilates Studio":         ["?","?","?","Y","?","?","?","?","?","?","?","?","?","?","?","?"],
    "Pool":                          ["?","?","?","?","Y","Y","?","?","?","?","Y","?","?","?","?","Y"],
    "Hot Tub":                       ["?","?","?","?","?","?","?","?","?","?","?","?","?","?","?","?"],
    "Sauna / Steam":                 ["?","?","?","?","?","?","?","?","?","?","?","?","?","?","?","Y"],
    "Rooftop Patio / Lounge":        ["Y","Y","?","Y","Y","Y","Y","?","?","?","Y","?","?","?","Y","?"],
    "BBQ Area / Outdoor Kitchen":    ["Y","?","?","Y","?","Y","?","?","?","Y","?","?","Y","?","Y","?"],
    "Concierge / On-site Mgmt":     ["Y","Y","?","?","Y","Y","?","?","?","?","?","?","?","?","?","?"],
    "Secure Fob Entry":              ["Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y"],
    "Security Cameras":              ["Y","Y","?","Y","Y","Y","Y","Y","?","?","?","?","?","?","Y","Y"],
    "Pet Friendly":                  ["Y","Y","?","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y","Y"],
    "Pet Spa / Dog Wash":            ["?","?","?","Y","Y","?","?","?","?","Y","?","?","?","Y","?","?"],
    "Smoke-Free Building":           ["?","?","?","?","?","?","?","?","?","?","?","?","?","?","?","?"],
    "Furnished Option":              ["?","?","?","?","?","?","?","?","?","?","?","?","?","?","Y","?"],
    "Internet Included":             ["?","Y","?","?","?","?","?","?","?","?","?","?","Y","?","?","?"],
    "Heat/Water Included":           ["?","Y","?","?","?","?","?","Y","?","Y","Y","?","Y","?","?","Y"],
}
for amenity in amenities:
    row = [amenity] + am.get(amenity, ["?"] * (len(header) - 1))
    ws.append(row)
# style amenity column
for r in range(2, ws.max_row + 1):
    ws.cell(row=r, column=1).fill = SECTION_FILL
    ws.cell(row=r, column=1).font = SECTION_FONT
    # green-tint user properties columns 2-5
    for c in range(2, 6):
        ws.cell(row=r, column=c).fill = MY_FILL
autosize(ws, [32] + [14]*4 + [14]*12)


# ============================================================
# Concessions Log
# ============================================================
ws = wb.create_sheet("Concessions Log")
cols = ["Survey Date", "Property", "Property ID / Comp ID", "Concession Type",
        "Details", "Value", "Eligible Units", "Lease Term", "Source", "Notes"]
ws.append(cols)
style_header_row(ws, 1, len(cols))

concessions = [
    # Mine
    [SURVEY_DATE, "UXBorough Living", "MP-004", "Free rent + free parking + reduced deposit",
     "1 month free + 3 months FREE parking + reduced deposit on 13+ month lease",
     "1 mo + 3 mo parking", "All", "13+ month",
     "liveatuxborough.com", "Active May 2026"],
    [SURVEY_DATE, "The Underwood", "MP-002", "Free rent + free parking",
     "1 month free + 3 months free parking", "1 mo + 3 mo parking",
     "select", "13+ month", "liveatunderwood.com",
     "Active May 2026"],
    [SURVEY_DATE, "Fourth Street Lofts (4SL)", "MP-001", "None observed",
     "No active concession indexed publicly", "—", "—", "—",
     "liveat4sl.com", "Recommend phone-verify"],
    [SURVEY_DATE, "Lynnbrooke", "MP-003", "Unknown",
     "Not indexed publicly", "—", "—", "—", "liveatlynnbrooke.com",
     "Recommend phone-verify"],
    # Beltline comps
    [SURVEY_DATE, "UPTEN", "C-B03", "Free rent + reduced deposit + reduced pet fee",
     "2 months free on 15-mo lease; reduced security deposit $1,000; pet fee $50/mo",
     "2 mo free", "select", "15-month", "liveupten.com", "Active May 2026"],
    [SURVEY_DATE, "BLVD Beltline", "C-B04", "Free rent + reduced deposit",
     "2 months free; security deposit as low as $1,000",
     "2 mo free", "select", "unknown", "blvdbeltline.com",
     "Active May 2026; move-in as early as May 9"],
    [SURVEY_DATE, "The Met", "C-B05", "Flash discount",
     "Flash discounted rent on select 2BR/2BA MC1 suites; no move-in fees",
     "varies", "select 2BR/2BA", "unknown", "liveatthemet.com",
     "Call for terms"],
    [SURVEY_DATE, "Skygate Tower (Boardwalk)", "C-B08", "Reduced security deposit",
     "Security deposit as low as $499", "$499 SD", "select", "unknown",
     "bwalk.com", ""],
    [SURVEY_DATE, "Mainstreet Beltline portfolio", "C-B11", "Free early move-in",
     "Free early move-in on rent-ready suites moving in after March 17, 2026",
     "free early move-in", "rent-ready", "12-month", "mainst.biz",
     "Across Beltline cluster"],
    # Mission / LMR comps
    [SURVEY_DATE, "Elva", "C-M04", "Free rent + reduced deposit",
     "Two months free + $499 reduced security deposit",
     "2 mo free + $499 SD", "all", "unknown", "elvayyc.com",
     "Active May 2026"],
    [SURVEY_DATE, "Mission Landing", "C-M05", "Free rent",
     "2 months free on 2BR suites for new residents", "2 mo free",
     "2BR", "unknown", "livemission.ca", "Active May 2026"],
    [SURVEY_DATE, "Mission Riverside", "C-M06", "Free early move-in",
     "Move-in early FREE on rent-ready suites after April 17, 2026, 12-month lease",
     "free early move-in", "rent-ready", "12-month",
     "mainst.biz", ""],
    [SURVEY_DATE, "Mission Apartments", "C-M07", "Free early move-in",
     "Free early move-in after March 17, 2026, 12-month lease",
     "free early move-in", "rent-ready", "12-month", "mainst.biz", ""],
    [SURVEY_DATE, "Avenue Tower", "C-M08", "Free rent + free move-in",
     "Up to 1 month free; free early move-in after April 17, 2026, 12-month lease",
     "up to 1 mo free", "select", "12-month", "mainst.biz", ""],
    [SURVEY_DATE, "Royal Mission", "C-M09", "Reduced deposit + free move-in",
     "$499 security deposit; move-in promo on rent-ready 12-mo lease",
     "$499 SD", "rent-ready", "12-month", "mainst.biz", ""],
    [SURVEY_DATE, "Elbow Mission", "C-M10", "Reduced deposit + free move-in",
     "$499 SD; free move-in on rent-ready after March 17, 2026",
     "$499 SD + free move-in", "rent-ready", "12-month", "mainst.biz", ""],
    [SURVEY_DATE, "Avenue Houses", "C-M11", "Free early move-in",
     "Free move-in on rent-ready suites after Dec 17, 2025, 12-month lease",
     "free early move-in", "rent-ready", "12-month", "mainst.biz", "Still active"],
    [SURVEY_DATE, "Mission on 2nd", "C-M12", "Free early move-in",
     "Free move-in on rent-ready after April 17, 2026, 12-month lease",
     "free early move-in", "rent-ready", "12-month", "mainst.biz", ""],
    [SURVEY_DATE, "Mission 17", "C-M02", "Reduced deposit",
     "Security deposit $999 on 12-month lease", "$999 SD", "all", "12-month",
     "mission17.ca", "No free-rent promo currently"],
    # NW / UD comps
    [SURVEY_DATE, "Esquire (Truman)", "C-U03", "Free rent + free parking + $0 pet fee + free locker",
     "1 month free on 13-month term; FREE underground parking; $0 pet fee; free storage locker",
     "1 mo free + free parking + $0 pet fee", "new leases", "13-month",
     "renttruman.com/esquire", "Aggressive UD promo"],
    [SURVEY_DATE, "Encore UD", "C-U04", "Free rent + $99 deposit",
     "First 2 months free + $99 security deposit", "2 mo free + $99 SD",
     "all", "unknown", "zumper.com", "Per Zumper snippet"],
    [SURVEY_DATE, "BRIO", "C-U06", "Move-in bonus",
     "$250 move-in bonus on select suites", "$250 credit",
     "select", "unknown", "rentbrio.com", ""],
    [SURVEY_DATE, "Plaza Brentwood", "C-U07", "Move-in credit",
     "Up to $750 move-in rental credit on 1-year lease (varies by suite)",
     "up to $750", "varies", "12-month", "rentcanada.com",
     "Active from March 1, 2026"],
    [SURVEY_DATE, "The Hub Calgary", "C-U09", "Free rent",
     "Up to 2 months FREE (conditions apply)", "up to 2 mo free",
     "select", "unknown", "campussuites.com", "Student-cycle focused"],
    [SURVEY_DATE, "Varsity Square", "C-U10", "Reduced deposit",
     "Reduced security deposit $499", "$499 SD", "select", "unknown",
     "rentals.ca", ""],
    [SURVEY_DATE, "Aria UD", "C-U01", "None active",
     "Not currently offering rent specials per Apartments.com", "—",
     "—", "—", "apartments.com", "Per snippet"],
]
for r in concessions:
    ws.append(r)
autosize(ws, [12, 28, 14, 36, 60, 22, 18, 16, 24, 30])


# ============================================================
# Neighborhood Profile
# ============================================================
ws = wb.create_sheet("Neighborhood Profile")
cols = ["Neighborhood", "Quadrant", "Walk Score", "Nearest LRT/BRT",
        "Grocery", "Restaurants / Cafes", "Retail / Shopping",
        "Services", "Recreation", "Highlights", "Concerns"]
ws.append(cols)
style_header_row(ws, 1, len(cols))

neighborhoods = [
    ["Beltline", "SW", "91",
     "Victoria Park/Stampede C-Train; Downtown West/Kerby C-Train; many bus routes",
     "Safeway, Co-op Midtown, multiple independents",
     "17 Ave SW (Red Mile) — 70+ restaurants/cafés (The Beltliner, Sweatered Hen, Red's Diner); The District food hall (Kama, Central, Uzumaki Ramen, Oakberry)",
     "17 Ave SW boutique retail; Mountain Equipment Company nearby; salons/yoga",
     "Banks, post office, medical clinics, dental, vet",
     "Central Memorial Park, Haultain Park; Stampede Park to SE; Bow River pathway",
     "Highest-density walkable inner-city; 13,289 rental units; ~5.6% vacancy; avg rent $1,774",
     "Construction noise from ongoing supply additions; pricing pressure from new luxury supply"],
    ["Lower Mount Royal", "SW", "85+",
     "Buses on 17 Ave SW (3, 6, 7); 10–15 min walk to Victoria Park/Stampede LRT",
     "Safeway Mission (5 min), Sunterra Market downtown (10 min)",
     "17 Ave SW corridor immediately adjacent — full Red Mile dining; Mount Royal Village mall",
     "17 Ave SW boutique retail; Holt Renfrew nearby",
     "Medical/dental clinics on 17 Ave; banks on 4 St SW",
     "Central Memorial Park; Lougheed House; Elbow River pathway",
     "Prestigious heritage neighborhood; quieter than core Beltline; walking distance to 17 Ave nightlife and downtown",
     "Limited purpose-built rental supply; competes with Beltline highrises but offers more low/mid-rise character"],
    ["Mission", "SW", "84–98",
     "Erlton/Stampede LRT (east edge); 39 Ave LRT to south",
     "Safeway Mission, Community Natural Foods (Macleod), Sunterra downtown",
     "4 St SW spine: Shokunin, Joyce on 4th, Vin Room, Yann Patisserie, La Boulangerie, Mercato, Una Pizza, Wurst",
     "4 St SW shops; close to Mount Royal Village",
     "Repsol Sport Centre (50m pool, climbing); banks; clinics",
     "Lindsay Park, Elbow River pathway; Stampede Park 5–10 min",
     "Dense walking neighborhood; Lilac Festival Jun 7, 2026; bike score commonly 97–98",
     "Erlton avg rent down ~9% MoM, 6% YoY per HonestDoor — softening"],
    ["University District / Foothills", "NW", "high (UD core)",
     "Brentwood LRT (~8 min ride); Banff Trail LRT next stop south",
     "Save-On-Foods, Market Wines (UD); Co-op Brentwood nearby",
     "OEB Breakfast Co., Canadian Brewhouse, Cineplex VIP Cinemas (5 VIP auditoriums, 18+)",
     "UD Main Street: 50+ shops along University Ave NW / Kovitz Ave NW; Market Mall (5 min); Northland Village",
     "Foothills Medical Centre, Alberta Children's Hospital, U of C, Tom Baker Cancer Centre, Pet Planet, Scotiabank",
     "Bow River pathway; UD parks; Foothills Athletic Park",
     "Master-planned community (200 acres); proximity to U of C + healthcare; ~6.0% NW vacancy",
     "NW Zone has highest vacancy in Calgary (6.0%, CMHC Oct 2025); Academy (222u) + Scholar (203u) deliver 2027 — supply risk"],
]
for r in neighborhoods:
    ws.append(r)
autosize(ws, [28, 10, 12, 28, 32, 40, 32, 30, 28, 40, 36])


# ============================================================
# Rent Comparison Summary
# ============================================================
ws = wb.create_sheet("Rent Comparison Summary")
cols = ["Survey Date", "My Property", "Unit Type", "My Asking Rent",
        "Comp Median", "Comp Min", "Comp Max",
        "Gap to Median ($)", "Gap to Median (%)", "Concession Pressure",
        "Recommended Action", "Notes"]
ws.append(cols)
style_header_row(ws, 1, len(cols))

# rows: [property, unit, my_rent, comp_med, comp_min, comp_max, concession_pressure, action, notes]
rcs = [
    # 4SL — vs Beltline new-build class-A
    ["4SL", "1BR", 1737, 1730, 1300, 1980,
     "Moderate — 2 of 4 closest comps (UPTEN, BLVD) running 2 mo free",
     "Hold face rent; consider matching 1 mo free for hard-to-lease units",
     "4SL entry $1,737 sits right at median of class-A Beltline comps (1PC $1,700, 2PC $1,699, Arch $1,685, UPTEN $1,865)"],
    ["4SL", "2BR", 2950, 2400, 1450, 3700,
     "Moderate — 2PC and 1PC matching at $2,233; UPTEN 2BR $2,640",
     "Test rent reduction to $2,650–$2,750 or layer 1 mo free promo on slow units",
     "4SL 2BR at $2,950 is ~25% above median; only Two Park Central matches at this finish quality"],
    # Underwood
    ["Underwood", "Studio", 1458, 1458, 850, 1575,
     "Low — Boardwalk Arch ($1,479) and 2PC ($1,458) at parity",
     "Hold; current 1 mo free + 3 mo parking is competitive",
     "Underwood studio at median of new-build set"],
    ["Underwood", "1BR", 1699, 1700, 1100, 1980,
     "Moderate — most close comps offering free rent",
     "Hold face rent; 1 mo free + 3 mo parking promo is already aggressive",
     "Tied with 1PC and 2PC at $1,699–$1,700"],
    ["Underwood", "2BR", 2243, 2243, 1400, 3100,
     "High — UPTEN $2,640 with 2 mo free; BLVD $1,800–$3,100 with 2 mo free; The Arch $2,263",
     "Hold face; consider matching 2 mo free on 13-month for stale units",
     "Underwood already includes select utilities — emphasize in marketing"],
    # Lynnbrooke (vs Beltline + LMR/Mission)
    ["Lynnbrooke", "1BR", None, 1700, 1100, 2025,
     "Moderate — Mainstreet portfolio + Avenue Tower low end; new-build cluster at $1,600–$1,800",
     "Confirm Lynnbrooke 1BR ask; target $1,795–$1,950 to land in upper quartile of comp set",
     "1BR not indexed publicly — verify with leasing office"],
    ["Lynnbrooke", "2BR", 2495, 2360, 1450, 3700,
     "Moderate — Mission Landing 2 mo free; Elva 2 mo free + $499 SD",
     "$2,495 sits ~6% above comp median; defensible given LMR location and 17 Ave proximity; consider 1 mo free on 13-mo if vacancy",
     "Strongest 2BR comps in same band: Rouleau ($2,340–$2,475), Mission 17 ($2,360), Mission Apts ($2,360)"],
    ["Lynnbrooke", "3BR", None, None, None, None,
     "Limited 3BR supply in inner SW",
     "Position at premium; very limited 3BR competition in LMR/Mission — survey UD 3BR (Aria, Esquire, Encore $3,400) as alt pricing reference",
     "Confirm 3BR ask; this is your scarcest product type and warrants the highest $/sqft"],
    # UXBorough vs UD/NW
    ["UXBorough", "1BR", 1805, 1775, 1142, 2000,
     "High — Esquire 1 mo free + free parking; Encore 2 mo free; Plaza $750 credit",
     "Hold face $1,805 — your 1 mo free + 3 mo parking promo matches comp set; emphasize Foothills Med Centre proximity",
     "UXBorough median 1BR $1,600 per Zumper Mar 2026 is below the current asking — track gap"],
    ["UXBorough", "2BR", 1880, 2200, 1499, 2855,
     "Very High — Esquire FREE parking + 1 mo free; Plaza up to $750 credit; Encore 2 mo free",
     "Hold — $1,880 is materially below median; growth opportunity if vacancy supports it",
     "Underpriced vs UD class-A; competitive vs older Brentwood (Brentview $1,499 / BRIO $2,200)"],
    ["UXBorough", "3BR", 2250, 2751, 2229, 3400,
     "Moderate — Aria & Esquire 3BR scarce; Encore 3BR $3,400 with 2 mo free",
     "Test rent increase toward $2,500 for new leases; 3BR is tightest unit type citywide (3.8% vacancy)",
     "Only Plaza, Varsity Square, and Encore offer 3BR comps in NW — UXBorough is well-positioned"],
]
for r in rcs:
    row = [SURVEY_DATE, r[0], r[1], r[2], r[3], r[4], r[5], None, None, r[6], r[7], r[8]]
    ws.append(row)
# gap formulas
for r in range(2, ws.max_row + 1):
    ws.cell(row=r, column=8, value=f"=IFERROR(E{r}-D{r},\"\")")
    ws.cell(row=r, column=9, value=f"=IFERROR((E{r}-D{r})/D{r},\"\")")
    ws.cell(row=r, column=9).number_format = "0.0%"
# style user property column
for r in range(2, ws.max_row + 1):
    for c in range(2, 5):
        ws.cell(row=r, column=c).fill = MY_FILL
autosize(ws, [12, 14, 12, 14, 14, 12, 12, 14, 14, 44, 50, 60])


# ============================================================
# Survey Sources
# ============================================================
ws = wb.create_sheet("Survey Sources")
cols = ["Survey Date", "Source Type", "Source", "URL", "Covers", "Notes"]
ws.append(cols)
style_header_row(ws, 1, len(cols))

sources = [
    # Your property sites
    [SURVEY_DATE, "Property website", "Fourth Street Lofts (4SL)",
     "https://www.liveat4sl.com/", "MP-001", "Returned 403 to fetch; data from indexed snippets"],
    [SURVEY_DATE, "Property website", "The Underwood",
     "https://www.liveatunderwood.com/", "MP-002", "Returned 403 to fetch; data from indexed snippets"],
    [SURVEY_DATE, "Property website", "Lynnbrooke",
     "https://www.liveatlynnbrooke.com/", "MP-003", "Returned 403 to fetch; data from indexed snippets"],
    [SURVEY_DATE, "Property website", "UXBorough Living",
     "https://www.liveatuxborough.com/", "MP-004", "Returned 403 to fetch; data from indexed snippets"],
    # Aggregators
    [SURVEY_DATE, "Aggregator", "Rentals.ca",
     "https://rentals.ca/calgary", "All areas", "Listing portal"],
    [SURVEY_DATE, "Aggregator", "RentFaster.ca",
     "https://www.rentfaster.ca/ab/calgary/", "All areas", "Listing portal"],
    [SURVEY_DATE, "Aggregator", "Apartments.com",
     "https://www.apartments.com/calgary-ab/", "All areas", "Listing portal"],
    [SURVEY_DATE, "Aggregator", "Zumper",
     "https://www.zumper.com/rent-research/calgary-ab", "All areas", "Listing + market data"],
    [SURVEY_DATE, "Aggregator", "Point2Homes",
     "https://www.point2homes.com/CA/Apartment-Buildings/AB/Calgary/", "All areas", "Listing portal"],
    [SURVEY_DATE, "Aggregator", "PadMapper",
     "https://www.padmapper.com/apartments/calgary-ab", "All areas", "Listing portal"],
    [SURVEY_DATE, "Aggregator", "RentCafe",
     "https://www.rentcafe.com/apartments-for-rent/ca/ab/calgary/", "All areas", "Listing portal"],
    # Beltline comps
    [SURVEY_DATE, "Comp website", "One Park Central", "https://www.oneparkcentral.com/", "C-B01", ""],
    [SURVEY_DATE, "Comp website", "Two Park Central", "https://www.twoparkcentral.com/", "C-B02", ""],
    [SURVEY_DATE, "Comp website", "UPTEN", "https://www.liveupten.com/", "C-B03", ""],
    [SURVEY_DATE, "Comp website", "BLVD Beltline", "https://www.blvdbeltline.com/", "C-B04", ""],
    [SURVEY_DATE, "Comp website", "The Met", "https://www.liveatthemet.com/", "C-B05", ""],
    [SURVEY_DATE, "Comp website", "Boardwalk Calgary", "https://www.bwalk.com/en-ca/apartments-for-rent-in-calgary", "C-B06–B10, C-U06, C-U08", "Includes The Arch, Broadway Centre, Skygate, Brentview, BRIO"],
    [SURVEY_DATE, "Comp website", "Mainstreet Equity", "https://www.mainst.biz/apartments/calgary", "C-B11, C-M06–M12", "Beltline + Mission portfolio"],
    [SURVEY_DATE, "Comp website", "Battistella", "https://www.battistella.ca/rent/", "C-B16, C-B18", "Nude + INK"],
    [SURVEY_DATE, "Comp website", "West Village Towers", "https://westvillagetowers.com/", "C-B17", ""],
    # Mission
    [SURVEY_DATE, "Comp website", "MISSAO", "https://www.missao.ca/", "C-M01", ""],
    [SURVEY_DATE, "Comp website", "Mission 17", "https://www.mission17.ca/", "C-M02", ""],
    [SURVEY_DATE, "Comp website", "Rouleau (QuadReal)", "https://quadrealresidential.com/calgary/rouleau/", "C-M03", ""],
    [SURVEY_DATE, "Comp website", "Elva", "https://www.elvayyc.com/", "C-M04", ""],
    [SURVEY_DATE, "Comp website", "Mission Landing", "https://livemission.ca/", "C-M05", ""],
    # UD / NW
    [SURVEY_DATE, "Comp website", "Aria Calgary", "https://www.ariacalgary.ca/", "C-U01", ""],
    [SURVEY_DATE, "Comp website", "Argyle UD (AssetWest)", "https://assetwest.com/properties/the-argyle-at-university-district/", "C-U02", ""],
    [SURVEY_DATE, "Comp website", "Esquire (Truman)", "https://renttruman.com/esquire/", "C-U03", ""],
    [SURVEY_DATE, "Comp website", "Encore UD", "https://rentencoreud.ca/", "C-U04", ""],
    [SURVEY_DATE, "Comp website", "Capella UD", "https://capella.brookfieldresidential.com/", "C-U05", ""],
    [SURVEY_DATE, "Comp website", "BRIO", "https://www.rentbrio.com/", "C-U06", ""],
    [SURVEY_DATE, "Comp website", "Plaza Brentwood", "https://www.rentcanada.com/calgary-ab/5055-northland-drive/62001", "C-U07", ""],
    [SURVEY_DATE, "Comp website", "The Hub Calgary", "https://campussuites.com/projects/the-hub/", "C-U09", ""],
    [SURVEY_DATE, "Comp website", "Academy by Truman (pipeline)", "https://renttruman.com/academy/", "C-U12", "Not yet leasing"],
    [SURVEY_DATE, "Comp website", "Scholar UCPG+Truman (pipeline)", "https://renttruman.com/scholar/", "C-U13", "Not yet leasing"],
    [SURVEY_DATE, "Market data", "CMHC Rental Market Reports",
     "https://www.cmhc-schl.gc.ca/professionals/housing-markets-data-and-research/market-reports/rental-market-reports-major-centres",
     "Calgary market context", "Vacancy 5.0% Oct 2025; NW 6.0%"],
    [SURVEY_DATE, "Market data", "Zumper Calgary Research",
     "https://www.zumper.com/rent-research/calgary-ab", "Calgary medians", ""],
    [SURVEY_DATE, "Market data", "UrbanLease Calgary Market",
     "https://www.urbanlease.ca/calgary-rental-market", "Calgary trends", ""],
    [SURVEY_DATE, "Market data", "HonestDoor Erlton",
     "https://www.honestdoor.com/cities/ab/calgary/erlton", "Erlton/Mission trends",
     "Erlton avg rent down ~9% MoM, 6% YoY"],
]
for r in sources:
    ws.append(r)
autosize(ws, [12, 18, 32, 70, 24, 40])


# move README first
wb.move_sheet("README", offset=-wb.sheetnames.index("README"))

out = "/home/user/Calgary-rental-market-survey/Calgary_Rental_Market_Survey_2026-05-19.xlsx"
wb.save(out)
print(f"Saved: {out}")
