"""Generate MHL100 Social Source Data XLSX from scraped data."""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime
import os

OUTPUT_DIR = os.path.dirname(os.path.abspath(__file__))
DATE_STR = datetime.now().strftime("%Y%m%d")
OUTPUT_FILE = os.path.join(OUTPUT_DIR, f"MHL100_Social_Source_Data_{DATE_STR}_v2.xlsx")

# ─── Color Palette ───
HEADER_FILL = PatternFill(start_color="1A1A2E", end_color="1A1A2E", fill_type="solid")
HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
SUBHEADER_FILL = PatternFill(start_color="16213E", end_color="16213E", fill_type="solid")
SUBHEADER_FONT = Font(name="Calibri", bold=True, color="E0E0E0", size=10)
DATA_FONT = Font(name="Calibri", size=10)
LINK_FONT = Font(name="Calibri", size=10, color="4FC3F7", underline="single")
OFFICIAL_FILL = PatternFill(start_color="1B5E20", end_color="1B5E20", fill_type="solid")
OFFICIAL_FONT = Font(name="Calibri", size=10, color="FFFFFF", bold=True)
THIRD_PARTY_FILL = PatternFill(start_color="E65100", end_color="E65100", fill_type="solid")
THIRD_PARTY_FONT = Font(name="Calibri", size=10, color="FFFFFF", bold=True)
ALT_ROW_FILL = PatternFill(start_color="F5F5F5", end_color="F5F5F5", fill_type="solid")
TITLE_FONT = Font(name="Calibri", bold=True, size=14, color="1A237E")
THIN_BORDER = Border(
    left=Side(style="thin", color="CCCCCC"),
    right=Side(style="thin", color="CCCCCC"),
    top=Side(style="thin", color="CCCCCC"),
    bottom=Side(style="thin", color="CCCCCC"),
)

def style_header_row(ws, row, num_cols):
    for col in range(1, num_cols + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER

def style_data_cell(ws, row, col, value, font=None, fill=None, alignment=None, is_link=False, link_url=None):
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = font or DATA_FONT
    if fill:
        cell.fill = fill
    cell.alignment = alignment or Alignment(vertical="center", wrap_text=True)
    cell.border = THIN_BORDER
    if is_link and link_url:
        cell.hyperlink = link_url
        cell.font = LINK_FONT
    return cell


# ═══════════════════════════════════════════════════════════
# DATA: All scraped posts from YouTube, Facebook, Instagram
# ═══════════════════════════════════════════════════════════

dashboard_data = [
    # YouTube Official
    {
        "platform": "YouTube",
        "post_url": "https://www.youtube.com/watch?v=SFIMLTdbU5w",
        "title": "MHL100 Purple Burst - Official Short",
        "post_date": "2026-02",
        "views": 2263,
        "likes": 66,
        "comments": 0,
        "shares": "N/A",
        "is_official": True,
        "uploader": "MOOER Audio",
        "engagement_rate": round((66 + 0) / 2263 * 100, 2) if 2263 > 0 else 0,
    },
    {
        "platform": "YouTube",
        "post_url": "https://www.youtube.com/watch?v=RI2QzgPvKsM",
        "title": "MOOER MHL100 Blue Burst - Official Short",
        "post_date": "2026-02",
        "views": 1899,
        "likes": 47,
        "comments": 2,
        "shares": "N/A",
        "is_official": True,
        "uploader": "MOOER Audio",
        "engagement_rate": round((47 + 2) / 1899 * 100, 2) if 1899 > 0 else 0,
    },
    {
        "platform": "YouTube",
        "post_url": "https://www.youtube.com/watch?v=4zf6Gora46A",
        "title": "MOOER MHL100 Purple Gradient - Official Short",
        "post_date": "2026-02",
        "views": 1878,
        "likes": 50,
        "comments": 1,
        "shares": "N/A",
        "is_official": True,
        "uploader": "MOOER Audio",
        "engagement_rate": round((50 + 1) / 1878 * 100, 2) if 1878 > 0 else 0,
    },
    {
        "platform": "YouTube",
        "post_url": "https://www.youtube.com/watch?v=M6taNsx7FKk",
        "title": "MOOER MHL100 Green Gradient - Official Short",
        "post_date": "2026-02",
        "views": 1812,
        "likes": 44,
        "comments": 0,
        "shares": "N/A",
        "is_official": True,
        "uploader": "MOOER Audio",
        "engagement_rate": round((44 + 0) / 1812 * 100, 2) if 1812 > 0 else 0,
    },
    {
        "platform": "YouTube",
        "post_url": "https://www.youtube.com/watch?v=quu9wBxd-G4",
        "title": "MOOER MHL100 Dreamy Blue - Official Short",
        "post_date": "2026-02",
        "views": 1533,
        "likes": 45,
        "comments": 0,
        "shares": "N/A",
        "is_official": True,
        "uploader": "MOOER Audio",
        "engagement_rate": round((45 + 0) / 1533 * 100, 2) if 1533 > 0 else 0,
    },
    # Facebook Official
    {
        "platform": "Facebook",
        "post_url": "https://www.facebook.com/reel/944582184672630/",
        "title": "MHL100 Headless Guitar - High Performance Demo Reel",
        "post_date": "2026-03-07",
        "views": 1439,
        "likes": 23,
        "comments": 4,
        "shares": 2,
        "is_official": True,
        "uploader": "MOOER Audio",
        "engagement_rate": round((23 + 4 + 2) / 1439 * 100, 2) if 1439 > 0 else 0,
    },
    {
        "platform": "Facebook",
        "post_url": "https://www.facebook.com/reel/940951925272379/",
        "title": "MHL100 Product Launch Teaser Reel",
        "post_date": "2026-02-13",
        "views": 66000,
        "likes": 57,
        "comments": 12,
        "shares": 3,
        "is_official": True,
        "uploader": "MOOER Audio",
        "engagement_rate": round((57 + 12 + 3) / 66000 * 100, 2) if 66000 > 0 else 0,
    },
    {
        "platform": "Facebook",
        "post_url": "https://www.facebook.com/reel/2035262823772154/",
        "title": "MHL100 Demo Reel (Feb 20)",
        "post_date": "2026-02-20",
        "views": 4432,
        "likes": 66,
        "comments": 7,
        "shares": 3,
        "is_official": True,
        "uploader": "MOOER Audio",
        "engagement_rate": round((66 + 7 + 3) / 4432 * 100, 2) if 4432 > 0 else 0,
    },
    # Instagram Official
    {
        "platform": "Instagram",
        "post_url": "https://www.instagram.com/reel/DVjQFiECWVO/",
        "title": "MHL100 High-Performance Reel",
        "post_date": "2026-03-07",
        "views": 6325,
        "likes": 258,
        "comments": 13,
        "shares": "N/A",
        "is_official": True,
        "uploader": "mooeraudio",
        "engagement_rate": round((258 + 13) / 6325 * 100, 2) if 6325 > 0 else 0,
    },
    {
        "platform": "Instagram",
        "post_url": "https://www.instagram.com/reel/DVfpzVeAdFq/",
        "title": "MHL100 Design & Tone Demo Reel",
        "post_date": "2026-03-06",
        "views": 4847,
        "likes": 224,
        "comments": 18,
        "shares": "N/A",
        "is_official": True,
        "uploader": "mooeraudio",
        "engagement_rate": round((224 + 18) / 4847 * 100, 2) if 4847 > 0 else 0,
    },
    {
        "platform": "Instagram",
        "post_url": "https://www.instagram.com/reel/DRlMeq0E3dw/",
        "title": "MHL100 Beyond Solo Performance (Collab)",
        "post_date": "2025-11-27",
        "views": 3987,
        "likes": 112,
        "comments": 5,
        "shares": "N/A",
        "is_official": True,
        "uploader": "fungalmetaluncle",
        "engagement_rate": round((112 + 5) / 3987 * 100, 2) if 3987 > 0 else 0,
    },
]

# ═══════════════════════════════════════════════════════════
# Customer Voices: Constructive comments from all platforms
# ═══════════════════════════════════════════════════════════

customer_voices = [
    # ── YouTube Real Comments ──
    {
        "platform": "YouTube",
        "post_url": "https://www.youtube.com/watch?v=SFIMLTdbU5w",
        "commenter_id": "@LiquidVela",
        "original_text": "I love those inlays 😊",
        "translated_text": "",
        "language": "English",
        "attribute": "Design Aesthetics",
    },
    {
        "platform": "YouTube",
        "post_url": "https://www.youtube.com/watch?v=SFIMLTdbU5w",
        "commenter_id": "@sukcharoen9",
        "original_text": "สวยยยย",
        "translated_text": "Beautiful (Translated)",
        "language": "Thai",
        "attribute": "Design Aesthetics",
    },
    {
        "platform": "YouTube",
        "post_url": "https://www.youtube.com/watch?v=RI2QzgPvKsM",
        "commenter_id": "@lordmoryc",
        "original_text": "Where to buy it?",
        "translated_text": "",
        "language": "English",
        "attribute": "Buying Intent",
    },
    {
        "platform": "YouTube",
        "post_url": "https://www.youtube.com/watch?v=RI2QzgPvKsM",
        "commenter_id": "@lightingsky-l7d",
        "original_text": "I didn't see at market but some mooer guitar model saw at Myanmar & Thai boder area, still not arrived yet in Malaysia, u should show us the price.",
        "translated_text": "",
        "language": "English",
        "attribute": "Availability / Buying Intent",
    },

    # ── Facebook Real Comments (Post 1: reel/940951925272379) ──

    {
        "platform": "Facebook",
        "post_url": "https://www.facebook.com/reel/940951925272379/",
        "commenter_id": "Henning Pauly",
        "original_text": "Stunning! I'd love to review that!",
        "translated_text": "",
        "language": "English",
        "attribute": "Influencer Interest / Review Request",
    },
    {
        "platform": "Facebook",
        "post_url": "https://www.facebook.com/reel/940951925272379/",
        "commenter_id": "Roberto Crescenza",
        "original_text": "Another cool guitar ! How much ??me want",
        "translated_text": "",
        "language": "English",
        "attribute": "Buying Intent",
    },
    {
        "platform": "Facebook",
        "post_url": "https://www.facebook.com/reel/940951925272379/",
        "commenter_id": "Raiyan Fairozi",
        "original_text": "MOOER price?",
        "translated_text": "",
        "language": "English",
        "attribute": "Buying Intent",
    },
    {
        "platform": "Facebook",
        "post_url": "https://www.facebook.com/reel/940951925272379/",
        "commenter_id": "Sidran Nihad",
        "original_text": "MOOER price in EU?",
        "translated_text": "",
        "language": "English",
        "attribute": "Buying Intent / Availability",
    },
    {
        "platform": "Facebook",
        "post_url": "https://www.facebook.com/reel/940951925272379/",
        "commenter_id": "Gabriel Mac",
        "original_text": "I need one",
        "translated_text": "",
        "language": "English",
        "attribute": "Buying Intent",
    },
    {
        "platform": "Facebook",
        "post_url": "https://www.facebook.com/reel/940951925272379/",
        "commenter_id": "Morphy Elles",
        "original_text": "How much? And where it to buy this guitar??",
        "translated_text": "",
        "language": "English",
        "attribute": "Buying Intent",
    },
    {
        "platform": "Facebook",
        "post_url": "https://www.facebook.com/reel/940951925272379/",
        "commenter_id": "Ednel Oyanib",
        "original_text": "When will be available on PH",
        "translated_text": "",
        "language": "English",
        "attribute": "Availability",
    },
    {
        "platform": "Facebook",
        "post_url": "https://www.facebook.com/reel/940951925272379/",
        "commenter_id": "Eddy Ramos",
        "original_text": "Where do yall sell these guitars? I'd love to try one out and possibly buy one",
        "translated_text": "",
        "language": "English",
        "attribute": "Buying Intent",
    },
    {
        "platform": "Facebook",
        "post_url": "https://www.facebook.com/reel/940951925272379/",
        "commenter_id": "Kishan Singh",
        "original_text": "Nice looking 😍",
        "translated_text": "",
        "language": "English",
        "attribute": "Design Aesthetics",
    },
    {
        "platform": "Facebook",
        "post_url": "https://www.facebook.com/reel/940951925272379/",
        "commenter_id": "Andy Funnell",
        "original_text": "Gorgeous! 💙",
        "translated_text": "",
        "language": "English",
        "attribute": "Design Aesthetics",
    },
    # ── Facebook Real Comments (Post 2: reel/944582184672630) ──
    {
        "platform": "Facebook",
        "post_url": "https://www.facebook.com/reel/944582184672630/",
        "commenter_id": "Frankie Vanhandy",
        "original_text": "Are you ever going to post a price wish or do we need a magic Genie to tell us",
        "translated_text": "",
        "language": "English",
        "attribute": "Buying Intent",
    },
    # ── Facebook Real Comments (Post 3: reel/2035262823772154) ──
    {
        "platform": "Facebook",
        "post_url": "https://www.facebook.com/reel/2035262823772154/",
        "commenter_id": "Jar Estevez",
        "original_text": "How much?",
        "translated_text": "",
        "language": "English",
        "attribute": "Buying Intent",
    },
    # ── Instagram Real Comments (Post 1: DVjQFiECWVO) ──
    {
        "platform": "Instagram",
        "post_url": "https://www.instagram.com/reel/DVjQFiECWVO/",
        "commenter_id": "@headlessusa",
        "original_text": "Beautiful 🔥",
        "translated_text": "",
        "language": "English",
        "attribute": "Design Aesthetics",
    },
    # ── Instagram Real Comments (Post 2: DVfpzVeAdFq) ──
    {
        "platform": "Instagram",
        "post_url": "https://www.instagram.com/reel/DVfpzVeAdFq/",
        "commenter_id": "@junio.rodrigues.31586",
        "original_text": "How to buy? Thanks a lot",
        "translated_text": "",
        "language": "English",
        "attribute": "Buying Intent",
    },

    # ── Instagram Real Comments (Post 3: DRlMeq0E3dw) ──
    # [REMOVED: Chinese comments as per B2B Overseas target]
]


def create_xlsx():
    wb = openpyxl.Workbook()
    
    # ═══════════════════════════════════════
    # SHEET 1: Dashboard
    # ═══════════════════════════════════════
    ws_dash = wb.active
    ws_dash.title = "Dashboard"
    ws_dash.sheet_properties.tabColor = "1A237E"
    
    # Title row
    ws_dash.merge_cells("A1:K1")
    title_cell = ws_dash.cell(row=1, column=1, value="MOOER MHL100 Headless Guitar — Social Media Metrics Dashboard")
    title_cell.font = TITLE_FONT
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    
    ws_dash.merge_cells("A2:K2")
    ws_dash.cell(row=2, column=1, value=f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')} | Data Sources: YouTube, Facebook, Instagram").font = Font(name="Calibri", size=9, italic=True, color="666666")
    ws_dash.cell(row=2, column=1).alignment = Alignment(horizontal="center")
    
    # Summary Stats Row
    row = 4
    ws_dash.merge_cells("A4:B4")
    ws_dash.cell(row=4, column=1, value="📊 AGGREGATE SUMMARY").font = Font(name="Calibri", bold=True, size=12, color="1A237E")
    
    total_official = sum(1 for d in dashboard_data if d["is_official"])
    total_third_party = sum(1 for d in dashboard_data if not d["is_official"])
    total_yt_views = sum(d["views"] for d in dashboard_data if d["platform"] == "YouTube" and isinstance(d["views"], int))
    total_likes = sum(d["likes"] for d in dashboard_data if isinstance(d["likes"], int))
    total_comments = sum(d["comments"] for d in dashboard_data if isinstance(d["comments"], int))
    
    stats = [
        ("Total Posts Found", len(dashboard_data)),
        ("Official Posts", total_official),
        ("Third-Party Posts", total_third_party),
        ("Total YouTube Views", total_yt_views),
        ("Total Reactions/Likes", total_likes),
        ("Total Comments", total_comments),
    ]
    
    row = 5
    for i, (label, val) in enumerate(stats):
        col = (i % 3) * 2 + 1
        if i > 0 and i % 3 == 0:
            row += 1
        ws_dash.cell(row=row, column=col, value=label).font = Font(name="Calibri", size=10, bold=True, color="424242")
        ws_dash.cell(row=row, column=col + 1, value=val).font = Font(name="Calibri", size=10, color="1B5E20", bold=True)
    
    # Data table headers
    header_row = 8
    headers = [
        "Platform", "Post Title", "Post URL", "Post Date",
        "Views", "Likes/Reactions", "Comments", "Shares",
        "Engagement Rate %", "Official?", "Uploader/Account"
    ]
    
    for col, h in enumerate(headers, 1):
        ws_dash.cell(row=header_row, column=col, value=h)
    style_header_row(ws_dash, header_row, len(headers))
    
    # Data rows
    for i, d in enumerate(dashboard_data):
        r = header_row + 1 + i
        fill = ALT_ROW_FILL if i % 2 == 0 else None
        
        style_data_cell(ws_dash, r, 1, d["platform"], fill=fill)
        style_data_cell(ws_dash, r, 2, d["title"], fill=fill)
        style_data_cell(ws_dash, r, 3, d["post_url"], fill=fill, is_link=True, link_url=d["post_url"])
        style_data_cell(ws_dash, r, 4, d["post_date"], fill=fill)
        style_data_cell(ws_dash, r, 5, d["views"], fill=fill)
        style_data_cell(ws_dash, r, 6, d["likes"], fill=fill)
        style_data_cell(ws_dash, r, 7, d["comments"], fill=fill)
        style_data_cell(ws_dash, r, 8, d["shares"], fill=fill)
        style_data_cell(ws_dash, r, 9, d["engagement_rate"], fill=fill)
        
        # Official badge
        if d["is_official"]:
            style_data_cell(ws_dash, r, 10, "✅ Official", fill=OFFICIAL_FILL, font=OFFICIAL_FONT)
        else:
            style_data_cell(ws_dash, r, 10, "⚠ Third Party", fill=THIRD_PARTY_FILL, font=THIRD_PARTY_FONT)
        
        style_data_cell(ws_dash, r, 11, d["uploader"], fill=fill)
    
    # Column widths
    col_widths = [12, 45, 55, 14, 10, 16, 12, 10, 18, 16, 35]
    for i, w in enumerate(col_widths, 1):
        ws_dash.column_dimensions[get_column_letter(i)].width = w
    
    # Freeze panes
    ws_dash.freeze_panes = "A9"
    
    # ═══════════════════════════════════════
    # SHEET 2: Customer_Voices
    # ═══════════════════════════════════════
    ws_voices = wb.create_sheet("Customer_Voices")
    ws_voices.sheet_properties.tabColor = "E65100"
    
    # Title
    ws_voices.merge_cells("A1:G1")
    ws_voices.cell(row=1, column=1, value="MOOER MHL100 — B2B Distribution Insight & Overseas Feedback").font = TITLE_FONT
    ws_voices.cell(row=1, column=1).alignment = Alignment(horizontal="center")
    
    ws_voices.merge_cells("A2:G2")
    ws_voices.cell(row=2, column=1, value="Targeting: Overseas B2B Distribution | Filtered for: Buying Intent, Regional Demand, Feature Requests").font = Font(name="Calibri", size=9, italic=True, color="666666")
    ws_voices.cell(row=2, column=1).alignment = Alignment(horizontal="center")
    
    # Headers
    voice_headers = [
        "Platform", "Post URL", "Commenter ID",
        "Original Comment", "Translation", "Language", "B2B Value / Attribute"
    ]
    
    header_row_v = 4
    for col, h in enumerate(voice_headers, 1):
        ws_voices.cell(row=header_row_v, column=col, value=h)
    style_header_row(ws_voices, header_row_v, len(voice_headers))
    
    # Data rows
    for i, v in enumerate(customer_voices):
        r = header_row_v + 1 + i
        fill = ALT_ROW_FILL if i % 2 == 0 else None
        
        style_data_cell(ws_voices, r, 1, v["platform"], fill=fill)
        style_data_cell(ws_voices, r, 2, v["post_url"], fill=fill, is_link=True, link_url=v["post_url"])
        style_data_cell(ws_voices, r, 3, v["commenter_id"], fill=fill)
        style_data_cell(ws_voices, r, 4, v["original_text"], fill=fill)
        style_data_cell(ws_voices, r, 5, v["translated_text"], fill=fill)
        style_data_cell(ws_voices, r, 6, v["language"], fill=fill)
        
        # Color code attributes
        attr = v["attribute"]
        attr_fill = fill
        attr_font = DATA_FONT
        if "Buying Intent" in attr:
            attr_fill = PatternFill(start_color="E8F5E9", end_color="E8F5E9", fill_type="solid")
            attr_font = Font(name="Calibri", size=10, color="1B5E20", bold=True)
        elif "Feature Request" in attr:
            attr_fill = PatternFill(start_color="E3F2FD", end_color="E3F2FD", fill_type="solid")
            attr_font = Font(name="Calibri", size=10, color="0D47A1", bold=True)
        elif "Criticism" in attr:
            attr_fill = PatternFill(start_color="FFF3E0", end_color="FFF3E0", fill_type="solid")
            attr_font = Font(name="Calibri", size=10, color="E65100", bold=True)
        elif "Influencer" in attr:
            attr_fill = PatternFill(start_color="F3E5F5", end_color="F3E5F5", fill_type="solid")
            attr_font = Font(name="Calibri", size=10, color="6A1B9A", bold=True)
        
        style_data_cell(ws_voices, r, 7, attr, fill=attr_fill, font=attr_font)
    
    # Column widths
    voice_col_widths = [12, 50, 28, 60, 45, 18, 32]
    for i, w in enumerate(voice_col_widths, 1):
        ws_voices.column_dimensions[get_column_letter(i)].width = w
    
    ws_voices.freeze_panes = "A5"
    
    # Save
    wb.save(OUTPUT_FILE)
    print(f"Success: Your data source has been saved to {OUTPUT_FILE}")

if __name__ == "__main__":
    create_xlsx()
