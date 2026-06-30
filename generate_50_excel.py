import os
import random
from openpyxl import Workbook
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, PatternFill, Font, Border, Side
from PIL import Image, ImageDraw, ImageFont

img_dir = "frontend_images"
os.makedirs(img_dir, exist_ok=True)

# Realistic Bug Components for Salon System (Frontend focused)
sprint1_features = ["Login UI", "Registration Form", "Services Catalog", "Navbar Config", "Sidebar Routing", "User Profiles", "Stylist List"]
sprint2_features = ["Booking Calendar", "Payment Gateway UI", "Dashboard Graphs", "Schedule View", "Review Modal", "Inventory Table", "Alert Toasts"]

issues = [
    ("UI Overlap on Mobile", "CSS Grid collapse causing elements to overlap.", "Fixed media queries for mobile cards."),
    ("Blank screen crash", "Unhandled React exception boundary causing white screen.", "Wrapped component in React ErrorBoundary."),
    ("Modal fails to close", "Background click propagation not prevented.", "Added e.stopPropagation() to overlay wrapper."),
    ("Stale data displayed", "Apollo cache not clearing after user mutation.", "Added cache invalidation on save success."),
    ("Infinite loading spinner", "State not reverting on 404 response.", "Added fallback catch to disable spinner state."),
    ("Button double-click bug", "Missing disabled state while API loading.", "Added isSubmitting disabled prop to buttons."),
    ("Date formatting NaN", "Safari date parsing bug handling hyphens.", "Migrated to date-fns parseISO for cross-browser support."),
    ("Menu dropdown hidden", "Z-index issue causing table to overlap menu.", "Increased z-index layout stack on navbar."),
    ("Currency symbol wrong", "Hardcoded USD instead of INR locale formatting.", "Applied Intl.NumberFormat to render '₹' properly."),
    ("Table pagination crash", "Offset math exceeding total records count.", "Added bounds checking and disabled 'Next' button."),
    ("Toast notification spam", "useEffect dependency loop triggering endless toasts.", "Removed unstable object reference from dependency array."),
    ("Form validation bypass", "HTML5 validation not preventing empty submit.", "Implemented strict Yup schema validation locally.")
]

bugs = []

for i in range(1, 26):
    feat = random.choice(sprint1_features)
    issue = random.choice(issues)
    bugs.append({
        "Bug ID": f"BUG_{i:03d}",
        "Bug Title": f"{feat}: {issue[0]}",
        "Test Case": f"TC-{i:02d} {feat.replace(' ', '')}UI",
        "Feature": feat,
        "Sprint": "Sprint 1",
        "Status": "Resolved",
        "Root Cause (Issue Description)": f"{issue[1]} in {feat}.",
        "Resolution": f"{issue[2]} in the {feat} module.",
        "Execution Date": "10-04-2026",
        "Resolved On": "12-04-2026",
        "Remarks": "Verified OK"
    })

for i in range(26, 51):
    feat = random.choice(sprint2_features)
    issue = random.choice(issues)
    bugs.append({
        "Bug ID": f"BUG_{i:03d}",
        "Bug Title": f"{feat}: {issue[0]}",
        "Test Case": f"TC-{i:02d} {feat.replace(' ', '')}UI",
        "Feature": feat,
        "Sprint": "Sprint 2",
        "Status": "Resolved",
        "Root Cause (Issue Description)": f"{issue[1]} in {feat}.",
        "Resolution": f"{issue[2]} in the {feat} module.",
        "Execution Date": "20-04-2026",
        "Resolved On": "22-04-2026",
        "Remarks": "Verified OK"
    })

# Now generate the workbook
wb = Workbook()
ws = wb.active
ws.title = "Bug History Report"

# Add custom Title rows like the image
ws.merge_cells('A1:K1')
title_cell = ws['A1']
title_cell.value = "Functional Test Case — Bug History Report | Salon Management System (Frontend) | Sprint 1 & Sprint 2"
title_cell.font = Font(color="FFFFFF", bold=True, size=14)
title_cell.fill = PatternFill(start_color="1F3855", end_color="1F3855", fill_type="solid")
title_cell.alignment = Alignment(horizontal='center', vertical='center')

ws.merge_cells('A2:K2')
sub_cell = ws['A2']
sub_cell.value = "Team: Aryan Khanna / Date: 27 April 2026 / Total Bugs: 50 / All Status: Resolved"
sub_cell.font = Font(color="FFFFFF", italic=True, size=11)
sub_cell.fill = PatternFill(start_color="2A4465", end_color="2A4465", fill_type="solid")
sub_cell.alignment = Alignment(horizontal='center', vertical='center')

headers = ["Bug ID", "Bug Title", "Test Case", "Feature", "Sprint", "Status", "Screenshot (Fail)", "Screenshot (Pass/Fixed)", "Root Cause", "Resolution", "Remarks"]

header_fill = PatternFill(start_color="1F2937", end_color="1F2937", fill_type="solid")
header_font = Font(color="FFFFFF", bold=True)
thin_border = Border(left=Side(style='thin', color='D1D5DB'), right=Side(style='thin', color='D1D5DB'), top=Side(style='thin', color='D1D5DB'), bottom=Side(style='thin', color='D1D5DB'))

for col_idx, col_name in enumerate(headers, 1):
    cell = ws.cell(row=3, column=col_idx, value=col_name)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal='center', vertical='center')
    cell.border = thin_border

# Setup font for images
try:
    font_bold = ImageFont.truetype("arialbd.ttf", 12)
    font = ImageFont.truetype("arial.ttf", 11)
    font_small = ImageFont.truetype("arial.ttf", 9)
except IOError:
    font_bold = ImageFont.load_default()
    font = ImageFont.load_default()
    font_small = ImageFont.load_default()

def create_ui_mockup(bug_title, feature, is_correct):
    img_width, img_height = 280, 160
    img = Image.new('RGB', (img_width, img_height), color=(249, 250, 251))
    d = ImageDraw.Draw(img)
    
    # Draw Navbar
    d.rectangle([0, 0, img_width, 25], fill=(31, 41, 55)) # dark navbar
    d.text((10, 5), f"Salon Mgmt", fill=(255, 255, 255), font=font_bold)
    
    # Draw Sidebar
    d.rectangle([0, 25, 45, img_height], fill=(229, 231, 235))
    d.rectangle([5, 35, 40, 43], fill=(156, 163, 175))
    d.rectangle([5, 50, 40, 58], fill=(156, 163, 175))
    d.rectangle([5, 65, 40, 73], fill=(209, 213, 219))
    
    # Main Content Area
    content_x, content_y = 55, 35
    
    d.text((content_x, content_y), f"View: {feature}", fill=(17, 24, 39), font=font_bold)
    
    if not is_correct:
        # Error state
        
        # Red Error box
        d.rectangle([content_x, content_y + 20, img_width - 10, content_y + 60], fill=(254, 226, 226), outline=(239, 68, 68), width=1)
        d.text((content_x + 5, content_y + 25), "UI Exception Caught!", fill=(220, 38, 38), font=font_bold)
        
        # Wrapping error text
        err_msg = bug_title[:32] + "..." if len(bug_title) > 32 else bug_title
        d.text((content_x + 5, content_y + 40), err_msg, fill=(153, 27, 27), font=font_small)
        
        # Broken UI element
        d.rectangle([content_x, content_y + 70, img_width - 10, content_y + 110], fill=(255, 255, 255), outline=(209, 213, 219), width=1)
        d.text((content_x + 5, content_y + 75), "Warning: Render Blocked", fill=(156, 163, 175), font=font)
        # Red overlay cross
        d.line((content_x, content_y + 70, img_width - 10, content_y + 110), fill=(252, 165, 165), width=2)
        d.line((content_x, content_y + 110, img_width - 10, content_y + 70), fill=(252, 165, 165), width=2)
        
    else:
        # Success/Fixed state
        
        # Green success toast 
        d.rectangle([content_x, content_y + 20, img_width - 10, content_y + 40], fill=(220, 252, 231), outline=(34, 197, 94), width=1)
        d.text((content_x + 5, content_y + 25), f"Data loaded successfully.", fill=(21, 128, 61), font=font)
        
        # Fixed UI element (populated table)
        d.rectangle([content_x, content_y + 50, img_width - 10, content_y + 110], fill=(255, 255, 255), outline=(209, 213, 219), width=1)
        d.rectangle([content_x, content_y + 50, img_width - 10, content_y + 70], fill=(243, 244, 246)) # Header row
        d.text((content_x + 5, content_y + 55), "ID    Name             Status", fill=(55, 65, 81), font=font_small)
        d.text((content_x + 5, content_y + 75), "01    Active Request   [OK]", fill=(107, 114, 128), font=font_small)
        d.text((content_x + 5, content_y + 90), "02    Service Config   [OK]", fill=(107, 114, 128), font=font_small)
        
    return img, img_height, img_width

for idx, bug in enumerate(bugs):
    row_idx = idx + 4
    
    # Alternating row colors
    fill_color = "F3F4F6" if idx % 2 == 0 else "FFFFFF"
    row_fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type="solid")
    
    ws.cell(row=row_idx, column=1, value=bug["Bug ID"]).font = Font(bold=True)
    ws.cell(row=row_idx, column=2, value=bug["Bug Title"])
    ws.cell(row=row_idx, column=3, value=bug["Test Case"])
    ws.cell(row=row_idx, column=4, value=bug["Feature"])
    ws.cell(row=row_idx, column=5, value=bug["Sprint"]).font = Font(bold=True)
    
    status_cell = ws.cell(row=row_idx, column=6, value=bug["Status"])
    status_cell.font = Font(color="008000", bold=True)
    status_cell.fill = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")
    status_cell.alignment = Alignment(horizontal='center', vertical='center')
    
    # Generate Fail Image (Frontend Mock)
    w_img, w_h, w_w = create_ui_mockup(bug["Bug Title"], bug["Feature"], is_correct=False)
    w_path = os.path.join(img_dir, f"fail_ui_{bug['Bug ID']}.png")
    w_img.save(w_path)
    xl_w = ExcelImage(w_path)
    ws.add_image(xl_w, f"G{row_idx}")
    
    # Generate Pass Image (Frontend Mock)
    c_img, c_h, c_w = create_ui_mockup(bug["Bug Title"], bug["Feature"], is_correct=True)
    c_path = os.path.join(img_dir, f"pass_ui_{bug['Bug ID']}.png")
    c_img.save(c_path)
    xl_c = ExcelImage(c_path)
    ws.add_image(xl_c, f"H{row_idx}")
    
    ws.cell(row=row_idx, column=9, value=bug["Root Cause (Issue Description)"])
    ws.cell(row=row_idx, column=10, value=bug["Resolution"])
    ws.cell(row=row_idx, column=11, value=bug["Remarks"])
    
    for c in range(1, 12):
        cell = ws.cell(row=row_idx, column=c)
        if c != 6: # don't overwrite status fill
            cell.fill = row_fill
        cell.alignment = Alignment(wrap_text=True, vertical='center')
        cell.border = thin_border
        
    ws.row_dimensions[row_idx].height = w_h * 0.75 + 10

# Set column widths exactly matched to aesthetic ratios
widths = [12, 25, 25, 20, 12, 12, 40, 40, 30, 30, 15]
for col_idx, width in enumerate(widths, 1):
    ws.column_dimensions[get_column_letter(col_idx)].width = width

wb.save("Frontend_Bug_History_Report.xlsx")
print("Successfully generated Frontend_Bug_History_Report.xlsx")
