import pandas as pd
from PIL import Image, ImageDraw, ImageFont
import os
from openpyxl import Workbook
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, PatternFill, Font

# Ensure an images folder exists
img_dir = "snippet_images"
os.makedirs(img_dir, exist_ok=True)

df = pd.read_csv('Comprehensive_Bug_Report.csv')

# Create a new workbook
wb = Workbook()
ws = wb.active
ws.title = "Bug Report"

# Headers
columns = list(df.columns)
columns.append("Screenshot (Auto-generated)")

header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
header_font = Font(color="FFFFFF", bold=True)

for col_idx, col_name in enumerate(columns, 1):
    cell = ws.cell(row=1, column=col_idx, value=col_name)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal='center', vertical='center')

# Font for Pillow (use default if none found)
try:
    font = ImageFont.truetype("cour.ttf", 14)
    char_width = 9
    line_height = 20
except IOError:
    font = ImageFont.load_default()
    char_width = 6
    line_height = 12

for index, row in df.iterrows():
    row_idx = index + 2
    # Write text data
    for col_idx, col_name in enumerate(df.columns, 1):
        cell = ws.cell(row=row_idx, column=col_idx, value=str(row[col_name]))
        cell.alignment = Alignment(wrap_text=True, vertical='top')
    
    # Generate image
    snippet_text = str(row['Code Snippet (Before vs After)'])
    
    # Calculate image size
    lines = snippet_text.split('\n')
    img_height = max(len(lines) * line_height + 20, 60)
    max_line_len = max([len(line) for line in lines] + [10])
    img_width = max(max_line_len * char_width + 40, 300)
    
    # Dark theme background
    img = Image.new('RGB', (img_width, img_height), color=(40, 44, 52))
    d = ImageDraw.Draw(img)
    
    y_text = 10
    for line in lines:
        if line.startswith("[Wrong Code]"):
            color = (224, 108, 117) # Reddish
        elif line.startswith("[Correct Code]"):
            color = (152, 195, 121) # Greenish
        else:
            color = (171, 178, 191) # White/Grey
        d.text((20, y_text), line, font=font, fill=color)
        y_text += line_height
        
    img_path = os.path.join(img_dir, f"snippet_{index}.png")
    img.save(img_path)
    
    # Insert image into excel
    xl_img = ExcelImage(img_path)
    
    ws.row_dimensions[row_idx].height = img_height * 0.75 # Excel row height is in points
    
    img_cell = f"{get_column_letter(len(columns))}{row_idx}"
    # Position image slightly offset inside the cell
    ws.add_image(xl_img, img_cell)

# Adjust column widths
for col_idx in range(1, len(columns)):
    ws.column_dimensions[get_column_letter(col_idx)].width = 25
ws.column_dimensions[get_column_letter(len(columns))].width = 60 # Make image column wider

wb.save("Comprehensive_Bug_Report_With_Screenshots.xlsx")
print("Successfully generated Comprehensive_Bug_Report_With_Screenshots.xlsx")
