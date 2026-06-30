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

# Create new columns list
original_columns = list(df.columns)
# Remove the combined column
if "Code Snippet (Before vs After)" in original_columns:
    original_columns.remove("Code Snippet (Before vs After)")

final_columns = original_columns + ["Wrong Code Text", "Correct Code Text", "Wrong Code Screenshot", "Correct Code Screenshot"]

header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
header_font = Font(color="FFFFFF", bold=True)

for col_idx, col_name in enumerate(final_columns, 1):
    cell = ws.cell(row=1, column=col_idx, value=col_name)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal='center', vertical='center')

# Font for Pillow
try:
    font = ImageFont.truetype("cour.ttf", 14)
    char_width = 9
    line_height = 20
except IOError:
    font = ImageFont.load_default()
    char_width = 6
    line_height = 12

def create_image(text, is_correct):
    lines = text.strip().split('\n')
    img_height = max(len(lines) * line_height + 20, 60)
    max_line_len = max([len(line) for line in lines] + [10])
    img_width = max(max_line_len * char_width + 40, 250)
    
    img = Image.new('RGB', (img_width, img_height), color=(40, 44, 52))
    d = ImageDraw.Draw(img)
    
    y_text = 10
    color = (152, 195, 121) if is_correct else (224, 108, 117)
    
    for line in lines:
        d.text((20, y_text), line, font=font, fill=color)
        y_text += line_height
        
    return img, img_height, img_width

for index, row in df.iterrows():
    row_idx = index + 2
    
    # Write text data for original columns
    for col_idx, col_name in enumerate(original_columns, 1):
        cell = ws.cell(row=row_idx, column=col_idx, value=str(row[col_name]))
        cell.alignment = Alignment(wrap_text=True, vertical='top')
    
    # Parse combined snippet
    snippet_text = str(row.get('Code Snippet (Before vs After)', ''))
    
    wrong_text = ""
    correct_text = ""
    
    if "[Correct Code]" in snippet_text:
        parts = snippet_text.split("[Correct Code]")
        wrong_text = parts[0].replace("[Wrong Code]", "").strip()
        correct_text = parts[1].strip()
    else:
        wrong_text = snippet_text
        
    # Write text columns
    ws.cell(row=row_idx, column=len(original_columns) + 1, value=wrong_text).alignment = Alignment(wrap_text=True, vertical='top')
    ws.cell(row=row_idx, column=len(original_columns) + 2, value=correct_text).alignment = Alignment(wrap_text=True, vertical='top')
    
    # Generate Wrong Image
    w_img, w_h, w_w = create_image(wrong_text, is_correct=False)
    w_img_path = os.path.join(img_dir, f"wrong_{index}.png")
    w_img.save(w_img_path)
    xl_w_img = ExcelImage(w_img_path)
    # Position image slightly offset inside the cell
    ws.add_image(xl_w_img, f"{get_column_letter(len(original_columns) + 3)}{row_idx}")
    
    # Generate Correct Image
    c_img, c_h, c_w = create_image(correct_text, is_correct=True)
    c_img_path = os.path.join(img_dir, f"correct_{index}.png")
    c_img.save(c_img_path)
    xl_c_img = ExcelImage(c_img_path)
    ws.add_image(xl_c_img, f"{get_column_letter(len(original_columns) + 4)}{row_idx}")
    
    # Adjust row height (take max of both image heights)
    max_h = max(w_h, c_h)
    ws.row_dimensions[row_idx].height = max_h * 0.75

# Adjust column widths
for col_idx in range(1, len(original_columns) + 3):
    ws.column_dimensions[get_column_letter(col_idx)].width = 25
    
ws.column_dimensions[get_column_letter(len(original_columns) + 3)].width = 45 # Wrong Image col
ws.column_dimensions[get_column_letter(len(original_columns) + 4)].width = 45 # Correct Image col

wb.save("Comprehensive_Bug_Report_Separated.xlsx")
print("Successfully generated Comprehensive_Bug_Report_Separated.xlsx")
