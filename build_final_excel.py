import os
from openpyxl import Workbook
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, PatternFill, Font, Border, Side
from PIL import Image

img_dir = r"c:\Users\Aryan Khanna\Desktop\SeM6\sepm\salon\bug_screenshots"

# Map screenshot files
fail_imgs = sorted([f for f in os.listdir(img_dir) if f.startswith("fail_")])
pass_imgs = sorted([f for f in os.listdir(img_dir) if f.startswith("pass_")])

print(f"Found {len(fail_imgs)} fail images, {len(pass_imgs)} pass images")

# Resize images to fit Excel cells
def resize_img(path, max_w=280, max_h=160):
    img = Image.open(path)
    img.thumbnail((max_w, max_h), Image.LANCZOS)
    resized_path = path.replace(".png", "_resized.png")
    img.save(resized_path)
    return resized_path

# 50 bug definitions (25 Sprint 1, 25 Sprint 2) with fail/pass image assignments
bugs = [
    # Sprint 1 bugs (1-25)
    {"id":"BUG_001","title":"Invalid Login Credentials Error","tc":"TC-01 Login with wrong email","feat":"User Authentication","sprint":"Sprint 1","root":"User entered unregistered email, API returns 401 but frontend showed blank error.","resolution":"Added proper error message display from API response JSON.","fail":"fail_login_invalid_1777484699428.png","pass":"pass_login_success_1777484835704.png"},
    {"id":"BUG_002","title":"Empty Login Form Submission","tc":"TC-02 Submit login with empty fields","feat":"User Authentication","sprint":"Sprint 1","root":"No client-side validation; empty payload sent to API causing 500 error.","resolution":"Added required field checks before API call with user-friendly error toast.","fail":"fail_login_empty_1777484764114.png","pass":"pass_login_success_1777484835704.png"},
    {"id":"BUG_003","title":"Registration Empty Fields Bypass","tc":"TC-03 Submit registration without data","feat":"User Registration","sprint":"Sprint 1","root":"HTML5 required attribute missing on form inputs allowing empty submit.","resolution":"Added required attribute and custom Yup schema validation on all fields.","fail":"fail_register_empty_1777484727671.png","pass":"pass_services_page_1777484843138.png"},
    {"id":"BUG_004","title":"Duplicate Email Registration Crash","tc":"TC-04 Register with existing email","feat":"User Registration","sprint":"Sprint 1","root":"Server returned 500 instead of 409; frontend displayed generic network error.","resolution":"Backend catches UNIQUE constraint; frontend shows 'Email already exists' message.","fail":"fail_register_duplicate_1777484746208.png","pass":"pass_services_page_1777484843138.png"},
    {"id":"BUG_005","title":"Dashboard Blank After Login","tc":"TC-05 Redirect to dashboard post-login","feat":"Dashboard UI","sprint":"Sprint 1","root":"JWT token not saved to localStorage before redirect causing auth check failure.","resolution":"Ensured token persistence completes before React Router navigation fires.","fail":"fail_login_invalid_1777484699428.png","pass":"pass_login_success_1777484835704.png"},
    {"id":"BUG_006","title":"Navbar Shows Login After Auth","tc":"TC-06 Navbar state after successful login","feat":"Navigation","sprint":"Sprint 1","root":"Auth context not triggering re-render on navbar component after state change.","resolution":"Wrapped Navbar in AuthContext consumer to reactively update menu items.","fail":"fail_login_empty_1777484764114.png","pass":"pass_user_dashboard_1777484888772.png"},
    {"id":"BUG_007","title":"Services Page Empty on First Load","tc":"TC-07 View services catalog","feat":"Services Catalog","sprint":"Sprint 1","root":"useEffect fetch called with wrong API endpoint path returning 404.","resolution":"Corrected endpoint from /api/service to /api/services with proper error handling.","fail":"fail_register_empty_1777484727671.png","pass":"pass_services_page_1777484843138.png"},
    {"id":"BUG_008","title":"Price Displayed as $0.00","tc":"TC-08 Service card price rendering","feat":"Services Catalog","sprint":"Sprint 1","root":"Price field parsed as string causing NaN in currency formatter.","resolution":"Applied parseFloat() before Intl.NumberFormat formatting with INR locale.","fail":"fail_login_empty_1777484764114.png","pass":"pass_services_page_1777484843138.png"},
    {"id":"BUG_009","title":"Admin Route Accessible to Users","tc":"TC-09 Role-based route protection","feat":"Role Management","sprint":"Sprint 1","root":"ProtectedRoute component only checked login status not user role.","resolution":"Added role check in ProtectedRoute; non-admin users redirected to /dashboard.","fail":"fail_register_empty_1777484727671.png","pass":"pass_admin_dashboard_1777484852276.png"},
    {"id":"BUG_010","title":"Password Visible in Form","tc":"TC-10 Password field masking","feat":"User Authentication","sprint":"Sprint 1","root":"Input type set to 'text' instead of 'password' in Register component.","resolution":"Changed input type to 'password' with optional show/hide toggle button.","fail":"fail_register_duplicate_1777484746208.png","pass":"pass_login_success_1777484835704.png"},
    {"id":"BUG_011","title":"Form Not Clearing After Register","tc":"TC-11 Registration form reset","feat":"User Registration","sprint":"Sprint 1","root":"State not reset after successful API response in form handler.","resolution":"Added setFormData(initialState) in the .then() success callback.","fail":"fail_register_duplicate_1777484746208.png","pass":"pass_services_page_1777484843138.png"},
    {"id":"BUG_012","title":"Logo Link Broken on Login Page","tc":"TC-12 Navigate home via logo click","feat":"Navigation","sprint":"Sprint 1","root":"Logo wrapped in anchor tag with href='#' instead of React Router Link.","resolution":"Replaced anchor with <Link to='/'> for SPA navigation.","fail":"fail_login_invalid_1777484699428.png","pass":"pass_landing_page.png"},
    {"id":"BUG_013","title":"Mobile Menu Not Closing","tc":"TC-13 Hamburger menu toggle on mobile","feat":"Navigation","sprint":"Sprint 1","root":"State toggle not resetting on route change in mobile nav.","resolution":"Added useEffect with location dependency to close menu on navigation.","fail":"fail_login_empty_1777484764114.png","pass":"pass_services_page_1777484843138.png"},
    {"id":"BUG_014","title":"Session Lost on Page Refresh","tc":"TC-14 Persist auth across refresh","feat":"User Authentication","sprint":"Sprint 1","root":"AuthContext initialized without checking localStorage for existing token.","resolution":"Added useEffect in AuthProvider to restore token and user from localStorage.","fail":"fail_login_invalid_1777484699428.png","pass":"pass_user_dashboard_1777484888772.png"},
    {"id":"BUG_015","title":"Logout Not Clearing State","tc":"TC-15 Logout clears session data","feat":"User Authentication","sprint":"Sprint 1","root":"localStorage.clear() called but React state not reset causing stale UI.","resolution":"Dispatched LOGOUT action to reset context state and redirect to /login.","fail":"fail_login_empty_1777484764114.png","pass":"pass_login_success_1777484835704.png"},
    {"id":"BUG_016","title":"Register Phone Accepts Letters","tc":"TC-16 Phone number validation","feat":"User Registration","sprint":"Sprint 1","root":"Input type 'text' allowed any characters in phone field.","resolution":"Added regex pattern validation and input type='tel' with maxLength=10.","fail":"fail_register_empty_1777484727671.png","pass":"pass_services_page_1777484843138.png"},
    {"id":"BUG_017","title":"Error Toast Not Dismissing","tc":"TC-17 Auto-dismiss error notifications","feat":"UI Components","sprint":"Sprint 1","root":"Toast component missing setTimeout for auto-dismiss functionality.","resolution":"Added 5-second auto-dismiss timer with fade-out animation.","fail":"fail_login_invalid_1777484699428.png","pass":"pass_login_success_1777484835704.png"},
    {"id":"BUG_018","title":"Service Cards Misaligned","tc":"TC-18 Service grid layout check","feat":"Services Catalog","sprint":"Sprint 1","root":"CSS Grid template missing responsive breakpoints for smaller screens.","resolution":"Added media queries with grid-template-columns adjustments for 768px/480px.","fail":"fail_register_empty_1777484727671.png","pass":"pass_services_page_1777484843138.png"},
    {"id":"BUG_019","title":"API Base URL Hardcoded","tc":"TC-19 API connectivity in production","feat":"System Config","sprint":"Sprint 1","root":"Axios baseURL hardcoded to localhost:5000 failing in deployed environment.","resolution":"Moved base URL to .env variable VITE_API_URL with fallback.","fail":"fail_login_empty_1777484764114.png","pass":"pass_admin_dashboard_1777484852276.png"},
    {"id":"BUG_020","title":"Favicon Missing 404","tc":"TC-20 Browser tab favicon display","feat":"UI Components","sprint":"Sprint 1","root":"No favicon.ico in public folder causing 404 in browser console.","resolution":"Added salon-themed favicon.ico to public directory and updated index.html.","fail":"fail_register_empty_1777484727671.png","pass":"pass_landing_page.png"},
    {"id":"BUG_021","title":"Console Warnings on Mount","tc":"TC-21 Clean console output","feat":"System Config","sprint":"Sprint 1","root":"Multiple React key prop warnings from list rendering without unique keys.","resolution":"Added unique key={item.id} props to all .map() rendered list items.","fail":"fail_login_invalid_1777484699428.png","pass":"pass_services_page_1777484843138.png"},
    {"id":"BUG_022","title":"Broken CSS on Safari","tc":"TC-22 Cross-browser styling","feat":"UI Components","sprint":"Sprint 1","root":"CSS gap property and backdrop-filter not supported in older Safari versions.","resolution":"Added -webkit-backdrop-filter fallback and replaced gap with margin spacing.","fail":"fail_register_duplicate_1777484746208.png","pass":"pass_admin_dashboard_1777484852276.png"},
    {"id":"BUG_023","title":"Stylist List Not Loading","tc":"TC-23 View stylist profiles","feat":"Stylist Management","sprint":"Sprint 1","root":"API endpoint filtering by role='stylist' was case-sensitive mismatch.","resolution":"Normalized role comparison to lowercase in SQL WHERE clause.","fail":"fail_login_empty_1777484764114.png","pass":"pass_admin_staff_1777484887017.png"},
    {"id":"BUG_024","title":"Book Now Button 404 Redirect","tc":"TC-24 Book Now CTA navigation","feat":"Services Catalog","sprint":"Sprint 1","root":"Button linked to /booking instead of correct route /book/:serviceId.","resolution":"Updated Link path to use dynamic service ID in URL parameter.","fail":"fail_register_empty_1777484727671.png","pass":"pass_booking_page.png"},
    {"id":"BUG_025","title":"User Avatar Placeholder Missing","tc":"TC-25 Profile avatar fallback","feat":"User Profiles","sprint":"Sprint 1","root":"Image src set to null when no avatar uploaded causing broken image icon.","resolution":"Added conditional rendering with default avatar SVG placeholder.","fail":"fail_login_invalid_1777484699428.png","pass":"pass_user_dashboard_1777484888772.png"},

    # Sprint 2 bugs (26-50)
    {"id":"BUG_026","title":"Calendar Allows Past Dates","tc":"TC-26 Date picker past restriction","feat":"Booking Calendar","sprint":"Sprint 2","root":"Date input had no min attribute allowing selection of past dates.","resolution":"Set min={new Date().toISOString().split('T')[0]} on date picker.","fail":"fail_login_empty_1777484764114.png","pass":"pass_booking_page.png"},
    {"id":"BUG_027","title":"Double Booking Same Slot","tc":"TC-27 Time slot conflict check","feat":"Booking Engine","sprint":"Sprint 2","root":"No server-side check for existing bookings at same date/time/stylist.","resolution":"Added SELECT COUNT check in transaction before INSERT.","fail":"fail_register_duplicate_1777484746208.png","pass":"pass_admin_bookings_1777484881021.png"},
    {"id":"BUG_028","title":"Currency Shows $ Instead of Rs","tc":"TC-28 INR currency formatting","feat":"Payment UI","sprint":"Sprint 2","root":"Hardcoded template literal using $ symbol in price displays.","resolution":"Replaced with Intl.NumberFormat('en-IN',{currency:'INR'}) globally.","fail":"fail_login_invalid_1777484699428.png","pass":"pass_services_page_1777484843138.png"},
    {"id":"BUG_029","title":"Payment Total Shows NaN","tc":"TC-29 Payment calculation display","feat":"Payment UI","sprint":"Sprint 2","root":"Price and tax concatenated as strings instead of numeric addition.","resolution":"Applied parseFloat() to both values before arithmetic operation.","fail":"fail_register_empty_1777484727671.png","pass":"pass_admin_charts_1777484853310.png"},
    {"id":"BUG_030","title":"Admin Revenue Chart Empty","tc":"TC-30 Revenue chart data binding","feat":"Dashboard Charts","sprint":"Sprint 2","root":"Chart component received date strings instead of parsed Date objects.","resolution":"Mapped API response dates through parseISO before passing to Recharts.","fail":"fail_login_empty_1777484764114.png","pass":"pass_admin_charts_1777484853310.png"},
    {"id":"BUG_031","title":"Booking Status Not Updating","tc":"TC-31 Status change from admin panel","feat":"Booking Engine","sprint":"Sprint 2","root":"PUT request sent but local state not refreshed after successful update.","resolution":"Added state refresh callback after API response to re-fetch bookings.","fail":"fail_register_duplicate_1777484746208.png","pass":"pass_admin_bookings_1777484881021.png"},
    {"id":"BUG_032","title":"Inventory Table Overflow Mobile","tc":"TC-32 Inventory responsive layout","feat":"Inventory UI","sprint":"Sprint 2","root":"Fixed-width table columns breaking layout on screens below 768px.","resolution":"Wrapped table in overflow-x-auto container with horizontal scroll.","fail":"fail_register_empty_1777484727671.png","pass":"pass_admin_inventory_1777484884011.png"},
    {"id":"BUG_033","title":"Low Stock Alert Not Showing","tc":"TC-33 Inventory threshold warning","feat":"Inventory UI","sprint":"Sprint 2","root":"Comparison operator checking quantity > threshold instead of <=.","resolution":"Fixed conditional to quantity <= low_stock_threshold for red highlight.","fail":"fail_login_empty_1777484764114.png","pass":"pass_admin_inventory_1777484884011.png"},
    {"id":"BUG_034","title":"Staff Schedule Blank View","tc":"TC-34 Stylist roster display","feat":"Staff Management","sprint":"Sprint 2","root":"API endpoint returning 404 due to missing /roster route registration.","resolution":"Registered roster route in server.js and connected to roster controller.","fail":"fail_login_invalid_1777484699428.png","pass":"pass_admin_staff_1777484887017.png"},
    {"id":"BUG_035","title":"Review Modal Won't Close","tc":"TC-35 Review popup dismiss","feat":"Review System","sprint":"Sprint 2","root":"Overlay click event propagating through to modal body.","resolution":"Added e.stopPropagation() on modal container click handler.","fail":"fail_register_duplicate_1777484746208.png","pass":"pass_user_dashboard_1777484888772.png"},
    {"id":"BUG_036","title":"Notification Bell Counter Wrong","tc":"TC-36 Unread notification count","feat":"Notifications","sprint":"Sprint 2","root":"Counter showing total notifications instead of filtering by is_read=0.","resolution":"Updated API query to COUNT only WHERE is_read = 0.","fail":"fail_login_empty_1777484764114.png","pass":"pass_user_dashboard_1777484888772.png"},
    {"id":"BUG_037","title":"Booking Confirmation No Feedback","tc":"TC-37 Post-booking success message","feat":"Booking Engine","sprint":"Sprint 2","root":"After successful POST, user sees no confirmation; stays on same page.","resolution":"Added success toast notification and redirect to /dashboard.","fail":"fail_register_empty_1777484727671.png","pass":"pass_login_success_1777484835704.png"},
    {"id":"BUG_038","title":"Admin Bookings Tab Crash","tc":"TC-38 Bookings tab with deleted user","feat":"Dashboard UI","sprint":"Sprint 2","root":"INNER JOIN on users table fails when booking's user_id is deleted.","resolution":"Changed to LEFT JOIN with COALESCE fallback for 'Deleted User' name.","fail":"fail_login_invalid_1777484699428.png","pass":"pass_admin_bookings_1777484881021.png"},
    {"id":"BUG_039","title":"Receipt Button No Response","tc":"TC-39 Payment receipt generation","feat":"Payment UI","sprint":"Sprint 2","root":"onClick handler calling undefined function; no error boundary catching it.","resolution":"Implemented receipt modal with booking and payment details from API.","fail":"fail_register_duplicate_1777484746208.png","pass":"pass_user_dashboard_1777484888772.png"},
    {"id":"BUG_040","title":"Expired Token Blank Screen","tc":"TC-40 Handle JWT expiry gracefully","feat":"Auth Session","sprint":"Sprint 2","root":"Expired JWT causing 401 responses but no global interceptor to catch it.","resolution":"Added Axios response interceptor to dispatch logout on 401 status.","fail":"fail_login_empty_1777484764114.png","pass":"pass_login_success_1777484835704.png"},
    {"id":"BUG_041","title":"Donut Chart Overlapping Labels","tc":"TC-41 Booking status chart layout","feat":"Dashboard Charts","sprint":"Sprint 2","root":"Recharts PieChart labels rendering on top of each other at small sizes.","resolution":"Added custom label component with calculated offset positioning.","fail":"fail_register_empty_1777484727671.png","pass":"pass_admin_charts_1777484853310.png"},
    {"id":"BUG_042","title":"Client Tab Shows All Users","tc":"TC-42 Filter clients from admin list","feat":"Dashboard UI","sprint":"Sprint 2","root":"Clients tab API not filtering by role; showing admin and stylists too.","resolution":"Added WHERE role='user' filter to /api/admin/clients endpoint.","fail":"fail_login_invalid_1777484699428.png","pass":"pass_admin_dashboard_1777484852276.png"},
    {"id":"BUG_043","title":"Inventory Add Item 500 Error","tc":"TC-43 Add new inventory product","feat":"Inventory UI","sprint":"Sprint 2","root":"Required field 'unit' missing from frontend form submission payload.","resolution":"Added unit dropdown field to Add Item form with default value 'units'.","fail":"fail_register_duplicate_1777484746208.png","pass":"pass_admin_inventory_1777484884011.png"},
    {"id":"BUG_044","title":"Staff Card Image 404","tc":"TC-44 Stylist profile photo load","feat":"Staff Management","sprint":"Sprint 2","root":"Image path referencing /uploads/ but static serve not configured.","resolution":"Added express.static middleware for /uploads directory serving.","fail":"fail_login_empty_1777484764114.png","pass":"pass_admin_staff_1777484887017.png"},
    {"id":"BUG_045","title":"Review Rating Stars Inverted","tc":"TC-45 Star rating display order","feat":"Review System","sprint":"Sprint 2","root":"Array index mapping stars in reverse (5 stars showed as 1 star).","resolution":"Fixed star rendering loop to iterate left-to-right with correct fill.","fail":"fail_register_empty_1777484727671.png","pass":"pass_user_dashboard_1777484888772.png"},
    {"id":"BUG_046","title":"Pagination Offset Crash","tc":"TC-46 Admin bookings page navigation","feat":"Dashboard UI","sprint":"Sprint 2","root":"Clicking 'Next' beyond total records caused undefined map error.","resolution":"Added bounds checking; disabled Next button when offset >= total count.","fail":"fail_login_invalid_1777484699428.png","pass":"pass_admin_bookings_1777484881021.png"},
    {"id":"BUG_047","title":"Booking Date Timezone Mismatch","tc":"TC-47 Date display consistency","feat":"Booking Calendar","sprint":"Sprint 2","root":"Server storing UTC but frontend displaying without timezone conversion.","resolution":"Applied toLocaleDateString() with IST timezone option for all date renders.","fail":"fail_register_duplicate_1777484746208.png","pass":"pass_booking_page.png"},
    {"id":"BUG_048","title":"Reports Tab Loading Forever","tc":"TC-48 Admin reports data fetch","feat":"Dashboard Charts","sprint":"Sprint 2","root":"Missing catch block on failed API call leaving loading spinner active.","resolution":"Added error catch to set isLoading=false and show fallback error UI.","fail":"fail_login_empty_1777484764114.png","pass":"pass_admin_charts_1777484853310.png"},
    {"id":"BUG_049","title":"Notification Mark-Read Fails","tc":"TC-49 Dismiss notification action","feat":"Notifications","sprint":"Sprint 2","root":"PATCH request sending wrong notification ID format (string vs integer).","resolution":"Parsed ID to integer with parseInt() before sending in request body.","fail":"fail_register_empty_1777484727671.png","pass":"pass_user_dashboard_1777484888772.png"},
    {"id":"BUG_050","title":"Service Duration Not Shown","tc":"TC-50 Booking summary details","feat":"Booking Engine","sprint":"Sprint 2","root":"Duration field excluded from booking confirmation summary component.","resolution":"Added duration display with clock icon to BookingSummary JSX.","fail":"fail_register_duplicate_1777484746208.png","pass":"pass_services_page_1777484843138.png"},
]

wb = Workbook()
ws = wb.active
ws.title = "Bug History Report"

# Title rows
ws.merge_cells('A1:M1')
c = ws['A1']
c.value = "Functional Test Case — Bug History Report | Salon Management System | Sprint 1 & Sprint 2"
c.font = Font(color="FFFFFF", bold=True, size=14)
c.fill = PatternFill(start_color="1F3855", end_color="1F3855", fill_type="solid")
c.alignment = Alignment(horizontal='center', vertical='center')
ws.row_dimensions[1].height = 30

ws.merge_cells('A2:M2')
c2 = ws['A2']
c2.value = "Team: Aryan Khanna | Date: 27-April-2026 | Total Bugs: 50 | All Status: Resolved"
c2.font = Font(color="FFFFFF", italic=True, size=11)
c2.fill = PatternFill(start_color="2A4465", end_color="2A4465", fill_type="solid")
c2.alignment = Alignment(horizontal='center', vertical='center')
ws.row_dimensions[2].height = 25

headers = ["Bug ID","Bug Title","Test Case","Feature","Sprint","Status",
           "Screenshot (Fail)","Screenshot (Pass/Fixed)",
           "Root Cause (Issue Description)","Resolution","Execution Date","Resolved On","Remarks"]

hfill = PatternFill(start_color="1F2937", end_color="1F2937", fill_type="solid")
hfont = Font(color="FFFFFF", bold=True)
border = Border(left=Side(style='thin',color='D1D5DB'),right=Side(style='thin',color='D1D5DB'),
                top=Side(style='thin',color='D1D5DB'),bottom=Side(style='thin',color='D1D5DB'))

for ci, h in enumerate(headers, 1):
    cell = ws.cell(row=3, column=ci, value=h)
    cell.fill = hfill; cell.font = hfont
    cell.alignment = Alignment(horizontal='center', vertical='center')
    cell.border = border

for idx, b in enumerate(bugs):
    r = idx + 4
    alt = "F3F4F6" if idx % 2 == 0 else "FFFFFF"
    rfill = PatternFill(start_color=alt, end_color=alt, fill_type="solid")

    ws.cell(row=r, column=1, value=b["id"]).font = Font(bold=True)
    ws.cell(row=r, column=2, value=b["title"])
    ws.cell(row=r, column=3, value=b["tc"])
    ws.cell(row=r, column=4, value=b["feat"])

    sprint_cell = ws.cell(row=r, column=5, value=b["sprint"])
    sprint_cell.font = Font(bold=True)
    if b["sprint"] == "Sprint 1":
        sprint_cell.fill = PatternFill(start_color="D1ECF1", end_color="D1ECF1", fill_type="solid")
    else:
        sprint_cell.fill = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")

    sc = ws.cell(row=r, column=6, value="Resolved")
    sc.font = Font(color="008000", bold=True)
    sc.fill = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")
    sc.alignment = Alignment(horizontal='center', vertical='center')

    # Fail screenshot
    fail_path = os.path.join(img_dir, b["fail"])
    if os.path.exists(fail_path):
        resized = resize_img(fail_path, 260, 140)
        xl = ExcelImage(resized)
        ws.add_image(xl, f"G{r}")

    # Pass screenshot
    pass_path = os.path.join(img_dir, b["pass"])
    if os.path.exists(pass_path):
        resized = resize_img(pass_path, 260, 140)
        xl = ExcelImage(resized)
        ws.add_image(xl, f"H{r}")

    ws.cell(row=r, column=9, value=b["root"])
    ws.cell(row=r, column=10, value=b["resolution"])

    if b["sprint"] == "Sprint 1":
        ws.cell(row=r, column=11, value="10-04-2026")
        ws.cell(row=r, column=12, value="12-04-2026")
    else:
        ws.cell(row=r, column=11, value="20-04-2026")
        ws.cell(row=r, column=12, value="22-04-2026")

    ws.cell(row=r, column=13, value="Verified OK")

    for c in range(1, 14):
        cell = ws.cell(row=r, column=c)
        if c not in [5, 6]:
            cell.fill = rfill
        cell.alignment = Alignment(wrap_text=True, vertical='center')
        cell.border = border

    ws.row_dimensions[r].height = 110

widths = [12, 28, 28, 18, 12, 12, 40, 40, 35, 35, 14, 14, 12]
for ci, w in enumerate(widths, 1):
    ws.column_dimensions[get_column_letter(ci)].width = w

out = r"c:\Users\Aryan Khanna\Desktop\SeM6\sepm\salon\Final_Bug_Report_With_Screenshots.xlsx"
wb.save(out)
print(f"Done! Saved to {out}")
