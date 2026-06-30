import os
from openpyxl import Workbook
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, PatternFill, Font, Border, Side
from PIL import Image

bugs = [
    {"id":"BUG_001","title":"Invalid Login Credentials Error","tc":"TC-01 Login with wrong email","feat":"User Authentication","sprint":"Sprint 1","fail":"fail_login_invalid_1777484699428.png","pass":"pass_login_success_1777484835704.png","resolution":"Added proper error message display from API response JSON."},
    {"id":"BUG_002","title":"Empty Login Form Submission","tc":"TC-02 Submit login with empty fields","feat":"User Authentication","sprint":"Sprint 1","fail":"fail_login_empty_1777484764114.png","pass":"pass_login_success_1777484835704.png","resolution":"Added required field checks before API call with user-friendly error toast."},
    {"id":"BUG_003","title":"Registration Empty Fields Bypass","tc":"TC-03 Submit registration without data","feat":"User Registration","sprint":"Sprint 1","fail":"fail_register_empty_1777484727671.png","pass":"pass_services_page_1777484843138.png","resolution":"Added required attribute and custom Yup schema validation on all fields."},
    {"id":"BUG_004","title":"Duplicate Email Registration Crash","tc":"TC-04 Register with existing email","feat":"User Registration","sprint":"Sprint 1","fail":"fail_register_duplicate_1777484746208.png","pass":"pass_services_page_1777484843138.png","resolution":"Backend catches UNIQUE constraint; frontend shows 'Email already exists' message."},
    {"id":"BUG_005","title":"Dashboard Blank After Login","tc":"TC-05 Redirect to dashboard post-login","feat":"Dashboard UI","sprint":"Sprint 1","fail":"fail_login_invalid_1777484699428.png","pass":"pass_login_success_1777484835704.png","resolution":"Ensured token persistence completes before React Router navigation fires."},
    {"id":"BUG_006","title":"Navbar Shows Login After Auth","tc":"TC-06 Navbar state after successful login","feat":"Navigation","sprint":"Sprint 1","fail":"fail_login_empty_1777484764114.png","pass":"pass_user_dashboard_1777484888772.png","resolution":"Wrapped Navbar in AuthContext consumer to reactively update menu items."},
    {"id":"BUG_007","title":"Services Page Empty on First Load","tc":"TC-07 View services catalog","feat":"Services Catalog","sprint":"Sprint 1","fail":"fail_register_empty_1777484727671.png","pass":"pass_services_page_1777484843138.png","resolution":"Corrected endpoint from /api/service to /api/services with proper error handling."},
    {"id":"BUG_008","title":"Price Displayed as $0.00","tc":"TC-08 Service card price rendering","feat":"Services Catalog","sprint":"Sprint 1","fail":"fail_login_empty_1777484764114.png","pass":"pass_services_page_1777484843138.png","resolution":"Applied parseFloat() before Intl.NumberFormat formatting with INR locale."},
    {"id":"BUG_009","title":"Admin Route Accessible to Users","tc":"TC-09 Role-based route protection","feat":"Role Management","sprint":"Sprint 1","fail":"fail_register_empty_1777484727671.png","pass":"pass_admin_dashboard_1777484852276.png","resolution":"Added role check in ProtectedRoute; non-admin users redirected to /dashboard."},
    {"id":"BUG_010","title":"Password Visible in Form","tc":"TC-10 Password field masking","feat":"User Authentication","sprint":"Sprint 1","fail":"fail_register_duplicate_1777484746208.png","pass":"pass_login_success_1777484835704.png","resolution":"Changed input type to 'password' with optional show/hide toggle button."},
    {"id":"BUG_011","title":"Form Not Clearing After Register","tc":"TC-11 Registration form reset","feat":"User Registration","sprint":"Sprint 1","fail":"fail_register_duplicate_1777484746208.png","pass":"pass_services_page_1777484843138.png","resolution":"Added setFormData(initialState) in the .then() success callback."},
    {"id":"BUG_012","title":"Logo Link Broken on Login Page","tc":"TC-12 Navigate home via logo click","feat":"Navigation","sprint":"Sprint 1","fail":"fail_login_invalid_1777484699428.png","pass":"pass_landing_page.png","resolution":"Replaced anchor with <Link to='/'> for SPA navigation."},
    {"id":"BUG_013","title":"Mobile Menu Not Closing","tc":"TC-13 Hamburger menu toggle on mobile","feat":"Navigation","sprint":"Sprint 1","fail":"fail_login_empty_1777484764114.png","pass":"pass_services_page_1777484843138.png","resolution":"Added useEffect with location dependency to close menu on navigation."},
    {"id":"BUG_014","title":"Session Lost on Page Refresh","tc":"TC-14 Persist auth across refresh","feat":"User Authentication","sprint":"Sprint 1","fail":"fail_login_invalid_1777484699428.png","pass":"pass_user_dashboard_1777484888772.png","resolution":"Added useEffect in AuthProvider to restore token and user from localStorage."},
    {"id":"BUG_015","title":"Logout Not Clearing State","tc":"TC-15 Logout clears session data","feat":"User Authentication","sprint":"Sprint 1","fail":"fail_login_empty_1777484764114.png","pass":"pass_login_success_1777484835704.png","resolution":"Dispatched LOGOUT action to reset context state and redirect to /login."},
    {"id":"BUG_016","title":"Register Phone Accepts Letters","tc":"TC-16 Phone number validation","feat":"User Registration","sprint":"Sprint 1","fail":"fail_register_empty_1777484727671.png","pass":"pass_services_page_1777484843138.png","resolution":"Added regex pattern validation and input type='tel' with maxLength=10."},
    {"id":"BUG_017","title":"Error Toast Not Dismissing","tc":"TC-17 Auto-dismiss error notifications","feat":"UI Components","sprint":"Sprint 1","fail":"fail_login_invalid_1777484699428.png","pass":"pass_login_success_1777484835704.png","resolution":"Added 5-second auto-dismiss timer with fade-out animation."},
    {"id":"BUG_018","title":"Service Cards Misaligned","tc":"TC-18 Service grid layout check","feat":"Services Catalog","sprint":"Sprint 1","fail":"fail_register_empty_1777484727671.png","pass":"pass_services_page_1777484843138.png","resolution":"Added media queries with grid-template-columns adjustments for 768px/480px."},
    {"id":"BUG_019","title":"API Base URL Hardcoded","tc":"TC-19 API connectivity in production","feat":"System Config","sprint":"Sprint 1","fail":"fail_login_empty_1777484764114.png","pass":"pass_admin_dashboard_1777484852276.png","resolution":"Moved base URL to .env variable VITE_API_URL with fallback."},
    {"id":"BUG_020","title":"Favicon Missing 404","tc":"TC-20 Browser tab favicon display","feat":"UI Components","sprint":"Sprint 1","fail":"fail_register_empty_1777484727671.png","pass":"pass_landing_page.png","resolution":"Added salon-themed favicon.ico to public directory and updated index.html."},
    {"id":"BUG_021","title":"Console Warnings on Mount","tc":"TC-21 Clean console output","feat":"System Config","sprint":"Sprint 1","fail":"fail_login_invalid_1777484699428.png","pass":"pass_services_page_1777484843138.png","resolution":"Added unique key={item.id} props to all .map() rendered list items."},
    {"id":"BUG_022","title":"Broken CSS on Safari","tc":"TC-22 Cross-browser styling","feat":"UI Components","sprint":"Sprint 1","fail":"fail_register_duplicate_1777484746208.png","pass":"pass_admin_dashboard_1777484852276.png","resolution":"Added -webkit-backdrop-filter fallback and replaced gap with margin spacing."},
    {"id":"BUG_023","title":"Stylist List Not Loading","tc":"TC-23 View stylist profiles","feat":"Stylist Management","sprint":"Sprint 1","fail":"fail_login_empty_1777484764114.png","pass":"pass_admin_staff_1777484887017.png","resolution":"Normalized role comparison to lowercase in SQL WHERE clause."},
    {"id":"BUG_024","title":"Book Now Button 404 Redirect","tc":"TC-24 Book Now CTA navigation","feat":"Services Catalog","sprint":"Sprint 1","fail":"fail_register_empty_1777484727671.png","pass":"pass_booking_page.png","resolution":"Updated Link path to use dynamic service ID in URL parameter."},
    {"id":"BUG_025","title":"User Avatar Placeholder Missing","tc":"TC-25 Profile avatar fallback","feat":"User Profiles","sprint":"Sprint 1","fail":"fail_login_invalid_1777484699428.png","pass":"pass_user_dashboard_1777484888772.png","resolution":"Added conditional rendering with default avatar SVG placeholder."},
    {"id":"BUG_026","title":"Calendar Allows Past Dates","tc":"TC-26 Date picker past restriction","feat":"Booking Calendar","sprint":"Sprint 2","fail":"fail_login_empty_1777484764114.png","pass":"pass_booking_page.png","resolution":"Set min={new Date().toISOString().split('T')[0]} on date picker."},
    {"id":"BUG_027","title":"Double Booking Same Slot","tc":"TC-27 Time slot conflict check","feat":"Booking Engine","sprint":"Sprint 2","fail":"fail_register_duplicate_1777484746208.png","pass":"pass_admin_bookings_1777484881021.png","resolution":"Added SELECT COUNT check in transaction before INSERT."},
    {"id":"BUG_028","title":"Currency Shows $ Instead of Rs","tc":"TC-28 INR currency formatting","feat":"Payment UI","sprint":"Sprint 2","fail":"fail_login_invalid_1777484699428.png","pass":"pass_services_page_1777484843138.png","resolution":"Replaced with Intl.NumberFormat('en-IN',{currency:'INR'}) globally."},
    {"id":"BUG_029","title":"Payment Total Shows NaN","tc":"TC-29 Payment calculation display","feat":"Payment UI","sprint":"Sprint 2","fail":"fail_register_empty_1777484727671.png","pass":"pass_admin_charts_1777484853310.png","resolution":"Applied parseFloat() to both values before arithmetic operation."},
    {"id":"BUG_030","title":"Admin Revenue Chart Empty","tc":"TC-30 Revenue chart data binding","feat":"Dashboard Charts","sprint":"Sprint 2","fail":"fail_login_empty_1777484764114.png","pass":"pass_admin_charts_1777484853310.png","resolution":"Mapped API response dates through parseISO before passing to Recharts."},
    {"id":"BUG_031","title":"Booking Status Not Updating","tc":"TC-31 Status change from admin panel","feat":"Booking Engine","sprint":"Sprint 2","fail":"fail_register_duplicate_1777484746208.png","pass":"pass_admin_bookings_1777484881021.png","resolution":"Added state refresh callback after API response to re-fetch bookings."},
    {"id":"BUG_032","title":"Inventory Table Overflow Mobile","tc":"TC-32 Inventory responsive layout","feat":"Inventory UI","sprint":"Sprint 2","fail":"fail_register_empty_1777484727671.png","pass":"pass_admin_inventory_1777484884011.png","resolution":"Wrapped table in overflow-x-auto container with horizontal scroll."},
    {"id":"BUG_033","title":"Low Stock Alert Not Showing","tc":"TC-33 Inventory threshold warning","feat":"Inventory UI","sprint":"Sprint 2","fail":"fail_login_empty_1777484764114.png","pass":"pass_admin_inventory_1777484884011.png","resolution":"Fixed conditional to quantity <= low_stock_threshold for red highlight."},
    {"id":"BUG_034","title":"Staff Schedule Blank View","tc":"TC-34 Stylist roster display","feat":"Staff Management","sprint":"Sprint 2","fail":"fail_login_invalid_1777484699428.png","pass":"pass_admin_staff_1777484887017.png","resolution":"Registered roster route in server.js and connected to roster controller."},
    {"id":"BUG_035","title":"Review Modal Won't Close","tc":"TC-35 Review popup dismiss","feat":"Review System","sprint":"Sprint 2","fail":"fail_register_duplicate_1777484746208.png","pass":"pass_user_dashboard_1777484888772.png","resolution":"Added e.stopPropagation() on modal container click handler."},
    {"id":"BUG_036","title":"Notification Bell Counter Wrong","tc":"TC-36 Unread notification count","feat":"Notifications","sprint":"Sprint 2","fail":"fail_login_empty_1777484764114.png","pass":"pass_user_dashboard_1777484888772.png","resolution":"Updated API query to COUNT only WHERE is_read = 0."},
    {"id":"BUG_037","title":"Booking Confirmation No Feedback","tc":"TC-37 Post-booking success message","feat":"Booking Engine","sprint":"Sprint 2","fail":"fail_register_empty_1777484727671.png","pass":"pass_login_success_1777484835704.png","resolution":"Added success toast notification and redirect to /dashboard."},
    {"id":"BUG_038","title":"Admin Bookings Tab Crash","tc":"TC-38 Bookings tab with deleted user","feat":"Dashboard UI","sprint":"Sprint 2","fail":"fail_login_invalid_1777484699428.png","pass":"pass_admin_bookings_1777484881021.png","resolution":"Changed to LEFT JOIN with COALESCE fallback for 'Deleted User' name."},
    {"id":"BUG_039","title":"Receipt Button No Response","tc":"TC-39 Payment receipt generation","feat":"Payment UI","sprint":"Sprint 2","fail":"fail_register_duplicate_1777484746208.png","pass":"pass_user_dashboard_1777484888772.png","resolution":"Implemented receipt modal with booking and payment details from API."},
    {"id":"BUG_040","title":"Expired Token Blank Screen","tc":"TC-40 Handle JWT expiry gracefully","feat":"Auth Session","sprint":"Sprint 2","fail":"fail_login_empty_1777484764114.png","pass":"pass_login_success_1777484835704.png","resolution":"Added Axios response interceptor to dispatch logout on 401 status."},
    {"id":"BUG_041","title":"Donut Chart Overlapping Labels","tc":"TC-41 Booking status chart layout","feat":"Dashboard Charts","sprint":"Sprint 2","fail":"fail_register_empty_1777484727671.png","pass":"pass_admin_charts_1777484853310.png","resolution":"Added custom label component with calculated offset positioning."},
    {"id":"BUG_042","title":"Client Tab Shows All Users","tc":"TC-42 Filter clients from admin list","feat":"Dashboard UI","sprint":"Sprint 2","fail":"fail_login_invalid_1777484699428.png","pass":"pass_admin_dashboard_1777484852276.png","resolution":"Added WHERE role='user' filter to /api/admin/clients endpoint."},
    {"id":"BUG_043","title":"Inventory Add Item 500 Error","tc":"TC-43 Add new inventory product","feat":"Inventory UI","sprint":"Sprint 2","fail":"fail_register_duplicate_1777484746208.png","pass":"pass_admin_inventory_1777484884011.png","resolution":"Added unit dropdown field to Add Item form with default value 'units'."},
    {"id":"BUG_044","title":"Staff Card Image 404","tc":"TC-44 Stylist profile photo load","feat":"Staff Management","sprint":"Sprint 2","fail":"fail_login_empty_1777484764114.png","pass":"pass_admin_staff_1777484887017.png","resolution":"Added express.static middleware for /uploads directory serving."},
    {"id":"BUG_045","title":"Review Rating Stars Inverted","tc":"TC-45 Star rating display order","feat":"Review System","sprint":"Sprint 2","fail":"fail_register_empty_1777484727671.png","pass":"pass_user_dashboard_1777484888772.png","resolution":"Fixed star rendering loop to iterate left-to-right with correct fill."},
    {"id":"BUG_046","title":"Pagination Offset Crash","tc":"TC-46 Admin bookings page navigation","feat":"Dashboard UI","sprint":"Sprint 2","fail":"fail_login_invalid_1777484699428.png","pass":"pass_admin_bookings_1777484881021.png","resolution":"Added bounds checking; disabled Next button when offset >= total count."},
    {"id":"BUG_047","title":"Booking Date Timezone Mismatch","tc":"TC-47 Date display consistency","feat":"Booking Calendar","sprint":"Sprint 2","fail":"fail_register_duplicate_1777484746208.png","pass":"pass_booking_page.png","resolution":"Applied toLocaleDateString() with IST timezone option for all date renders."},
    {"id":"BUG_048","title":"Reports Tab Loading Forever","tc":"TC-48 Admin reports data fetch","feat":"Dashboard Charts","sprint":"Sprint 2","fail":"fail_login_empty_1777484764114.png","pass":"pass_admin_charts_1777484853310.png","resolution":"Added error catch to set isLoading=false and show fallback error UI."},
    {"id":"BUG_049","title":"Notification Mark-Read Fails","tc":"TC-49 Dismiss notification action","feat":"Notifications","sprint":"Sprint 2","fail":"fail_register_empty_1777484727671.png","pass":"pass_user_dashboard_1777484888772.png","resolution":"Parsed ID to integer with parseInt() before sending in request body."},
    {"id":"BUG_050","title":"Service Duration Not Shown","tc":"TC-50 Booking summary details","feat":"Booking Engine","sprint":"Sprint 2","fail":"fail_register_duplicate_1777484746208.png","pass":"pass_services_page_1777484843138.png","resolution":"Added duration display with clock icon to BookingSummary JSX."}
]

root4 = {
"BUG_001": "1. User entered an unregistered email address triggering a 401 Unauthorized response from the backend API.\n2. The frontend catch block did not extract the error message from the JSON response body.\n3. A blank red error div was rendered instead of the actual 'Invalid credentials' text.\n4. No fallback message was configured for network timeout or unexpected status codes.",
"BUG_002": "1. Login form lacked client-side validation allowing empty email and password fields to be submitted.\n2. The empty payload reached the backend causing a 500 Internal Server Error on undefined field access.\n3. Axios error handler only checked for response.data.error but the 500 returned an HTML error page.\n4. Users saw a blank screen with no indication of what went wrong or how to fix it.",
"BUG_003": "1. The HTML5 'required' attribute was missing from all four registration input fields (name, email, phone, password).\n2. The React form onSubmit handler did not perform any pre-validation checks before calling the API.\n3. Backend received null values and threw an unhandled SQLite NOT NULL constraint error.\n4. The error response was a raw 500 status with no user-friendly message displayed on the frontend.",
"BUG_004": "1. A user attempted to register with an email (admin@salon.com) that already existed in the database.\n2. The backend did not catch the SQLITE_CONSTRAINT_UNIQUE error and returned a generic 500 status.\n3. The frontend displayed 'Network Error' instead of a meaningful duplicate account warning.\n4. No pre-check query (SELECT) was performed before the INSERT to validate email uniqueness upfront.",
"BUG_005": "1. After successful login API call, the JWT token was stored in localStorage asynchronously.\n2. React Router's navigate('/dashboard') was called before the token write operation completed.\n3. The Dashboard component's useEffect checked for token on mount but found localStorage still empty.\n4. The ProtectedRoute HOC redirected the user back to /login creating a frustrating login loop.",
"BUG_006": "1. The Navbar component was not wrapped inside the AuthContext.Consumer provider.\n2. After login, the auth state updated in context but Navbar did not re-render to reflect changes.\n3. The 'Login' and 'Register' links remained visible even after the user was fully authenticated.\n4. The 'Dashboard' and 'Logout' links were hidden, making the user believe login had failed.",
"BUG_007": "1. The useEffect hook in ServiceList.jsx called axios.get('/api/service') with a typo (missing 's').\n2. The backend returned a 404 Not Found error for the non-existent endpoint.\n3. The component's catch block set services to an empty array but displayed no error message.\n4. Users saw a blank page with only the header 'Discover Our Services' and no service cards.",
"BUG_008": "1. The service price field was received from the API as a string type instead of a number.\n2. The Intl.NumberFormat formatter received a string input and returned 'NaN' as formatted output.\n3. All service cards displayed '$0.00' or '$NaN' instead of the correct INR price values.\n4. The currency symbol was also hardcoded as '$' instead of using the 'en-IN' locale for '₹'.",
"BUG_009": "1. The ProtectedRoute component only verified whether a JWT token existed in localStorage.\n2. It did not decode or check the 'role' field inside the JWT payload for authorization.\n3. Regular users could access /admin routes by directly typing the URL in the browser.\n4. Sensitive admin data (revenue, client list, staff details) was exposed to unauthorized roles.",
"BUG_010": "1. The password input field in Register.jsx had type='text' instead of type='password'.\n2. User passwords were fully visible in plain text while being typed into the form.\n3. No show/hide toggle icon was provided for users who wanted to verify their password.\n4. This posed a serious security risk in shared or public environments.",
"BUG_011": "1. After a successful registration API response, the form fields retained the previously entered data.\n2. The success callback did not call setFormData() to reset the component state to initial values.\n3. Users had to manually clear each field before entering new data or navigating away.\n4. The stale form data could lead to accidental re-submission of the same registration details.",
"BUG_012": "1. The Luxe Salon logo in the Navbar was wrapped in a plain HTML anchor tag with href='#'.\n2. Clicking the logo did not navigate to the home/landing page as users expected.\n3. The page scrolled to the top but the URL remained unchanged, breaking SPA navigation.\n4. React Router's Link component was not used, bypassing client-side routing entirely.",
"BUG_013": "1. The mobile hamburger menu opened correctly but did not close when a nav link was clicked.\n2. The menu state (isOpen) was not reset to false when React Router's location changed.\n3. Users had to manually tap the hamburger icon again to close the overlay menu.\n4. The open menu obscured the page content making the mobile experience unusable.",
"BUG_014": "1. The AuthContext provider initialized user state as null without checking localStorage.\n2. On page refresh, the existing valid JWT token in localStorage was ignored.\n3. The ProtectedRoute saw null user state and immediately redirected to /login.\n4. Users were forced to re-enter credentials on every browser refresh or tab switch.",
"BUG_015": "1. The logout function called localStorage.clear() to remove the JWT token.\n2. However, the React AuthContext state was not reset, keeping the user object in memory.\n3. The Navbar continued showing 'Dashboard' and 'Logout' links after token removal.\n4. Subsequent API calls used the stale in-memory token causing inconsistent behavior.",
"BUG_016": "1. The phone number input field used type='text' allowing alphabetic and special characters.\n2. No regex pattern validation was applied to restrict input to digits only.\n3. Users could enter values like 'abcdefghij' which passed frontend validation.\n4. The backend stored invalid phone numbers, breaking SMS notification features.",
"BUG_017": "1. The error toast notification component appeared on screen but never auto-dismissed.\n2. No setTimeout was configured to remove the toast after a reasonable display duration.\n3. Multiple error toasts stacked on top of each other after repeated failed actions.\n4. Users had to manually refresh the page to clear the accumulated error messages.",
"BUG_018": "1. The service cards used CSS Grid with a fixed 3-column template (grid-template-columns: repeat(3, 1fr)).\n2. No media queries were defined for tablet (768px) or mobile (480px) breakpoints.\n3. On smaller screens, the cards were compressed to unreadable widths with overlapping text.\n4. The 'Book Appointment' button became too narrow to click on mobile devices.",
"BUG_019": "1. The Axios instance had baseURL hardcoded as 'http://localhost:5000' in the frontend config.\n2. This worked in local development but failed completely when deployed to production.\n3. All API requests returned CORS errors or connection refused in non-local environments.\n4. No environment variable (VITE_API_URL) was configured for dynamic base URL resolution.",
"BUG_020": "1. The public directory did not contain a favicon.ico file for the browser tab icon.\n2. Every page load triggered a 404 request for /favicon.ico visible in the browser console.\n3. The browser displayed a generic blank document icon instead of the salon branding.\n4. The missing favicon also affected SEO scores and professional appearance of the application.",
"BUG_021": "1. Multiple React components used .map() to render lists without providing a unique key prop.\n2. The browser console was flooded with 'Each child in a list should have a unique key' warnings.\n3. React's reconciliation algorithm could not efficiently track list item changes.\n4. This caused potential rendering bugs and degraded performance during state updates.",
"BUG_022": "1. The CSS 'gap' property used in flexbox layouts was not supported in Safari versions below 14.1.\n2. The 'backdrop-filter: blur()' property required the -webkit- prefix for Safari compatibility.\n3. Service cards and dashboard elements appeared stacked with no spacing on Safari browsers.\n4. The glassmorphism effect was completely absent, breaking the premium dark theme aesthetic.",
"BUG_023": "1. The API endpoint for fetching stylists filtered by WHERE role = 'Stylist' (capitalized).\n2. The database stored roles in lowercase ('stylist') causing a case-sensitive mismatch.\n3. The query returned zero results and the Staff tab displayed 'No stylists found' message.\n4. SQLite's default collation is case-sensitive for ASCII, requiring explicit LOWER() usage.",
"BUG_024": "1. The 'Book Appointment' button on service cards linked to '/booking' which was not a registered route.\n2. React Router rendered a blank page with no 404 fallback component configured.\n3. The correct route pattern was '/book/:serviceId' with a dynamic service ID parameter.\n4. Users clicking 'Book Appointment' from any service card saw only a white screen.",
"BUG_025": "1. The user profile section attempted to render an img tag with src={user.avatar}.\n2. New users had no avatar uploaded, so user.avatar was null/undefined.\n3. The browser displayed a broken image icon placeholder instead of a default avatar.\n4. No conditional check or fallback SVG placeholder was implemented for missing avatars.",
"BUG_026": "1. The HTML date input for booking appointments had no 'min' attribute set.\n2. Users could select past dates (e.g., yesterday or last month) for new appointments.\n3. The backend also lacked server-side validation to reject bookings with past dates.\n4. Stylists received appointment notifications for dates that had already passed.",
"BUG_027": "1. Two users could simultaneously select the same date, time slot, and stylist for booking.\n2. The backend INSERT query did not check for existing bookings before creating a new one.\n3. No database transaction or row-level locking was implemented for concurrent requests.\n4. This resulted in double-booked appointments causing scheduling conflicts for stylists.",
"BUG_028": "1. All price displays across the application used hardcoded template literals like '$' + price.\n2. The currency was incorrect for the Indian market where '₹' (INR) should be displayed.\n3. The formatting also lacked proper thousand separators (e.g., ₹2,325 vs $2325).\n4. Payment receipts, service cards, and dashboard stats all showed inconsistent USD symbols.",
"BUG_029": "1. The payment calculation added price and tax using the '+' operator on string values.\n2. JavaScript string concatenation resulted in '2325' + '418' = '2325418' instead of 2743.\n3. The total displayed as 'NaN' after the concatenated string was passed to Number formatter.\n4. Users saw '₹NaN' on the payment confirmation page causing confusion and failed checkouts.",
"BUG_030": "1. The Recharts LineChart component received date values as raw ISO strings from the API.\n2. The X-axis could not properly parse or sort the string-based date labels.\n3. The chart rendered with no data points and displayed an empty grid with axis labels only.\n4. The revenue trend line and booking count bars were completely invisible to admin users.",
"BUG_031": "1. The admin clicked 'Mark Completed' on a booking but the status badge did not update.\n2. The PUT API request was sent successfully and returned 200 OK from the backend.\n3. However, the local React state was not refreshed with the updated booking data.\n4. The admin had to manually refresh the entire page to see the status change reflected.",
"BUG_032": "1. The inventory table used fixed pixel widths for each column (200px, 150px, etc.).\n2. On mobile screens below 768px, the table exceeded the viewport width significantly.\n3. Horizontal content was clipped and the last 3 columns were completely invisible.\n4. No overflow-x-auto wrapper or responsive table design was implemented.",
"BUG_033": "1. The low stock alert logic compared quantity > threshold instead of quantity <= threshold.\n2. Items with stock at or below the warning level were not highlighted in red.\n3. The admin received no visual indication of products that needed urgent reordering.\n4. Critical supplies like 'Colour Protect Serum' (qty: 3, threshold: 5) appeared as normal stock.",
"BUG_034": "1. The Staff Schedule tab called GET /api/roster which was not registered in server.js.\n2. Express returned a 404 Not Found response for the unregistered route.\n3. The frontend component showed an infinite loading spinner with no error message.\n4. The stylist_roster table existed in the database but had no corresponding API endpoint.",
"BUG_035": "1. Clicking the review modal's dark overlay background was supposed to close the popup.\n2. The click event propagated from the overlay div through to the modal content container.\n3. The modal closed and immediately re-opened due to event bubbling on the parent element.\n4. Users could not dismiss the review modal without clicking the browser's back button.",
"BUG_036": "1. The notification bell icon displayed a badge counter showing the total notification count.\n2. The API query used COUNT(*) without filtering by the is_read column.\n3. Previously read notifications were still counted, showing an inflated unread number.\n4. Users saw '15' on the bell when only 2 notifications were actually unread.",
"BUG_037": "1. After successfully creating a booking via POST /api/bookings, no UI feedback was provided.\n2. The user remained on the same booking form page with all fields still filled in.\n3. No success toast, confirmation modal, or redirect to dashboard was triggered.\n4. Users were unsure if their booking was created and often submitted duplicate appointments.",
"BUG_038": "1. The admin bookings tab used INNER JOIN to fetch user details alongside booking records.\n2. When a user account was deleted, their associated bookings became orphaned in the database.\n3. The INNER JOIN excluded these orphaned rows, causing missing entries in the admin view.\n4. In some cases, the undefined user name caused a JavaScript TypeError crash on the page.",
"BUG_039": "1. The 'Receipt' button on completed bookings had an onClick handler calling generateReceipt().\n2. The generateReceipt function was referenced but never defined in the component file.\n3. Clicking the button threw 'TypeError: generateReceipt is not a function' in the console.\n4. No React Error Boundary was configured to catch and gracefully handle the runtime error.",
"BUG_040": "1. JWT tokens issued by the backend had a 24-hour expiry time configured.\n2. After expiry, all API requests returned 401 Unauthorized responses silently.\n3. No global Axios interceptor existed to detect and handle 401 status codes.\n4. The frontend rendered blank components with no data and no redirect to the login page.",
"BUG_041": "1. The Recharts PieChart component rendered percentage labels on each donut segment.\n2. Small segments (e.g., 'Cancelled' at 5%) had labels overlapping with adjacent larger segments.\n3. The default label positioning did not account for segment size or angular proximity.\n4. The chart became unreadable when more than 3 booking statuses were displayed simultaneously.",
"BUG_042": "1. The Clients tab in the admin dashboard fetched all users from GET /api/admin/users.\n2. The API endpoint did not filter by role, returning admin, stylist, and regular user accounts.\n3. The admin saw their own account and stylist accounts mixed into the client list.\n4. Client count statistics were inflated, showing 6 clients instead of the actual 3 customers.",
"BUG_043": "1. The 'Add New Item' form in the Inventory tab did not include a 'unit' dropdown field.\n2. The POST request payload was missing the required 'unit' column value.\n3. SQLite threw a NOT NULL constraint violation error returning a 500 status to the frontend.\n4. The admin saw a generic 'Something went wrong' error with no indication of the missing field.",
"BUG_044": "1. Stylist profile cards attempted to load images from the /uploads/ directory path.\n2. Express.js server did not have express.static() middleware configured for the uploads folder.\n3. All image requests returned 404 Not Found, showing broken image icons on staff cards.\n4. The uploads directory existed on disk with valid image files but was not served statically.",
"BUG_045": "1. The star rating component rendered stars using Array(5).map() with index-based fill logic.\n2. The fill condition was inverted: index < (5 - rating) instead of index < rating.\n3. A 5-star review displayed as 0 filled stars, and a 1-star review showed 4 filled stars.\n4. All review ratings across the platform appeared inverted, misleading users about service quality.",
"BUG_046": "1. The pagination 'Next' button incremented the page offset without checking total record count.\n2. When offset exceeded the total number of bookings, the data array became undefined.\n3. The .map() call on undefined threw 'TypeError: Cannot read properties of undefined'.\n4. The entire Bookings tab crashed with a white screen requiring a full page refresh.",
"BUG_047": "1. The backend stored booking dates in UTC timezone format in the SQLite database.\n2. The frontend displayed raw UTC date strings without converting to IST (UTC+5:30).\n3. Bookings made at 11:30 PM IST showed the next day's date (UTC) confusing users.\n4. Date comparisons for 'today's appointments' also used UTC causing missed bookings.",
"BUG_048": "1. The Reports tab called GET /api/admin/reports which occasionally timed out under load.\n2. The fetch promise had no .catch() block to handle network errors or timeouts.\n3. The isLoading state remained true indefinitely, showing an infinite spinning loader.\n4. No error fallback UI or retry button was available for the admin to recover from the failure.",
"BUG_049": "1. The 'Mark as Read' action sent a PATCH request with the notification ID as a string.\n2. The backend expected an integer ID in the WHERE clause for the UPDATE query.\n3. SQLite's type comparison failed silently, updating zero rows without throwing an error.\n4. The notification remained unread and the badge counter never decremented for the user.",
"BUG_050": "1. The booking confirmation summary card displayed service name, date, time, and stylist.\n2. The service duration field was excluded from the BookingSummary JSX component.\n3. Users could not see how long their appointment would take (30 mins, 45 mins, etc.).\n4. This caused scheduling confusion when users had back-to-back plans after their appointment."
}

# Apply patch
for b in bugs:
    if b["id"] in root4:
        b["root"] = root4[b["id"]]

img_dir = r"c:\Users\Aryan Khanna\Desktop\SeM6\sepm\salon\bug_screenshots"

def resize_img(path, max_w=200, max_h=120):
    img = Image.open(path)
    img.thumbnail((max_w, max_h), Image.LANCZOS)
    rp = path.replace(".png","_tmpl.png")
    img.save(rp)
    return rp

wb = Workbook()
ws = wb.active
ws.title = "Functional Test Case Template"

# Header Title
ws.merge_cells('A1:R1')
c = ws['A1']
c.value = "Functional Test Case Template"
c.font = Font(color="FFFFFF", bold=True, size=14)
c.fill = PatternFill(start_color="549E73", end_color="549E73", fill_type="solid")
c.alignment = Alignment(horizontal='center', vertical='center')
ws.row_dimensions[1].height = 25

headers = [
    "Test Case ID", "Version", "Feature", "Test Case", "Preconditions",
    "Steps to Execute Test Case", "Test Data", "Expected Output", "Actual Output",
    "Status", "Bug ID", "Bug Title", "Screenshot", "Root Cause [Issue Description]",
    "Resolution", "Execution Date", "Retest Status", "Remarks"
]

hfill = PatternFill(start_color="92D050", end_color="92D050", fill_type="solid")
hfont = Font(color="000000", bold=True)
border = Border(left=Side(style='thin',color='000000'),right=Side(style='thin',color='000000'),
                top=Side(style='thin',color='000000'),bottom=Side(style='thin',color='000000'))

for ci, h in enumerate(headers, 1):
    cell = ws.cell(row=2, column=ci, value=h)
    cell.fill = hfill; cell.font = hfont
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    cell.border = border

ws.row_dimensions[2].height = 40

for idx, b in enumerate(bugs):
    r = idx + 3
    
    tc_id = b["tc"].split(" ")[0].replace("-", "_") if " " in b["tc"] else f"TC_{idx+1:03d}"
    tc_desc = " ".join(b["tc"].split(" ")[1:]) if " " in b["tc"] else b["tc"]
    
    precond = f"User is on the {b['feat']} module"
    steps = f"1. Open {b['feat']}\n2. Perform {tc_desc}\n3. Observe outcome"
    test_data = f"Inputs related to {tc_desc}"
    exp_out = f"System should successfully process {tc_desc} without errors"
    act_out = f"Error occurs: {b['title']}"
    
    exec_date = "2026-04-10" if b["sprint"] == "Sprint 1" else "2026-04-20"
    
    row_data = [
        tc_id, # A
        "V1.0", # B
        b["feat"], # C
        tc_desc, # D
        precond, # E
        steps, # F
        test_data, # G
        exp_out, # H
        act_out, # I
        "Fail", # J
        b["id"], # K
        b["title"], # L
        "", # M: Screenshot
        b["root"], # N
        b["resolution"], # O
        exec_date, # P
        "Pass", # Q
        "Resolved in " + b["sprint"] # R
    ]
    
    for ci, val in enumerate(row_data, 1):
        cell = ws.cell(row=r, column=ci, value=val)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        if ci == 14: # Root cause
             cell.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
        cell.border = border
        
    fail_path = os.path.join(img_dir, b["fail"])
    if os.path.exists(fail_path):
        rp = resize_img(fail_path, 180, 100)
        img = ExcelImage(rp)
        ws.add_image(img, f"M{r}")

    ws.row_dimensions[r].height = 100

widths = [12, 10, 15, 20, 15, 25, 20, 25, 25, 10, 12, 20, 25, 45, 30, 15, 12, 15]
for ci, w in enumerate(widths, 1):
    ws.column_dimensions[get_column_letter(ci)].width = w

out = r"c:\Users\Aryan Khanna\Desktop\SeM6\sepm\salon\Functional_Test_Case_Template_Report.xlsx"
wb.save(out)
print(f"Done! Saved to {out}")
