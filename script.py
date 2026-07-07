from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

# === CREATE NEW WORKBOOK ===
wb = Workbook()
ws = wb.active
ws.title = "Test Cases"

# Headers
headers = ["Test ID", "Test Scenario", "Test Case Description", "Test Steps", 
           "Expected Result", "Actual Result", "Status", "Notes"]

for col, header in enumerate(headers, 1):
    cell = ws.cell(row=1, column=col, value=header)
    cell.font = Font(bold=True)
    cell.fill = PatternFill(start_color="DDDDDD", end_color="DDDDDD", fill_type="solid")
    cell.alignment = Alignment(horizontal="center", vertical="center")

# Initial data
initial_data = [
    ["TC001", "Homepage Load", "Verify homepage loads correctly", 
     "1. Navigate to https://www.jumia.com.ng/\n2. Observe page content", 
     "Homepage loads without errors, displays products and navigation", 
     "Loaded successfully with flash sales and categories visible", "Pass", "Tested on desktop"],
    
    ["TC002", "Search Functionality", "Search for a product", 
     '1. Enter "Samsung phone" in search bar\n2. Submit search', 
     "Relevant products displayed", 
     "Multiple Samsung phones shown", "Pass", ""],
]

for row_data in initial_data:
    ws.append(row_data)

# Save initial version
wb.save("jumia_test_cases.xlsx")
print("Initial spreadsheet created.")

# === ADD MORE TEST CASES (Second step) ===
wb = load_workbook("jumia_test_cases.xlsx")
ws = wb.active

additional_data = [
    ["TC003", "Product Details", "View product page", 
     "1. Click on a product from homepage\n2. Check details, images, price", 
     "Detailed info, multiple images, add to cart button visible", 
     "All elements loaded correctly", "Pass", "Good image zoom"],
    
    ["TC004", "Add to Cart", "Add item to shopping cart", 
     "1. Select product\n2. Click Add to Cart", 
     "Item added, cart count updates", 
     "Item in cart, count increased", "Pass", ""],
    
    ["TC005", "Cart Management", "Modify cart items", 
     "1. Go to cart\n2. Change quantity or remove item", 
     "Quantity updates, total recalculates", 
     "Changes applied successfully", "Pass", ""],
    
    ["TC006", "Checkout Process", "Initiate checkout", 
     "1. Proceed to checkout from cart\n2. Enter shipping info", 
     "Proceeds to payment without errors", "Flow worked", "Pass", "No account needed for guest?"],
    
    ["TC007", "Filters and Sorting", "Apply filters on category page", 
     "1. Go to Electronics\n2. Apply price filter", 
     "Results filtered correctly", "Fewer relevant results", "Pass", ""],
    
    ["TC008", "User Registration", "Create new account", 
     "1. Click sign up\n2. Fill form and submit", 
     "Account created, confirmation email", "Success", "Pass", "Tested with dummy data"],
    
    ["TC009", "Login", "User login", 
     "1. Enter credentials\n2. Submit", 
     "Access to account dashboard", "Logged in", "Pass", ""],
    
    ["TC010", "Search with Filters", "Search and refine", 
     '1. Search "laptop"\n2. Filter by brand', 
     "Accurate results", "Results match", "Pass", ""],
    
    ["TC011", "Mobile Responsiveness", "Test on mobile view", 
     "Resize browser or use mobile", 
     "Site adapts well", "Responsive layout", "Pass", ""],
    
    ["TC012", "Payment Options", "View payment methods", 
     "During checkout, check options", 
     "Multiple methods available (card, cash on delivery)", 
     "Visible options", "Pass", ""],
]

for row_data in additional_data:
    ws.append(row_data)

# Auto-adjust column widths
for column in ws.columns:
    max_length = 0
    column_letter = column[0].column_letter
    for cell in column:
        try:
            if len(str(cell.value)) > max_length:
                max_length = len(str(cell.value))
        except:
            pass
    adjusted_width = min((max_length + 2), 60)
    ws.column_dimensions[column_letter].width = adjusted_width

wb.save("jumia_test_cases.xlsx")
print("All test cases added and spreadsheet finalized.")
