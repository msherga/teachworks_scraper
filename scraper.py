import requests
from bs4 import BeautifulSoup
import openpyxl
import time
import re
import getpass
import tkinter as tk
from tkinter import filedialog


# Create a session to persist login and cookies
session = requests.Session()

subdomain = ""#needs input
login_url = "https://NULL.teachworks.com/accounts/login"#replace NULL with whatever is needed

# Keep prompting until login succeeds
while True:
    # Prompt for creds
    email = input("Enter your login email: ").strip()
    password = getpass.getpass("Enter your password: ")

    # Get login page and extract CSRF token (must be fresh each attempt)
    login_page = session.get(login_url)
    soup = BeautifulSoup(login_page.text, "html.parser")
    auth_token_input = soup.find("input", {"name": "authenticity_token"})
    auth_token = auth_token_input["value"] if auth_token_input else None

    # Prepare and send login form with token
    login_data = {
        "authenticity_token": auth_token,
        "user[email]": email,
        "user[password]": password,
        "user[remember_me]": "0",
        "user[subdomain]": subdomain
    }
    response = session.post(login_url, data=login_data)

    # Confirm login by checking redirect to /calendar
    if response.url.endswith("/calendar"):
        print("[+] Login successful.")
        break

    print("[-] Login failed. Please try again.\n")

# Step 4: Setup Excel file
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Session Data"

# Define column headers
headers = [
    "Date", "Start", "Lesson Name", "Teacher", "Student", "Status",
    "Service", "Location", "Cost", "Shared Notes"
]
ws.append(headers)

# Step 5: Loop through paginated lesson pages
page = 1
while True:
    print(f"[>] Scraping page {page}...")
    url = f"https://NULL.teachworks.com/participants?page={page}"#replace NULL with appropriate text
    page_html = session.get(url)
    soup = BeautifulSoup(page_html.text, "html.parser")

    rows = soup.select("table tbody tr")

    # Stop if table says "No results found."
    if len(rows) == 1 and "No results found" in rows[0].text:
        print("[*] No more results. Stopping.")
        break

    for row in rows:
        cols = row.find_all("td")
        if not cols or len(cols) < 6:
            continue

        # Extract base row info
        date = cols[0].text.strip()
        start = cols[1].text.strip()
        lesson_link = cols[2].find("a")
        lesson_name = lesson_link.text.strip() if lesson_link else cols[2].text.strip()
        detail_url = "https://NULL.teachworks.com" + lesson_link["href"] if lesson_link else ""#replace NULL as above
        teacher = cols[3].text.strip()
        student = cols[4].text.strip()
        status = cols[5].text.strip()

        # Defaults for detail fields
        service = location = cost = notes = ""

        # Visit the detail page
        if detail_url:
            detail_page = session.get(detail_url)
            detail_soup = BeautifulSoup(detail_page.text, "html.parser")

            # Helper function to extract labeled text
            def get_label_value(label_text):
                el = detail_soup.find("strong", string=label_text)
                if el and el.next_sibling:
                    return el.next_sibling.strip().strip(":").strip()
                return ""

            service = get_label_value("Service:")
            location = get_label_value("Location:")
            cost = get_label_value("Cost:")

            notes_div = detail_soup.find("div", class_="participant-notes")
            notes = notes_div.text.strip() if notes_div else ""

            # Remove leading "Shared notes" if present
            if notes.lower().startswith("shared notes"):
                notes = notes[len("shared notes"):].strip(" :.-\n")

            # Normalize quotes
            notes = notes.replace('“', '"').replace('”', '"').replace('‘', "'").replace('’', "'")

            # Fix doubled double-quotes
            notes = notes.replace('""', '"')

            # Collapse multiple spaces/newlines
            notes = re.sub(r'\s+', ' ', notes).strip()

            time.sleep(0.5)  # Be nice to the server

        # Append row to Excel sheet
        ws.append([
            date, start, lesson_name, teacher, student, status,
            service, location, cost, notes
        ])

    page += 1  # Move to next page

# Prompt user to choose save location and filename
root = tk.Tk()
root.withdraw()  # Hide the empty Tk window
root.attributes("-topmost", True)

output_file = filedialog.asksaveasfilename(
    title="Save session notes as...",
    defaultextension=".xlsx",
    filetypes=[("Excel files", "*.xlsx")],
    initialfile="participants.xlsx"
)

if not output_file:
    print("[-] No file selected. Exiting without saving.")
    exit()

wb.save(output_file)
print(f"[+] Data saved to {output_file}")
