#  Landlord Ledger Pro 360 - Project Handoff

**Status:** Version 4 Complete (Import Hub Fixed)
**Last Update:** January 20, 2026
**GitHub Repo:** https://github.com/kfrem/landlord-ledger-pro

## 🚀 Quick Resume
To continue working on this project in the future, simply share this file or the generator.py script with your AI assistant.

**Current State:**
The project is fully chemically defined in the generator.py script. This Python script generates the entire Excel workbook from scratch, including formatting, formulas, and data validation.

---

##  Key Files
| File | Description |
|------|-------------|
| **generator.py** |  **MASTER FILE**. This script builds the Excel file. Always edit this to make changes to the tool. |
| Landlord_Ledger_Pro_360_v4.xlsx | The latest downloadable product. Includes the fixed Import Hub. |
| sample_bank_data.csv | Dummy data for testing the import feature. |

---

##  "Memory Bank" for Next AI Session
*(If you start a new chat, paste this section to your AI)*

> "I am working on the 'Landlord Ledger Pro 360'.
> The project uses openpyxl to generate a locked/tiered Excel workbook.
> 
> **Current Logic Implemented:**
> 1. **Tier System:** Checks 'START HERE'!C10 (Count) and 'START HERE'!C12 (Key). 
> 2. **Locking:** Uses Conditional Formatting to grey out rows > 1 if Key is invalid.
> 3. **Import Hub (Version 4):** A dedicated sheet for 'Data > From Text/CSV'. 
>    - CRITICAL: The instructions tell the user to 'Load To' cell **B20** (Orange Header).
>    - Formulas in columns F:K (Blue Zone) are aligned to read specifically from Row 21 downwards.
>    - DO NOT change independent column widths in the Import Hub without checking the instruction alignment.
> 4. **Auto-Categorisation:** The Import Hub has a formula to detect 'Rent' in descriptions.
>
> **Next Steps / Ideas:**
> - [ ] Add a Mortgage Amortisation schedule?
> - [ ] Add a PDF Export macro (if user agrees to macros)?
> - [ ] Create a branded cover sheet for Gumroad images?"

---

## 🔄 How to Resume This Project
**(Copy & Paste one of these messages to your AI Assistant)**

**Option A: Same Computer**
> "I am resuming work on the Landlord Ledger Pro project in this folder. Please read the `HANDOFF_README.md` file to understand the project history, the tier-locking logic, and the Python generator script, then help me continue."

**Option B: Different Computer / New Environment**
> "I want to resume work on my Landlord Ledger Pro project. Please clone the repository `https://github.com/kfrem/landlord-ledger-pro.git` and specifically read the `HANDOFF_README.md` file to get up to speed on the project architecture."

## 🛠 How to Modify
Do **not** edit the .xlsx file manually if you want to keep version control. 
1. Open generator.py.
2. Edit the code (e.g., change colors, add sheets, fix formulas).
3. Run python generator.py.
4. A new .xlsx file will be created instantly.
