# 🤖 Employee Registration Portal — UiPath RPA Automation

> An end-to-end Robotic Process Automation (RPA) project built with **UiPath Studio** that reads **50 structured employee records** from Excel and automatically fills a **16-field custom web portal** with live logging and completion verification.

**Built with:** ⚡ UiPath Studio (Modern Design) • 💻 VB.NET • 📊 Microsoft Excel • 🌐 HTML / CSS / JavaScript • 🧭 Google Chrome

---

## 📊 At a Glance

- **Records Processed:** 50 employees
- **Fields Per Record:** 16 fields across 3 sections
- **Total Automated Inputs:** 800 form entries
- **Input Mode:** `Simulate` (fast & reliable background execution)
- **Target Application:** Custom local HTML/CSS portal (`web/index.html`)

---

## 🎥 Live Demo Videos

### 1️⃣ Starting the Workflow in UiPath Studio
Shows the complete `Main.xaml` sequence inside UiPath Studio and starting execution using **Debug File / Run**.

https://github.com/Aap2605/UiPath-Employee-Registration-Automation/raw/main/demo/01_uipath_workflow_run.mp4

### 2️⃣ Automated Form Filling in Chrome (16 Fields + Live Counter)
Shows the bot dynamically typing data into **Personal Information**, **Company Details**, and **Address Details**, clicking **Submit Record**, and updating the live submission counter.

https://github.com/Aap2605/UiPath-Employee-Registration-Automation/raw/main/demo/02_automated_form_filling.mp4

---

## 💡 Problem Statement & Why This Matters

In HR, onboarding, and operations teams, transferring employee data from Excel sheets into web portals manually is slow and prone to errors. Typing **16 fields × 50 employees (800 entries)** by hand takes time and makes it easy to miss a row or introduce typos.

This RPA bot solves that completely:
- ⏱️ **Faster Execution:** Processes all 50 records in a single run (`Ctrl + F5`).
- 🎯 **High Accuracy:** Maps Excel columns directly to form fields using `DataTable` expressions.
- 👀 **Live Visibility:** Updates a real-time counter (`0 → 50 RECORDS SUBMITTED`) and **Recent Submissions** table.
- 📂 **Background Reading:** Reads `.xlsx` files via `Read Range Workbook` without needing Excel open.

---

## 🔄 How the Workflow Works (`Main.xaml`)

1. **Read Range Workbook**  
   Reads `data\employee_data.xlsx` (`Sheet1`) into a `DataTable` variable named `dtChallenge` with headers enabled.

2. **Use Application/Browser (Modern)**  
   Attaches to the Google Chrome window running `web/index.html` to keep UI selectors fast and reliable.

3. **For Each Row in Data Table**  
   Loops through every row (`CurrentRow`) in `dtChallenge`:
   - Fills **6 fields** in *Personal Information*
   - Fills **6 fields** in *Company Details*
   - Fills **4 fields** in *Address Details*
   - Clicks the **Submit Record** button

4. **Message Box**  
   After all 50 rows are processed, displays a dynamic completion popup:
   > `"Excel sheet data form filling is completed! Total records submitted: " + dtChallenge.Rows.Count.ToString`

---

## 🧩 Complete 16-Field Mapping (Excel → Web Portal)

### 👤 Section 1: Personal Information
| # | Web Form Field | Excel Column | Activity | VB.NET Expression | Input Mode |
| :---: | :--- | :--- | :---: | :--- | :---: |
| 1 | First Name | `First Name` | `Type Into` | `CurrentRow("First Name").ToString` | `Simulate` |
| 2 | Last Name | `Last Name` | `Type Into` | `CurrentRow("Last Name").ToString` | `Simulate` |
| 3 | Email | `Email` | `Type Into` | `CurrentRow("Email").ToString` | `Simulate` |
| 4 | Phone Number | `Phone Number` | `Type Into` | `CurrentRow("Phone Number").ToString` | `Simulate` |
| 5 | Date of Birth | `Date of Birth` | `Type Into` | `CurrentRow("Date of Birth").ToString` | `Simulate` |
| 6 | Gender | `Gender` | `Type Into` | `CurrentRow("Gender").ToString` | `Simulate` |

### 🏢 Section 2: Company Details
| # | Web Form Field | Excel Column | Activity | VB.NET Expression | Input Mode |
| :---: | :--- | :--- | :---: | :--- | :---: |
| 7 | Employee ID | `Employee ID` | `Type Into` | `CurrentRow("Employee ID").ToString` | `Simulate` |
| 8 | Company Name | `Company Name` | `Type Into` | `CurrentRow("Company Name").ToString` | `Simulate` |
| 9 | Department | `Department` | `Type Into` | `CurrentRow("Department").ToString` | `Simulate` |
| 10 | Role in Company | `Role in Company` | `Type Into` | `CurrentRow("Role in Company").ToString` | `Simulate` |
| 11 | Experience (Years) | `Experience` | `Type Into` | `CurrentRow("Experience").ToString` | `Simulate` |
| 12 | Primary Skill | `Primary Skill` | `Type Into` | `CurrentRow("Primary Skill").ToString` | `Simulate` |

### 📍 Section 3: Address Details & Submit
| # | Web Form Field | Excel Column | Activity | VB.NET Expression | Input Mode |
| :---: | :--- | :--- | :---: | :--- | :---: |
| 13 | Address | `Address` | `Type Into` | `CurrentRow("Address").ToString` | `Simulate` |
| 14 | City | `City` | `Type Into` | `CurrentRow("City").ToString` | `Simulate` |
| 15 | State | `State` | `Type Into` | `CurrentRow("State").ToString` | `Simulate` |
| 16 | Pincode | `Pincode` | `Type Into` | `CurrentRow("Pincode").ToString` | `Simulate` |
| 17 | **Submit Record** | — | `Click` | Submits form & updates live log | `Simulate` |

### Variables Used
- **`dtChallenge`** (`System.Data.DataTable`, Scope: `Main`) — Stores all 50 rows and 16 columns from `employee_data.xlsx`.
- **`CurrentRow`** (`System.Data.DataRow`, Scope: `For Each Row`) — Holds the current employee record during each loop iteration.

---

## 🛠️ Key Technical Decisions

- **`Read Range Workbook` over Excel Application Scope:** Reads `.xlsx` files directly from disk without opening Microsoft Excel, keeping execution lightweight.
- **`Simulate` Input Mode:** Sends keystrokes and clicks directly to the Chrome DOM instead of using hardware mouse/keyboard events, making 50-row automation fast and stable.
- **Custom Local Web Portal (`web/index.html`):** Gives full control over testing and live visual verification without relying on external websites.

---

## 📁 Folder Structure

```text
UiPath-Employee-Registration-Automation/
├── Main.xaml
├── data/
│   └── employee_data.xlsx
├── web/
│   └── index.html
├── demo/
│   ├── 01_uipath_workflow_run.mp4
│   └── 02_automated_form_filling.mp4
└── README.md
