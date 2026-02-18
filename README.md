# LGU Tourism Collection System

A Python GUI application designed to manage tourism collections for local government units. The system tracks payments, handles OR (Official Receipt) numbers, calculates fees, and generates Excel reports—all with a modern and user-friendly interface.

---

## 🚀 Purpose

This project demonstrates:

- **Backend logic in Python**: handling calculations, data validation, and record management.
- **GUI development with Tkinter**: intuitive, modern design for ease of use.
- **Excel automation with OpenPyXL**: exporting structured reports with proper formatting.
- **Problem-solving & workflow automation**: reduces manual work in recording tourism collections.

The application is ideal for small-scale municipal tourism offices that need a reliable, low-maintenance digital tool for collections and reporting.

---

## ✨ Features

- **Add, Edit, Delete Records**: Manage tourists’ data efficiently.
- **OR Number Management**: Prevents duplicate OR numbers and tracks current OR automatically.
- **Fee Calculation**: Computes registration and environmental fees per tourist.
- **Dynamic Totals**: Auto-updating totals for all records (tourists, fees, grand total).
- **Excel Report Generation**: Generates well-formatted abstracts for official use.
- **Modern GUI**: Clean and responsive interface with tooltips for usability.

---

## 🛠 Tech Stack

- **Python 3.x**
- **Tkinter** for GUI
- **OpenPyXL** for Excel reports
- **Standard Python libraries**: `datetime`, `os`, etc.

---

## 💡 Thought Process

1. **Data Handling**: All records stored in-memory with OR tracking to avoid duplicates.
2. **Validation & UX**: User input is validated for correctness; tooltips guide the user.
3. **Automation**: Automated Excel report generation reduces manual formatting work.
4. **Scalable Design**: Modular functions allow easy addition of new features or reports.

---

## 📋 How to Run
1. Clone the repository:
   ```bash
   git clone https://github.com/Cressida007/TourismCollectionSystem.git
2. Install dependencies
   pip install -r requirements.txt
3. Run the application
   python "LGU Tourism Collection System.py"

# Screenshot
<img width="1914" height="1011" alt="app screenshot" src="https://github.com/user-attachments/assets/39d0bab0-32e7-49c1-9fd8-041e524accaf" />
