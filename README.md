# ExpenseParser

A lightweight bookkeeping tool built with **Python** and **Streamlit** to parse raw text expense logs into structured tables and Excel files.  
Perfect for quickly recalculating expenses, keeping daily logs, and maintaining clean records.

---

## Features
- Parse expense text (e.g. `Item - Price`) grouped by **dates**
- Auto-detect **item, quantity, and price**
- Preview expenses in a clean interactive **table**
- Append parsed data to an existing Excel file OR create a new one
- Automatically calculate **subtotals** and **grand totals**
- Error handling for invalid text and Excel uploads
- Mobile-friendly (Streamlit deployment)

---

## Tech Stack
- **Python**
- **Streamlit** – GUI for mobile & web
- **Pandas** – Data manipulation
- **OpenPyXL** – Excel writing
- **Regex** – Parsing raw text

---


## Project Structure
```
ExpenseParser/
│── app.py # Main Streamlit app
│── requirements.txt # Dependencies
│── README.md # Documentation
```


## **Live Demo**
[Try ExpenseParser here](https://expenseparser.onrender.com/)
