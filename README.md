# Nutzwertanalyse (Utility/Scoring Analysis)

An Excel-based tool for performing a **Nutzwertanalyse** (multi-criteria decision analysis).

A Nutzwertanalyse is a structured decision-making method used to evaluate and prioritize multiple alternatives based on weighted criteria. It combines both quantitative and qualitative factors to create a clear ranking of options. ([Wikipedia](https://en.wikipedia.org/wiki/Utility_analysis))

---

## 📌 Repository Contents

This repository provides an Excel workbook and VBA modules to create and calculate a Nutzwertanalyse. The main components include:

| File                    | Description                                     |
| ----------------------- | ----------------------------------------------- |
| `DieseArbeitsmappe.cls` | Workbook-specific class module                  |
| `Modul1.bas`            | Main VBA module with the logic for the analysis |
| (other files)           | Additional tables, classes, or helper modules   |

> **Note:** The original repository does not include a README; this document provides an overview and guidance.

---

## 🚀 Purpose & Functionality

This project helps users:

* Structure multi-dimensional decision problems,
* Define and weight criteria,
* Compare alternatives objectively,
* Obtain a transparent ranking of options.

The VBA tool calculates scores for each alternative and evaluates them automatically.

---

## 🛠 Installation

1. **Clone the repository**

   ```bash
   git clone https://github.com/delobezno/Nutzwertanalyse.git
   ```
2. **Open the Excel file**
   Open the workbook in Microsoft Excel with macros enabled.
3. **Enable macros**
   Make sure Excel is allowed to run macros (e.g., trust the file location).
4. **Check the VBA editor**
   Press `ALT + F11` to view the VBA modules.

---

## 📊 How the Analysis Works

Typical steps for a Nutzwertanalyse:

1. **Define alternatives** – List all options to compare.
2. **Set evaluation criteria** – Factors that influence the decision (e.g., cost, quality, time).
3. **Assign weights** – Give each criterion a relative importance (e.g., points or percentages).

---

## 📌 Usage

Exact usage depends on the VBA implementation in the workbook, but usually:

1. Open the main worksheet.
2. Enter criteria, weights, and alternatives.
3. Run the calculation macro (via button or VBA menu).
4. Results are automatically calculated and displayed.

---

## 🧩 Possible Extensions

* Graphical evaluation (bar charts of utility values),
* Sensitivity analysis to check stability of weights,
* Export or print the analysis results.

---

## 📄 Background & Theory

The Nutzwertanalyse (utility or scoring method) is a decision tool especially useful when goals are not fully measurable in monetary terms. It combines multiple criteria to compare alternatives and supports informed decision-making.

---

## 💬 License & Contributions

No license is currently provided in the repository. If you plan to use or extend this project, define the license and add it here. Contributions via pull requests are welcome.
