# Poultry Production Optimization System

An Excel-based optimization tool developed to determine the optimal number of birds to select from different weight categories while satisfying poultry portion production requirements.

## Project Overview

This project applies **Linear Programming (LP)** to poultry production planning. It uses Microsoft Excel Solver and VBA automation to minimize the total number of birds required while meeting specified production requirements.

## Key Features

- Linear Programming-based production optimization
- Multiple bird weight category management
- Portion yield coefficient matrix
- Configurable bird availability and portion requirements
- Automated optimization using Excel Solver
- VBA macro-based execution
- Automatic constraint satisfaction checking
- Protected worksheet with editable input cells
- Optimization results and KPI summary

## Mathematical Model

**Objective Function:**

Minimize the total number of birds used.

$$
\text{Minimize } Z = \sum_{j=1}^{5} x_j
$$

**Subject to:**

- Minimum portion production requirements
- Bird availability constraints
- Non-negativity constraints

**Subject to:**

- Minimum portion production requirements
- Bird availability constraints
- Non-negativity constraints

## Technology Stack

- Microsoft Excel
- Excel Solver
- VBA (Visual Basic for Applications)
- Linear Programming
- Operations Research

## Repository Structure

```text
Poultry-Production-Optimizer/
│
├── Excel-Application/
│   └── Poultry_Optimizer.xlsm
│
├── VBA-Code/
│   └── Run_Optimization.bas
│
├── Documentation/
│   ├── Mathematical_Model.pdf
│
│
├── Screenshots/
│   ├── Dashboard.png
│   └── Solver_Results.png
│
├── Demo/
│
└── README.md
```

## How to Use

1. Download the Excel workbook from the `Excel-Application` folder.
2. Open the workbook in Microsoft Excel.
3. Enable macros if prompted.
4. Ensure that the Excel Solver Add-in is enabled.
5. Enter bird availability and portion production requirements.
6. Click the **Run Optimization** button.
7. Review the optimal bird allocation and production results.

## Data Disclaimer

This repository uses sample data for demonstration purposes. No confidential company production data is included.

## Project Category

Operations Research | Linear Programming | Production Planning | Excel Automation
