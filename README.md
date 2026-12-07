# 📊 FUNDAMENTAL BOOSTER – PR.1
## Excel Functions & Data Analysis Project

Welcome to my **Fundamental Booster – PR.1** project!

This project is created using **Microsoft Excel** to understand and practice fundamental to intermediate Excel functions. The main objective of this project is to learn how Excel formulas, logical functions, lookup functions, text functions, date and time functions, and data analysis techniques work with real datasets.

This project includes student performance analysis, sales analysis, employee salary analysis, dynamic lookups, conditional calculations, and data filtering.

---

## 🎯 Project Objectives

The main objectives of this project are:

- Understand Excel fundamentals and formulas.
- Learn Relative and Absolute Cell References.
- Apply IF, Nested IF, AND, and OR functions.
- Perform conditional calculations using COUNTIFS, SUMIFS, and AVERAGEIFS.
- Retrieve information using VLOOKUP and XLOOKUP.
- Practice XMATCH and INDEX/MATCH functions.
- Manipulate text using Excel text functions.
- Understand INDIRECT and OFFSET functions.
- Perform Date and Time calculations.
- Apply mathematical functions.
- Filter records based on specific conditions.
- Improve data presentation using formatting and data validation.

---

## 🗂️ Project Workbook Structure

This project contains **7 worksheets**.

| No. | Worksheet Name | Description |
|---|---|---|
| 1 | Students Grade | Original student dataset |
| 2 | Sales Data | Original sales dataset |
| 3 | Employee Data | Original employee dataset |
| 4 | Student Analysis | Student performance and formula analysis |
| 5 | Sales Analysis | Sales calculations and lookup analysis |
| 6 | Employee Analysis | Employee salary and joining date analysis |
| 7 | Project Instructions | Project topics and instructions |

---

## 📁 Dataset Information

### 1. Students Grade

This sheet contains student information and academic performance.

**Columns:**
- Student ID
- Name
- Math
- Science
- English
- Enrollment Date

**Purpose:** Used for student grade classification, subject-wise counting, text manipulation, date analysis, and student filtering.

### 2. Sales Data

This sheet contains sales-related information.

**Columns:**
- Sales ID
- Product
- Region
- Salesperson
- Amount
- Date

**Purpose:** Used for sales calculations, commission calculation, conditional analysis, and product sales lookup.

### 3. Employee Data

This sheet contains employee information.

**Columns:**
- Employee ID
- Name
- Department
- Salary
- Joining Date

**Purpose:** Used for salary lookup, employee search, position matching, and joining date analysis.

---

## 📝 Main Project Tasks

### Task 1: Student Grade Classification

**Sheet:** Student Analysis

**Functions Used:** AVERAGE, IF, Nested IF

**Description:**

Calculate the average marks of each student and classify students into different grades based on their average marks.

**Grade Criteria:**

| Average Marks | Grade |
|---|---|
| 80 and above | A |
| 60–79 | B |
| 50–59 | C |
| Below 50 | D |

**Formula:**

`=AVERAGE('Students Grade'!C2:E2)`

`=IF(C2>=80,"A",IF(C2>=60,"B",IF(C2>=50,"C","D")))`

### Task 2: Count Students Scoring Above 60

**Sheet:** Student Analysis

**Function Used:** COUNTIFS

**Description:**

Count the number of students who scored more than 60 marks in different subjects.

**Formula Example:**

`=COUNTIFS(C2:C21,">60")`

### Task 3: Product Sales Lookup

**Sheet:** Sales Analysis

**Function Used:** VLOOKUP

**Description:**

Retrieve the sales amount using a selected Sales ID. A dropdown list is used to select the Sales ID dynamically.

**Formula:**

`=VLOOKUP(G2,$A$2:$E$21,5,FALSE)`

### Task 4: Employee Salary Lookup System

**Sheet:** Employee Analysis

**Function Used:** XLOOKUP

**Description:**

Retrieve employee salary by selecting an Employee ID from a dropdown list.

**Formula:**

`=XLOOKUP(G3,$A$2:$A$21,$D$2:$D$21,"Not Found")`

### Task 5: Employee Joining Date Analysis

**Sheet:** Employee Analysis

**Functions Used:** XLOOKUP, YEAR, MONTH, DAY

**Description:**

Retrieve an employee's joining date and analyze the year, month, and day separately.

### Task 6: High-Performing Students Filter

**Sheet:** Student Analysis

**Function Used:** FILTER

**Description:**

Display students whose average marks are greater than 80.

**Formula Example:**

`=FILTER(A2:D21,C2:C21>80)`

---

## 📚 Additional Excel Topics Covered

### 1. Relative & Absolute References

**Sheet:** Sales Analysis

Learned how cell references behave when formulas are copied to other cells.

- Relative Reference
- Absolute Reference
- Formatting
- Data Input

A commission calculation was also practiced using a fixed commission rate.

### 2. Logical Functions

**Sheet:** Student Analysis

**Functions Used:** IF, AND, OR, Nested IF

Used logical conditions to check student performance and display results such as Pass, Fail, Excellent, and Normal.

### 3. Conditional Sales Analysis

**Sheet:** Sales Analysis

**Functions Used:** SUMIFS, AVERAGEIFS

- SUMIFS calculates total sales based on a selected region.
- AVERAGEIFS calculates average sales based on a selected region.

Dropdown selection is used for dynamic analysis.

### 4. Lookup Functions

**Sheets:** Sales Analysis and Employee Analysis

**Functions Used:** VLOOKUP, XLOOKUP, XMATCH

Used to search and retrieve information from datasets.

### 5. Dynamic Search Analysis

**Sheet:** Employee Analysis

**Functions Used:** INDEX, MATCH

Used to retrieve employee salary based on Employee ID.

**Formula:**

`=INDEX($D$2:$D$21,MATCH(K2,$A$2:$A$21,0))`

### 6. Text Manipulation & Email Generation

**Sheet:** Student Analysis

**Functions Used:**

- LEFT
- FIND
- UPPER
- LOWER
- SUBSTITUTE

**Description:**

Practiced extracting first names, converting text into uppercase and lowercase, and generating sample email addresses from student names.

**Formula Examples:**

`=LEFT(E2,FIND(" ",E2)-1)`

`=UPPER(E2)`

`=LOWER(E5)`

`=LOWER(SUBSTITUTE(J2," ",".")&"@gmail.com")`

*Note: Generated email addresses are practice examples, not verified email accounts.*

### 7. INDIRECT Function

**Sheet:** Student Analysis

Used INDIRECT to create a cell reference dynamically and retrieve the selected student's information.

### 8. OFFSET Function

**Sheet:** Student Analysis

Used OFFSET to return a value from a cell based on a selected student's position.

### 9. Date & Time Functions

**Sheet:** Student Analysis

**Functions Used:** XLOOKUP, YEAR, MONTH, DAY, TODAY

Used to retrieve enrollment dates and extract year, month, and day.

### 10. Mathematical Functions

**Sheet:** Sales Analysis

**Functions Used:** ROUND, ROUNDUP, ROUNDDOWN

Used to practice rounding commission-related calculated values.

---

## 🎨 Formatting & Data Input

**Sheets:** Student Analysis, Sales Analysis, Employee Analysis

Formatting and data input techniques were practiced to make the workbook organized and easy to understand.

**Formatting Techniques:**
- Bold headings
- Cell background colours
- Borders
- Text alignment
- Date formatting
- Number and currency formatting
- Proper column widths

**Data Input Techniques:**
- Entering data into rows and columns
- Using dropdown lists
- Data Validation
- Selecting IDs and regions dynamically

---

## 🛠️ Tools & Technologies

- Microsoft Excel
- Excel Formulas
- Data Validation
- Conditional Calculations
- Lookup Functions
- Data Analysis Techniques

---

## 💡 Key Learning Outcomes

After completing this project, I gained practical knowledge of:

- Working with structured datasets.
- Writing and applying Excel formulas.
- Using logical conditions.
- Performing calculations on multiple criteria.
- Searching and retrieving data dynamically.
- Extracting and modifying text.
- Working with dates and mathematical calculations.
- Creating dropdown lists using Data Validation.
- Organizing and formatting worksheets.
- Improving data analysis skills.

---

## 🚀 Conclusion

The **Fundamental Booster – PR.1** project helped me understand how Excel functions can be used to solve practical data-related problems.

By working with student, sales, and employee datasets, I gained hands-on experience with different Excel formulas and analysis techniques.

This project is an important step in improving my Excel knowledge and building a strong foundation in data analysis.

---

## 👩‍💻 Author

**Digna Vora**

B.Sc. IT – Semester 1  
Vidhyadeep University

**Project:** Fundamental Booster – PR.1

**Area of Interest:**
- Data Analytics
- Microsoft Excel
- Python
- SQL
- Artificial Intelligence
- Machine Learning

---

## ⭐ Thank You!

Thank you for visiting my project!

I am continuously learning new technologies and improving my technical skills through practical projects.

**Learning • Practicing • Growing 🚀**
