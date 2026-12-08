# Assignment-1---Excel-Functions
Product Data Analysis Using Functions - SUM, COUNT, AVERAGE, MIN, MAX, IF, SUMIF, COUNTIF, LEFT, RIGHT, MID
# Excel Data Analysis Assignment – Product Dataset

## Project Overview

This project demonstrates the practical application of Microsoft Excel functions for data analysis, data manipulation, and data extraction using a product dataset.

The assignment focuses on using essential Excel functions to perform calculations, analyze product prices, categorize products based on price ranges, and extract meaningful information from Product IDs.

The dataset contains product-related information, including Product ID, Product Name, Brand Name, Price, Quantity, and Category. Excel formulas are applied to analyze the dataset and generate additional information.

## Project Objectives

The main objectives of this assignment are:

- Perform basic statistical calculations using Excel functions.
- Analyze product prices using minimum, maximum, average, and total calculations.
- Categorize products based on their prices using the IF function.
- Calculate category-specific totals using SUMIF.
- Count products that meet specific conditions using COUNTIF.
- Extract specific information from Product IDs using LEFT, RIGHT, and MID functions.
- Develop practical Excel data analysis skills.

## Dataset Description

The dataset contains 34 product records with the following columns:

| Column Name | Description |
|---|---|
| Product ID | Unique identifier containing day, month, and country code information |
| Product Name | Name of the product |
| Brand Name | Brand associated with the product |
| Price ($) | Price of the product in dollars |
| Quantity | Available quantity of the product |
| Category | Product category |
| Price Range | Classification of products based on price |
| Day | Extracted day from Product ID |
| Country Code | Extracted country code from Product ID |
| Month | Extracted month from Product ID |

## Excel Functions Used

### 1. SUM, COUNT, and AVERAGE

These functions are used to perform basic statistical analysis.

- **SUM:** Calculates the total of all product prices.
- **COUNT:** Determines the number of products in the dataset.
- **AVERAGE:** Calculates the average product price.

### 2. MIN and MAX

These functions identify the lowest and highest product prices.

- **MIN:** Finds the minimum product price.
- **MAX:** Finds the maximum product price.

### 3. IF Function

The IF function is used to categorize products according to their prices.

**Condition:**
- If the product price is greater than or equal to $500, it is classified as "High Price".
- Otherwise, it is classified as "Standard Price".

**Formula:**
```excel
=IF(D2>=500,"High Price","Standard Price")
```

The result is stored in the new column named **Price Range**.

### 4. SUMIF and COUNTIF

These functions are used for conditional calculations.

- **SUMIF:** Calculates the total price of products belonging to the Electronics category.
- **COUNTIF:** Counts the number of products with a price below $100.

**Example formulas:**
```excel
=SUMIF(F2:F35,"Electronics",D2:D35)
```

```excel
=COUNTIF(D2:D35,"<100")
```

### 5. Text Functions – LEFT, RIGHT, and MID

These functions extract specific characters from the Product ID column.

- **LEFT:** Extracts the first two characters to identify the Day.
- **RIGHT:** Extracts the last two characters to identify the Country Code.
- **MID:** Extracts characters from the fourth position to the sixth position to identify the Month.

**Example formulas:**
```excel
=LEFT(A2,2)
```

```excel
=RIGHT(A2,2)
```

```excel
=MID(A2,4,3)
```

## Key Analysis Results

The following results are obtained from the dataset:

| Analysis | Result |
|---|---:|
| Total Product Price | $10,100 |
| Number of Products | 34 |
| Average Product Price | $297.06 |
| Minimum Product Price | $30 |
| Maximum Product Price | $1,000 |
| Total Price of Electronics Products | $8,050 |
| Products Below $100 | 11 |

*Note: Total product price refers to the sum of the Price column, not Price multiplied by Quantity.*

## Tools and Technologies

- Microsoft Excel
- Excel Formulas and Functions
- Data Analysis
- Data Extraction
- Conditional Calculations

## Skills Demonstrated

- Data Cleaning and Manipulation
- Basic Statistical Analysis
- Logical Functions
- Conditional Aggregation
- Text Manipulation
- Spreadsheet Data Analysis
- Formula Implementation

## Project Files

- `Lidhiya Assignment.xlsx` – Excel workbook containing the assignment instructions, product dataset, and applied formulas.

## Conclusion

This assignment provides hands-on experience with commonly used Microsoft Excel functions for analyzing and manipulating structured datasets.

By applying SUM, COUNT, AVERAGE, MIN, MAX, IF, SUMIF, COUNTIF, LEFT, RIGHT, and MID functions, the project demonstrates how Excel can be used to perform calculations, apply logical conditions, extract text information, and generate meaningful insights from raw product data.

This project strengthens foundational spreadsheet and data analysis skills and provides practical experience relevant to entry-level data analyst tasks.

---
**Project:** Excel Data Analysis Assignment  
**Author:** Lidhiya  
**Tool Used:** Microsoft Excel
