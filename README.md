# Automatic Fence Board Price Update

Python script for **automatically updating fence board prices** based on their parameters:  
**width, length, color, finish (milling/frezing)**.  
Input data comes from a **CSV file with products** and an **Excel file with new prices**.

---

## Features

Loads **Excel (`new_prices.xlsx`)** with a price table and converts it into a dictionary.  
Loads **CSV (`products.csv`)** with a list of products.  
For each product of type *fence board*:  
- Reads parameters (width, length, color, finish),  
- Finds the corresponding price in the Excel table,  
- Updates the **Price** column.  
Saves the updated CSV as **`updated_products.csv`**.  
Prints statistics and a list of products without a price to the console.
