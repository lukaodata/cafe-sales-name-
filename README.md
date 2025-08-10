# Café Sales Tracker - Excel Project

A beginner friendly Excel project analysing a small café's August sales.

## Tasks

Import CSVs
Format each range as a Excel Table

Add calculated columns (in Sales table)
- Revenue: =[@Units]*[@UnitPrice]
- Category: =XLOOKUP([@Product], Products[Product], Products[Category], "Unknown")
- UnitCost: =XLOOKUP([@Product], Products[Product], Products[UnitCost], 0)
- Cost: =[@Units]*[@UnitCost]
- Profit: =[@Revenue]-[@Cost]

Quick KPIs 
- Total Revenue: =SUM(Sales[Revenue])
- Total Profit: =SUM(Sales[Profit])
- Orders Count: =COUNTA(Sales[OrderID])

