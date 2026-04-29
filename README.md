# Chemical-Analysis

This repository contains tools for collecting and analyzing chemical process data from PLC-generated CSV files. A Python script (`Data_Analyzer_v1.py`) provides a graphical user interface that lets the user specify a date and time range, then automatically locates and consolidates the relevant CSV data files into a combined Excel workbook. An Excel macro-enabled workbook (`Chem_Analyzer.xlsm`) with accompanying VBA code (`chem_analyzer_vba.cls`) is then used to process that combined data and generate graphical displays for analysis.

---

Uses python to collect multiple excel files based upon a user specified time frame through a user interface window, then in the combined excel files use VBA to analyze the data to produce graphical displays
