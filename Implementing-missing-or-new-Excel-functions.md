Epplus has a number of builtin Excel functions, these should cover the most commonly used functions in Excel. For various reasons you might want to add new ones - for example, you could implement missing Excel functions or you could implement functions that corresponds to VBA functions in a workbook. Here is how you do it:

#The ExcelFunction class
Every function in Epplus must inherit the abstract _OfficeOpenXml.FormulaParsing.Excel.Functions.ExcelFunction_.