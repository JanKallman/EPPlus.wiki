Epplus has a number of builtin Excel functions, these should cover the most commonly used functions in Excel. For various reasons you might want to add new ones - for example, you could implement missing Excel functions or you could implement functions that corresponds to VBA functions in a workbook. Here is how you do it:

## The ExcelFunction class
Every function in Epplus must inherit the abstract _OfficeOpenXml.FormulaParsing.Excel.Functions.ExcelFunction_. Here is an example of how to implement a function, using the existing Cos function in EPPlus:

```C#
    public class Cos : ExcelFunction
    {
        public override CompileResult Execute(IEnumerable<FunctionArgument> arguments, ParsingContext context)
        {
            ValidateArguments(arguments, 1);
            var arg = ArgToDecimal(arguments, 0);
            return CreateResult(System.Math.Cos(arg), DataType.Decimal);
        }
    }
```
Epplus will execute this function and send in the arguments to the function via the parameter arguments. The parameter _context _contains some useful information, one example is _context.Scopes.Current.Address_ which gives you the address of the current cell.

_ValidateArguments_, _ArgToDecimal_and _CreateResult_are examples of helper methods that you will find in the ExcelFunction class.

## Add a new function to EPPlus code base
New functions should be added to the namespace hierarchy under _OfficeOpenXml.FormulaParsing.Excel.Functions_. When this is done you need to register the new function in the constructur of the _OfficeOpenXml.FormulaParsing.Excel.Functions.BuildInFunctions_ class.

```C#
Functions["cos"] = new Cos();
```