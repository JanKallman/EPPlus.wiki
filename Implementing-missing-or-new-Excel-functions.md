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
Epplus will execute this function and send in the arguments to the function via the parameter _arguments_. The parameter _context_ contains some useful information, one example is _context.Scopes.Current.Address_ which gives you the address of the current cell.

_ValidateArguments_, _ArgToDecimal_ and _CreateResult_ are examples of helper methods that you will find in the ExcelFunction class.

## Add a new function to EPPlus code base
New functions should be added to the namespace hierarchy under _OfficeOpenXml.FormulaParsing.Excel.Functions_. When this is done you need to register the new function in the constructor of the _OfficeOpenXml.FormulaParsing.Excel.Functions.BuildInFunctions_ class.

```C#
Functions["cos"] = new Cos();
```
If you want to commit new functions to the EPPlus project you must also write unit tests for the added function/functions. These tests are located in the _EPPlusTest_ project, see namespace _EPPlusTest.Excel.Functions_. _**Contributions/Pull requests without test coverage will not be accepted.**_

## Add a new function in runtime
If you don't want to add your function to EPPlus code to your ExcelPackage instance in runtime.
```C#
using (var package = new ExcelPackage()
{
    package.Workbook.FormulaParserManager.AddOrReplaceFunction("cos", new Cos());
}
```
