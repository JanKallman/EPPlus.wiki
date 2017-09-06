Epplus has a number of builtin Excel functions, these should cover the most commonly used functions in Excel. For various reasons you might want to add new ones - for example, you could implement missing Excel functions or you could implement functions that corresponds to VBA functions in a workbook. Here is how you do it:

## The ExcelFunction class
Every function in Epplus must inherit the abstract _OfficeOpenXml.FormulaParsing.Excel.Functions.ExcelFunction_. Here is an example of how to implement a function, using the existing Cos function in EPPlus:

    public class Cos : ExcelFunction
    {
        public override CompileResult Execute(IEnumerable<FunctionArgument> arguments, ParsingContext context)
        {
            ValidateArguments(arguments, 1);
            var arg = ArgToDecimal(arguments, 0);
            return CreateResult(System.Math.Cos(arg), DataType.Decimal);
        }
    }