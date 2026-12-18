using Microsoft.Office.Interop.Excel;
using System;
using System.Numerics;
using System.Text;
using Excel = Microsoft.Office.Interop.Excel;

namespace JExcelExtension;

//VERSION 1.022

//TODO
//Merge application into ExcelFunctions to make setup easier and faster

//Functions for inputting and extracting data in an excel sheet
public class ExcelFunctions
{
    public ExcelFunctions() {}
    public ExcelFunctions(ref Excel.Worksheet sheetRef)
    {
        sheetRange = new SheetRange(ref sheetRef);
    }

    //WARNING
    //THIS FUNCTION IS REQUIRED TO BE RUN AFTER YOU ARE FINISHED WITH "ExcelFunctions" OTHERWISE EXCEL PROCESS WON'T CLOSE
    //
    public void Free()
    {
        sheetRange.Free();
    }


    //WARNING
    //YOU NEED TO KEEP TRACK OF WHAT SHEET IS CURRENTLY SET
    //
    public void switchSheet(ref Worksheet sheetRef) => sheetRange.switchSheet(ref sheetRef);

    //
    //REPEATED FUNCTIONS
    //

    //Loops through all cells in "range" and adds it to appropriate index in "result"
    private void getRangeTypes<T> (ref T[] array) {
        int i = 0;
        foreach (Excel.Range c in sheetRange.range)
        {
            if(ignoreEmptyCells)
            if (c.Value2 == null)
                continue;

            try
            {
                array[i] = (T)Convert.ChangeType(c.Value2, typeof(T));
            }
            catch { }
            i++;
        }
    }

    //Loops through all cells in "range" and adds it to appropriate index in "result" but for 2D arrays
    private void getRangeTypes<T>(ref T[,] array)
    {
        foreach (Excel.Range c in sheetRange.range)
        {
            if (ignoreEmptyCells)
            if (c.Value2 == null)
                continue;

            try
            {
                array[c.Column - 1, c.Row - 1] = (T)Convert.ChangeType(c.Value2, typeof(T));
            } catch {}
        }
    }

    //END OF REPEATED FUNCTIONS
    //THESE FUNCTIONS ARE RECOMMENDED AND STABLE FUNCTIONS
    //FUNCTIONS HERE AFTER

    //Gets a cell value and converts it to the specified type
    //Range version
    public T cellToType<T>(Excel.Range _range)
    {
        sheetRange.setRange(_range);

        if (sheetRange.Value2 == null)
            return default!;

        try
        {
            return Convert.ChangeType(sheetRange.Value2, typeof(T));
        } catch 
        {
            return default!;
        }
    }
    //SheetRange version
    public T cellToType<T>(SheetRange _sheetRange)
    {
        sheetRange.setRange(_sheetRange);

        if (sheetRange.Value2 == null)
            return default!;

        try
        {
            return Convert.ChangeType(sheetRange.Value2, typeof(T));
        }
        catch
        {
            return default!;
        }
    }
    //Number version
    public T cellToType<T>(int x, int y)
    {
        sheetRange.setRange(x, y);

        if (sheetRange.Value2 == null)
            return default!;

        try
        {
            return Convert.ChangeType(sheetRange.Value2, typeof(T));
        }
        catch
        {
            return default!;
        }
    }

    //Gets a type array of a column from "startRow" to "endRow"
    public T[] columnToTypes<T>(int column, int startRow, int endRow)
    {
        //Checks if range would be valid
        if (endRow <= startRow)
            return new T[0];

        if (startRow > sheetRange.UsedRowCount)
            return new T[0];

        //Sets range
        sheetRange.setRange(column, startRow, column, endRow);

        //Makes type array with the size of all cells in "range"
        T[] result = new T[sheetRange.Count];

        if (sheetRange.UsedRowCount <= startRow - endRow)
            return result;

        //Gets all values in range and transfers them to result
        getRangeTypes(ref result);

        return result;
    }

    //Gets a type array of a whole selected column from "startRow"
    public T[] columnToTypes<T>(int column, int startRow)
    {
        //Checks if range would be valid
        if (startRow > sheetRange.UsedRowCount)
            return new T[0];

        //Sets range
        sheetRange.setRange(column, startRow, column, sheetRange.UsedRowCount);

        //Makes type array with the size of all cells in "range"
        T[] result = new T[sheetRange.Count];

        //Gets all values in range and transfers them to result
        getRangeTypes(ref result);

        return result;
    }

    //Gets a type array of a whole selected column with all rows
    public T[] columnToTypes<T>(int column)
    {
        //Sets range
        sheetRange.setRange(column, 1, column, sheetRange.UsedRowCount);

        //Makes type array with the size of all cells in "range"
        T[] result = new T[sheetRange.Count];

        //Gets all values in range and transfers them to result
        getRangeTypes(ref result);

        return result;
    }


    //Gets a type array of a row from "startColumn" to "endColumn"
    public T[] rowToTypes<T>(int row, int startColumn, int endColumn)
    {
       //Checks if range would be valid
        if (endColumn <= startColumn)
            return new T[0];
        if (startColumn > sheetRange.UsedColumnCount)
            return new T[0];

        //Sets range
        sheetRange.setRange(startColumn, row, endColumn, row);

        //Makes type array with the size of all cells in "range"
        T[] result = new T[sheetRange.Count];

        //Gets all values in range and transfers them to result
        getRangeTypes(ref result);

        return result;
    }

    //Gets a string array of a whole selected row from "startColumn"
    public T[] rowToTypes<T>(int row, int startColumn)
    {
        //Checks if range would be valid
        if (startColumn > sheetRange.UsedColumnCount)
            return new T[0];

        //Sets range
        sheetRange.setRange(startColumn, row, sheetRange.UsedColumnCount, row);

        //Makes type array with the size of all cells in "range"
        T[] result = new T[sheetRange.Count];

        //Gets all values in range and transfers them to result
        getRangeTypes(ref result);

        return result;
    }
    //Gets a type array of a whole selected row with all columns
    public T[] rowToTypes<T>(int row)
    {
        //Sets range
        sheetRange.setRange(0, row, sheetRange.UsedColumnCount, row);

        //Makes type array with the size of all cells in "range"
        T[] result = new T[sheetRange.Count];

        //Gets all values in range and transfers them to result
        getRangeTypes(ref result);

        return result;
    }

    //Gets a type array of all values in between the selected points
    public T[,] rangeToTypes<T>(int startColumn, int startRow, int endColumn, int endRow)
    {
        //Checks if range would be valid
        if (endRow <= startRow)
            return new T[0, 0];
        if(endColumn <= startColumn)
            return new T[0, 0];

        //Sets range
        sheetRange.setRange(startColumn, startRow, endColumn, endRow);

        //Makes type array with the size of all cells in "range"
        T[,] result = new T[endColumn - startColumn, endRow - startRow];

        //Gets all values in range and transfers them to result
        getRangeTypes(ref result);

        return result;
    }

    //Gets type array from of the selected point to the end of the sheet
    public T[,] rangeToTypes<T>(int startColumn, int startRow)
    {
        //Checks if range would be valid
        if (startRow > sheetRange.UsedRowCount)
            return new T[0, 0];
        if (startColumn > sheetRange.UsedColumnCount)
            return new T[0, 0];

        //Sets range
        sheetRange.setRange(startColumn, startRow, sheetRange.UsedColumnCount, sheetRange.UsedRowCount);

        T[,] result = new T[sheetRange.UsedColumnCount - startColumn, sheetRange.UsedRowCount - startRow];

        //Gets all values in range and transfers them to result
        getRangeTypes(ref result);

        return result;
    }

    //Gets string array from the whole sheet
    public T[,] rangeToTypes<T>()
    {
        //Sets range
        sheetRange.setRange(0, 1, sheetRange.UsedColumnCount, sheetRange.UsedRowCount);

        T[,] result = new T[sheetRange.UsedColumnCount, sheetRange.UsedRowCount];

        //Gets all values in range and transfers them to result
        getRangeTypes(ref result);

        return result;
    }

    //Inserts value into specified cell 
    //Range version
    public void insertCellType<T> (T value, Excel.Range _range)
    {
        sheetRange.setRange(_range);

        if (value == null)
            return;

        sheetRange.Value2 = value;
    }
    //SheetRange version
    public void insertCellType<T>(T value, SheetRange _sheetRange)
    {
        sheetRange.setRange(_sheetRange);

        if (value == null)
            return;

        sheetRange.Value2 = value;
    }
    //Number version
    public void insertCellType<T>(T value, int x, int y)
    {
        sheetRange.setRange(x, y);

        if (value == null)
            return;

        sheetRange.Value2 = value;
    }

    //Inserts "insertType" at all rows specified by "insertAt" in specified column
    public void insertTypeAt<T>(int column, int[] insertAt, T insertType)
    {
        if(insertType == null)
            return;

        foreach (int i in insertAt)
        {
            sheetRange.setRange(column, i);

            sheetRange.Value2 = insertType;
        }
    }

    //Inserts "types" into an excel column of choosing. Size depends on array length.
    //Range version
    public void insertColumnTypes<T>(T[] types, Excel.Range _range)
    {
        sheetRange.setRange(_range);

        sheetRange.Value2 = types.toTypeColumn();
    }

    //SheetRange version
    public void insertColumnTypes<T>(T[] types, SheetRange _sheetRange)
    {
        sheetRange.setRange(_sheetRange);

        sheetRange.Value2 = types.toTypeColumn();
    }

    //Number version
    public void insertColumnTypes<T>(T[] types, int x, int y)
    {
        sheetRange.setRange(x, y, x, y + types.Length - 1);

        sheetRange.Value2 = types.toTypeColumn();
    }

    //Inserts a "types" into an excel row of choosing. Size depends on array length.
    //Range version
    public void insertRowTypes<T>(T[] types, Excel.Range _range)
    {
        sheetRange.setRange(_range);

        sheetRange.Value2 = types.toTypeRow();
    }

    //SheetRange version
    public void insertRowTypes<T>(T[] types, SheetRange _sheetRange)
    {
        sheetRange.setRange(_sheetRange);

        sheetRange.Value2 = types.toTypeRow();
    }

    //Number version
    public void insertRowTypes<T>(T[] types, int x, int y)
    {
        sheetRange.setRange(x, y, x + types.Length - 1, y);

        sheetRange.Value2 = types.toTypeRow();
    }

    //Inserts a 2D array of types straight into specified position in excel
    //Number version
    public void insertTypes<T>(T[,] types, int x, int y)
    {
        sheetRange.setRange(x, y, x + types.GetLength(1) - 1, y + types.GetLength(0) - 1);

        sheetRange.Value2 = types;
    }

    //Range version
    public void insertTypes<T>(T[,] types, Excel.Range _range)
    {
        sheetRange.setRange(_range.Column - 1, _range.Row, _range.Column - 1 + types.GetLength(1) - 1, _range.Row + types.GetLength(0) - 1);

        sheetRange.Value2 = types;
    }

    //SheetRange version
    public void insertTypes<T>(T[,] types, SheetRange _sheetRange)
    {
        sheetRange.setRange(_sheetRange.Column - 1, _sheetRange.Row, _sheetRange.Column - 1 + types.GetLength(1) - 1, _sheetRange.Row + types.GetLength(0) - 1);

        sheetRange.Value2 = types;
    }

    //Sets a cells values to specied value
    //Number version
    public void setCellValue(dynamic value, int x, int y)
    {
        setRange(x, y);

        Value2 = value;
    }

    //Range version
    public void setCellValue(dynamic value, Excel.Range _range)
    {
        setRange(_range.Column - 1, _range.Row);

        Value2 = value;
    }

    //SheetRange version
    public void setCellValue(dynamic value, SheetRange _sheetRange)
    {
        setRange(_sheetRange.Column - 1, _sheetRange.Row);

        Value2 = value;
    }

    //Sets a ranges values to specied value
    //Number version
    public void setRangeValues(dynamic value, int x1, int y1, int x2, int y2)
    {
        setRange(x1, y1, x2, y2);

        Value2 = value;
    }

    //Range version
    public void setRangeValues(dynamic value, Excel.Range _range)
    {
        setRange(_range.Column - 1, _range.Row, _range.Column - 1 + _range.Columns.Count, _range.Row + _range.Rows.Count);

        Value2 = value;
    }

    //SheetRange version
    public void setRangeValues(dynamic value, SheetRange _sheetRange)
    {
        setRange(_sheetRange.Column - 1, _sheetRange.Row, _sheetRange.Column - 1 + sheetRange.range.Columns.Count, sheetRange.Row + sheetRange.range.Rows.Count);

        Value2 = value;
    }

    //Copies the Value2 of another Value2
    //ExcelFunctions version
    public void copyValue2(ref ExcelFunctions _func)
    {
        Value2 = _func.Value2;
    }

    //Range version
    public void copyValue2(ref Excel.Range _range)
    {
        Value2 = _range.Value2;
    }

    //SheetRange version
    public void copyValue2(ref SheetRange _sheetRange)
    {
        Value2 = _sheetRange.Value2;
    }

    //Copies the Value2 of another Value2 to a specific Range
    //Number and ExcelFunctions version
    public void copyValue2To(ref ExcelFunctions value, int x, int y)
    {
        setRange(x, y);

        Value2 = value.Value2;
    }

    //Number and ExcelFunctions version 2
    public void copyValue2To(ref ExcelFunctions value, int x1, int y1, int x2, int y2)
    {
        setRange(x1, y1, x2, y2);

        Value2 = value.Value2;
    }

    //Number and Range version
    public void copyValue2To(ref Excel.Range value, int x, int y)
    {
        setRange(x, y);

        Value2 = value.Value2;
    }

    //Number and Range version 2
    public void copyValue2To(ref Excel.Range value, int x1, int y1, int x2, int y2)
    {
        setRange(x1, y1, x2, y2);

        Value2 = value.Value2;
    }

    //Range and ExcelFunctions version
    public void copyValue2To(ref ExcelFunctions value, Excel.Range _range)
    {
        setRange(_range);

        Value2 = value.Value2;
    }

    //Range and Range version
    public void copyValue2To(ref Excel.Range value, Excel.Range _range)
    {
        setRange(_range);

        Value2 = value.Value2;
    }

    //SheetRange and ExcelFunctions version
    public void copyValue2To(ref ExcelFunctions value, SheetRange sheetRange)
    {
        setRange(sheetRange);

        Value2 = value.Value2;
    }

    //SheetRange and Range version
    public void copyValue2To(ref Excel.Range value, SheetRange sheetRange)
    {
        setRange(sheetRange);

        Value2 = value.Value2;
    }

    //Sets a Excel Formula in specified range
    //Preset range version
    public void setFormula(string formula)
    {
        range.Formula = formula;
    }

    //Number version
    public void setFormula(string formula, int x, int y)
    {
        setRange(x, y);

        range.Formula = formula;
    }

    //Number version 2
    public void setFormula(string formula, int x1, int y1, int x2, int y2)
    {
        setRange(x1, y1, x2, y2);

        range.Formula = formula;
    }

    //Range version
    public void setFormula(string formula, Excel.Range _range)
    {
        setRange(_range);

        range.Formula = formula;
    }

    //SheetRange version
    public void setFormula(string formula, SheetRange sheetRange)
    {
        setRange(sheetRange);

        range.Formula = formula;
    }

    //END OF FUNCTIONS
    //EVERYTHING HERE AFTER IS MISCELLANEOUS FUNCTIONS WHICH WILL RECIEVE UPDATES OR ADDITIONS WHEN NEEDED
    //FUNCTIONS HERE AFTER ARE MISCELLANEOUS FUNCTIONS

    //Checks if the specified cell is empty. If range will always take first column and row
    //Range version
    public bool isCellEmpty(Excel.Range _range)
    {
        sheetRange.setRange(_range);

        if (sheetRange.Value2 == null)
            return true;
        return false;
    }
    //SheetRange version
    public bool isCellEmpty(SheetRange _sheetRange)
    {
        sheetRange.setRange(_sheetRange);

        if (sheetRange.Value2 == null)
            return true;
        return false;
    }
    //Number version
    public bool isCellEmpty(int x, int y)
    {
        sheetRange.setRange(x, y);

        if (sheetRange.Value2 == null)
            return true;
        return false;
    }

    //Checks if the specified range is empty
    //Range version
    public bool isRangeEmpty(Excel.Range range)
    {
        sheetRange.setRange(range);

        foreach(Excel.Range c in sheetRange.range)
        {
            if (c.Value2 != null)
            {
                return false;
            }
        }

        return true;
    }
    //SheetRange version
    public bool isRangeEmpty(SheetRange _sheetRange)
    {
        sheetRange.setRange(_sheetRange);

        foreach (Excel.Range c in sheetRange.range)
        {
            if (c.Value2 != null)
            {
                return false;
            }
        }

        return true;
    }
    //Number version
    public bool isRangeEmpty(int x1, int y1, int x2, int y2)
    {
        sheetRange.setRange(x1, y1, x2, y2);

        foreach (Excel.Range c in sheetRange.range)
        {
            if (c.Value2 != null)
            {
                return false;
            }
        }

        return true;
    }

    public bool possibleCellType(Excel.Range _range, Type type)
    {
        sheetRange.setRange(_range);

        if (sheetRange.Value2 == null)
            return false;

        try
        {
            object getType = Convert.ChangeType(sheetRange.Value2, type);
            if (getType.GetType() == type)
                return true;
            else
                return false;
        }
        catch
        {
            return false;
        }
    }

    public bool possibleCellType(Excel.Range _range, Type type, char seperator)
    {
        sheetRange.setRange(_range);

        if (sheetRange.Value2 == null)
            return false;

        try
        {
            if (!sheetRange.Value2.ToString().Contains(seperator))
            {
                object getType = Convert.ChangeType(sheetRange.Value2, type);
                if (getType.GetType() == type)
                    return true;
                else
                    return false;
            }
            else
            {
                string[] getStrings = sheetRange.Value2.ToString().Split(seperator);

                for (int i = 0; i < getStrings.Length; i++)
                {
                    object getType = Convert.ChangeType(getStrings[i], type);
                    if (getType.GetType() != type)
                        return false;
                }

                return true;
            }
        }
        catch
        {
            return false;
        }
    }

    public bool possibleCellType(SheetRange _sheetRange, Type type)
    {
        sheetRange.setRange(_sheetRange);

        if (sheetRange.Value2 == null)
            return false;

        try
        {
            object getType = Convert.ChangeType(sheetRange.Value2, type);
            if (getType.GetType() == type)
                return true;
            else
                return false;
        }
        catch
        {
            return false;
        }
    }

    public bool possibleCellType(SheetRange _sheetRange, Type type, char seperator)
    {
        sheetRange.setRange(_sheetRange);

        if (sheetRange.Value2 == null)
            return false;

        try
        {
            if (!sheetRange.Value2.ToString().Contains(seperator))
            {
                object getType = Convert.ChangeType(sheetRange.Value2, type);
                if (getType.GetType() == type)
                    return true;
                else
                    return false;
            }
            else
            {
                string[] getStrings = sheetRange.Value2.ToString().Split(seperator);

                for (int i = 0; i < getStrings.Length; i++)
                {
                    object getType = Convert.ChangeType(getStrings[i], type);
                    if (getType.GetType() != type)
                        return false;
                }

                return true;
            }
        }
        catch
        {
            return false;
        }
    }

    public bool possibleCellType(int x, int y, Type type)
    {
        sheetRange.setRange(x, y);

        if (sheetRange.Value2 == null)
            return false;

        try
        {
            object getType = Convert.ChangeType(sheetRange.Value2, type);
            if (getType.GetType() == type)
                return true;
            else
                return false;
        }
        catch
        {
            return false;
        }
    }

    public bool possibleCellType(int x, int y, Type type, char seperator)
    {
        sheetRange.setRange(x, y);

        if (sheetRange.Value2 == null)
            return false;

        try
        {
            if (!sheetRange.Value2.ToString().Contains(seperator))
            {
                object getType = Convert.ChangeType(sheetRange.Value2, type);
                if (getType.GetType() == type)
                    return true;
                else
                    return false;
            }
            else
            {
                string[] getStrings = sheetRange.Value2.ToString().Split(seperator);

                for (int i = 0; i < getStrings.Length; i++ )
                {
                    object getType = Convert.ChangeType(getStrings[i], type);
                    if (getType.GetType() != type)
                        return false;
                }

                return true;
            }
        }
        catch
        {
            return false;
        }
    }

    //Colors the specified cell. If range will always take first column and row. Uses Excel color index
    //Range version
    public void colorCell(int colorIndex, Excel.Range _range)
    {
        sheetRange.setRange(_range);

        sheetRange.ColorIndex = colorIndex;
    }

    //SheetRange version
    public void colorCell(int colorIndex, SheetRange _sheetRange)
    {
        sheetRange.setRange(_sheetRange);

        sheetRange.ColorIndex = colorIndex;
    }

    //Number version
    public void colorCell(int colorIndex, int x, int y)
    {
        sheetRange.setRange(x, y);

        sheetRange.ColorIndex = colorIndex;
    }
    //Range previously set version
    public void colorCell(int colorIndex)
    {
        sheetRange.ColorIndex = colorIndex;
    }

    //Colors the specified range. Uses Excel color index
    //Range version
    public void colorRange(int colorIndex, Excel.Range _range)
    {
        sheetRange.setRange(_range);

        sheetRange.ColorIndex = colorIndex;
    }

    //SheetRange version
    public void colorRange(int colorIndex, SheetRange _sheetRange)
    {
        sheetRange.setRange(_sheetRange);

        sheetRange.ColorIndex = colorIndex;
    }

    //Number version
    public void colorRange(int colorIndex, int x1, int y1, int x2, int y2)
    {
        sheetRange.setRange(x1, y1, x2, y2);

        sheetRange.ColorIndex = colorIndex;
    }
    //Range previously set version
    public void colorRange(int colorIndex)
    {
        sheetRange.ColorIndex = colorIndex;
    }

    //Clears sheet
    //Whole sheet
    public void clearSheet()
    {
        sheetRange.setRange(0, 1, sheetRange.UsedColumnCount, sheetRange.UsedRowCount);

        sheetRange.Value2 = "";
        colorRange(0);
    }
    //Clears sheet from start "startColumn" and "startRow", anything before these will not be cleared.
    public void clearSheet(int startColumn, int startRow)
    {
        sheetRange.setRange(startColumn, startRow, sheetRange.UsedColumnCount, sheetRange.UsedRowCount);

        sheetRange.Value2 = "";
        colorRange(0);
    }

    //Empties column of values
    //Whole column
    public void emptyColumn(int column)
    {
        sheetRange.setRange(column, 1, column, sheetRange.UsedRowCount);

        sheetRange.Value2 = "";
    }
    //Empties column from "startRow", anything before this will not be cleared.
    public void emptyColumn(int column, int startRow)
    {
        sheetRange.setRange(column, startRow, column, sheetRange.UsedRowCount);

        sheetRange.Value2 = "";
    }
    //Empties row of values
    //Whole row
    public void emptyRow(int row)
    {
        sheetRange.setRange(0, row, sheetRange.UsedColumnCount, row);

        sheetRange.Value2 = "";
    }
    //Empties row from start "startColumn", anything before this will not be cleared.
    public void emptyRow(int startColumn, int row)
    {
        sheetRange.setRange(startColumn, row, sheetRange.UsedColumnCount, row);

        sheetRange.Value2 = "";
    }

    //END OF MISCELLANEOUS FUNCTIONS
    //EVERYTHING HERE AFTER IS REFERENCES AND PUBLIC VALUES
    //REFERENCES AND PUBLIC VALUES

    //Values NEEDED for ExcelFunctions to work
    public SheetRange sheetRange;

    public bool ignoreEmptyCells = false;

    //References to sheetRange

    //Sheet references
    public void import(ref Worksheet sheetRef) => sheetRange.import(ref sheetRef);

    //Set range references
    public void setRange(int x, int y) => sheetRange.setRange(x, y);

    public void setRange(int x1, int y1, int x2, int y2) => sheetRange.setRange(x1, y1, x2, y2);

    public void setRange(SheetRange _sheetRange) => sheetRange.setRange(_sheetRange);

    public void setRange(Excel.Range _range) => sheetRange.setRange(_range);

    //Values
    public int Count => sheetRange.Count;
    public int Column => sheetRange.Column;
    public int Row => sheetRange.Row;
    public int UsedRowCount => sheetRange.UsedRowCount;
    public int UsedColumnCount => sheetRange.UsedColumnCount;
    public dynamic Value2
    {
        get => sheetRange.Value2;
        set => sheetRange.Value2 = value;
    }

    public Excel.Range range => sheetRange.range;
    public Worksheet sheet => sheetRange.sheet;
}
