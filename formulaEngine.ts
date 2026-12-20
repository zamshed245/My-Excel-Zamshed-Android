import type { NamedRange, SheetData, WorkbookData } from './types';
import {
  addrToRC,
  cellKey,
  colToLetter,
  excelDateToJS,
  formatCellValue,
  isExcelError,
  jsToExcelDate,
  letterToCol,
  normalizeRange,
  parseRange,
} from './utils';

export interface FormulaDoc {
  name: string;
  category: 'Math & Trig' | 'Statistical' | 'Logical' | 'Lookup & Ref' | 'Text' | 'Date & Time' | 'Financial' | 'Information';
  signature: string;
  description: string;
}

export const FORMULA_CATALOG: FormulaDoc[] = [
  // Math & Trig
  { name: 'SUM', category: 'Math & Trig', signature: 'SUM(number1, [number2], ...)', description: 'Adds all numbers in the specified cells or ranges.' },
  { name: 'SUMIF', category: 'Math & Trig', signature: 'SUMIF(range, criteria, [sum_range])', description: 'Sums cells that meet a single condition.' },
  { name: 'SUMIFS', category: 'Math & Trig', signature: 'SUMIFS(sum_range, criteria_range1, criteria1, ...)', description: 'Sums cells that meet multiple conditions.' },
  { name: 'SUMPRODUCT', category: 'Math & Trig', signature: 'SUMPRODUCT(array1, [array2], ...)', description: 'Returns the sum of products of corresponding range values.' },
  { name: 'PRODUCT', category: 'Math & Trig', signature: 'PRODUCT(number1, [number2], ...)', description: 'Multiplies all the numbers given as arguments.' },
  { name: 'ABS', category: 'Math & Trig', signature: 'ABS(number)', description: 'Returns the absolute value of a number.' },
  { name: 'ROUND', category: 'Math & Trig', signature: 'ROUND(number, num_digits)', description: 'Rounds a number to a specified number of digits.' },
  { name: 'ROUNDUP', category: 'Math & Trig', signature: 'ROUNDUP(number, num_digits)', description: 'Rounds a number up, away from zero.' },
  { name: 'ROUNDDOWN', category: 'Math & Trig', signature: 'ROUNDDOWN(number, num_digits)', description: 'Rounds a number down, toward zero.' },
  { name: 'MROUND', category: 'Math & Trig', signature: 'MROUND(number, multiple)', description: 'Rounds a number to the nearest desired multiple.' },
  { name: 'CEILING', category: 'Math & Trig', signature: 'CEILING(number, [significance])', description: 'Rounds a number up to the nearest multiple.' },
  { name: 'FLOOR', category: 'Math & Trig', signature: 'FLOOR(number, [significance])', description: 'Rounds a number down to the nearest multiple.' },
  { name: 'INT', category: 'Math & Trig', signature: 'INT(number)', description: 'Rounds a number down to the nearest integer.' },
  { name: 'TRUNC', category: 'Math & Trig', signature: 'TRUNC(number, [num_digits])', description: 'Truncates a number to an integer or specified decimals.' },
  { name: 'MOD', category: 'Math & Trig', signature: 'MOD(number, divisor)', description: 'Returns the remainder after division.' },
  { name: 'QUOTIENT', category: 'Math & Trig', signature: 'QUOTIENT(numerator, denominator)', description: 'Returns the integer portion of a division.' },
  { name: 'POWER', category: 'Math & Trig', signature: 'POWER(number, power)', description: 'Returns a number raised to a power.' },
  { name: 'SQRT', category: 'Math & Trig', signature: 'SQRT(number)', description: 'Returns the positive square root.' },
  { name: 'EXP', category: 'Math & Trig', signature: 'EXP(number)', description: 'Returns e raised to the power of a given number.' },
  { name: 'LN', category: 'Math & Trig', signature: 'LN(number)', description: 'Returns the natural logarithm of a number.' },
  { name: 'LOG', category: 'Math & Trig', signature: 'LOG(number, [base])', description: 'Returns the logarithm of a number to a specified base.' },
  { name: 'LOG10', category: 'Math & Trig', signature: 'LOG10(number)', description: 'Returns the base-10 logarithm of a number.' },
  { name: 'PI', category: 'Math & Trig', signature: 'PI()', description: 'Returns the mathematical constant pi.' },
  { name: 'RAND', category: 'Math & Trig', signature: 'RAND()', description: 'Returns a random number between 0 and 1.' },
  { name: 'RANDBETWEEN', category: 'Math & Trig', signature: 'RANDBETWEEN(bottom, top)', description: 'Returns a random integer between two numbers.' },
  { name: 'SIGN', category: 'Math & Trig', signature: 'SIGN(number)', description: 'Returns 1 if positive, -1 if negative, or 0.' },
  { name: 'FACT', category: 'Math & Trig', signature: 'FACT(number)', description: 'Returns the factorial of a non-negative integer.' },
  { name: 'GCD', category: 'Math & Trig', signature: 'GCD(number1, [number2], ...)', description: 'Returns the greatest common divisor.' },
  { name: 'LCM', category: 'Math & Trig', signature: 'LCM(number1, [number2], ...)', description: 'Returns the least common multiple.' },
  { name: 'EVEN', category: 'Math & Trig', signature: 'EVEN(number)', description: 'Rounds a number up to the nearest even integer.' },
  { name: 'ODD', category: 'Math & Trig', signature: 'ODD(number)', description: 'Rounds a number up to the nearest odd integer.' },
  { name: 'SIN', category: 'Math & Trig', signature: 'SIN(number)', description: 'Returns the sine of an angle in radians.' },
  { name: 'COS', category: 'Math & Trig', signature: 'COS(number)', description: 'Returns the cosine of an angle in radians.' },
  { name: 'TAN', category: 'Math & Trig', signature: 'TAN(number)', description: 'Returns the tangent of an angle in radians.' },
  { name: 'ASIN', category: 'Math & Trig', signature: 'ASIN(number)', description: 'Returns the arcsine in radians.' },
  { name: 'ACOS', category: 'Math & Trig', signature: 'ACOS(number)', description: 'Returns the arccosine in radians.' },
  { name: 'ATAN', category: 'Math & Trig', signature: 'ATAN(number)', description: 'Returns the arctangent in radians.' },
  { name: 'ATAN2', category: 'Math & Trig', signature: 'ATAN2(x_num, y_num)', description: 'Returns the arctangent from x and y coordinates.' },
  { name: 'DEGREES', category: 'Math & Trig', signature: 'DEGREES(angle)', description: 'Converts radians into degrees.' },
  { name: 'RADIANS', category: 'Math & Trig', signature: 'RADIANS(angle)', description: 'Converts degrees into radians.' },
  { name: 'SUBTOTAL', category: 'Math & Trig', signature: 'SUBTOTAL(function_num, ref1, ...)', description: 'Returns a subtotal using function code (9=SUM, 1=AVG, 2=COUNT, 3=COUNTA, 4=MAX, 5=MIN).' },

  // Statistical
  { name: 'AVERAGE', category: 'Statistical', signature: 'AVERAGE(number1, [number2], ...)', description: 'Returns the arithmetic mean of numeric arguments.' },
  { name: 'AVERAGEIF', category: 'Statistical', signature: 'AVERAGEIF(range, criteria, [average_range])', description: 'Returns the average of cells that meet a criterion.' },
  { name: 'AVERAGEIFS', category: 'Statistical', signature: 'AVERAGEIFS(avg_range, criteria_range1, criteria1, ...)', description: 'Returns the average of cells meeting multiple criteria.' },
  { name: 'COUNT', category: 'Statistical', signature: 'COUNT(value1, [value2], ...)', description: 'Counts cells that contain numeric values.' },
  { name: 'COUNTA', category: 'Statistical', signature: 'COUNTA(value1, [value2], ...)', description: 'Counts non-empty cells in a range.' },
  { name: 'COUNTBLANK', category: 'Statistical', signature: 'COUNTBLANK(range)', description: 'Counts empty cells in a range.' },
  { name: 'COUNTIF', category: 'Statistical', signature: 'COUNTIF(range, criteria)', description: 'Counts cells in a range that match a condition.' },
  { name: 'COUNTIFS', category: 'Statistical', signature: 'COUNTIFS(criteria_range1, criteria1, ...)', description: 'Counts cells that satisfy multiple conditions.' },
  { name: 'MIN', category: 'Statistical', signature: 'MIN(number1, [number2], ...)', description: 'Returns the smallest number in a set of values.' },
  { name: 'MAX', category: 'Statistical', signature: 'MAX(number1, [number2], ...)', description: 'Returns the largest number in a set of values.' },
  { name: 'MINIFS', category: 'Statistical', signature: 'MINIFS(min_range, criteria_range1, criteria1, ...)', description: 'Returns the minimum value matching criteria.' },
  { name: 'MAXIFS', category: 'Statistical', signature: 'MAXIFS(max_range, criteria_range1, criteria1, ...)', description: 'Returns the maximum value matching criteria.' },
  { name: 'MEDIAN', category: 'Statistical', signature: 'MEDIAN(number1, [number2], ...)', description: 'Returns the median (middle) value.' },
  { name: 'MODE', category: 'Statistical', signature: 'MODE(number1, [number2], ...)', description: 'Returns the most frequently occurring value.' },
  { name: 'STDEV', category: 'Statistical', signature: 'STDEV(number1, [number2], ...)', description: 'Estimates sample standard deviation.' },
  { name: 'STDEVP', category: 'Statistical', signature: 'STDEVP(number1, [number2], ...)', description: 'Calculates population standard deviation.' },
  { name: 'VAR', category: 'Statistical', signature: 'VAR(number1, [number2], ...)', description: 'Estimates sample variance.' },
  { name: 'VARP', category: 'Statistical', signature: 'VARP(number1, [number2], ...)', description: 'Calculates population variance.' },
  { name: 'LARGE', category: 'Statistical', signature: 'LARGE(array, k)', description: 'Returns the k-th largest value in a dataset.' },
  { name: 'SMALL', category: 'Statistical', signature: 'SMALL(array, k)', description: 'Returns the k-th smallest value in a dataset.' },
  { name: 'RANK', category: 'Statistical', signature: 'RANK(number, ref, [order])', description: 'Returns the rank of a number in a list of numbers.' },
  { name: 'PERCENTILE', category: 'Statistical', signature: 'PERCENTILE(array, k)', description: 'Returns the k-th percentile of values in a range.' },
  { name: 'GEOMEAN', category: 'Statistical', signature: 'GEOMEAN(number1, [number2], ...)', description: 'Returns the geometric mean of positive numbers.' },
  { name: 'AVEDEV', category: 'Statistical', signature: 'AVEDEV(number1, [number2], ...)', description: 'Returns the average absolute deviation from the mean.' },

  // Logical
  { name: 'IF', category: 'Logical', signature: 'IF(logical_test, value_if_true, [value_if_false])', description: 'Returns one value if true and another if false.' },
  { name: 'IFS', category: 'Logical', signature: 'IFS(test1, value1, [test2, value2], ...)', description: 'Checks multiple conditions and returns the first true match.' },
  { name: 'IFERROR', category: 'Logical', signature: 'IFERROR(value, value_if_error)', description: 'Returns a fallback value if a formula evaluates to an error.' },
  { name: 'IFNA', category: 'Logical', signature: 'IFNA(value, value_if_na)', description: 'Returns a fallback value if a formula evaluates to #N/A.' },
  { name: 'SWITCH', category: 'Logical', signature: 'SWITCH(expression, val1, res1, ..., [default])', description: 'Matches an expression against values and returns the corresponding result.' },
  { name: 'AND', category: 'Logical', signature: 'AND(logical1, [logical2], ...)', description: 'Returns TRUE if all arguments are TRUE.' },
  { name: 'OR', category: 'Logical', signature: 'OR(logical1, [logical2], ...)', description: 'Returns TRUE if any argument is TRUE.' },
  { name: 'NOT', category: 'Logical', signature: 'NOT(logical)', description: 'Reverses the logic of its argument.' },
  { name: 'XOR', category: 'Logical', signature: 'XOR(logical1, [logical2], ...)', description: 'Returns TRUE if an odd number of arguments are TRUE.' },
  { name: 'TRUE', category: 'Logical', signature: 'TRUE()', description: 'Returns the logical value TRUE.' },
  { name: 'FALSE', category: 'Logical', signature: 'FALSE()', description: 'Returns the logical value FALSE.' },

  // Lookup & Reference
  { name: 'VLOOKUP', category: 'Lookup & Ref', signature: 'VLOOKUP(lookup_value, table_array, col_index, [range_lookup])', description: 'Looks up a value in the first column and returns a value in the same row.' },
  { name: 'HLOOKUP', category: 'Lookup & Ref', signature: 'HLOOKUP(lookup_value, table_array, row_index, [range_lookup])', description: 'Looks up a value in the top row and returns a value in the same column.' },
  { name: 'XLOOKUP', category: 'Lookup & Ref', signature: 'XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found])', description: 'Modern flexible lookup across any matching row or column range.' },
  { name: 'LOOKUP', category: 'Lookup & Ref', signature: 'LOOKUP(lookup_value, lookup_vector, [result_vector])', description: 'Looks up a value in a vector and returns matching result.' },
  { name: 'INDEX', category: 'Lookup & Ref', signature: 'INDEX(array, row_num, [column_num])', description: 'Returns the value at a given row and column in a range.' },
  { name: 'MATCH', category: 'Lookup & Ref', signature: 'MATCH(lookup_value, lookup_array, [match_type])', description: 'Returns the relative position of an item in a range.' },
  { name: 'CHOOSE', category: 'Lookup & Ref', signature: 'CHOOSE(index_num, value1, [value2], ...)', description: 'Chooses a value from a list based on an index number.' },
  { name: 'ROW', category: 'Lookup & Ref', signature: 'ROW([reference])', description: 'Returns the row number of a reference.' },
  { name: 'COLUMN', category: 'Lookup & Ref', signature: 'COLUMN([reference])', description: 'Returns the column number of a reference.' },
  { name: 'ROWS', category: 'Lookup & Ref', signature: 'ROWS(array)', description: 'Returns the number of rows in a reference.' },
  { name: 'COLUMNS', category: 'Lookup & Ref', signature: 'COLUMNS(array)', description: 'Returns the number of columns in a reference.' },
  { name: 'ADDRESS', category: 'Lookup & Ref', signature: 'ADDRESS(row_num, column_num, [abs_num])', description: 'Creates a cell reference string from row and column numbers.' },

  // Text
  { name: 'LEFT', category: 'Text', signature: 'LEFT(text, [num_chars])', description: 'Returns the leftmost characters from a text string.' },
  { name: 'RIGHT', category: 'Text', signature: 'RIGHT(text, [num_chars])', description: 'Returns the rightmost characters from a text string.' },
  { name: 'MID', category: 'Text', signature: 'MID(text, start_num, num_chars)', description: 'Returns characters from the middle of a text string.' },
  { name: 'LEN', category: 'Text', signature: 'LEN(text)', description: 'Returns the number of characters in a text string.' },
  { name: 'LOWER', category: 'Text', signature: 'LOWER(text)', description: 'Converts text to lowercase.' },
  { name: 'UPPER', category: 'Text', signature: 'UPPER(text)', description: 'Converts text to uppercase.' },
  { name: 'PROPER', category: 'Text', signature: 'PROPER(text)', description: 'Capitalizes the first letter of each word.' },
  { name: 'TRIM', category: 'Text', signature: 'TRIM(text)', description: 'Removes extra spaces from text.' },
  { name: 'CLEAN', category: 'Text', signature: 'CLEAN(text)', description: 'Removes non-printable characters from text.' },
  { name: 'CONCAT', category: 'Text', signature: 'CONCAT(text1, [text2], ...)', description: 'Combines text from multiple strings or ranges.' },
  { name: 'CONCATENATE', category: 'Text', signature: 'CONCATENATE(text1, [text2], ...)', description: 'Joins several text strings into one.' },
  { name: 'TEXTJOIN', category: 'Text', signature: 'TEXTJOIN(delimiter, ignore_empty, text1, ...)', description: 'Joins text values using a delimiter.' },
  { name: 'FIND', category: 'Text', signature: 'FIND(find_text, within_text, [start_num])', description: 'Case-sensitive position of one text string inside another.' },
  { name: 'SEARCH', category: 'Text', signature: 'SEARCH(find_text, within_text, [start_num])', description: 'Case-insensitive position of text inside another string.' },
  { name: 'SUBSTITUTE', category: 'Text', signature: 'SUBSTITUTE(text, old_text, new_text, [instance])', description: 'Replaces occurrences of old text with new text.' },
  { name: 'REPLACE', category: 'Text', signature: 'REPLACE(old_text, start_num, num_chars, new_text)', description: 'Replaces part of a text string based on position.' },
  { name: 'REPT', category: 'Text', signature: 'REPT(text, number_times)', description: 'Repeats text a given number of times.' },
  { name: 'VALUE', category: 'Text', signature: 'VALUE(text)', description: 'Converts a text string that represents a number into a number.' },
  { name: 'TEXT', category: 'Text', signature: 'TEXT(value, format_text)', description: 'Formats a number or date as text.' },
  { name: 'EXACT', category: 'Text', signature: 'EXACT(text1, text2)', description: 'Checks if two text strings are exactly equal (case-sensitive).' },
  { name: 'CHAR', category: 'Text', signature: 'CHAR(number)', description: 'Returns the character specified by a code number.' },
  { name: 'CODE', category: 'Text', signature: 'CODE(text)', description: 'Returns the numeric code for the first character in text.' },

  // Date & Time
  { name: 'DATE', category: 'Date & Time', signature: 'DATE(year, month, day)', description: 'Creates a date serial number from year, month, and day.' },
  { name: 'TODAY', category: 'Date & Time', signature: 'TODAY()', description: 'Returns the current date serial number.' },
  { name: 'NOW', category: 'Date & Time', signature: 'NOW()', description: 'Returns the current date and time serial number.' },
  { name: 'YEAR', category: 'Date & Time', signature: 'YEAR(date)', description: 'Returns the year of a date.' },
  { name: 'MONTH', category: 'Date & Time', signature: 'MONTH(date)', description: 'Returns the month (1-12) of a date.' },
  { name: 'DAY', category: 'Date & Time', signature: 'DAY(date)', description: 'Returns the day of the month (1-31).' },
  { name: 'HOUR', category: 'Date & Time', signature: 'HOUR(time)', description: 'Returns the hour (0-23) of a time serial.' },
  { name: 'MINUTE', category: 'Date & Time', signature: 'MINUTE(time)', description: 'Returns the minute (0-59) of a time serial.' },
  { name: 'SECOND', category: 'Date & Time', signature: 'SECOND(time)', description: 'Returns the second (0-59) of a time serial.' },
  { name: 'TIME', category: 'Date & Time', signature: 'TIME(hour, minute, second)', description: 'Returns a time serial number.' },
  { name: 'DAYS', category: 'Date & Time', signature: 'DAYS(end_date, start_date)', description: 'Returns the number of days between two dates.' },
  { name: 'DATEDIF', category: 'Date & Time', signature: 'DATEDIF(start_date, end_date, unit)', description: 'Calculates days (D), months (M), or years (Y) between dates.' },
  { name: 'EDATE', category: 'Date & Time', signature: 'EDATE(start_date, months)', description: 'Returns a date a specified number of months before/after.' },
  { name: 'EOMONTH', category: 'Date & Time', signature: 'EOMONTH(start_date, months)', description: 'Returns the last day of the month offset by months.' },
  { name: 'WEEKDAY', category: 'Date & Time', signature: 'WEEKDAY(date, [return_type])', description: 'Returns the day of the week (1=Sun..7=Sat by default).' },
  { name: 'WEEKNUM', category: 'Date & Time', signature: 'WEEKNUM(date)', description: 'Returns the ISO-like week number of the year.' },
  { name: 'NETWORKDAYS', category: 'Date & Time', signature: 'NETWORKDAYS(start_date, end_date)', description: 'Counts business weekdays between two dates.' },
  { name: 'WORKDAY', category: 'Date & Time', signature: 'WORKDAY(start_date, days)', description: 'Returns a date a number of working days ahead or behind.' },
  { name: 'DATEVALUE', category: 'Date & Time', signature: 'DATEVALUE(date_text)', description: 'Converts a date string into a serial date number.' },

  // Financial
  { name: 'PMT', category: 'Financial', signature: 'PMT(rate, nper, pv, [fv], [type])', description: 'Calculates the periodic payment for a loan.' },
  { name: 'FV', category: 'Financial', signature: 'FV(rate, nper, pmt, [pv], [type])', description: 'Returns the future value of an investment.' },
  { name: 'PV', category: 'Financial', signature: 'PV(rate, nper, pmt, [fv], [type])', description: 'Returns the present value of an investment.' },
  { name: 'NPER', category: 'Financial', signature: 'NPER(rate, pmt, pv, [fv], [type])', description: 'Returns the number of periods for an investment.' },
  { name: 'NPV', category: 'Financial', signature: 'NPV(rate, value1, [value2], ...)', description: 'Calculates the net present value of cash flows.' },
  { name: 'RATE', category: 'Financial', signature: 'RATE(nper, pmt, pv, [fv], [type])', description: 'Estimates the interest rate per period of an annuity.' },
  { name: 'IRR', category: 'Financial', signature: 'IRR(values, [guess])', description: 'Calculates the internal rate of return for cash flows.' },
  { name: 'SLN', category: 'Financial', signature: 'SLN(cost, salvage, life)', description: 'Returns straight-line depreciation per period.' },

  // Information
  { name: 'ISNUMBER', category: 'Information', signature: 'ISNUMBER(value)', description: 'Returns TRUE if the value is a number.' },
  { name: 'ISTEXT', category: 'Information', signature: 'ISTEXT(value)', description: 'Returns TRUE if the value is text.' },
  { name: 'ISBLANK', category: 'Information', signature: 'ISBLANK(value)', description: 'Returns TRUE if the cell is empty.' },
  { name: 'ISERROR', category: 'Information', signature: 'ISERROR(value)', description: 'Returns TRUE if the value is any error.' },
  { name: 'ISERR', category: 'Information', signature: 'ISERR(value)', description: 'Returns TRUE if the value is an error other than #N/A.' },
  { name: 'ISNA', category: 'Information', signature: 'ISNA(value)', description: 'Returns TRUE if the value is #N/A.' },
  { name: 'ISLOGICAL', category: 'Information', signature: 'ISLOGICAL(value)', description: 'Returns TRUE if the value is boolean.' },
  { name: 'ISEVEN', category: 'Information', signature: 'ISEVEN(number)', description: 'Returns TRUE if the number is even.' },
  { name: 'ISODD', category: 'Information', signature: 'ISODD(number)', description: 'Returns TRUE if the number is odd.' },
  { name: 'TYPE', category: 'Information', signature: 'TYPE(value)', description: 'Returns a number indicating the data type (1=num, 2=text, 4=bool, 16=error).' },
  { name: 'N', category: 'Information', signature: 'N(value)', description: 'Converts a value to a number.' },
  { name: 'NA', category: 'Information', signature: 'NA()', description: 'Returns the error value #N/A.' },
];

type Scalar = string | number | boolean | null;
type EvalResult = Scalar | EvalResult[][];

class FormulaError extends Error {
  constructor(public code: string) {
    super(code);
  }
}

type TokenType = 'NUMBER' | 'STRING' | 'BOOL' | 'IDENT' | 'REF' | 'OP' | 'LPAREN' | 'RPAREN' | 'COMMA' | 'COLON' | 'PERCENT' | 'EOF';

interface Token {
  type: TokenType;
  value: string;
}

function tokenize(input: string): Token[] {
  const tokens: Token[] = [];
  let i = 0;
  const n = input.length;

  while (i < n) {
    const ch = input[i];
    if (/\s/.test(ch)) {
      i++;
      continue;
    }
    if (ch === '(') { tokens.push({ type: 'LPAREN', value: ch }); i++; continue; }
    if (ch === ')') { tokens.push({ type: 'RPAREN', value: ch }); i++; continue; }
    if (ch === ',' || ch === ';') { tokens.push({ type: 'COMMA', value: ',' }); i++; continue; }
    if (ch === ':') { tokens.push({ type: 'COLON', value: ch }); i++; continue; }
    if (ch === '%') { tokens.push({ type: 'PERCENT', value: ch }); i++; continue; }

    // Two-char comparison operators
    const two = input.slice(i, i + 2);
    if (['<=', '>=', '<>'].includes(two)) {
      tokens.push({ type: 'OP', value: two });
      i += 2;
      continue;
    }
    if (['+', '-', '*', '/', '^', '&', '=', '<', '>'].includes(ch)) {
      tokens.push({ type: 'OP', value: ch });
      i++;
      continue;
    }

    // String literal
    if (ch === '"') {
      let s = '';
      i++;
      while (i < n) {
        if (input[i] === '"' && input[i + 1] === '"') {
          s += '"';
          i += 2;
        } else if (input[i] === '"') {
          i++;
          break;
        } else {
          s += input[i++];
        }
      }
      tokens.push({ type: 'STRING', value: s });
      continue;
    }

    // Quoted sheet name reference e.g. 'Q1 Sales'!A1
    if (ch === "'") {
      let sheet = '';
      i++;
      while (i < n) {
        if (input[i] === "'" && input[i + 1] === "'") {
          sheet += "'";
          i += 2;
        } else if (input[i] === "'") {
          i++;
          break;
        } else {
          sheet += input[i++];
        }
      }
      if (input[i] === '!') {
        i++;
        let ref = '';
        while (i < n && /[A-Za-z0-9_$]/.test(input[i])) ref += input[i++];
        tokens.push({ type: 'REF', value: `${sheet}!${ref}` });
        continue;
      }
      throw new FormulaError('#NAME?');
    }

    // Number literal
    if (/\d/.test(ch) || (ch === '.' && /\d/.test(input[i + 1] || ''))) {
      let num = '';
      while (i < n && /[\d.]/.test(input[i])) num += input[i++];
      if (input[i] === 'E' || input[i] === 'e') {
        if (/[+\-\d]/.test(input[i + 1] || '')) {
          num += input[i++];
          if (input[i] === '+' || input[i] === '-') num += input[i++];
          while (i < n && /\d/.test(input[i])) num += input[i++];
        }
      }
      tokens.push({ type: 'NUMBER', value: num });
      continue;
    }

    // Error literal e.g. #N/A, #REF!, #DIV/0!
    if (ch === '#') {
      let err = '';
      while (i < n && /[A-Za-z0-9/_?!]/.test(input[i])) err += input[i++];
      tokens.push({ type: 'STRING', value: err.toUpperCase() });
      continue;
    }

    // Identifiers, cell refs, sheet!ref
    if (/[A-Za-z_$]/.test(ch)) {
      let id = '';
      while (i < n && /[A-Za-z0-9_$.]/.test(input[i])) id += input[i++];
      if (input[i] === '!') {
        i++;
        let ref = '';
        while (i < n && /[A-Za-z0-9_$]/.test(input[i])) ref += input[i++];
        tokens.push({ type: 'REF', value: `${id}!${ref}` });
        continue;
      }
      if (id.toUpperCase() === 'TRUE' && input[i] !== '(') {
        tokens.push({ type: 'BOOL', value: 'TRUE' });
      } else if (id.toUpperCase() === 'FALSE' && input[i] !== '(') {
        tokens.push({ type: 'BOOL', value: 'FALSE' });
      } else if (/^\$?[A-Za-z]{1,3}\$?\d+$/.test(id) && input[i] !== '(') {
        tokens.push({ type: 'REF', value: id });
      } else {
        tokens.push({ type: 'IDENT', value: id.toUpperCase() });
      }
      continue;
    }

    throw new FormulaError('#ERROR!');
  }

  tokens.push({ type: 'EOF', value: '' });
  return tokens;
}

function toNum(v: unknown): number {
  if (typeof v === 'string' && isExcelError(v)) throw new FormulaError(v);
  if (v === null || v === undefined || v === '') return 0;
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (typeof v === 'string') {
    const cleaned = v.replace(/[$,\s]/g, '');
    if (cleaned === '') return 0;
    const n = Number(cleaned);
    if (!Number.isNaN(n)) return n;
  }
  throw new FormulaError('#VALUE!');
}

function toBool(v: unknown): boolean {
  if (typeof v === 'string' && isExcelError(v)) throw new FormulaError(v);
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  if (typeof v === 'string') {
    const up = v.trim().toUpperCase();
    if (up === 'TRUE') return true;
    if (up === 'FALSE' || up === '') return false;
    const n = Number(v);
    if (!Number.isNaN(n)) return n !== 0;
  }
  if (v === null || v === undefined) return false;
  throw new FormulaError('#VALUE!');
}

function toStr(v: unknown): string {
  if (typeof v === 'string' && isExcelError(v)) throw new FormulaError(v);
  if (v === null || v === undefined) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  return String(v);
}

function flatten(vals: EvalResult[]): Scalar[] {
  const out: Scalar[] = [];
  for (const v of vals) {
    if (Array.isArray(v)) {
      for (const row of v) {
        if (Array.isArray(row)) out.push(...flatten(row));
        else out.push(row);
      }
    } else {
      out.push(v);
    }
  }
  return out;
}

function flattenNumbers(vals: EvalResult[]): number[] {
  const out: number[] = [];
  for (const v of flatten(vals)) {
    if (typeof v === 'number') out.push(v);
    else if (typeof v === 'string' && isExcelError(v)) throw new FormulaError(v);
  }
  return out;
}

function toMatrix(v: EvalResult): Scalar[][] {
  if (Array.isArray(v)) return v as Scalar[][];
  return [[v]];
}

function firstScalar(v: EvalResult): Scalar {
  if (Array.isArray(v)) {
    const first = v[0];
    if (Array.isArray(first)) return firstScalar(first[0] ?? null);
    return first ?? null;
  }
  return v;
}

function compareScalars(a: Scalar, b: Scalar): number {
  if (a === b) return 0;
  if (a === null || a === '') {
    if (b === null || b === '') return 0;
    if (typeof b === 'number') return 0 < b ? -1 : 0 > b ? 1 : 0;
    return -1;
  }
  if (b === null || b === '') {
    if (typeof a === 'number') return a < 0 ? -1 : a > 0 ? 1 : 0;
    return 1;
  }
  if (typeof a === 'number' && typeof b === 'number') return a - b;
  if (typeof a === 'boolean' && typeof b === 'boolean') return (a ? 1 : 0) - (b ? 1 : 0);
  const sa = String(a).toLowerCase();
  const sb = String(b).toLowerCase();
  return sa < sb ? -1 : sa > sb ? 1 : 0;
}

function matchesCriteria(val: Scalar, criteria: Scalar): boolean {
  if (criteria === null || criteria === undefined) return val === null || val === '';
  if (typeof criteria === 'number' || typeof criteria === 'boolean') {
    return compareScalars(val, criteria) === 0;
  }
  const cs = String(criteria).trim();
  const opMatch = cs.match(/^(<=|>=|<>|=|<|>)(.*)$/);
  if (opMatch) {
    const op = opMatch[1];
    const rhsRaw = opMatch[2].trim();
    const rhsNum = rhsRaw !== '' && !Number.isNaN(Number(rhsRaw)) ? Number(rhsRaw) : null;
    const rhsVal: Scalar = rhsNum !== null ? rhsNum : rhsRaw;
    if (rhsNum !== null && typeof val === 'number') {
      if (op === '=') return val === rhsNum;
      if (op === '<>') return val !== rhsNum;
      if (op === '<') return val < rhsNum;
      if (op === '<=') return val <= rhsNum;
      if (op === '>') return val > rhsNum;
      if (op === '>=') return val >= rhsNum;
    }
    const cmp = compareScalars(val, rhsVal);
    if (op === '=') {
      if (rhsRaw === '') return val === null || val === '';
      if (rhsRaw.includes('*') || rhsRaw.includes('?')) {
        return wildcardMatch(toStr(val), rhsRaw);
      }
      return cmp === 0;
    }
    if (op === '<>') return cmp !== 0;
    if (op === '<') return cmp < 0;
    if (op === '<=') return cmp <= 0;
    if (op === '>') return cmp > 0;
    if (op === '>=') return cmp >= 0;
  }
  if (cs.includes('*') || cs.includes('?')) {
    return wildcardMatch(val === null ? '' : String(val), cs);
  }
  const cNum = cs !== '' && !Number.isNaN(Number(cs)) ? Number(cs) : null;
  if (cNum !== null && typeof val === 'number') return val === cNum;
  return String(val ?? '').toLowerCase() === cs.toLowerCase();
}

function wildcardMatch(text: string, pattern: string): boolean {
  const escaped = pattern.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.');
  return new RegExp(`^${escaped}$`, 'i').test(text);
}

function parseDateArg(v: unknown): Date {
  if (typeof v === 'number') return excelDateToJS(v);
  if (typeof v === 'string') {
    const d = new Date(v);
    if (!Number.isNaN(d.getTime())) return d;
  }
  throw new FormulaError('#VALUE!');
}

export class WorkbookEvaluator {
  private cache = new Map<string, Scalar>();
  private visiting = new Set<string>();
  private namedMap = new Map<string, NamedRange>();

  constructor(private workbook: WorkbookData) {
    for (const nr of workbook.namedRanges || []) {
      this.namedMap.set(nr.name.toUpperCase(), nr);
    }
  }

  private getSheetByName(name: string): SheetData | undefined {
    const lower = name.toLowerCase();
    return this.workbook.sheets.find((s) => s.name.toLowerCase() === lower);
  }

  private getSheetById(id: string): SheetData | undefined {
    return this.workbook.sheets.find((s) => s.id === id);
  }

  public getCellValue(sheetId: string, r: number, c: number): Scalar {
    const key = `${sheetId}!${r},${c}`;
    if (this.cache.has(key)) return this.cache.get(key)!;
    if (this.visiting.has(key)) return '#CIRCULAR!';

    const sheet = this.getSheetById(sheetId);
    if (!sheet) return '#REF!';
    const cell = sheet.cells[cellKey(r, c)];
    if (!cell || cell.raw === null || cell.raw === undefined || cell.raw === '') {
      this.cache.set(key, null);
      return null;
    }

    const raw = cell.raw;
    if (typeof raw === 'string' && raw.startsWith('=')) {
      this.visiting.add(key);
      let result: Scalar;
      try {
        result = this.evalFormula(raw.slice(1), sheetId, r, c);
      } catch (err) {
        result = err instanceof FormulaError ? err.code : '#ERROR!';
      } finally {
        this.visiting.delete(key);
      }
      this.cache.set(key, result);
      return result;
    }

    // Leading apostrophe means literal text
    if (typeof raw === 'string' && raw.startsWith("'")) {
      const lit = raw.slice(1);
      this.cache.set(key, lit);
      return lit;
    }

    this.cache.set(key, raw);
    return raw;
  }

  public evaluateFormulaPreview(formula: string, sheetId: string, r = 0, c = 0): Scalar {
    try {
      if (!formula.startsWith('=')) return formula;
      return this.evalFormula(formula.slice(1), sheetId, r, c);
    } catch (err) {
      return err instanceof FormulaError ? err.code : '#ERROR!';
    }
  }

  private evalFormula(expr: string, sheetId: string, curR: number, curC: number): Scalar {
    const trimmed = expr.trim();
    if (!trimmed) return null;
    const tokens = tokenize(trimmed);
    let pos = 0;

    const peek = () => tokens[pos];
    const next = () => tokens[pos++];

    const resolveRefRange = (refA: string, refB?: string): { targetSheetId: string; r1: number; c1: number; r2: number; c2: number } => {
      let targetSheetId = sheetId;
      let cellA = refA;
      let cellB = refB;

      if (refA.includes('!')) {
        const idx = refA.lastIndexOf('!');
        const shName = refA.slice(0, idx);
        cellA = refA.slice(idx + 1);
        const sh = this.getSheetByName(shName);
        if (!sh) throw new FormulaError('#REF!');
        targetSheetId = sh.id;
      }
      if (cellB && cellB.includes('!')) {
        cellB = cellB.slice(cellB.lastIndexOf('!') + 1);
      }

      const rcA = addrToRC(cellA);
      if (!rcA) throw new FormulaError('#REF!');
      if (!cellB) {
        return { targetSheetId, r1: rcA.r, c1: rcA.c, r2: rcA.r, c2: rcA.c };
      }
      const rcB = addrToRC(cellB);
      if (!rcB) throw new FormulaError('#REF!');
      const norm = normalizeRange(rcA.r, rcA.c, rcB.r, rcB.c);
      return { targetSheetId, ...norm };
    };

    const readRangeMatrix = (targetSheetId: string, r1: number, c1: number, r2: number, c2: number): Scalar[][] => {
      const mat: Scalar[][] = [];
      const rowCap = Math.min(r2, r1 + 5000);
      const colCap = Math.min(c2, c1 + 200);
      for (let rr = r1; rr <= rowCap; rr++) {
        const row: Scalar[] = [];
        for (let cc = c1; cc <= colCap; cc++) {
          row.push(this.getCellValue(targetSheetId, rr, cc));
        }
        mat.push(row);
      }
      return mat;
    };

    const parseComparison = (): EvalResult => {
      let left = parseConcat();
      while (peek().type === 'OP' && ['=', '<>', '<', '<=', '>', '>='].includes(peek().value)) {
        const op = next().value;
        const right = parseConcat();
        const a = firstScalar(left);
        const b = firstScalar(right);
        if (typeof a === 'string' && isExcelError(a)) throw new FormulaError(a);
        if (typeof b === 'string' && isExcelError(b)) throw new FormulaError(b);
        const cmp = compareScalars(a, b);
        if (op === '=') left = cmp === 0;
        else if (op === '<>') left = cmp !== 0;
        else if (op === '<') left = cmp < 0;
        else if (op === '<=') left = cmp <= 0;
        else if (op === '>') left = cmp > 0;
        else if (op === '>=') left = cmp >= 0;
      }
      return left;
    };

    const parseConcat = (): EvalResult => {
      let left = parseAddSub();
      while (peek().type === 'OP' && peek().value === '&') {
        next();
        const right = parseAddSub();
        left = toStr(firstScalar(left)) + toStr(firstScalar(right));
      }
      return left;
    };

    const parseAddSub = (): EvalResult => {
      let left = parseMulDiv();
      while (peek().type === 'OP' && (peek().value === '+' || peek().value === '-')) {
        const op = next().value;
        const right = parseMulDiv();
        const a = toNum(firstScalar(left));
        const b = toNum(firstScalar(right));
        left = op === '+' ? a + b : a - b;
      }
      return left;
    };

    const parseMulDiv = (): EvalResult => {
      let left = parsePower();
      while (peek().type === 'OP' && (peek().value === '*' || peek().value === '/')) {
        const op = next().value;
        const right = parsePower();
        const a = toNum(firstScalar(left));
        const b = toNum(firstScalar(right));
        if (op === '/') {
          if (b === 0) throw new FormulaError('#DIV/0!');
          left = a / b;
        } else {
          left = a * b;
        }
      }
      return left;
    };

    const parsePower = (): EvalResult => {
      let left = parseUnary();
      if (peek().type === 'OP' && peek().value === '^') {
        next();
        const right = parsePower();
        left = Math.pow(toNum(firstScalar(left)), toNum(firstScalar(right)));
      }
      return left;
    };

    const parseUnary = (): EvalResult => {
      if (peek().type === 'OP' && (peek().value === '+' || peek().value === '-')) {
        const op = next().value;
        const val = parseUnary();
        return op === '-' ? -toNum(firstScalar(val)) : toNum(firstScalar(val));
      }
      return parsePostfix();
    };

    const parsePostfix = (): EvalResult => {
      let val = parsePrimary();
      while (peek().type === 'PERCENT') {
        next();
        val = toNum(firstScalar(val)) / 100;
      }
      return val;
    };

    const parsePrimary = (): EvalResult => {
      const tok = peek();
      if (tok.type === 'NUMBER') {
        next();
        return Number(tok.value);
      }
      if (tok.type === 'STRING') {
        next();
        if (isExcelError(tok.value)) throw new FormulaError(tok.value);
        return tok.value;
      }
      if (tok.type === 'BOOL') {
        next();
        return tok.value === 'TRUE';
      }
      if (tok.type === 'LPAREN') {
        next();
        const inner = parseComparison();
        if (peek().type === 'RPAREN') next();
        return inner;
      }
      if (tok.type === 'REF') {
        next();
        if (peek().type === 'COLON') {
          next();
          const tokB = next();
          const r = resolveRefRange(tok.value, tokB.value);
          return readRangeMatrix(r.targetSheetId, r.r1, r.c1, r.r2, r.c2);
        }
        const r = resolveRefRange(tok.value);
        return this.getCellValue(r.targetSheetId, r.r1, r.c1);
      }
      if (tok.type === 'IDENT') {
        next();
        // Function call
        if (peek().type === 'LPAREN') {
          next();
          const args: EvalResult[] = [];
          const rawArgCoords: ({ targetSheetId: string; r1: number; c1: number; r2: number; c2: number } | null)[] = [];
          if (peek().type !== 'RPAREN') {
            while (true) {
              if (peek().type === 'COMMA') {
                args.push(null);
                rawArgCoords.push(null);
                next();
                continue;
              }
              const startPos = pos;
              // Lazy handling for IF / IFERROR / IFNA so unused branches don't throw errors
              if (['IFERROR', 'IFNA', 'IF', 'IFS', 'SWITCH'].includes(tok.value)) {
                const startTok = tokens[startPos];
                void startTok;
                try {
                  args.push(parseComparison());
                } catch (e) {
                  args.push(e instanceof FormulaError ? e.code : '#ERROR!');
                }
                rawArgCoords.push(null);
              } else {
                // Capture ref coordinate metadata for ROW/COLUMN/ROWS/COLUMNS/COUNTBLANK
                if (peek().type === 'REF') {
                  const rTok = tokens[pos];
                  if (tokens[pos + 1]?.type === 'COLON' && tokens[pos + 2]?.type === 'REF') {
                    try {
                      rawArgCoords.push(resolveRefRange(rTok.value, tokens[pos + 2].value));
                    } catch {
                      rawArgCoords.push(null);
                    }
                  } else {
                    try {
                      rawArgCoords.push(resolveRefRange(rTok.value));
                    } catch {
                      rawArgCoords.push(null);
                    }
                  }
                } else {
                  rawArgCoords.push(null);
                }
                args.push(parseComparison());
              }
              if (peek().type === 'COMMA') {
                next();
                if (peek().type === 'RPAREN') {
                  args.push(null);
                  rawArgCoords.push(null);
                  break;
                }
              } else {
                break;
              }
            }
          }
          if (peek().type === 'RPAREN') next();
          return this.callFunction(tok.value, args, rawArgCoords, sheetId, curR, curC);
        }

        // Named range lookup
        const named = this.namedMap.get(tok.value);
        if (named) {
          const parsed = parseRange(named.range);
          if (!parsed) throw new FormulaError('#REF!');
          if (parsed.r1 === parsed.r2 && parsed.c1 === parsed.c2) {
            return this.getCellValue(named.sheetId, parsed.r1, parsed.c1);
          }
          return readRangeMatrix(named.sheetId, parsed.r1, parsed.c1, parsed.r2, parsed.c2);
        }

        throw new FormulaError('#NAME?');
      }
      if (tok.type === 'EOF' || tok.type === 'RPAREN' || tok.type === 'COMMA') return null;
      throw new FormulaError('#ERROR!');
    };

    const res = parseComparison();
    return firstScalar(res);
  }

  private callFunction(
    fn: string,
    args: EvalResult[],
    coords: ({ targetSheetId: string; r1: number; c1: number; r2: number; c2: number } | null)[],
    sheetId: string,
    curR: number,
    curC: number
  ): EvalResult {
    const a0 = args[0];
    const a1 = args[1];
    const a2 = args[2];
    const a3 = args[3];
    const a4 = args[4];

    switch (fn) {
      // ===== MATH & TRIG =====
      case 'SUM': return flattenNumbers(args).reduce((s, x) => s + x, 0);
      case 'PRODUCT': {
        const nums = flattenNumbers(args);
        return nums.length === 0 ? 0 : nums.reduce((p, x) => p * x, 1);
      }
      case 'SUMPRODUCT': {
        if (args.length === 0) return 0;
        const mats = args.map((a) => flatten([a]));
        const len = mats[0].length;
        let sum = 0;
        for (let i = 0; i < len; i++) {
          let prod = 1;
          for (const m of mats) {
            const v = m[i];
            prod *= typeof v === 'number' ? v : 0;
          }
          sum += prod;
        }
        return sum;
      }
      case 'SUMIF': {
        const range = flatten([a0]);
        const crit = firstScalar(a1);
        const sumRange = args.length >= 3 ? flatten([a2]) : range;
        let total = 0;
        for (let i = 0; i < range.length; i++) {
          if (matchesCriteria(range[i], crit)) {
            const v = sumRange[i];
            if (typeof v === 'number') total += v;
          }
        }
        return total;
      }
      case 'SUMIFS': {
        const sumRange = flatten([a0]);
        let total = 0;
        for (let i = 0; i < sumRange.length; i++) {
          let ok = true;
          for (let j = 1; j + 1 < args.length; j += 2) {
            const cRange = flatten([args[j]]);
            const crit = firstScalar(args[j + 1]);
            if (!matchesCriteria(cRange[i] ?? null, crit)) { ok = false; break; }
          }
          if (ok && typeof sumRange[i] === 'number') total += sumRange[i] as number;
        }
        return total;
      }
      case 'ABS': return Math.abs(toNum(firstScalar(a0)));
      case 'ROUND': {
        const num = toNum(firstScalar(a0));
        const d = toNum(firstScalar(a1 ?? 0));
        const f = Math.pow(10, d);
        return Math.round(num * f) / f;
      }
      case 'ROUNDUP': {
        const num = toNum(firstScalar(a0));
        const d = toNum(firstScalar(a1 ?? 0));
        const f = Math.pow(10, d);
        return (num >= 0 ? Math.ceil(num * f) : Math.floor(num * f)) / f;
      }
      case 'ROUNDDOWN': {
        const num = toNum(firstScalar(a0));
        const d = toNum(firstScalar(a1 ?? 0));
        const f = Math.pow(10, d);
        return Math.trunc(num * f) / f;
      }
      case 'MROUND': {
        const num = toNum(firstScalar(a0));
        const m = toNum(firstScalar(a1));
        if (m === 0) return 0;
        return Math.round(num / m) * m;
      }
      case 'CEILING': {
        const num = toNum(firstScalar(a0));
        const s = a1 !== undefined && a1 !== null ? toNum(firstScalar(a1)) : 1;
        if (s === 0) return 0;
        return Math.ceil(num / s) * s;
      }
      case 'FLOOR': {
        const num = toNum(firstScalar(a0));
        const s = a1 !== undefined && a1 !== null ? toNum(firstScalar(a1)) : 1;
        if (s === 0) throw new FormulaError('#DIV/0!');
        return Math.floor(num / s) * s;
      }
      case 'INT': return Math.floor(toNum(firstScalar(a0)));
      case 'TRUNC': {
        const num = toNum(firstScalar(a0));
        const d = a1 !== undefined ? toNum(firstScalar(a1)) : 0;
        const f = Math.pow(10, d);
        return Math.trunc(num * f) / f;
      }
      case 'MOD': {
        const n = toNum(firstScalar(a0));
        const d = toNum(firstScalar(a1));
        if (d === 0) throw new FormulaError('#DIV/0!');
        return n - d * Math.floor(n / d);
      }
      case 'QUOTIENT': {
        const n = toNum(firstScalar(a0));
        const d = toNum(firstScalar(a1));
        if (d === 0) throw new FormulaError('#DIV/0!');
        return Math.trunc(n / d);
      }
      case 'POWER': return Math.pow(toNum(firstScalar(a0)), toNum(firstScalar(a1)));
      case 'SQRT': {
        const n = toNum(firstScalar(a0));
        if (n < 0) throw new FormulaError('#NUM!');
        return Math.sqrt(n);
      }
      case 'EXP': return Math.exp(toNum(firstScalar(a0)));
      case 'LN': {
        const n = toNum(firstScalar(a0));
        if (n <= 0) throw new FormulaError('#NUM!');
        return Math.log(n);
      }
      case 'LOG': {
        const n = toNum(firstScalar(a0));
        const base = a1 !== undefined ? toNum(firstScalar(a1)) : 10;
        if (n <= 0 || base <= 0 || base === 1) throw new FormulaError('#NUM!');
        return Math.log(n) / Math.log(base);
      }
      case 'LOG10': {
        const n = toNum(firstScalar(a0));
        if (n <= 0) throw new FormulaError('#NUM!');
        return Math.log10(n);
      }
      case 'PI': return Math.PI;
      case 'RAND': return Math.random();
      case 'RANDBETWEEN': {
        const lo = Math.ceil(toNum(firstScalar(a0)));
        const hi = Math.floor(toNum(firstScalar(a1)));
        if (lo > hi) throw new FormulaError('#NUM!');
        return Math.floor(Math.random() * (hi - lo + 1)) + lo;
      }
      case 'SIGN': {
        const n = toNum(firstScalar(a0));
        return n > 0 ? 1 : n < 0 ? -1 : 0;
      }
      case 'FACT': {
        const n = Math.floor(toNum(firstScalar(a0)));
        if (n < 0) throw new FormulaError('#NUM!');
        let res = 1;
        for (let i = 2; i <= n && i <= 170; i++) res *= i;
        return res;
      }
      case 'GCD': {
        const gcd = (a: number, b: number): number => (b === 0 ? Math.abs(a) : gcd(b, a % b));
        const nums = flattenNumbers(args).map((x) => Math.floor(Math.abs(x)));
        return nums.reduce((acc, x) => gcd(acc, x), 0);
      }
      case 'LCM': {
        const gcd = (a: number, b: number): number => (b === 0 ? Math.abs(a) : gcd(b, a % b));
        const nums = flattenNumbers(args).map((x) => Math.floor(Math.abs(x)));
        if (nums.some((x) => x === 0)) return 0;
        return nums.reduce((acc, x) => (acc * x) / gcd(acc, x), 1);
      }
      case 'EVEN': {
        const n = toNum(firstScalar(a0));
        const c = Math.ceil(Math.abs(n) / 2) * 2;
        return n < 0 ? -c : c;
      }
      case 'ODD': {
        const n = toNum(firstScalar(a0));
        if (n === 0) return 1;
        let c = Math.ceil(Math.abs(n));
        if (c % 2 === 0) c += 1;
        return n < 0 ? -c : c;
      }
      case 'SIN': return Math.sin(toNum(firstScalar(a0)));
      case 'COS': return Math.cos(toNum(firstScalar(a0)));
      case 'TAN': return Math.tan(toNum(firstScalar(a0)));
      case 'ASIN': return Math.asin(toNum(firstScalar(a0)));
      case 'ACOS': return Math.acos(toNum(firstScalar(a0)));
      case 'ATAN': return Math.atan(toNum(firstScalar(a0)));
      case 'ATAN2': return Math.atan2(toNum(firstScalar(a1)), toNum(firstScalar(a0)));
      case 'DEGREES': return (toNum(firstScalar(a0)) * 180) / Math.PI;
      case 'RADIANS': return (toNum(firstScalar(a0)) * Math.PI) / 180;
      case 'SUBTOTAL': {
        const code = Math.floor(toNum(firstScalar(a0))) % 100;
        const rest = args.slice(1);
        const nums = flattenNumbers(rest);
        if (code === 1) return nums.length ? nums.reduce((s, x) => s + x, 0) / nums.length : 0;
        if (code === 2) return nums.length;
        if (code === 3) return flatten(rest).filter((v) => v !== null && v !== '').length;
        if (code === 4) return nums.length ? Math.max(...nums) : 0;
        if (code === 5) return nums.length ? Math.min(...nums) : 0;
        if (code === 6) return nums.reduce((p, x) => p * x, 1);
        if (code === 9) return nums.reduce((s, x) => s + x, 0);
        return nums.reduce((s, x) => s + x, 0);
      }

      // ===== STATISTICAL =====
      case 'AVERAGE': {
        const nums = flattenNumbers(args);
        if (nums.length === 0) throw new FormulaError('#DIV/0!');
        return nums.reduce((s, x) => s + x, 0) / nums.length;
      }
      case 'AVERAGEIF': {
        const range = flatten([a0]);
        const crit = firstScalar(a1);
        const avgRange = args.length >= 3 ? flatten([a2]) : range;
        let sum = 0; let cnt = 0;
        for (let i = 0; i < range.length; i++) {
          if (matchesCriteria(range[i], crit) && typeof avgRange[i] === 'number') {
            sum += avgRange[i] as number; cnt++;
          }
        }
        if (cnt === 0) throw new FormulaError('#DIV/0!');
        return sum / cnt;
      }
      case 'AVERAGEIFS': {
        const avgRange = flatten([a0]);
        let sum = 0; let cnt = 0;
        for (let i = 0; i < avgRange.length; i++) {
          let ok = true;
          for (let j = 1; j + 1 < args.length; j += 2) {
            if (!matchesCriteria(flatten([args[j]])[i] ?? null, firstScalar(args[j + 1]))) { ok = false; break; }
          }
          if (ok && typeof avgRange[i] === 'number') { sum += avgRange[i] as number; cnt++; }
        }
        if (cnt === 0) throw new FormulaError('#DIV/0!');
        return sum / cnt;
      }
      case 'COUNT': return flattenNumbers(args).length;
      case 'COUNTA': return flatten(args).filter((v) => v !== null && v !== '').length;
      case 'COUNTBLANK': return flatten([a0]).filter((v) => v === null || v === '').length;
      case 'COUNTIF': {
        const range = flatten([a0]);
        const crit = firstScalar(a1);
        return range.filter((v) => matchesCriteria(v, crit)).length;
      }
      case 'COUNTIFS': {
        const first = flatten([a0]);
        let cnt = 0;
        for (let i = 0; i < first.length; i++) {
          let ok = true;
          for (let j = 0; j + 1 < args.length; j += 2) {
            if (!matchesCriteria(flatten([args[j]])[i] ?? null, firstScalar(args[j + 1]))) { ok = false; break; }
          }
          if (ok) cnt++;
        }
        return cnt;
      }
      case 'MIN': {
        const nums = flattenNumbers(args);
        return nums.length ? Math.min(...nums) : 0;
      }
      case 'MAX': {
        const nums = flattenNumbers(args);
        return nums.length ? Math.max(...nums) : 0;
      }
      case 'MINIFS': {
        const vals = flatten([a0]);
        const matches: number[] = [];
        for (let i = 0; i < vals.length; i++) {
          let ok = true;
          for (let j = 1; j + 1 < args.length; j += 2) {
            if (!matchesCriteria(flatten([args[j]])[i] ?? null, firstScalar(args[j + 1]))) { ok = false; break; }
          }
          if (ok && typeof vals[i] === 'number') matches.push(vals[i] as number);
        }
        return matches.length ? Math.min(...matches) : 0;
      }
      case 'MAXIFS': {
        const vals = flatten([a0]);
        const matches: number[] = [];
        for (let i = 0; i < vals.length; i++) {
          let ok = true;
          for (let j = 1; j + 1 < args.length; j += 2) {
            if (!matchesCriteria(flatten([args[j]])[i] ?? null, firstScalar(args[j + 1]))) { ok = false; break; }
          }
          if (ok && typeof vals[i] === 'number') matches.push(vals[i] as number);
        }
        return matches.length ? Math.max(...matches) : 0;
      }
      case 'MEDIAN': {
        const nums = flattenNumbers(args).sort((a, b) => a - b);
        if (!nums.length) throw new FormulaError('#NUM!');
        const mid = Math.floor(nums.length / 2);
        return nums.length % 2 === 0 ? (nums[mid - 1] + nums[mid]) / 2 : nums[mid];
      }
      case 'MODE': {
        const nums = flattenNumbers(args);
        const freq = new Map<number, number>();
        let best = nums[0]; let maxC = 0;
        for (const x of nums) {
          const c = (freq.get(x) || 0) + 1;
          freq.set(x, c);
          if (c > maxC) { maxC = c; best = x; }
        }
        if (maxC <= 1) throw new FormulaError('#N/A');
        return best;
      }
      case 'STDEV':
      case 'STDEV.S': {
        const nums = flattenNumbers(args);
        if (nums.length < 2) throw new FormulaError('#DIV/0!');
        const mean = nums.reduce((s, x) => s + x, 0) / nums.length;
        return Math.sqrt(nums.reduce((s, x) => s + (x - mean) ** 2, 0) / (nums.length - 1));
      }
      case 'STDEVP':
      case 'STDEV.P': {
        const nums = flattenNumbers(args);
        if (!nums.length) throw new FormulaError('#DIV/0!');
        const mean = nums.reduce((s, x) => s + x, 0) / nums.length;
        return Math.sqrt(nums.reduce((s, x) => s + (x - mean) ** 2, 0) / nums.length);
      }
      case 'VAR':
      case 'VAR.S': {
        const nums = flattenNumbers(args);
        if (nums.length < 2) throw new FormulaError('#DIV/0!');
        const mean = nums.reduce((s, x) => s + x, 0) / nums.length;
        return nums.reduce((s, x) => s + (x - mean) ** 2, 0) / (nums.length - 1);
      }
      case 'VARP':
      case 'VAR.P': {
        const nums = flattenNumbers(args);
        if (!nums.length) throw new FormulaError('#DIV/0!');
        const mean = nums.reduce((s, x) => s + x, 0) / nums.length;
        return nums.reduce((s, x) => s + (x - mean) ** 2, 0) / nums.length;
      }
      case 'LARGE': {
        const nums = flattenNumbers([a0]).sort((a, b) => b - a);
        const k = Math.floor(toNum(firstScalar(a1)));
        if (k < 1 || k > nums.length) throw new FormulaError('#NUM!');
        return nums[k - 1];
      }
      case 'SMALL': {
        const nums = flattenNumbers([a0]).sort((a, b) => a - b);
        const k = Math.floor(toNum(firstScalar(a1)));
        if (k < 1 || k > nums.length) throw new FormulaError('#NUM!');
        return nums[k - 1];
      }
      case 'RANK': {
        const val = toNum(firstScalar(a0));
        const order = a2 !== undefined ? toNum(firstScalar(a2)) : 0;
        const nums = flattenNumbers([a1]).sort((a, b) => (order === 0 ? b - a : a - b));
        const idx = nums.indexOf(val);
        if (idx === -1) throw new FormulaError('#N/A');
        return idx + 1;
      }
      case 'PERCENTILE': {
        const nums = flattenNumbers([a0]).sort((a, b) => a - b);
        const k = toNum(firstScalar(a1));
        if (!nums.length || k < 0 || k > 1) throw new FormulaError('#NUM!');
        const pos = k * (nums.length - 1);
        const lo = Math.floor(pos);
        const hi = Math.ceil(pos);
        return nums[lo] + (nums[hi] - nums[lo]) * (pos - lo);
      }
      case 'GEOMEAN': {
        const nums = flattenNumbers(args);
        if (!nums.length || nums.some((x) => x <= 0)) throw new FormulaError('#NUM!');
        return Math.pow(nums.reduce((p, x) => p * x, 1), 1 / nums.length);
      }
      case 'AVEDEV': {
        const nums = flattenNumbers(args);
        if (!nums.length) throw new FormulaError('#NUM!');
        const mean = nums.reduce((s, x) => s + x, 0) / nums.length;
        return nums.reduce((s, x) => s + Math.abs(x - mean), 0) / nums.length;
      }

      // ===== LOGICAL =====
      case 'IF': {
        const cond = firstScalar(a0);
        if (typeof cond === 'string' && isExcelError(cond)) throw new FormulaError(cond);
        const b = toBool(cond);
        return b ? (args.length >= 2 ? a1 : true) : args.length >= 3 ? a2 : false;
      }
      case 'IFS': {
        for (let i = 0; i + 1 < args.length; i += 2) {
          const cond = firstScalar(args[i]);
          if (typeof cond === 'string' && isExcelError(cond)) continue;
          if (toBool(cond)) return args[i + 1];
        }
        throw new FormulaError('#N/A');
      }
      case 'IFERROR': {
        const v = firstScalar(a0);
        if (typeof v === 'string' && isExcelError(v)) return a1 ?? null;
        return v;
      }
      case 'IFNA': {
        const v = firstScalar(a0);
        return v === '#N/A' ? (a1 ?? null) : v;
      }
      case 'SWITCH': {
        const expr = firstScalar(a0);
        for (let i = 1; i + 1 < args.length; i += 2) {
          if (compareScalars(expr, firstScalar(args[i])) === 0) return args[i + 1];
        }
        if (args.length % 2 === 0) return args[args.length - 1];
        throw new FormulaError('#N/A');
      }
      case 'AND': {
        const vals = flatten(args).filter((v) => v !== null);
        if (!vals.length) throw new FormulaError('#VALUE!');
        return vals.every((v) => toBool(v));
      }
      case 'OR': {
        const vals = flatten(args).filter((v) => v !== null);
        if (!vals.length) throw new FormulaError('#VALUE!');
        return vals.some((v) => toBool(v));
      }
      case 'NOT': return !toBool(firstScalar(a0));
      case 'XOR': {
        const vals = flatten(args).filter((v) => v !== null);
        const trueCount = vals.filter((v) => toBool(v)).length;
        return trueCount % 2 === 1;
      }
      case 'TRUE': return true;
      case 'FALSE': return false;

      // ===== LOOKUP & REFERENCE =====
      case 'VLOOKUP': {
        const key = firstScalar(a0);
        const mat = toMatrix(a1);
        const colIdx = Math.floor(toNum(firstScalar(a2))) - 1;
        const approx = a3 !== undefined && a3 !== null ? toBool(firstScalar(a3)) : true;
        if (colIdx < 0 || !mat[0] || colIdx >= mat[0].length) throw new FormulaError('#REF!');
        if (!approx) {
          for (const row of mat) {
            if (compareScalars(row[0], key) === 0) return row[colIdx] ?? null;
          }
          throw new FormulaError('#N/A');
        }
        let bestRow: Scalar[] | null = null;
        for (const row of mat) {
          if (compareScalars(row[0], key) <= 0) bestRow = row;
        }
        if (!bestRow) throw new FormulaError('#N/A');
        return bestRow[colIdx] ?? null;
      }
      case 'HLOOKUP': {
        const key = firstScalar(a0);
        const mat = toMatrix(a1);
        const rowIdx = Math.floor(toNum(firstScalar(a2))) - 1;
        const approx = a3 !== undefined && a3 !== null ? toBool(firstScalar(a3)) : true;
        if (rowIdx < 0 || rowIdx >= mat.length) throw new FormulaError('#REF!');
        const top = mat[0] || [];
        if (!approx) {
          const ci = top.findIndex((x) => compareScalars(x, key) === 0);
          if (ci === -1) throw new FormulaError('#N/A');
          return mat[rowIdx][ci] ?? null;
        }
        let bestCi = -1;
        for (let ci = 0; ci < top.length; ci++) {
          if (compareScalars(top[ci], key) <= 0) bestCi = ci;
        }
        if (bestCi === -1) throw new FormulaError('#N/A');
        return mat[rowIdx][bestCi] ?? null;
      }
      case 'XLOOKUP': {
        const key = firstScalar(a0);
        const lookupArr = flatten([a1]);
        const returnArr = flatten([a2]);
        const notFound = args.length >= 4 ? firstScalar(a3) : '#N/A';
        const matchMode = args.length >= 5 ? Math.floor(toNum(firstScalar(a4))) : 0;
        let idx = -1;
        if (matchMode === 0) {
          idx = lookupArr.findIndex((v) =>
            typeof key === 'string' && (key.includes('*') || key.includes('?'))
              ? wildcardMatch(String(v ?? ''), key)
              : compareScalars(v, key) === 0
          );
        } else {
          idx = lookupArr.findIndex((v) => compareScalars(v, key) === 0);
          if (idx === -1 && matchMode === -1) {
            for (let i = 0; i < lookupArr.length; i++) {
              if (compareScalars(lookupArr[i], key) <= 0) idx = i;
            }
          }
          if (idx === -1 && matchMode === 1) {
            for (let i = 0; i < lookupArr.length; i++) {
              if (compareScalars(lookupArr[i], key) >= 0) { idx = i; break; }
            }
          }
        }
        if (idx === -1) {
          if (notFound === '#N/A') throw new FormulaError('#N/A');
          return notFound;
        }
        return returnArr[idx] ?? null;
      }
      case 'LOOKUP': {
        const key = firstScalar(a0);
        const vec = flatten([a1]);
        const resVec = args.length >= 3 ? flatten([a2]) : vec;
        let idx = -1;
        for (let i = 0; i < vec.length; i++) {
          if (compareScalars(vec[i], key) <= 0) idx = i;
        }
        if (idx === -1) throw new FormulaError('#N/A');
        return resVec[idx] ?? null;
      }
      case 'INDEX': {
        const mat = toMatrix(a0);
        const rIdx = Math.floor(toNum(firstScalar(a1))) - 1;
        const cIdx = a2 !== undefined && a2 !== null ? Math.floor(toNum(firstScalar(a2))) - 1 : 0;
        if (mat.length === 1 && a2 === undefined) {
          // Horizontal vector
          if (rIdx < 0 || rIdx >= mat[0].length) throw new FormulaError('#REF!');
          return mat[0][rIdx] ?? null;
        }
        if (rIdx < 0 || rIdx >= mat.length || cIdx < 0 || cIdx >= (mat[0]?.length || 0)) {
          throw new FormulaError('#REF!');
        }
        return mat[rIdx][cIdx] ?? null;
      }
      case 'MATCH': {
        const key = firstScalar(a0);
        const arr = flatten([a1]);
        const matchType = a2 !== undefined && a2 !== null ? Math.floor(toNum(firstScalar(a2))) : 1;
        if (matchType === 0) {
          const i = arr.findIndex((v) =>
            typeof key === 'string' && (key.includes('*') || key.includes('?'))
              ? wildcardMatch(String(v ?? ''), key)
              : compareScalars(v, key) === 0
          );
          if (i === -1) throw new FormulaError('#N/A');
          return i + 1;
        }
        let best = -1;
        for (let i = 0; i < arr.length; i++) {
          const cmp = compareScalars(arr[i], key);
          if (matchType === 1 && cmp <= 0) best = i;
          if (matchType === -1 && cmp >= 0) best = i;
        }
        if (best === -1) throw new FormulaError('#N/A');
        return best + 1;
      }
      case 'CHOOSE': {
        const idx = Math.floor(toNum(firstScalar(a0)));
        if (idx < 1 || idx >= args.length) throw new FormulaError('#VALUE!');
        return args[idx];
      }
      case 'ROW': return coords[0] ? coords[0].r1 + 1 : curR + 1;
      case 'COLUMN': return coords[0] ? coords[0].c1 + 1 : curC + 1;
      case 'ROWS': return toMatrix(a0).length;
      case 'COLUMNS': return toMatrix(a0)[0]?.length || 0;
      case 'ADDRESS': {
        const rr = Math.floor(toNum(firstScalar(a0)));
        const cc = Math.floor(toNum(firstScalar(a1)));
        const abs = a2 !== undefined ? Math.floor(toNum(firstScalar(a2))) : 1;
        const colS = colToLetter(cc - 1);
        if (abs === 1) return `$${colS}$${rr}`;
        if (abs === 2) return `${colS}$${rr}`;
        if (abs === 3) return `$${colS}${rr}`;
        return `${colS}${rr}`;
      }

      // ===== TEXT =====
      case 'LEFT': {
        const s = toStr(firstScalar(a0));
        const n = a1 !== undefined && a1 !== null ? Math.floor(toNum(firstScalar(a1))) : 1;
        return s.slice(0, Math.max(0, n));
      }
      case 'RIGHT': {
        const s = toStr(firstScalar(a0));
        const n = a1 !== undefined && a1 !== null ? Math.floor(toNum(firstScalar(a1))) : 1;
        return n <= 0 ? '' : s.slice(-n);
      }
      case 'MID': {
        const s = toStr(firstScalar(a0));
        const start = Math.floor(toNum(firstScalar(a1))) - 1;
        const len = Math.floor(toNum(firstScalar(a2)));
        return s.slice(Math.max(0, start), Math.max(0, start) + Math.max(0, len));
      }
      case 'LEN': return toStr(firstScalar(a0)).length;
      case 'LOWER': return toStr(firstScalar(a0)).toLowerCase();
      case 'UPPER': return toStr(firstScalar(a0)).toUpperCase();
      case 'PROPER': return toStr(firstScalar(a0)).replace(/\w\S*/g, (w) => w.charAt(0).toUpperCase() + w.slice(1).toLowerCase());
      case 'TRIM': return toStr(firstScalar(a0)).trim().replace(/\s+/g, ' ');
      case 'CLEAN': return toStr(firstScalar(a0)).replace(/[\x00-\x1F\x7F]/g, '');
      case 'CONCAT':
      case 'CONCATENATE': return flatten(args).map((v) => toStr(v)).join('');
      case 'TEXTJOIN': {
        const delim = toStr(firstScalar(a0));
        const ignoreEmpty = toBool(firstScalar(a1));
        const parts = flatten(args.slice(2)).map((v) => toStr(v));
        return (ignoreEmpty ? parts.filter((p) => p !== '') : parts).join(delim);
      }
      case 'FIND': {
        const needle = toStr(firstScalar(a0));
        const hay = toStr(firstScalar(a1));
        const start = a2 !== undefined ? Math.floor(toNum(firstScalar(a2))) - 1 : 0;
        const idx = hay.indexOf(needle, start);
        if (idx === -1) throw new FormulaError('#VALUE!');
        return idx + 1;
      }
      case 'SEARCH': {
        const needle = toStr(firstScalar(a0)).toLowerCase();
        const hay = toStr(firstScalar(a1)).toLowerCase();
        const start = a2 !== undefined ? Math.floor(toNum(firstScalar(a2))) - 1 : 0;
        const idx = hay.indexOf(needle, start);
        if (idx === -1) throw new FormulaError('#VALUE!');
        return idx + 1;
      }
      case 'SUBSTITUTE': {
        const s = toStr(firstScalar(a0));
        const oldT = toStr(firstScalar(a1));
        const newT = toStr(firstScalar(a2));
        if (!oldT) return s;
        if (a3 !== undefined && a3 !== null) {
          const inst = Math.floor(toNum(firstScalar(a3)));
          let count = 0;
          return s.split(oldT).reduce((acc, part, idx) => {
            if (idx === 0) return part;
            count++;
            return acc + (count === inst ? newT : oldT) + part;
          }, '');
        }
        return s.split(oldT).join(newT);
      }
      case 'REPLACE': {
        const s = toStr(firstScalar(a0));
        const start = Math.floor(toNum(firstScalar(a1))) - 1;
        const len = Math.floor(toNum(firstScalar(a2)));
        const rep = toStr(firstScalar(a3));
        return s.slice(0, start) + rep + s.slice(start + len);
      }
      case 'REPT': {
        const s = toStr(firstScalar(a0));
        const times = Math.max(0, Math.min(1000, Math.floor(toNum(firstScalar(a1)))));
        return s.repeat(times);
      }
      case 'VALUE': {
        const n = toNum(firstScalar(a0));
        return n;
      }
      case 'TEXT': {
        const v = firstScalar(a0);
        const fmt = toStr(firstScalar(a1)).toLowerCase();
        if (fmt.includes('yyyy') || fmt.includes('mmm')) {
          const d = parseDateArg(v);
          return d.toLocaleDateString('en-US', { year: 'numeric', month: fmt.includes('mmm') ? 'short' : '2-digit', day: '2-digit', timeZone: 'UTC' });
        }
        if (fmt.includes('%')) return formatCellValue(v, { numFormat: 'percent', decimals: (fmt.match(/\.(0+)/)?.[1].length ?? 0) });
        if (fmt.includes('$')) return formatCellValue(v, { numFormat: 'currency', decimals: (fmt.match(/\.(0+)/)?.[1].length ?? 2) });
        return formatCellValue(v, { numFormat: 'custom', customFormat: toStr(firstScalar(a1)) });
      }
      case 'EXACT': return toStr(firstScalar(a0)) === toStr(firstScalar(a1));
      case 'CHAR': return String.fromCharCode(Math.floor(toNum(firstScalar(a0))));
      case 'CODE': return toStr(firstScalar(a0)).charCodeAt(0) || 0;

      // ===== DATE & TIME =====
      case 'DATE': {
        const y = Math.floor(toNum(firstScalar(a0)));
        const m = Math.floor(toNum(firstScalar(a1))) - 1;
        const d = Math.floor(toNum(firstScalar(a2)));
        return Math.floor(jsToExcelDate(new Date(Date.UTC(y, m, d))));
      }
      case 'TODAY': {
        const now = new Date();
        return Math.floor(jsToExcelDate(new Date(Date.UTC(now.getFullYear(), now.getMonth(), now.getDate()))));
      }
      case 'NOW': {
        const now = new Date();
        return jsToExcelDate(new Date(Date.UTC(now.getFullYear(), now.getMonth(), now.getDate(), now.getHours(), now.getMinutes(), now.getSeconds())));
      }
      case 'YEAR': return parseDateArg(firstScalar(a0)).getUTCFullYear();
      case 'MONTH': return parseDateArg(firstScalar(a0)).getUTCMonth() + 1;
      case 'DAY': return parseDateArg(firstScalar(a0)).getUTCDate();
      case 'HOUR': return parseDateArg(firstScalar(a0)).getUTCHours();
      case 'MINUTE': return parseDateArg(firstScalar(a0)).getUTCMinutes();
      case 'SECOND': return parseDateArg(firstScalar(a0)).getUTCSeconds();
      case 'TIME': {
        const h = toNum(firstScalar(a0));
        const m = toNum(firstScalar(a1));
        const s = toNum(firstScalar(a2));
        return (h * 3600 + m * 60 + s) / 86400;
      }
      case 'DAYS': {
        const end = parseDateArg(firstScalar(a0));
        const start = parseDateArg(firstScalar(a1));
        return Math.round((end.getTime() - start.getTime()) / 86400000);
      }
      case 'DATEDIF': {
        const start = parseDateArg(firstScalar(a0));
        const end = parseDateArg(firstScalar(a1));
        const unit = toStr(firstScalar(a2)).toUpperCase();
        if (unit === 'D') return Math.round((end.getTime() - start.getTime()) / 86400000);
        if (unit === 'M') return (end.getUTCFullYear() - start.getUTCFullYear()) * 12 + (end.getUTCMonth() - start.getUTCMonth());
        if (unit === 'Y') return end.getUTCFullYear() - start.getUTCFullYear();
        throw new FormulaError('#NUM!');
      }
      case 'EDATE': {
        const d = parseDateArg(firstScalar(a0));
        const months = Math.floor(toNum(firstScalar(a1)));
        const out = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + months, d.getUTCDate()));
        return Math.floor(jsToExcelDate(out));
      }
      case 'EOMONTH': {
        const d = parseDateArg(firstScalar(a0));
        const months = Math.floor(toNum(firstScalar(a1)));
        const out = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + months + 1, 0));
        return Math.floor(jsToExcelDate(out));
      }
      case 'WEEKDAY': {
        const d = parseDateArg(firstScalar(a0));
        const ret = a1 !== undefined ? Math.floor(toNum(firstScalar(a1))) : 1;
        const dow = d.getUTCDay(); // 0=Sun..6=Sat
        if (ret === 2) return dow === 0 ? 7 : dow;
        return dow + 1;
      }
      case 'WEEKNUM': {
        const d = parseDateArg(firstScalar(a0));
        const start = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
        const days = Math.floor((d.getTime() - start.getTime()) / 86400000);
        return Math.ceil((days + start.getUTCDay() + 1) / 7);
      }
      case 'NETWORKDAYS': {
        const s = parseDateArg(firstScalar(a0));
        const e = parseDateArg(firstScalar(a1));
        const step = e >= s ? 1 : -1;
        const cur = new Date(s.getTime());
        let count = 0;
        while ((step === 1 && cur <= e) || (step === -1 && cur >= e)) {
          const dow = cur.getUTCDay();
          if (dow !== 0 && dow !== 6) count += step;
          cur.setUTCDate(cur.getUTCDate() + step);
        }
        return count;
      }
      case 'WORKDAY': {
        const s = parseDateArg(firstScalar(a0));
        let days = Math.floor(toNum(firstScalar(a1)));
        const step = days >= 0 ? 1 : -1;
        const cur = new Date(s.getTime());
        while (days !== 0) {
          cur.setUTCDate(cur.getUTCDate() + step);
          const dow = cur.getUTCDay();
          if (dow !== 0 && dow !== 6) days -= step;
        }
        return Math.floor(jsToExcelDate(cur));
      }
      case 'DATEVALUE': return Math.floor(jsToExcelDate(parseDateArg(firstScalar(a0))));

      // ===== FINANCIAL =====
      case 'PMT': {
        const rate = toNum(firstScalar(a0));
        const nper = toNum(firstScalar(a1));
        const pv = toNum(firstScalar(a2));
        const fv = a3 !== undefined ? toNum(firstScalar(a3)) : 0;
        const type = a4 !== undefined ? toNum(firstScalar(a4)) : 0;
        if (rate === 0) return -(pv + fv) / nper;
        const pvif = Math.pow(1 + rate, nper);
        return -(rate * (pv * pvif + fv)) / ((1 + rate * type) * (pvif - 1));
      }
      case 'FV': {
        const rate = toNum(firstScalar(a0));
        const nper = toNum(firstScalar(a1));
        const pmt = toNum(firstScalar(a2));
        const pv = a3 !== undefined ? toNum(firstScalar(a3)) : 0;
        const type = a4 !== undefined ? toNum(firstScalar(a4)) : 0;
        if (rate === 0) return -(pv + pmt * nper);
        const f = Math.pow(1 + rate, nper);
        return -(pv * f + (pmt * (1 + rate * type) * (f - 1)) / rate);
      }
      case 'PV': {
        const rate = toNum(firstScalar(a0));
        const nper = toNum(firstScalar(a1));
        const pmt = toNum(firstScalar(a2));
        const fv = a3 !== undefined ? toNum(firstScalar(a3)) : 0;
        const type = a4 !== undefined ? toNum(firstScalar(a4)) : 0;
        if (rate === 0) return -(fv + pmt * nper);
        const f = Math.pow(1 + rate, nper);
        return -(fv + (pmt * (1 + rate * type) * (f - 1)) / rate) / f;
      }
      case 'NPER': {
        const rate = toNum(firstScalar(a0));
        const pmt = toNum(firstScalar(a1));
        const pv = toNum(firstScalar(a2));
        const fv = a3 !== undefined ? toNum(firstScalar(a3)) : 0;
        if (rate === 0) return -(pv + fv) / pmt;
        return Math.log((pmt - fv * rate) / (pmt + pv * rate)) / Math.log(1 + rate);
      }
      case 'NPV': {
        const rate = toNum(firstScalar(a0));
        const cfs = flattenNumbers(args.slice(1));
        return cfs.reduce((sum, cf, i) => sum + cf / Math.pow(1 + rate, i + 1), 0);
      }
      case 'RATE': {
        const nper = toNum(firstScalar(a0));
        const pmt = toNum(firstScalar(a1));
        const pv = toNum(firstScalar(a2));
        const fv = a3 !== undefined ? toNum(firstScalar(a3)) : 0;
        let r = 0.05;
        for (let i = 0; i < 60; i++) {
          const f = Math.pow(1 + r, nper);
          const y = pv * f + (pmt * (f - 1)) / r + fv;
          const dy = nper * pv * Math.pow(1 + r, nper - 1) + pmt * (nper * r * Math.pow(1 + r, nper - 1) - (f - 1)) / (r * r);
          if (Math.abs(y) < 1e-9) break;
          r -= y / dy;
        }
        return r;
      }
      case 'IRR': {
        const cfs = flattenNumbers([a0]);
        let r = a1 !== undefined ? toNum(firstScalar(a1)) : 0.1;
        for (let iter = 0; iter < 80; iter++) {
          let npv = 0; let dnpv = 0;
          for (let i = 0; i < cfs.length; i++) {
            npv += cfs[i] / Math.pow(1 + r, i);
            if (i > 0) dnpv -= (i * cfs[i]) / Math.pow(1 + r, i + 1);
          }
          if (Math.abs(npv) < 1e-9) break;
          r -= npv / dnpv;
        }
        return r;
      }
      case 'SLN': {
        const cost = toNum(firstScalar(a0));
        const salvage = toNum(firstScalar(a1));
        const life = toNum(firstScalar(a2));
        if (life === 0) throw new FormulaError('#DIV/0!');
        return (cost - salvage) / life;
      }

      // ===== INFORMATION =====
      case 'ISNUMBER': return typeof firstScalar(a0) === 'number';
      case 'ISTEXT': {
        const v = firstScalar(a0);
        return typeof v === 'string' && !isExcelError(v);
      }
      case 'ISBLANK': {
        const v = firstScalar(a0);
        return v === null || v === '';
      }
      case 'ISERROR': {
        const v = firstScalar(a0);
        return typeof v === 'string' && isExcelError(v);
      }
      case 'ISERR': {
        const v = firstScalar(a0);
        return typeof v === 'string' && isExcelError(v) && v !== '#N/A';
      }
      case 'ISNA': return firstScalar(a0) === '#N/A';
      case 'ISLOGICAL': return typeof firstScalar(a0) === 'boolean';
      case 'ISEVEN': return Math.floor(Math.abs(toNum(firstScalar(a0)))) % 2 === 0;
      case 'ISODD': return Math.floor(Math.abs(toNum(firstScalar(a0)))) % 2 === 1;
      case 'TYPE': {
        const v = firstScalar(a0);
        if (typeof v === 'number') return 1;
        if (typeof v === 'boolean') return 4;
        if (typeof v === 'string' && isExcelError(v)) return 16;
        return 2;
      }
      case 'N': {
        const v = firstScalar(a0);
        if (typeof v === 'number') return v;
        if (typeof v === 'boolean') return v ? 1 : 0;
        return 0;
      }
      case 'NA': throw new FormulaError('#N/A');

      default:
        throw new FormulaError('#NAME?');
    }
  }
}

export function getSelectionStats(evaluator: WorkbookEvaluator, sheetId: string, r1: number, c1: number, r2: number, c2: number) {
  let count = 0;
  let numCount = 0;
  let sum = 0;
  let min = Infinity;
  let max = -Infinity;
  const maxCells = 4000;
  let seen = 0;
  for (let r = r1; r <= r2; r++) {
    for (let c = c1; c <= c2; c++) {
      if (seen++ > maxCells) break;
      const v = evaluator.getCellValue(sheetId, r, c);
      if (v !== null && v !== '') {
        count++;
        if (typeof v === 'number' && Number.isFinite(v)) {
          numCount++;
          sum += v;
          if (v < min) min = v;
          if (v > max) max = v;
        }
      }
    }
  }
  return {
    count,
    numCount,
    sum: numCount ? sum : 0,
    avg: numCount ? sum / numCount : 0,
    min: numCount ? min : 0,
    max: numCount ? max : 0,
  };
}

export { letterToCol };
