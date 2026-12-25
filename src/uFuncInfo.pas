{ mksheet - the spreadsheet layer of the MK programs (no GUI, no terminal).
  Copyright (C) 2026 The mksheet authors

  This program is free software: you can redistribute it and/or modify
  it under the terms of the GNU General Public License as published by
  the Free Software Foundation, either version 3 of the License, or
  (at your option) any later version.

  This program is distributed in the hope that it will be useful,
  but WITHOUT ANY WARRANTY; without even the implied warranty of
  MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
  GNU General Public License for more details.

  You should have received a copy of the GNU General Public License
  along with this program.  If not, see <https://www.gnu.org/licenses/>. }

{ What a person needs to choose and fill in a function: its category, the names of its arguments and a line about it
  (for a function wizard; no GUI).  The names are the OpenFormula ones. }
unit uFuncInfo;
{$mode objfpc}{$H+}

interface

uses Classes;

type
  TFuncInfo = record
    Name: string;
    Category: string;
    Args: string;               { names of the arguments, separated by ';'; the last one of a list function stands for more }
    Text: string;
  end;

function FuncInfoCount: Integer;
function FuncInfoAt(i: Integer): TFuncInfo;
function FindFuncInfo(const name: string; out info: TFuncInfo): Boolean;
{ the categories in the order a wizard shows them }
procedure FuncCategories(list: TStrings);
{ NAME(arg1; arg2; [optional]) as help text, using the number of arguments the function takes }
function FuncSyntax(const info: TFuncInfo; minArgs, maxArgs: Integer): string;
{ the names of the arguments split out }
procedure FuncArgNames(const info: TFuncInfo; list: TStrings);

implementation

uses SysUtils;

const
  Cats: array[0..10] of string = ('Math', 'Trigonometry', 'Statistics', 'Logical', 'Text', 'Date and Time',
    'Lookup and Reference', 'Information', 'Financial', 'Database', 'Engineering');

  Table: array[0..480] of string = (
    'COMPLEX|Math|real;imaginary;suffix|A complex number from its two parts, written with i or j',
    'IMREAL|Math|complex|The real part of a complex number',
    'IMAGINARY|Math|complex|The imaginary part of a complex number',
    'IMABS|Math|complex|The size of a complex number',
    'IMARGUMENT|Math|complex|The angle of a complex number, in radians',
    'IMCONJUGATE|Math|complex|The conjugate of a complex number',
    'IMSQRT|Math|complex|The square root of a complex number',
    'IMEXP|Math|complex|e raised to a complex number',
    'IMLN|Math|complex|The natural logarithm of a complex number',
    'IMLOG10|Math|complex|The logarithm of a complex number to base 10',
    'IMLOG2|Math|complex|The logarithm of a complex number to base 2',
    'IMSIN|Math|complex|The sine of a complex number',
    'IMCOS|Math|complex|The cosine of a complex number',
    'IMTAN|Math|complex|The tangent of a complex number',
    'IMSEC|Math|complex|The secant of a complex number',
    'IMCSC|Math|complex|The cosecant of a complex number',
    'IMCOT|Math|complex|The cotangent of a complex number',
    'IMSINH|Math|complex|The hyperbolic sine of a complex number',
    'IMCOSH|Math|complex|The hyperbolic cosine of a complex number',
    'IMSECH|Math|complex|The hyperbolic secant of a complex number',
    'IMCSCH|Math|complex|The hyperbolic cosecant of a complex number',
    'IMSUB|Math|complex1;complex2|One complex number less another',
    'IMDIV|Math|complex1;complex2|One complex number divided by another',
    'IMPOWER|Math|complex;power|A complex number raised to a power',
    'IMSUM|Math|complex1;complex2|The sum of complex numbers',
    'IMPRODUCT|Math|complex1;complex2|The product of complex numbers',
    'ANCHORARRAY|Lookup and Reference|first cell|The whole block spilled from a cell, also written A1#',
    'LAMBDA|Logical|parameter1;parameter2;calculation|A function of your own, to call or to give a name',
    'ISOMITTED|Information|parameter|Whether a LAMBDA parameter was left out',
    'MAP|Logical|array1;array2;lambda|A LAMBDA applied to each element',
    'REDUCE|Logical|start;array;lambda|One value built up over the elements of a block',
    'SCAN|Logical|start;array;lambda|Each step of building a value up over a block',
    'BYROW|Logical|array;lambda|A LAMBDA applied to each row',
    'BYCOL|Logical|array;lambda|A LAMBDA applied to each column',
    'MAKEARRAY|Logical|rows;columns;lambda|A block made by a LAMBDA of row and column',
    'BESSELJ|Engineering|x;order|The Bessel function J',
    'BESSELY|Engineering|x;order|The Bessel function Y',
    'BESSELI|Engineering|x;order|The modified Bessel function I',
    'BESSELK|Engineering|x;order|The modified Bessel function K',
    'FORECAST.ETS|Statistics|target;values;timeline;season;completion;aggregation|A forecast that follows the trend and the season (close to Excel, not the same)',
    'FORECAST.ETS.CONFINT|Statistics|target;values;timeline;confidence;season;completion;aggregation|How far either side of a forecast the value is likely to fall',
    'FORECAST.ETS.SEASONALITY|Statistics|values;timeline;completion;aggregation|The length of the season found in a history',
    'FORECAST.ETS.STAT|Statistics|values;timeline;statistic;season;completion;aggregation|A figure about how a forecast was fitted',
    'LET|Logical|name1;value1;calculation|Gives names to values used in a calculation',
    'TEXTSPLIT|Text|text;column delimiter;row delimiter;ignore empty;match mode;pad|Splits text into cells',
    'EXPAND|Lookup and Reference|array;rows;columns;pad|Makes a block bigger',
    'WRAPROWS|Lookup and Reference|vector;count;pad|Folds a list into rows',
    'WRAPCOLS|Lookup and Reference|vector;count;pad|Folds a list into columns',
    'VALUETOTEXT|Text|value;format|A value as text',
    'ARRAYTOTEXT|Text|array;format|A block as text',
    'ENCODEURL|Text|text|Text made safe for a web address',
    'MODE.MULT|Statistics|number1;number2|Every value that comes most often',
    'CEILING.PRECISE|Math|number;significance|Rounds up to a multiple',
    'ISO.CEILING|Math|number;significance|Rounds up to a multiple',
    'FLOOR.PRECISE|Math|number;significance|Rounds down to a multiple',
    'BIN2HEX|Engineering|number;places|Binary to hexadecimal',
    'BIN2OCT|Engineering|number;places|Binary to octal',
    'HEX2BIN|Engineering|number;places|Hexadecimal to binary',
    'HEX2OCT|Engineering|number;places|Hexadecimal to octal',
    'OCT2BIN|Engineering|number;places|Octal to binary',
    'OCT2HEX|Engineering|number;places|Octal to hexadecimal',
    'SHEET|Information|reference|The number of a sheet',
    'SHEETS|Information|reference|How many sheets there are',
    'COUPDAYBS|Financial|settlement;maturity;frequency;basis|Days from the coupon before settlement',
    'COUPDAYS|Financial|settlement;maturity;frequency;basis|Days in the coupon period',
    'COUPDAYSNC|Financial|settlement;maturity;frequency;basis|Days from settlement to the next coupon',
    'COUPNCD|Financial|settlement;maturity;frequency;basis|The next coupon date',
    'COUPNUM|Financial|settlement;maturity;frequency;basis|Coupons still to come',
    'COUPPCD|Financial|settlement;maturity;frequency;basis|The coupon date before settlement',
    'PRICE|Financial|settlement;maturity;rate;yield;redemption;frequency;basis|The price of a bond',
    'YIELD|Financial|settlement;maturity;rate;price;redemption;frequency;basis|The yield of a bond',
    'DURATION|Financial|settlement;maturity;coupon;yield;frequency;basis|Macaulay duration',
    'MDURATION|Financial|settlement;maturity;coupon;yield;frequency;basis|Modified duration',
    'DISC|Financial|settlement;maturity;price;redemption;basis|The discount rate of a security',
    'INTRATE|Financial|settlement;maturity;investment;redemption;basis|The interest rate of a fully invested security',
    'RECEIVED|Financial|settlement;maturity;investment;discount;basis|What a fully invested security pays at maturity',
    'PRICEDISC|Financial|settlement;maturity;discount;redemption;basis|The price of a discounted security',
    'YIELDDISC|Financial|settlement;maturity;price;redemption;basis|The yield of a discounted security',
    'PRICEMAT|Financial|settlement;maturity;issue;rate;yield;basis|The price of a security paying interest at maturity',
    'YIELDMAT|Financial|settlement;maturity;issue;rate;price;basis|The yield of a security paying interest at maturity',
    'ACCRINTM|Financial|issue;settlement;rate;par;basis|Interest earned on a security paying at maturity',
    'ACCRINT|Financial|issue;first interest;settlement;rate;par;frequency;basis;from issue|Interest earned on a security',
    'TBILLEQ|Financial|settlement;maturity;discount|The bond-equivalent yield of a Treasury bill',
    'TBILLPRICE|Financial|settlement;maturity;discount|The price of a Treasury bill',
    'TBILLYIELD|Financial|settlement;maturity;price|The yield of a Treasury bill',
    'TRANSPOSE|Lookup and Reference|block|A block turned on its side',
    'MMULT|Math|block1;block2|The matrix product of two blocks',
    'MINVERSE|Math|block|The inverse of a square matrix',
    'MDETERM|Math|block|The determinant of a square matrix',
    'MUNIT|Math|size|A unit matrix',
    'FREQUENCY|Statistics|data;bins|How many numbers fall in each bin',
    'LINEST|Statistics|known y;known x;constant;statistics|The coefficients of the best straight line',
    'LOGEST|Statistics|known y;known x;constant;statistics|The coefficients of the best exponential curve',
    'TREND|Statistics|known y;known x;new x;constant|Values along the best straight line',
    'GROWTH|Statistics|known y;known x;new x;constant|Values along the best exponential curve',
    'SORT|Lookup and Reference|block;column;order;across|A block sorted',
    'SORTBY|Lookup and Reference|block;by;order|A block sorted by other blocks',
    'UNIQUE|Lookup and Reference|block;across;once only|The rows of a block without repeats',
    'FILTER|Lookup and Reference|block;include;if none|The rows that meet a condition',
    'SEQUENCE|Math|rows;columns;start;step|A block of numbers in order',
    'VSTACK|Lookup and Reference|block1;block2|Blocks one under another',
    'HSTACK|Lookup and Reference|block1;block2|Blocks side by side',
    'TAKE|Lookup and Reference|block;rows;columns|The first or last rows and columns',
    'DROP|Lookup and Reference|block;rows;columns|A block without its first or last rows and columns',
    'CHOOSECOLS|Lookup and Reference|block;column1;column2|Chosen columns of a block',
    'CHOOSEROWS|Lookup and Reference|block;row1;row2|Chosen rows of a block',
    'TOCOL|Lookup and Reference|block;leave out;by column|A block as one column',
    'TOROW|Lookup and Reference|block;leave out;by column|A block as one row',
    'GAMMA|Statistics|number|The gamma function',
    'GAMMALN|Statistics|number|The natural logarithm of the gamma function',
    'GAMMALN.PRECISE|Statistics|number|The natural logarithm of the gamma function',
    'GAMMA.DIST|Statistics|x;alpha;beta;cumulative|The gamma distribution',
    'GAMMADIST|Statistics|x;alpha;beta;cumulative|The gamma distribution',
    'GAMMA.INV|Statistics|probability;alpha;beta|The x with a given probability in the gamma distribution',
    'GAMMAINV|Statistics|probability;alpha;beta|The x with a given probability in the gamma distribution',
    'CHISQ.DIST|Statistics|x;freedom;cumulative|The chi-square distribution from the left',
    'CHISQ.DIST.RT|Statistics|x;freedom|The right tail of the chi-square distribution',
    'CHIDIST|Statistics|x;freedom|The right tail of the chi-square distribution',
    'CHISQ.INV|Statistics|probability;freedom|The x with that much of the chi-square distribution on its left',
    'CHISQ.INV.RT|Statistics|probability;freedom|The x with that much of the chi-square distribution on its right',
    'CHIINV|Statistics|probability;freedom|The x with that much of the chi-square distribution on its right',
    'BETA.DIST|Statistics|x;alpha;beta;cumulative;low;high|The beta distribution',
    'BETADIST|Statistics|x;alpha;beta;low;high|The cumulative beta distribution',
    'BETA.INV|Statistics|probability;alpha;beta;low;high|The x with a given probability in the beta distribution',
    'BETAINV|Statistics|probability;alpha;beta;low;high|The x with a given probability in the beta distribution',
    'T.DIST|Statistics|x;freedom;cumulative|Student''s t distribution from the left',
    'T.DIST.RT|Statistics|x;freedom|The right tail of Student''s t distribution',
    'T.DIST.2T|Statistics|x;freedom|Both tails of Student''s t distribution',
    'TDIST|Statistics|x;freedom;tails|A tail or both tails of Student''s t distribution',
    'T.INV|Statistics|probability;freedom|The t with that much of the distribution on its left',
    'T.INV.2T|Statistics|probability;freedom|The t with that much of the distribution in both tails',
    'TINV|Statistics|probability;freedom|The t with that much of the distribution in both tails',
    'F.DIST|Statistics|x;freedom1;freedom2;cumulative|The F distribution from the left',
    'F.DIST.RT|Statistics|x;freedom1;freedom2|The right tail of the F distribution',
    'FDIST|Statistics|x;freedom1;freedom2|The right tail of the F distribution',
    'F.INV|Statistics|probability;freedom1;freedom2|The F with that much of the distribution on its left',
    'F.INV.RT|Statistics|probability;freedom1;freedom2|The F with that much of the distribution on its right',
    'FINV|Statistics|probability;freedom1;freedom2|The F with that much of the distribution on its right',
    'BINOM.DIST|Statistics|successes;trials;probability;cumulative|The binomial distribution',
    'BINOMDIST|Statistics|successes;trials;probability;cumulative|The binomial distribution',
    'BINOM.DIST.RANGE|Statistics|trials;probability;successes;to|The chance of so many successes, or of a number in a range',
    'BINOM.INV|Statistics|trials;probability;alpha|The fewest successes whose cumulative chance reaches alpha',
    'CRITBINOM|Statistics|trials;probability;alpha|The fewest successes whose cumulative chance reaches alpha',
    'NEGBINOM.DIST|Statistics|failures;successes;probability;cumulative|The negative binomial distribution',
    'NEGBINOMDIST|Statistics|failures;successes;probability|The negative binomial distribution',
    'POISSON.DIST|Statistics|x;mean;cumulative|The Poisson distribution',
    'POISSON|Statistics|x;mean;cumulative|The Poisson distribution',
    'HYPGEOM.DIST|Statistics|successes;sample;hits;population;cumulative|Drawing without putting back',
    'HYPGEOMDIST|Statistics|successes;sample;hits;population|Drawing without putting back',
    'EXPON.DIST|Statistics|x;rate;cumulative|The exponential distribution',
    'EXPONDIST|Statistics|x;rate;cumulative|The exponential distribution',
    'WEIBULL.DIST|Statistics|x;shape;scale;cumulative|The Weibull distribution',
    'WEIBULL|Statistics|x;shape;scale;cumulative|The Weibull distribution',
    'LOGNORM.DIST|Statistics|x;mean;deviation;cumulative|The lognormal distribution',
    'LOGNORMDIST|Statistics|x;mean;deviation|The cumulative lognormal distribution',
    'LOGNORM.INV|Statistics|probability;mean;deviation|The x with a given probability in the lognormal distribution',
    'LOGINV|Statistics|probability;mean;deviation|The x with a given probability in the lognormal distribution',
    'ERF|Engineering|low;high|The error function',
    'ERF.PRECISE|Engineering|number|The error function',
    'ERFC|Engineering|number|One less the error function',
    'ERFC.PRECISE|Engineering|number|One less the error function',
    'Z.TEST|Statistics|list;x;deviation|The one-tailed probability of a z-test',
    'ZTEST|Statistics|list;x;deviation|The one-tailed probability of a z-test',
    'T.TEST|Statistics|list1;list2;tails;type|The probability of a t-test',
    'TTEST|Statistics|list1;list2;tails;type|The probability of a t-test',
    'F.TEST|Statistics|list1;list2|Whether two samples vary alike',
    'FTEST|Statistics|list1;list2|Whether two samples vary alike',
    'CHISQ.TEST|Statistics|actual;expected|The chi-square test',
    'CHITEST|Statistics|actual;expected|The chi-square test',
    'CONFIDENCE.T|Statistics|alpha;deviation;size|Half the width of a confidence interval, by Student''s t',
    'PERCENTRANK|Statistics|list;x;figures|Where x stands among the numbers, 0 to 1',
    'PERCENTRANK.INC|Statistics|list;x;figures|Where x stands among the numbers, 0 to 1',
    'PERCENTRANK.EXC|Statistics|list;x;figures|Where x stands among the numbers, ends left out',
    'PROB|Statistics|values;probabilities;low;high|The chance of a value in a range',
    'VARA|Statistics|value1;value2|The variance of a sample, text counting as 0',
    'VARPA|Statistics|value1;value2|The variance of a whole set, text counting as 0',
    'STDEVA|Statistics|value1;value2|The deviation of a sample, text counting as 0',
    'STDEVPA|Statistics|value1;value2|The deviation of a whole set, text counting as 0',
    'MULTINOMIAL|Math|number1;number2|The ways to split a set into groups of these sizes',
    'SERIESSUM|Math|x;first power;step;coefficients|The sum of a power series',
    'SQRTPI|Math|number|The square root of a number times pi',
    'SEC|Trigonometry|angle|The secant',
    'CSC|Trigonometry|angle|The cosecant',
    'COT|Trigonometry|angle|The cotangent',
    'SECH|Trigonometry|number|The hyperbolic secant',
    'CSCH|Trigonometry|number|The hyperbolic cosecant',
    'COTH|Trigonometry|number|The hyperbolic cotangent',
    'ACOT|Trigonometry|number|The angle with this cotangent',
    'ACOTH|Trigonometry|number|The inverse hyperbolic cotangent',
    'COMBINA|Math|number;chosen|Combinations when one may be chosen more than once',
    'PERMUTATIONA|Math|number;chosen|Permutations when one may be chosen more than once',
    'RRI|Financial|periods;present;future|The rate that grows one value into another',
    'PDURATION|Financial|rate;present;future|The periods needed to grow one value into another',
    'ISPMT|Financial|rate;period;periods;present|The interest of a loan repaid in equal parts',
    'FVSCHEDULE|Financial|principal;rates|A sum grown by a list of rates',
    'DB|Financial|cost;salvage;life;period;months|Depreciation by a fixed declining balance',
    'VDB|Financial|cost;salvage;life;start;end;factor;no switch|Declining balance depreciation over a stretch of the life',
    'DOLLARDE|Financial|price;fraction|A price written in fractions, as a decimal',
    'DOLLARFR|Financial|price;fraction|A decimal price written in fractions',
    'FORMULATEXT|Information|cell|The formula in a cell, as text',
    'ISFORMULA|Information|cell|Whether a cell holds a formula',
    'ISREF|Information|value|Whether a value is a reference',
    'GETPIVOTDATA|Lookup and Reference|data_field;pivot_cell;field;item|A total of a pivot table',
    'CELL|Information|attribute;cell|The address, column, row, contents or type of a cell',
    'CONVERT|Engineering|number;from;to|A measurement in other units',
    'ABS|Math|number|The size of a number without its sign',
    'SQRT|Math|number|The square root of a number',
    'LOG10|Math|number|The logarithm of a number to base 10',
    'LN|Math|number|The natural logarithm of a number',
    'EXP|Math|number|e raised to a power',
    'LOG|Math|number;base|The logarithm of a number to a base (10 when there is none)',
    'POWER|Math|number;power|A number raised to a power',
    'PI|Math||The number pi, 3.14159...',
    'RAND|Math||A random number from 0 up to 1, new at every calculation',
    'INT|Math|number|A number rounded down to a whole number',
    'MOD|Math|number;divisor|What is left when a number is divided by another',
    'SIGN|Math|number|-1 for a negative number, 0 for zero, 1 for a positive one',
    'FACT|Math|number|The factorial of a whole number',
    'ROUND|Math|number;digits|A number rounded to the number of decimals (0 when there is none)',
    'ROUNDUP|Math|number;digits|A number rounded up, away from zero',
    'ROUNDDOWN|Math|number;digits|A number rounded down, towards zero',
    'TRUNC|Math|number;digits|A number cut off at the number of decimals, not rounded',
    'SUM|Math|number1;number2|The sum of the numbers and the cells of the ranges',
    'PRODUCT|Math|number1;number2|The numbers multiplied together',
    'SUMIF|Math|range;condition;sum_range|The sum of the cells that meet a condition',
    'SUMIFS|Math|sum_range;range1;condition1;range2;condition2|The sum of the cells whose rows meet every condition',
    'SUMPRODUCT|Math|range1;range2|The cells of the ranges multiplied in turn and added up',
    'IFS|Logical|test1;value1;test2;value2|The value of the first test that is true',
    'SWITCH|Logical|expression;match1;value1;otherwise|The value paired with the one the expression equals',
    'IFNA|Logical|value;if_na|The value, or the other one when it is "not available"',
    'TEXTJOIN|Text|separator;skip_empty;text1;text2|The texts joined with the separator between them',
    'CONCAT|Text|text1;text2|The texts and ranges joined',
    'TEXT|Text|value;format|The value written in a number format',
    'VALUE|Text|text|The number a text stands for',
    'CHAR|Text|number|The character with a code',
    'CODE|Text|text|The code of the first character',
    'COUNTBLANK|Statistics|range|How many cells are empty',
    'MAXIFS|Statistics|values;range1;condition1;range2;condition2|The largest of the values whose rows meet the conditions',
    'MINIFS|Statistics|values;range1;condition1;range2;condition2|The smallest of the values whose rows meet the conditions',
    'RANK|Statistics|number;range;ascending|The place of a number among others',
    'RANK.EQ|Statistics|number;range;ascending|The place of a number among others; equal ones share the best',
    'RANK.AVG|Statistics|number;range;ascending|The place of a number among others; equal ones share the average',
    'PERCENTILE|Statistics|range;fraction|The value a fraction of the way up the sorted numbers',
    'PERCENTILE.INC|Statistics|range;fraction|The value a fraction of the way up the sorted numbers',
    'QUARTILE|Statistics|range;quarter|The smallest, quarter, middle, three quarter or largest value',
    'QUARTILE.INC|Statistics|range;quarter|The smallest, quarter, middle, three quarter or largest value',
    'MODE|Statistics|number1;number2|The number that comes most often',
    'STDEV.S|Statistics|number1;number2|Standard deviation of a sample',
    'STDEV.P|Statistics|number1;number2|Standard deviation of a whole population',
    'VAR.S|Statistics|number1;number2|Variance of a sample',
    'VAR.P|Statistics|number1;number2|Variance of a whole population',
    'CEILING|Math|number;step|Rounded up to a multiple of the step',
    'FLOOR|Math|number;step|Rounded down to a multiple of the step',
    'CEILING.MATH|Math|number;step;away_from_zero|Rounded up to a multiple of the step',
    'FLOOR.MATH|Math|number;step;towards_zero|Rounded down to a multiple of the step',
    'MROUND|Math|number;multiple|Rounded to the nearest multiple',
    'EVEN|Math|number|Rounded away from zero to an even number',
    'ODD|Math|number|Rounded away from zero to an odd number',
    'QUOTIENT|Math|number;divisor|The whole part of a division',
    'GCD|Math|number1;number2|Greatest common divisor',
    'LCM|Math|number1;number2|Least common multiple',
    'RANDBETWEEN|Math|low;high|A random whole number from low to high',
    'SUMSQ|Math|number1;number2|The squares of the numbers added up',
    'EDATE|Date and Time|date;months|The same day some months on',
    'EOMONTH|Date and Time|date;months|The last day of the month some months on',
    'DAYS|Date and Time|end;start|Days between two dates',
    'NETWORKDAYS|Date and Time|start;end;holidays|Working days from start to end',
    'WORKDAY|Date and Time|start;days;holidays|The date some working days on',
    'DATEDIF|Date and Time|start;end;unit|Years ("y"), months ("m") or days ("d") between two dates',
    'WEEKNUM|Date and Time|date;week_starts|The week of the year',
    'ISOWEEKNUM|Date and Time|date|The ISO 8601 week of the year',
    'YEARFRAC|Date and Time|start;end;basis|The part of a year between two dates',
    'PMT|Financial|rate;periods;present;future;at_start|The regular payment of a loan',
    'PV|Financial|rate;periods;payment;future;at_start|What payments are worth now',
    'FV|Financial|rate;periods;payment;present;at_start|What payments grow to',
    'NPER|Financial|rate;payment;present;future;at_start|How many payments it takes',
    'RATE|Financial|periods;payment;present;future;at_start;guess|The interest rate per period',
    'IPMT|Financial|rate;period;periods;present;future;at_start|The interest in one payment',
    'PPMT|Financial|rate;period;periods;present;future;at_start|The principal in one payment',
    'NPV|Financial|rate;value1;value2|Net present value of payments a period apart',
    'IRR|Financial|values;guess|Internal rate of return',
    'XNPV|Financial|rate;values;dates|Net present value of dated payments',
    'XIRR|Financial|values;dates;guess|Internal rate of return of dated payments',
    'OFFSET|Lookup and Reference|reference;rows;columns;height;width|The cells some rows and columns from a reference',
    'INDIRECT|Lookup and Reference|text;a1_style|The cells a text names',
    'ADDRESS|Lookup and Reference|row;column;kind;a1_style;sheet|The text of a cell address',
    'SPILLFORMULA|Math|expression;rows;columns;row;column|A result that fills as many cells as it needs (what FILTER and SORT are typed as when spilling is on)',
    'ARRAYFORMULA|Math|expression;rows;columns;row;column|The expression with its ranges taken cell by cell (Ctrl+Shift+Enter)',
    'AGGREGATE|Math|function;options;range;k|A total that can leave out errors and hidden rows',
    'DSUM|Database|database;field;criteria|The sum of a column over the rows that meet the criteria',
    'DAVERAGE|Database|database;field;criteria|The average over the rows that meet the criteria',
    'DCOUNT|Database|database;field;criteria|How many numbers there are in the rows that meet the criteria',
    'DCOUNTA|Database|database;field;criteria|How many filled cells there are in the rows that meet the criteria',
    'DMIN|Database|database;field;criteria|The smallest in the rows that meet the criteria',
    'DMAX|Database|database;field;criteria|The largest in the rows that meet the criteria',
    'DPRODUCT|Database|database;field;criteria|The product over the rows that meet the criteria',
    'DSTDEV|Database|database;field;criteria|Standard deviation of a sample, from the rows that meet the criteria',
    'DSTDEVP|Database|database;field;criteria|Standard deviation of all, from the rows that meet the criteria',
    'DVAR|Database|database;field;criteria|Variance of a sample, from the rows that meet the criteria',
    'DVARP|Database|database;field;criteria|Variance of all, from the rows that meet the criteria',
    'DGET|Database|database;field;criteria|The one value in the row that meets the criteria',
    'NETWORKDAYS.INTL|Date and Time|start;end;weekend;holidays|Working days with a weekend of your choice',
    'WORKDAY.INTL|Date and Time|start;days;weekend;holidays|A date some working days on, with a weekend of your choice',
    'DAYS360|Date and Time|start;end;method|Days between two dates in a year of 360 days',
    'PERCENTILE.EXC|Statistics|range;fraction|The value a fraction of the way through, leaving out the ends',
    'QUARTILE.EXC|Statistics|range;quarter|A quartile, leaving out the ends',
    'MODE.SNGL|Statistics|number1;number2|The number met most often',
    'NORM.DIST|Statistics|x;mean;deviation;cumulative|The normal distribution',
    'NORM.INV|Statistics|probability;mean;deviation|The value below which the probability lies',
    'NORM.S.DIST|Statistics|z;cumulative|The standard normal distribution',
    'NORM.S.INV|Statistics|probability|The z below which the probability lies',
    'NORMDIST|Statistics|x;mean;deviation;cumulative|The normal distribution',
    'NORMINV|Statistics|probability;mean;deviation|The value below which the probability lies',
    'NORMSDIST|Statistics|z|The part of the standard normal distribution below z',
    'NORMSINV|Statistics|probability|The z below which the probability lies',
    'CONFIDENCE|Statistics|alpha;deviation;size|Half the width of a confidence interval',
    'CONFIDENCE.NORM|Statistics|alpha;deviation;size|Half the width of a confidence interval',
    'STANDARDIZE|Statistics|x;mean;deviation|How many deviations a value is from the mean',
    'FISHER|Statistics|x|The Fisher transformation',
    'FISHERINV|Statistics|y|The inverse Fisher transformation',
    'PHI|Statistics|z|The height of the standard normal curve',
    'GAUSS|Statistics|z|The part of the normal distribution between the mean and z',
    'SKEW|Statistics|number1;number2|How lopsided a sample is',
    'SKEW.P|Statistics|number1;number2|How lopsided a whole set is',
    'KURT|Statistics|number1;number2|How heavy the tails of a sample are',
    'BASE|Math|number;radix;length|A number written in another base',
    'DECIMAL|Math|text;radix|A number read from another base',
    'DEC2BIN|Engineering|number;places|A number in binary',
    'DEC2OCT|Engineering|number;places|A number in octal',
    'DEC2HEX|Engineering|number;places|A number in hexadecimal',
    'BIN2DEC|Engineering|text|A binary number in decimal',
    'OCT2DEC|Engineering|text|An octal number in decimal',
    'HEX2DEC|Engineering|text|A hexadecimal number in decimal',
    'BITAND|Engineering|number1;number2|The bits both numbers have',
    'BITOR|Engineering|number1;number2|The bits either number has',
    'BITXOR|Engineering|number1;number2|The bits only one number has',
    'BITLSHIFT|Engineering|number;places|Bits moved up',
    'BITRSHIFT|Engineering|number;places|Bits moved down',
    'DELTA|Engineering|number1;number2|1 when the numbers are equal',
    'GESTEP|Engineering|number;step|1 when the number is at least the step',
    'ROMAN|Text|number;form|A number in Roman numerals',
    'ARABIC|Text|text|A Roman numeral as a number',
    'NUMBERVALUE|Text|text;decimal_mark;group_mark|A number read from text with the marks you name',
    'FACTDOUBLE|Math|number|The product of every second number down from this one',
    'ERROR.TYPE|Information|value|A number saying which error a value is',
    'SUBTOTAL|Math|function;range|A total of the rows that show: 9 sum, 1 average, 3 count of filled cells',
    'COUNTIFS|Statistics|range1;condition1;range2;condition2|How many rows meet every condition',
    'AVERAGEIFS|Statistics|average_range;range1;condition1|The average of the cells whose rows meet every condition',
    'XLOOKUP|Lookup and Reference|value;search_range;result_range;if_missing;match;search|The value beside the one looked for',
    'DEGREES|Trigonometry|angle|An angle in radians converted to degrees',
    'RADIANS|Trigonometry|angle|An angle in degrees converted to radians',
    'SIN|Trigonometry|angle|The sine of an angle in radians',
    'COS|Trigonometry|angle|The cosine of an angle in radians',
    'TAN|Trigonometry|angle|The tangent of an angle in radians',
    'ASIN|Trigonometry|number|The angle (radians) whose sine is the number',
    'ACOS|Trigonometry|number|The angle (radians) whose cosine is the number',
    'ATAN|Trigonometry|number|The angle (radians) whose tangent is the number',
    'ATAN2|Trigonometry|x;y|The angle (radians) of the point x, y from the x axis',
    'AVERAGE|Statistics|number1;number2|The average of the numbers and the cells of the ranges',
    'MIN|Statistics|number1;number2|The smallest of the numbers',
    'MAX|Statistics|number1;number2|The largest of the numbers',
    'COUNT|Statistics|value1;value2|How many numbers there are',
    'COUNTA|Statistics|value1;value2|How many values there are, of any kind',
    'COUNTIF|Statistics|range;condition|How many cells meet a condition',
    'MEDIAN|Statistics|number1;number2|The middle value of the numbers',
    'VAR|Statistics|number1;number2|The variance of a sample',
    'VARP|Statistics|number1;number2|The variance of a whole population',
    'STDEV|Statistics|number1;number2|The standard deviation of a sample',
    'STDEVP|Statistics|number1;number2|The standard deviation of a whole population',
    'LARGE|Statistics|range;n|The n-th largest value of a range',
    'SMALL|Statistics|range;n|The n-th smallest value of a range',
    'IF|Logical|test;then_value;otherwise_value|One value when the test is true, another when it is not',
    'AND|Logical|condition1;condition2|True when all the conditions are true',
    'OR|Logical|condition1;condition2|True when at least one condition is true',
    'XOR|Logical|condition1;condition2|True when an odd number of the conditions are true',
    'NOT|Logical|condition|True becomes false, false becomes true',
    'TRUE|Logical||The truth value true',
    'FALSE|Logical||The truth value false',
    'IFERROR|Logical|value;if_error|The value, or the other one when the value is an error',
    'LEN|Text|text|How many characters a text has',
    'REPT|Text|text;times|A text repeated a number of times',
    'UPPER|Text|text|A text in capitals',
    'LOWER|Text|text|A text in small letters',
    'PROPER|Text|text|A text with a capital on every word',
    'TRIM|Text|text|A text without the spaces at the ends and doubled spaces',
    'CLEAN|Text|text|A text without the characters that do not print',
    'EXACT|Text|text1;text2|True when two texts are exactly the same, capitals included',
    'LEFT|Text|text;count|The first characters of a text',
    'RIGHT|Text|text;count|The last characters of a text',
    'MID|Text|text;start;count|Characters from the middle of a text',
    'FIND|Text|find;text;start|Where a text is found inside another (capitals matter)',
    'SEARCH|Text|find;text;start|Where a text is found inside another (capitals do not matter)',
    'REPLACE|Text|text;start;count;new_text|A text with a part of it replaced',
    'SUBSTITUTE|Text|text;old;new;occurrence|A text with one piece of text swapped for another',
    'CONCATENATE|Text|text1;text2|Several texts joined into one',
    'T|Text|value|The text of a value, or nothing when it is not text',
    'DATE|Date and Time|year;month;day|A date made from its year, month and day',
    'TIME|Date and Time|hour;minute;second|A time made from its hour, minute and second',
    'NOW|Date and Time||The date and time right now',
    'TODAY|Date and Time||The date today',
    'DAY|Date and Time|date|The day of the month of a date',
    'MONTH|Date and Time|date|The month of a date, 1 to 12',
    'YEAR|Date and Time|date|The year of a date',
    'HOUR|Date and Time|time|The hour of a time',
    'MINUTE|Date and Time|time|The minute of a time',
    'SECOND|Date and Time|time|The second of a time',
    'WEEKDAY|Date and Time|date;type|The day of the week of a date (type 1: Sunday is 1)',
    'CHOOSE|Lookup and Reference|index;value1;value2|The value at a position in the list that follows',
    'VLOOKUP|Lookup and Reference|search;range;column;sorted|Looks a value up in the first column of a range and gives the cell in a column to its right',
    'HLOOKUP|Lookup and Reference|search;range;row;sorted|Looks a value up in the first row of a range and gives the cell in a row below it',
    'MATCH|Lookup and Reference|search;range;type|The position of a value in a range',
    'INDEX|Lookup and Reference|range;row;column|The cell at a row and column of a range',
    'ROW|Lookup and Reference|reference|The row number of a cell',
    'COLUMN|Lookup and Reference|reference|The column number of a cell',
    'ROWS|Lookup and Reference|range|How many rows a range has',
    'COLUMNS|Lookup and Reference|range|How many columns a range has',
    'ISNA|Information|value|True when the value is the error "not available"',
    'ISERR|Information|value|True when the value is an error other than "not available"',
    'ISERROR|Information|value|True when the value is any error',
    'ISNUMBER|Information|value|True when the value is a number',
    'ISTEXT|Information|value|True when the value is text',
    'ISBLANK|Information|value|True when the cell is empty',
    'SLN|Financial|cost;salvage;life|Straight-line depreciation for one period',
    'AVERAGEIF|Statistics|range;condition;average_range|The average of the cells that meet a condition',
    'LOOKUP|Lookup and Reference|value;search_range;result_range|The last entry not greater than the value, in a sorted range',
    'XMATCH|Lookup and Reference|value;range;match;search|The position of a value (0 exact, -1 or next smaller, 1 or next larger)',
    'N|Information|value|The number a value stands for, 0 for text',
    'NA|Information||The error "not available"',
    'TYPE|Information|value|1 number, 2 text, 4 truth value, 16 error',
    'ISEVEN|Information|number|True for an even number',
    'ISODD|Information|number|True for an odd number',
    'ISLOGICAL|Information|value|True when the value is true or false',
    'ISNONTEXT|Information|value|True when the value is not text',
    'FIXED|Text|number;decimals;no_commas|A number written with a fixed number of decimals',
    'DOLLAR|Text|number;decimals|A number written as money',
    'USDOLLAR|Text|number;decimals|A number written as dollars',
    'DBCS|Text|text|Text with its characters doubled in width, on East Asian systems; here as it is',
    'HYPERLINK|Lookup and Reference|link;shown|The text to show for a link',
    'DATEVALUE|Date and Time|text|The date a text stands for',
    'TIMEVALUE|Date and Time|text|The time of day a text stands for',
    'SLOPE|Statistics|y_values;x_values|The slope of the line that fits the points best',
    'INTERCEPT|Statistics|y_values;x_values|Where that line crosses the y axis',
    'CORREL|Statistics|range1;range2|How closely two sets of numbers go together, -1 to 1',
    'PEARSON|Statistics|range1;range2|The correlation of two sets of numbers',
    'RSQ|Statistics|y_values;x_values|The square of the correlation',
    'STEYX|Statistics|y_values;x_values|The standard error of the fitted line',
    'COVAR|Statistics|range1;range2|Covariance of a whole population',
    'COVARIANCE.P|Statistics|range1;range2|Covariance of a whole population',
    'COVARIANCE.S|Statistics|range1;range2|Covariance of a sample',
    'FORECAST|Statistics|x;y_values;x_values|The y the fitted line gives at x',
    'FORECAST.LINEAR|Statistics|x;y_values;x_values|The y the fitted line gives at x',
    'COMBIN|Math|number;chosen|How many ways to choose, order aside',
    'PERMUT|Statistics|number;chosen|How many ways to choose in order',
    'TEXTBEFORE|Text|text;delimiter;occurrence|The text before a delimiter',
    'TEXTAFTER|Text|text;delimiter;occurrence|The text after a delimiter',
    'UNICODE|Text|text|The Unicode number of the first character',
    'UNICHAR|Text|number|The character with a Unicode number',
    'SINH|Trigonometry|number|The hyperbolic sine',
    'COSH|Trigonometry|number|The hyperbolic cosine',
    'TANH|Trigonometry|number|The hyperbolic tangent',
    'ASINH|Trigonometry|number|The inverse hyperbolic sine',
    'ACOSH|Trigonometry|number|The inverse hyperbolic cosine',
    'ATANH|Trigonometry|number|The inverse hyperbolic tangent',
    'SUMX2MY2|Math|range1;range2|The sum of the differences of the squares',
    'SUMX2PY2|Math|range1;range2|The sum of the sums of the squares',
    'SUMXMY2|Math|range1;range2|The sum of the squared differences',
    'GEOMEAN|Statistics|number1;number2|The geometric mean',
    'HARMEAN|Statistics|number1;number2|The harmonic mean',
    'AVEDEV|Statistics|number1;number2|The average distance from the mean',
    'DEVSQ|Statistics|number1;number2|The squared distances from the mean added up',
    'TRIMMEAN|Statistics|range;fraction|The average without the highest and lowest',
    'AVERAGEA|Statistics|value1;value2|The average, with text counting as 0',
    'MAXA|Statistics|value1;value2|The largest, with text counting as 0',
    'MINA|Statistics|value1;value2|The smallest, with text counting as 0',
    'EFFECT|Financial|nominal_rate;periods|The effective yearly rate',
    'NOMINAL|Financial|effective_rate;periods|The nominal yearly rate',
    'CUMIPMT|Financial|rate;periods;present;first;last;at_start|The interest paid between two payments',
    'CUMPRINC|Financial|rate;periods;present;first;last;at_start|The principal paid between two payments',
    'SYD|Financial|cost;salvage;life;period|Depreciation by the sum of the years'' digits',
    'DDB|Financial|cost;salvage;life;period;factor|Declining balance depreciation',
    'MIRR|Financial|values;finance_rate;reinvest_rate|Internal rate of return with both rates given'
  );

function FuncInfoCount: Integer;
begin
  Result := Length(Table);
end;

function Split(const s: string): TFuncInfo;
var
  p: TStringList;
begin
  p := TStringList.Create;
  try
    p.Delimiter := '|';
    p.StrictDelimiter := True;
    p.DelimitedText := s;
    Result.Name := p[0];
    Result.Category := p[1];
    Result.Args := p[2];
    Result.Text := p[3];
  finally
    p.Free;
  end;
end;

function FuncInfoAt(i: Integer): TFuncInfo;
begin
  Result := Split(Table[i]);
end;

function FindFuncInfo(const name: string; out info: TFuncInfo): Boolean;
var
  i: Integer;
  n: string;
begin
  n := UpperCase(name) + '|';
  for i := 0 to High(Table) do
    if Copy(Table[i], 1, Length(n)) = n then
    begin
      info := Split(Table[i]);
      Exit(True);
    end;
  Result := False;
end;

procedure FuncCategories(list: TStrings);
var
  i: Integer;
begin
  list.Clear;
  for i := 0 to High(Cats) do list.Add(Cats[i]);
end;

procedure FuncArgNames(const info: TFuncInfo; list: TStrings);
begin
  list.Clear;
  if info.Args = '' then Exit;
  list.Delimiter := ';';
  list.StrictDelimiter := True;
  list.DelimitedText := info.Args;
end;

function FuncSyntax(const info: TFuncInfo; minArgs, maxArgs: Integer): string;
var
  names: TStringList;
  i, shown: Integer;
  s: string;
begin
  names := TStringList.Create;
  try
    FuncArgNames(info, names);
    if maxArgs > 100 then shown := names.Count else shown := maxArgs;
    s := '';
    for i := 0 to shown - 1 do
    begin
      if i > 0 then s := s + '; ';
      if i < names.Count then
        if i < minArgs then s := s + names[i] else s := s + '[' + names[i] + ']'
      else
        s := s + '[...]';
    end;
    if (maxArgs > 100) and (names.Count > 0) then s := s + '; ...';
    Result := info.Name + '(' + s + ')';
  finally
    names.Free;
  end;
end;

end.
