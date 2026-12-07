#requires -Version 5.1
<#
.SYNOPSIS
Creates the two native Excel workbooks used for the desktop formula comparison.
.EXAMPLE
./New-ExcelFormulaOracle.ps1 -OutputDirectory ./artifacts/excel-formula-oracle
#>
[CmdletBinding()]
param([Parameter(Mandatory)][string] $OutputDirectory)

$ErrorActionPreference = 'Stop'
if (Get-Process EXCEL -ErrorAction SilentlyContinue) {
    throw 'Close Excel before generating fixtures in a dedicated Excel instance.'
}

$directory = (New-Item -ItemType Directory -Force -Path $OutputDirectory).FullName
$excel = New-Object -ComObject Excel.Application
try {
    $excel.AutomationSecurity = 3
    $excel.DisplayAlerts = $false

    $categories = [ordered]@{
        Financial = @(
            '=PV(0.05,4,-100)', '=FV(0.05,4,-100)', '=PMT(0.05,4,500)', '=RATE(4,-100,350)',
            '=NPER(0.05,-100,350)', '=IPMT(0.05,2,4,500)', '=PPMT(0.05,2,4,500)',
            '=NPV(0.05,10,20,30)', '=IRR({-100,30,40,50})', '=MIRR({-100,30,40,50},0.1,0.08)',
            '=XNPV(0.1,A1:A3,B1:B3)', '=XIRR(A1:A3,B1:B3)', '=SLN(100,10,5)', '=DB(100,10,5,2)',
            '=DDB(100,10,5,2)', '=SYD(100,10,5,2)', '=EFFECT(0.06,12)', '=NOMINAL(0.06,12)',
            '=CUMIPMT(0.05,4,500,1,2,0)', '=CUMPRINC(0.05,4,500,1,2,0)',
            '=FVSCHEDULE(100,{0.09,0.11,0.1})', '=RRI(4,100,150)', '=PDURATION(0.08,100,150)'
        )
        Statistical = @(
            '=AVERAGE({2,3,5,7})', '=MEDIAN(1,2,5,9)', '=MODE.SNGL(1,2,2,3)', '=MIN({2,3,5,7})',
            '=MAX({2,3,5,7})', '=COUNT(1,"a",2)', '=COUNTA(1,"",TRUE)', '=COUNTBLANK(C1:C3)',
            '=COUNTIF(A1:A3,">1")', '=COUNTIFS(A1:A3,">0",B1:B3,">0")', '=AVERAGEIF(A1:A3,">0")',
            '=AVERAGEIFS(A1:A3,A1:A3,">0",B1:B3,">0")', '=LARGE({2,3,5,7},2)', '=SMALL({2,3,5,7},2)',
            '=STDEV.S(2,3,5,7)', '=STDEV.P(2,3,5,7)', '=VAR.S(2,3,5,7)', '=VAR.P(2,3,5,7)',
            '=PERCENTILE.INC({2,3,5,7},0.25)', '=PERCENTILE.EXC({2,3,5,7},0.25)',
            '=QUARTILE.INC({2,3,5,7},3)', '=RANK.EQ(30,A1:A3)', '=CORREL({1,3,4},{2,9,10})',
            '=COVARIANCE.P({1,3,4},{2,9,10})', '=SLOPE({2,9,10},{1,3,4})',
            '=INTERCEPT({2,9,10},{1,3,4})', '=FORECAST.LINEAR(2,{2,9,10},{1,3,4})',
            '=NORM.DIST(1,0,1,TRUE)', '=NORM.S.DIST(1,TRUE)', '=NORM.INV(0.75,0,1)',
            '=BINOM.DIST(2,4,0.5,FALSE)', '=POISSON.DIST(2,3,FALSE)', '=GEOMEAN(2,3,5)',
            '=HARMEAN(2,3,5)', '=FREQUENCY({1,2,3,4,5},{2,4})', '=STANDARDIZE(5,2,3)'
        )
        Lookup = @(
            '=LOOKUP(4,{1,3,5},{10,30,50})', '=VLOOKUP(110,A1:B3,2,FALSE)', '=HLOOKUP(2,{1,2,3;10,20,30},2,FALSE)',
            '=XLOOKUP(110,A1:A3,B1:B3,"missing")', '=XLOOKUP(5,A1:A3,B1:B3,"missing")',
            '=MATCH(110,A1:A3,0)', '=XMATCH(110,A1:A3)', '=INDEX(A1:B3,2,2)',
            '=CHOOSE(2,"ash","elm","fir")', '=ADDRESS(2,3,4)', '=OFFSET(A1,1,0)',
            '=INDIRECT("A2")', '=ROWS(A1:B3)', '=COLUMNS(A1:B3)', '=ROW(A2)', '=COLUMN(B1)',
            '=FILTER(A1:B3,A1:A3>0,"empty")', '=FILTER(A1:B3,A1:A3>1000,"empty")',
            '=SORT({3;2;1})', '=SORTBY({3;2;1},{2;3;1})', '=UNIQUE({3;2;3;1;2})',
            '=SEQUENCE(3,2,10,2)', '=TAKE({1,2;3,4;5,6},-2)', '=DROP({1,2;3,4;5,6},1,1)',
            '=VSTACK({1,2},{3,4})', '=HSTACK({1;2},{3;4})', '=TEXTSPLIT("ash,elm;fir,oak",",",";")',
            '=TRANSPOSE({1,2;3,4;5,6})', '=CHOOSECOLS({1,2,3;4,5,6},3,1)',
            '=CHOOSEROWS({1,2;3,4;5,6},3,1)', '=TOCOL({1,2;3,4})', '=TOROW({1,2;3,4})',
            '=WRAPROWS({1,2,3},2,0)', '=WRAPCOLS({1,2,3},2,0)', '=EXPAND({1,2},2,3,0)'
        )
        Text = @(
            '=CONCAT("ash","elm")', '=CONCATENATE("ash","elm")', '=TEXTJOIN("|",TRUE,"ash","","elm")',
            '=LEFT("quartz",3)', '=RIGHT("quartz",2)', '=MID("quartz",2,3)', '=LEN("quartz")',
            '=FIND("a","quartz")', '=SEARCH("A","quartz")', '=SUBSTITUTE("a-b-a","a","z",2)',
            '=REPLACE("ash",2,1,"rc")', '=LOWER("ELM")', '=UPPER("elm")', '=PROPER("red elm")',
            '=EXACT("Elm","elm")', '=TRIM("  red   elm ")', '=CLEAN("a"&CHAR(9)&"b")', '=REPT("ab",3)',
            '=CODE("A")', '=CHAR(65)', '=UNICODE("A")', '=UNICHAR(9733)', '=T("elm")',
            '=VALUE("42")', '=NUMBERVALUE("1.234,75",",",".")', '=TEXT(0.25,"0%")',
            '=TEXTBEFORE("ash/elm/oak","/",-1)', '=TEXTAFTER("ash/elm/oak","/",-1)'
        )
        Logical = @(
            '=IF(2>1,"ash","elm")', '=IFS(1>2,"ash",2>1,"elm")', '=SWITCH(2,1,"ash",2,"elm","oak")',
            '=AND(TRUE,1,2>1)', '=OR(FALSE,0,2>1)', '=XOR(FALSE,TRUE,TRUE)', '=NOT(TRUE)',
            '=TRUE()', '=FALSE()', '=IFERROR(0/0,"bad")', '=IFNA(NA(),"missing")',
            '=ISBLANK(C1)', '=ISNUMBER(A1)', '=ISTEXT("42")', '=ISLOGICAL(TRUE)', '=ISNONTEXT(42)',
            '=ISERROR(NA())', '=ISERR(NA())', '=ISNA(NA())', '=ISREF(A1)', '=ISEVEN(-4)', '=ISODD(-3)',
            '=TYPE(TRUE)', '=N("42")', '=ISFORMULA(A1)'
        )
        Math = @(
            '=SUM(A1:A3)', '=SUMIF(A1:A3,">0")', '=SUMIFS(A1:A3,A1:A3,">0",B1:B3,">0")',
            '=SUMPRODUCT({1,2,3},{4,5,6})', '=PRODUCT(2,3,4)', '=SUMSQ(2,3,4)', '=ABS(-5)',
            '=SIGN(-5)', '=INT(-2.4)', '=TRUNC(-2.456,2)', '=ROUND(-2.55,1)', '=ROUNDUP(-2.51,1)',
            '=ROUNDDOWN(-2.59,1)', '=MROUND(13,5)', '=CEILING.MATH(-7,3)', '=FLOOR.MATH(-7,3)',
            '=MOD(-7,3)', '=QUOTIENT(-7,3)', '=POWER(2,3)', '=SQRT(9)', '=EXP(1)', '=LN(5)',
            '=LOG(16,2)', '=LOG10(100)', '=PI()', '=SIN(PI()/6)', '=COS(PI()/3)', '=TAN(PI()/4)',
            '=ATAN2(2,3)', '=RADIANS(180)', '=DEGREES(PI())', '=FACT(5)', '=COMBIN(5,2)',
            '=PERMUT(5,2)', '=GCD(12,18)', '=LCM(12,18)', '=SUBTOTAL(9,A1:A3)',
            '=AGGREGATE(9,6,A1:A3)', '=MMULT({1,2;3,4},{2;1})'
        )
        Arrays = @(
            '=LET(rate,3,units,5,rate*units)', '=LAMBDA(amount,amount*2)(7)',
            '=MAP({1,2,3},LAMBDA(amount,amount*2))', '=REDUCE(0,{1,2,3},LAMBDA(total,amount,total+amount))',
            '=SCAN(0,{1,2,3},LAMBDA(total,amount,total+amount))',
            '=BYROW({1,2;3,4},LAMBDA(values,SUM(values)))', '=BYCOL({1,2;3,4},LAMBDA(values,SUM(values)))',
            '=MAKEARRAY(2,3,LAMBDA(rowNum,colNum,rowNum*colNum))',
            '=SEQUENCE(3,2)', '=SUM(D69#)', '=SEQUENCE(2,2)'
        )
        EdgeCases = @(
            '=1/0', '=NA()', '=SQRT(-1)', '=VALUE("oak")', '=INDIRECT("A0")', '=SUM(C1:C3)',
            '=C1', '=C1=""', '=C1=0', '=ISBLANK(C1)', '=LEN(C1)', '=""', '="12"+3', '=SUM("12",3)',
            '=SUM(TRUE,3)', '=TRUE+1', '="12"=12', '=IF(FALSE,1/0,42)', '=ERROR.TYPE(1/0)',
            '=COUNT(C1:C3)', '=COUNTA(C1:C3)'
        )
        Dates = @(
            '=DATE(1904,1,1)', '=DATE(2024,2,29)', '=DATE(2023,2,29)', '=DATE(2024,13,1)',
            '=DATE(1900,2,29)', '=DATE(1904,1,1)+0.5', '=YEAR(60)', '=MONTH(60)', '=DAY(60)',
            '=DAYS(DATE(2024,3,1),DATE(2024,2,28))', '=DATEDIF(DATE(2000,1,1),DATE(2024,3,1),"Y")',
            '=EDATE(DATE(2024,1,31),1)', '=EOMONTH(DATE(2024,1,31),1)', '=WEEKDAY(DATE(2024,2,29),2)',
            '=WEEKNUM(DATE(2024,1,7),2)', '=ISOWEEKNUM(DATE(2024,1,7))',
            '=NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,10),DATE(2024,1,1))',
            '=WORKDAY(DATE(2024,1,5),1)', '=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,10),7)',
            '=WORKDAY.INTL(DATE(2024,1,5),1,7)', '=TIME(12,34,56)', '=HOUR(0.75)',
            '=MINUTE(TIME(12,34,56))', '=SECOND(TIME(12,34,56))', '=YEARFRAC(DATE(2024,1,1),DATE(2024,7,1),3)'
        )
    }

    foreach ($date1904 in $false, $true) {
        $year = if ($date1904) { 1904 } else { 1900 }
        $book = $excel.Workbooks.Add(-4167)
        try {
            $book.RemovePersonalInformation = $true
            $book.Date1904 = $date1904
            $names = if ($date1904) { @('Dates') } else { $categories.Keys }
            $first = $true
            foreach ($name in $names) {
                if ($first) {
                    $sheet = $book.Worksheets.Item(1)
                    $first = $false
                } else {
                    $sheet = $book.Worksheets.Add([Type]::Missing, $book.Worksheets.Item($book.Worksheets.Count))
                }
                $sheet.Name = $name
                $sheet.Range('A1').Value2 = -100.0
                $sheet.Range('A2').Value2 = 30.0
                $sheet.Range('A3').Value2 = 110.0
                $sheet.Range('B1').Formula = '=DATE(2022,1,1)'
                $sheet.Range('B2').Formula = '=DATE(2022,7,1)'
                $sheet.Range('B3').Formula = '=DATE(2023,1,1)'
                $row = 5
                foreach ($formula in $categories[$name]) {
                    $sheet.Range("D$row").Formula2 = $formula
                    $row += 8
                }
                if ($name -eq 'Arrays') {
                    $sheet.Range('E85').Value2 = 'spill blocker'
                }
            }
            $excel.CalculateFullRebuild()
            $book.SaveAs((Join-Path $directory "FormulaOracle$year.xlsx"), 51)
        } finally {
            $book.Close($false)
        }
    }

    [pscustomobject]@{
        Version = $excel.Version
        Build = $excel.Build
        ExecutableVersion = (Get-Item (Join-Path $excel.Path 'EXCEL.EXE')).VersionInfo.FileVersion
    } | ConvertTo-Json | Set-Content -Encoding ASCII (Join-Path $directory 'ExcelVersion.json')
} finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
}
