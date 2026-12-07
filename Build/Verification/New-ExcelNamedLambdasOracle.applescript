on run argv
    set inputPath to item 1 of argv
    set outputPath to item 2 of argv
    tell application "Microsoft Excel"
        set oracle to open workbook workbook file name inputPath add to mru false
        set originalName to name of oracle
        set samples to worksheet 1 of oracle
        set formula2 of range "Q1" of samples to "=IncrementNative(2)"
        set formula2 of range "Q2" of samples to "=IncrementNative()"
        set formula2 of range "Q3" of samples to "=FactorialNative(6)"
        set formula2 of range "Q4" of samples to "=LET(v,10,IncrementNative(v))"
        set formula2 of range "Q5" of samples to "=MAP({1,2,3},IncrementNative)"
        set formula2 of range "Q6" of samples to "=LET(offsetValue,10,MAP({1,2,3},LAMBDA(v,v+offsetValue)))"
        calculate samples
        save workbook as workbook originalName filename outputPath file format Excel XML file format
        set savedName to do shell script ("/usr/bin/basename " & quoted form of outputPath)
        close workbook savedName saving no
        return version
    end tell
end run
