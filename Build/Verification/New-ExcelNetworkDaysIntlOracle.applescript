-- Run with osascript and 1900 or 1904, then save the returned workbook locally in Excel as XLSX.
on run argv
    set use1904 to (item 1 of argv) is "1904"
    tell application "Microsoft Excel"
        set oracle to make new workbook
        set originalName to name of oracle
        set date 1904 of oracle to use1904
        set samples to worksheet 1 of oracle
        set name of samples to "Workdays"
        set value of range "A1" of samples to 7
        set value of range "A2" of samples to 7.9
        set value of range "A4" of samples to 8
        set formula2 of range "A5" of samples to "=NA()"
        set value of range "A6" of samples to "bad holiday"
        set value of range "A7" of samples to -1
        set value of range "A8" of samples to 2958466
        set formula2 of range "A9" of samples to "=TRUE()"
        set cases to {¬
            "1,14", "14,1", "1,1", "0,7", "58,62", "-1,1", "2958466,1", ¬
            "1.9,14.9,7", "1,14,17", "1,14,\"0010001\"", "1,14,\"1111111\"", ¬
            "1,14,\"0000000\"", "1,14,\"00000x0\"", "1,14,\"0\"", "1,14,8", ¬
            "1,14,0", "1,14,TRUE", "1,14,\"7\"", "1,14,7.8", "1,14,NA()", ¬
            "1,14,,A1:A4", "1,14,17,{7,7.9,8}", "1,14,17,A1:A5", "1,14,17,A3", ¬
            "1,14,17,NA()", "A3,14", "\"1\",\"14\"", "FALSE,14", "\"bad\",14", "NA(),14", ¬
            "1,14,1,A6", "1,14,1,A7", "1,14,1,A8", "1,14,1,A9", "1,14,1,FALSE", ¬
            "1,14,\"1111111\",NA()", "-0.2,1", "60,60", "1,14,A10", "0,7,17,A10"}
        repeat with index from 1 to count of cases
            set formula2 of range ("C" & index) of samples to ("=NETWORKDAYS.INTL(" & item index of cases & ")")
        end repeat
        calculate samples
        return {version, originalName}
    end tell
end run
