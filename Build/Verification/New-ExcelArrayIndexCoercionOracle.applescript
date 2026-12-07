on run argv
    set outputPath to item 1 of argv
    tell application "Microsoft Excel"
        set oracle to make new workbook
        set originalName to name of oracle
        set samples to worksheet 1 of oracle
        set name of samples to "Index Coercion"
        set value of range "A1:C3" of samples to {{1, 2, 3}, {4, 5, 6}, {7, 8, 9}}
        set formula2 of range "L1" of samples to "=\"2\""
        set formula2 of range "L2" of samples to "=TRUE()"
        set value of range "L3" of samples to 1
        make new named item at workbook originalName with properties {name:"TextIndices", references:"={\"2\"}"}
        make new named item at workbook originalName with properties {name:"TextIndex", references:"=\"2\""}
        make new named item at workbook originalName with properties {name:"NumericIndices", references:"={2,1}"}
        set cases to {¬
            "SUM(CHOOSECOLS(A1:C3,L1))", "SUM(CHOOSECOLS(A1:C3,L2))", "SUM(CHOOSECOLS(A1:C3,L1:L3))", "SUM(CHOOSECOLS(A1:C3,L2:L3))", ¬
            "SUM(CHOOSECOLS(A1:C3,TextIndex))", "SUM(CHOOSECOLS(A1:C3,TextIndices))", "SUM(CHOOSECOLS(A1:C3,NumericIndices))", ¬
            "SUM(CHOOSECOLS(A1:C3,HSTACK(\"2\")))", "SUM(CHOOSECOLS(A1:C3,HSTACK(TRUE())))", "SUM(CHOOSECOLS(A1:C3,INDEX(L1:L3,1)))", "SUM(CHOOSECOLS(A1:C3,IF(TRUE(),\"2\",\"1\")))", ¬
            "SUM(CHOOSEROWS(A1:C3,TextIndices))", "SUM(CHOOSEROWS(A1:C3,HSTACK(\"2\")))", "SUM(CHOOSEROWS(A1:C3,TextIndex))", "SUM(TAKE(NA(),1/0))", "SUM(CHOOSECOLS(NA(),1/0))"}
        repeat with index from 1 to count of cases
            set formula2 of range ("E" & index) of samples to ("=" & item index of cases)
        end repeat
        calculate samples
        save workbook as workbook originalName filename outputPath file format Excel XML file format
        set savedName to do shell script ("/usr/bin/basename " & quoted form of outputPath)
        close workbook savedName saving no
        return version
    end tell
end run
