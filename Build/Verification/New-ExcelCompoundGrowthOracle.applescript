on run argv
    set outputPath to item 1 of argv
    tell application "Microsoft Excel"
        set oracle to make new workbook
        set originalName to name of oracle
        set samples to worksheet 1 of oracle
        set name of samples to "CompoundGrowth"
        set value of range "A1" of samples to 0.1
        set value of range "A3" of samples to 0.2
        set value of range "A4" of samples to "bad"
        set formula2 of range "A5" of samples to "=TRUE()"
        set formula2 of range "A6" of samples to "=1/0"
        set formula2 of range "A8" of samples to "=\"0.25\""
        set formula2 of range "A9" of samples to "=\"2\""
        set cases to {¬
            "EFFECT(0.0525,4)", "EFFECT(0.0525,4.9)", "EFFECT(0.05,1)", "EFFECT(0,4)", ¬
            "EFFECT(-0.01,4)", "EFFECT(0.05,0.9)", "EFFECT(\"0.05\",\"12\")", "EFFECT(0.05,TRUE())", ¬
            "EFFECT(A4,4)", "EFFECT(A6,4)", "EFFECT(A7,4)", "EFFECT(1E-15,12)", ¬
            "EFFECT(1E300,4)", "NOMINAL(0.053543,4)", "NOMINAL(0.053543,4.9)", "NOMINAL(0.05,1)", ¬
            "NOMINAL(0,4)", "NOMINAL(-0.01,4)", "NOMINAL(0.05,0.9)", "NOMINAL(\"0.05\",\"12\")", ¬
            "NOMINAL(A6,4)", "NOMINAL(A7,4)", "NOMINAL(1E-15,12)", "RRI(96,10000,11000)", ¬
            "RRI(2.5,1000,1100)", "RRI(2,1000,900)", "RRI(2,1000,1000)", "RRI(2,1000,0)", ¬
            "RRI(2,0,1000)", "RRI(2,-1000,-1100)", "RRI(2,-1000,1100)", "RRI(2,1000,-1100)", ¬
            "RRI(0,1000,1100)", "RRI(-2,1000,1100)", "RRI(\"2\",\"100\",\"121\")", "RRI(A7,100,121)", ¬
            "RRI(A6,100,121)", "RRI(10,1.23456789012345,1.23456789012346)", "PDURATION(0.025,2000,2200)", "PDURATION(0.025/12,1000,1200)", ¬
            "PDURATION(0.025,2200,2000)", "PDURATION(0.025,1000,1000)", "PDURATION(0,1000,1200)", "PDURATION(-0.01,1000,1200)", ¬
            "PDURATION(0.03,0,1200)", "PDURATION(0.03,1000,0)", "PDURATION(0.03,-1000,-1200)", "PDURATION(\"0.025\",\"2000\",\"2200\")", ¬
            "PDURATION(A7,1000,1200)", "PDURATION(A6,1000,1200)", "PDURATION(1E-15,1,1.00001)", "FVSCHEDULE(1,{0.09,0.11,0.1})", ¬
            "FVSCHEDULE(100,A1:A3)", "FVSCHEDULE(100,A1:A4)", "FVSCHEDULE(100,A5)", "FVSCHEDULE(100,A6)", ¬
            "FVSCHEDULE(100,A7)", "FVSCHEDULE(100,A8)", "FVSCHEDULE(100,{0.1,\"0.2\"})", "FVSCHEDULE(100,{0.1,TRUE})", ¬
            "FVSCHEDULE(100,0.1)", "FVSCHEDULE(-100,{0.1,0.2})", "FVSCHEDULE(\"100\",{0.1,0.2})", "FVSCHEDULE(1,{0.1,-1.2})", ¬
            "FVSCHEDULE(1,{0.1,-1,0.2})", "FVSCHEDULE(A7,A1:A3)", "FVSCHEDULE(1E300,{1E50})", ¬
            "FVSCHEDULE(-1E300,{1E50})", "FVSCHEDULE(1E300,{1E50,-1})", "FVSCHEDULE(0,{1E300,1E300})", "FVSCHEDULE(1,{1E300,1E300})", "FVSCHEDULE(100,\"0.1\")", "FVSCHEDULE(100,{0.1;\"0.1\"})", "FVSCHEDULE(100,A5:A6)", "FVSCHEDULE(A6,A5)", "PDURATION(TRUE(),1,2)", "PDURATION(0.1,TRUE(),2)", "EFFECT(0.1,\"2\")", "NOMINAL(TRUE(),2)", "RRI(TRUE(),100,121)", "RRI(2,-1000,0)", "RRI(2,1E-200,1E200)", "PDURATION(1E-16,1,1.1)", ¬
            "PDURATION(\"0.1\",1,2)", "PDURATION(0.1,\"1\",2)", "PDURATION(0.1,1,\"2\")", "EFFECT(\"0.1\",2)", "NOMINAL(0.1,\"2\")", "NOMINAL(\"0.1\",2)", "FVSCHEDULE(TRUE(),{0.1,0.2})", "PDURATION(1E-16,1,1)", "EFFECT(0.1,A8)", ¬
            "EFFECT(0.1,A9)", "EFFECT(0.1,\"2\"&\"\")", "NOMINAL(0.1,A9)", "PDURATION(0.1,A9,4)", "RRI(A9,100,121)", "RRI(2,A9,4)", "FVSCHEDULE(A9,{0.1})", ¬
            "FVSCHEDULE(100,SEQUENCE(1,1,1/0))", "IFERROR(FVSCHEDULE(100,SEQUENCE(1,1,1/0)),42)", "FVSCHEDULE(100,SEQUENCE(2,1,0.1,0.1))", "FVSCHEDULE(1E-200,{1E200,1E200})", "1+FVSCHEDULE(1E300,{1E50})", "FVSCHEDULE(100,)", "FVSCHEDULE(,{0.1})", "EFFECT(,4)", "NOMINAL(0.1,)", "RRI(2,100,)", "PDURATION(0.1,,120)", "EFFECT(0.05,\"2,5\")"}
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
