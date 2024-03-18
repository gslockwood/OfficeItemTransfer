@echo off

xcopy /q/y "HelloWorld.xlsx" "HelloWorld TEST.xlsx"
rem xcopy /q/y "Membership.docx" "Membership TEST.docx"

rem xcopy /q/y "SingleFile.docx" "SingleFileTest.docx"
copy "SingleFile.docx" "SingleFileTest.docx"

xcopy /q/y "Word2WordDest - Ori.docx" "Word2WordDest.docx"

pause