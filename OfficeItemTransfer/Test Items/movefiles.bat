@echo off
setlocal enabledelayedexpansion

set folder=old
set file1=SingleFileTest.docx
:start


rem dir %folder%
rem pause 
rem goto end

if exist %file1% (
	echo file %file1% exists
	move %file1% old
	
	if X!errorlevel!X == X1X (
		echo was Ok
		goto end  
	)
) else (
	set errorMsg="Error: \n\nFile: '!file1!' doesn't exist"
	DosMessageBox.exe !errorMsg! "Error" "Ok" "Error"	
)

echo Moving files to %folder%

if exist %folder%\ (
	if exist TEST*.docx (
		echo file exists
		move TEST*.docx old
		goto end
	
	) else (
		rem echo TEST*.docx files don't exist
		DosMessageBox.exe "Error: \n\nTEST*.docx files don't exist" "Error" "Ok" "Error"
	)
  
  goto end  
  
  
) else (
	set errorMsg="Error: \n\nFolder: '!folder!' doesn't exist"
	DosMessageBox.exe !errorMsg! "Error" "Ok" "Error"	
	rem DosMessageBox.exe "Error: \n\nFolder doesn't exist" "Error" "Ok" "Error"
	
	if X!errorlevel!X == X1X (
		echo was Ok
		goto end  
	) 
	
	if X!errorlevel!X == X2X (
		echo was Cancel
		goto end  
	) 
	
	if X!errorlevel!X == X6X (
		echo was Yes
		goto end  
	) 
	
	if X!errorlevel!X == X7X (
		echo was No
		goto end  
	) else (
		echo !errorlevel!
		echo was somethings else
	)	

)

:end
rem pause