## MF_TelonFunctions

'#####################################################################
' Keyword Library
'
' Created 14-03-2016 by Prachi Malviya
'
' Functions Included
' - Function MF_OpenBrowser


'Changes:
'#####################################################################
Option Explicit

'#####################################################################
' Declarations
'#####################################################################
 Public Get_Action_Obj
 Public sQuery
 Public GetTextFlag
 Public inputpassword
 Public sParam
'' Public ErrMsg
'#####################################################################
' Constants
'#####################################################################


'#####################################################################
'Function:		    MF_OpenBrowser
'Date:				14-03-2016
'Author:			Prachi Malviya
'
'Purpose:           Open Browser
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################
Function MF_OpenBrowser(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim strVariable
Dim objKey
Dim strScreenshot
Dim arrVariables
Dim strBrowser
Dim strApp
Dim WshShell


MF_OpenBrowser = False
strScreenshot = arrTestScriptArray(strRow,7)
URL = "http://hod.nl.eu.abnamro.com/hod/3270d.html"
Username = Environment("MF_USER")
Password = Environment("MF_PASSWORD")
logoncmd = Environment("MF_LogonCommand")
'Get the variables from the array.
	SystemUtil.Run "iexplore.exe",URL,"","","3"

	 Browser("Browser_Mainframes").Sync
	 Wait(5)
	 If left(Environment("LocalHostName"),3) = "NLL" Then
	 	If Browser("Browser_Mainframes").InsightObject("InsightObject_MainframesIconLocal").Exist Then
			Browser("Browser_Mainframes").InsightObject("InsightObject_MainframesIconLocal").DblClick
	 	End If
	 ElseIf left(Environment("LocalHostName"),3) = "NLV" Then
	 	If Browser("Browser_Mainframes").InsightObject("InsightObject_MainframesIcon").Exist Then
			Browser("Browser_Mainframes").InsightObject("InsightObject_MainframesIcon").DblClick
	 	End If
	 End If
	
	 Wait(7)
'	 TeWindow("TeWindow").TeScreen("TeScreen_Login").TeField("TsField_Login").Set logoncmd
'	 Set WshShell  = CreateObject ("WScript.Shell")
'	 WshShell.SendKeys("{ENTER}")
'	 'TeWindow("short name:=A").TeScreen("Class Name:=TeScreen").TeField("start row:=8","start column:=15").Set "C20635"
'	 InputUserid = InputBox("Please enter your UserId") 
'	 TeWindow("TeWindow").TeScreen("TeScreen_Login").TeField("TeField_User_ID").Set Username
' 	 Set WshShell  = CreateObject ("WScript.Shell")
'	 WshShell.SendKeys("{TAB}")
'	 Wait(1)
'	 TeWindow("TeWindow").TeScreen("TeScreen_Login").TeField("TeField_Password").Set Password
'	 Set WshShell  = CreateObject ("WScript.Shell")
'	 WshShell.SendKeys("{ENTER}")
	 Wait(1)
	 If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micError,"MF_OpenBrowser" ,"Error in opening the application.Please enter correct URL. UFT error :- "&Err.Description)
	Else
			Call AR_AddExecuteLinetoReport(micPass,"MF_OpenBrowser" ,"The browser with URL '" & URL & "' has been launched" )
	End If
			
'Take screenshot if required
		  	If  strScreenshot <> "" Then
				Call GEN_CreateScreenShot(micDone,"MF_OpenBrowser")	
			End If
		  
	
End Function 
'#############################################################################
'Function:		    MF_SetText
'Date:				14-03-2016
'Author:			Prachi Malviya
'
'Purpose:           Sets Text in  Mainframe screen based on rows and columns
'Parameters:	    TestScript Array, TestScript Row number
'#############################################################################
Function MF_SetText(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim strVariable
Dim objKey
Dim strScreenshot
Dim SplitArr


MF_SetText = False
'Get the variables from the array.
strVariable = Data(arrTestScriptArray(strRow,4))
strScreenshot = arrTestScriptArray(strRow,7)

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)
	 
		'Set objControl = Eval(objControl)
		
		If Err.Number <> 0 Then
		MF_SetText = False
	    Else
		'Perform the required operation on the object.
		SplitArr = Split(objControl,",")
		 TeWindow("TeWindow").TeScreen("TeScreen_Login").SetText SplitArr(0),SplitArr(1),strVariable
		''objControl.Select strVariable
		
	      If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micError,"MF_SetText","Item: " & strVariable & " was not set in the text field" & objKey )
		  Else
			Call AR_AddExecuteLinetoReport(micPass,"MF_SetText","Item: " & strVariable & " was set in the text field " & objKey )
		  End If
'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"MF_SetText")	
			End If
		Set objControl = Nothing
	    End If
End Function

 
'#############################################################################
'Function:		    MF_SendKeys
'Date:				14-03-2016
'Author:			Prachi Malviya
'
'Purpose:           Sets Text in  Mainframe screen based on rows and columns
'Parameters:	    TestScript Array, TestScript Row number
'#############################################################################
Function MF_SendKeys(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim strVariable
Dim objKey
Dim strScreenshot
Dim WshShell


MF_SendKeys = False
'Get the variables from the array.
'strVariable = Data(arrTestScriptArray(strRow,4))
'strScreenshot = arrTestScriptArray(strRow,7)

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)

	 'objControl = GetObjectvalue(objKey)
		
		'Set objControl = Eval(objControl)
		
		If Err.Number <> 0 Then
			MF_SendKeys = False
	    Else
		'Perform the required operation on the object.
		If instr(1,UCase(objKey),"|")>0 Then
			keyarr = split(UCase(objKey),"|")
			
			Select Case keyarr(0)
				Case "ENTER"
					For IteratorSendkeys = 1 To keyarr(1)
						Set WshShell  = CreateObject ("WScript.Shell")
						TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 			WshShell.SendKeys("{ENTER}")
			 			'Wait(1)
			 		Next
			 		
				Case "TAB"
					For IteratorSendkeys = 1 To keyarr(1)					
						Set WshShell  = CreateObject ("WScript.Shell")
						TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 			WshShell.SendKeys("{TAB}")
					Next
					
				Case "WAIT"
			 		For IteratorSendkeys = 1 To keyarr(1)
			 			'TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
				 		Wait(1)
					Next
				
				Case "F1"
			 		For IteratorSendkeys = 1 To keyarr(1)
			 			Set WshShell  = CreateObject ("WScript.Shell")
			 			TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 			WshShell.SendKeys("{F1}")
			 		Next
			 		
			 	Case "F2"
			 		For IteratorSendkeys = 1 To keyarr(1)
			 			Set WshShell  = CreateObject ("WScript.Shell")
			 			TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 			WshShell.SendKeys("{F2}")
			 		Next
			 	
			 	Case "F3"
			 		For IteratorSendkeys = 1 To keyarr(1)
				 		Set WshShell  = CreateObject ("WScript.Shell")
				 		TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
				 		WshShell.SendKeys("{F3}")
					Next
					
				Case "F4"
					For IteratorSendkeys = 1 To keyarr(1)
				 		Set WshShell  = CreateObject ("WScript.Shell")
				 		TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
				 		WshShell.SendKeys("{F4}")
					Next
					
				Case "F5"
					For IteratorSendkeys = 1 To keyarr(1)
				 		Set WshShell  = CreateObject ("WScript.Shell")
				 		TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
				 		WshShell.SendKeys("{F5}")
					Next
				
				Case "F6"
			 		For IteratorSendkeys = 1 To keyarr(1)
				 		Set WshShell  = CreateObject ("WScript.Shell")
				 		TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
				 		WshShell.SendKeys("{F6}")
					Next
				
				Case "F7"						
				 	For IteratorSendkeys = 1 To keyarr(1)
					 	Set WshShell  = CreateObject ("WScript.Shell")
					 	TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
					 	WshShell.SendKeys("{F7}")
					Next
					
				Case "F8"				
				 	For IteratorSendkeys = 1 To keyarr(1)
					 	Set WshShell  = CreateObject ("WScript.Shell")
					 	TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
					 	WshShell.SendKeys("{F8}")
					Next
				
				Case "F9"
					For IteratorSendkeys = 1 To keyarr(1)
						Set WshShell  = CreateObject ("WScript.Shell")
						TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
					 	WshShell.SendKeys("{F9}")
					Next
				
				Case "F10"
				 	For IteratorSendkeys = 1 To keyarr(1)				 	
						Set WshShell  = CreateObject ("WScript.Shell")
						TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
					 	WshShell.SendKeys("{F10}")
					Next
					
				Case "F11"
				 	For IteratorSendkeys = 1 To keyarr(1)				 	
						Set WshShell  = CreateObject ("WScript.Shell")
						TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
					 	WshShell.SendKeys("{F4}")
					Next
				
				Case "F12"
				 	For IteratorSendkeys = 1 To keyarr(1)				 	
						Set WshShell  = CreateObject ("WScript.Shell")
						TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
					 	WshShell.SendKeys("{F12}")
					Next
					
				Case "F13"
					For IteratorSendkeys = 1 To keyarr(1)				 	
						Set WshShell  = CreateObject ("WScript.Shell")
						TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
					 	WshShell.SendKeys("+{F1}")
				 	Next
			 	
			 	Case "F14"
				 	For IteratorSendkeys = 1 To keyarr(1)				 	
						Set WshShell  = CreateObject ("WScript.Shell")
						TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
					 	WshShell.SendKeys("+{F2}")
				 	Next
				 	
			 	Case "F15"
				 	For IteratorSendkeys = 1 To keyarr(1)				 	
						Set WshShell  = CreateObject ("WScript.Shell")
						TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
					 	WshShell.SendKeys("+{F3}")
				 	Next
				 	
			 	Case "F16"
				 	For IteratorSendkeys = 1 To keyarr(1)				 	
						Set WshShell  = CreateObject ("WScript.Shell")
						TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
					 	WshShell.SendKeys("+{F4}")
				 	Next
			 	
			 	Case "F17"
				 	For IteratorSendkeys = 1 To keyarr(1)				 	
						Set WshShell  = CreateObject ("WScript.Shell")
						TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
					 	WshShell.SendKeys("+{F5}")
				 	Next
			 	
			 	Case "F18"
				 	For IteratorSendkeys = 1 To keyarr(1)				 	
						Set WshShell  = CreateObject ("WScript.Shell")
						TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
					 	WshShell.SendKeys("+{F6}")
				 	Next
			 	
			 	Case "F19"
				 	For IteratorSendkeys = 1 To keyarr(1)				 	
						Set WshShell  = CreateObject ("WScript.Shell")
						TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
					 	WshShell.SendKeys("+{F7}")
				 	Next
			 	
			 	Case "F20"
				 	For IteratorSendkeys = 1 To keyarr(1)				 	
						Set WshShell  = CreateObject ("WScript.Shell")
						TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
					 	WshShell.SendKeys("+{F8}")
				 	Next
				 	
			 	Case "F21"
				 	For IteratorSendkeys = 1 To keyarr(1)
						Set WshShell  = CreateObject ("WScript.Shell")
						TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
					 	WshShell.SendKeys("+{F9}")
				 	Next
			 	
			 	Case "F22"
				 	For IteratorSendkeys = 1 To keyarr(1)				 	
						Set WshShell  = CreateObject ("WScript.Shell")
					 	WshShell.SendKeys("+{F10}")
				 	Next
			 	
			 	Case "F23"
				 	For IteratorSendkeys = 1 To keyarr(1)					 	
						Set WshShell  = CreateObject ("WScript.Shell")
						TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
					 	WshShell.SendKeys("+{F11}")
				 	Next
				 	
			 	Case "F24"
				 	For IteratorSendkeys = 1 To keyarr(1)				 	
						Set WshShell  = CreateObject ("WScript.Shell")
						TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
					 	WshShell.SendKeys("+{F12}")
				 	Next
		 	
			End Select 
		Else
			Select Case UCase(objKey)
				Case "ENTER"
					Set WshShell  = CreateObject ("WScript.Shell")
					TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 		WshShell.SendKeys("{ENTER}")
			 		'Wait(1)
			 	Case "TAB"
					Set WshShell  = CreateObject ("WScript.Shell")
					TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 		WshShell.SendKeys("{TAB}")
			 	Case "WAIT"	
			 		Wait(1)
			 	Case "F1"
					Set WshShell  = CreateObject ("WScript.Shell")
					TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 		WshShell.SendKeys("{F1}")
			 	Case "F2"
					Set WshShell  = CreateObject ("WScript.Shell")
					TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 		WshShell.SendKeys("{F2}")
			 	Case "F3"
					Set WshShell  = CreateObject ("WScript.Shell")
					TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 		WshShell.SendKeys("{F3}")
			 	Case "F4"
					Set WshShell  = CreateObject ("WScript.Shell")
					TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 		WshShell.SendKeys("{F4}")
			 	Case "F5"
					Set WshShell  = CreateObject ("WScript.Shell")
					TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 		WshShell.SendKeys("{F5}")
			 	Case "F6"
					Set WshShell  = CreateObject ("WScript.Shell")
					TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 		WshShell.SendKeys("{F6}")
			 	Case "F7"
					Set WshShell  = CreateObject ("WScript.Shell")
					TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 		WshShell.SendKeys("{F7}")
			 	Case "F8"
					Set WshShell  = CreateObject ("WScript.Shell")
					TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 		WshShell.SendKeys("{F8}")
			 	Case "F9"
					Set WshShell  = CreateObject ("WScript.Shell")
					TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 		WshShell.SendKeys("{F9}")
			 	Case "F10"
					Set WshShell  = CreateObject ("WScript.Shell")
					TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 		WshShell.SendKeys("{F10}")
			 	Case "F11"
					Set WshShell  = CreateObject ("WScript.Shell")
					TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 		WshShell.SendKeys("{F11}")
			 	Case "F12"
					Set WshShell  = CreateObject ("WScript.Shell")
					TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 		WshShell.SendKeys("{F12}")
			 	Case "F13"
					Set WshShell  = CreateObject ("WScript.Shell")
					TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 		WshShell.SendKeys("+{F1}")
			 	Case "F14"
					Set WshShell  = CreateObject ("WScript.Shell")
					TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 		WshShell.SendKeys("+{F2}")
			 	Case "F15"
			 		'wait(2)
			 		Set WshShell  = CreateObject ("WScript.Shell")
			 		TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 		WshShell.SendKeys("+{F3}")
			 	Case "F16"
					Set WshShell  = CreateObject ("WScript.Shell")
					TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 		WshShell.SendKeys("+{F4}")
			 	Case "F17"
					Set WshShell  = CreateObject ("WScript.Shell")
					TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 		WshShell.SendKeys("+{F5}")
			 	Case "F18"
					Set WshShell  = CreateObject ("WScript.Shell")
					TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 		WshShell.SendKeys("+{F6}")
			 	Case "F19"
					Set WshShell  = CreateObject ("WScript.Shell")
					TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 		WshShell.SendKeys("+{F7}")
			 	Case "F20"
					Set WshShell  = CreateObject ("WScript.Shell")
					TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 		WshShell.SendKeys("+{F8}")
			 	Case "F21"
					Set WshShell  = CreateObject ("WScript.Shell")
					TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 		WshShell.SendKeys("+{F9}")
			 	Case "F22"
					Set WshShell  = CreateObject ("WScript.Shell")
					TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 		WshShell.SendKeys("+{F10}")
			 	Case "F23"
					Set WshShell  = CreateObject ("WScript.Shell")
					TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 		WshShell.SendKeys("+{F11}")
			 	Case "F24"
			 		'wait(2)
			 		Set WshShell  = CreateObject ("WScript.Shell")
			 		TeWindow("TeWindow").TeScreen("TeScreen_Login").CaptureBitmap "C:\LogFiles\temp.png",True
			 		WshShell.SendKeys("+{F12}")
			End Select 
	End If
	      If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micError,"MF_SendKeys","Item: " & strVariable & " was not set in the text field" & objKey )
		  Else
			Call AR_AddExecuteLinetoReport(micPass,"MF_SendKeys","Item: " & strVariable & " was set in the text field " & objKey )
		  End If
'Take screenshot if required
		  	If  strScreenshot <> "" Then
					Call GEN_CreateScreenShot(micDone,"MF_SendKeys")	
			End If
		Set WshShell = Nothing
	    End If
End Function	 

'#############################################################################
'Function:		    MF_SetText
'Date:				14-03-2016
'Author:			Prachi Malviya
'
'Purpose:           Get text from mainframe screen 
'Parameters:	    TestScript Array, TestScript Row number
'#############################################################################
Function MF_GetText(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim strVariable
Dim objKey
Dim strScreenshot
Dim SplitArr
Dim getVariable
Dim Get_Action_Obj
Dim GetText
Dim ObjArr


MF_GetText = False
'Get the variables from the array.
strVariable = arrTestScriptArray(strRow,4)
strScreenshot = arrTestScriptArray(strRow,7)

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)
		'Set objControl = Eval(objControl)
		
		If Err.Number <> 0 Then
		MF_GetText = False
	    Else
'		Perform the required operation on the object.
		Get_Action_Name = "ActionGetText"
		Get_Action_Path = Environment("ProjectPath") & "ATAF Driver\ATAF_Driver"
		Environment("Get_Action_Obj") = objControl
		GetTextFlag = True
		
		loadandrunaction Get_Action_Path,Get_Action_Name
		
'		sQuery = "UPDATE [Flows$] SET [Execution Status]=" & "'" & Flowstatus & "'" & "," & "[Execution Start Timestamp]=" & "'" & Flow_Start_TS & "'" & "," & "[Execution End Timestamp]="_
'            & "'" & Flow_End_TS & "'" & " where [Flow ID]=" & "'" & Flow_ID & "'" 
		
'		sQuery = "Update [" & Environment("Module_Name") & "$] Set ["& strVariable & "] = '" & Environment("Get_Text") & "'"
''		where [Scenario_Name]='" & Environment.Value("TEST_SCENARIO_NAME") & "' AND [Component_Name]='"& Component &"'"   
		
	      If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micError,"MF_SetText","Item: " & strVariable & " was not set in the text field" & objKey )
		  Else
			Call AR_AddExecuteLinetoReport(micPass,"MF_SetText","Item: " & strVariable & " was set in the text field " & objKey )
		  End If
'Take screenshot if required
		  	If  strScreenshot <> "" Then
					Call GEN_CreateScreenShot(micDone,"MF_SetText")	
			End If
		Set objControl = Nothing
	    End If
End Function


'#############################################################################
'Function:		    MF_SetText
'Date:				14-03-2016
'Author:			Prachi Malviya
'
'Purpose:           Get text from mainframe screen 
'Parameters:	    TestScript Array, TestScript Row number
'#############################################################################
Function MF_UpdateExcel(arrTestScriptArray, strRow)
Dim objControl
Dim strVariable
Dim objKey
Dim strScreenshot
Dim SplitArr
Dim getVariable
Dim Get_Action_Obj
Dim GetText

'MF_GetText = False

strVariable = arrTestScriptArray(strRow,4)
SplitArr = split(strVariable,".")

If strVariable <> "" Then
			
			GetText = cstr(Environment("Get_Text"))
			
			sQuery = "Update [" & TEST_DATA_FILE & "$] Set [" & SplitArr(1) & "] = '" & GetText & "' where [TEST_SCENARIO_NAME]='" & Environment.Value("TEST_SCENARIO_NAME") & "' AND [Component_Name]='"& SplitArr(0) &"'"   
			
	    	Call Update_XL(Environment("TestDataFileName"),sQuery)			
	
		End If
End Function



'#############################################################################
'Function:		    MF_UserName
'Date:				02-05-2016
'Author:			Prachi Malviya
'
'Purpose:           Set user name in  Mainframe screen based on rows and columns
'Parameters:	    TestScript Array, TestScript Row number
'#############################################################################
Function MF_UserName(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim strVariable
Dim objKey
Dim strScreenshot
Dim SplitArr
Dim EnvUserFlag
EnvUserFlag = True


MF_UserName = False
'Get the variables from the array.
strVariable = Data(arrTestScriptArray(strRow,4))
strScreenshot = arrTestScriptArray(strRow,7)

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)
	 
		'Set objControl = Eval(objControl)
		
'		If Err.Number <> 0 Then
'		MF_UserName = False
'	    Else
		'Perform the required operation on the object.
		SplitArr = Split(objControl,",")
		If Environment.Value("MF_UserName") = "" Then
			Environment.Value("MF_UserName") = InputBox("Please enter your UserId")
			EnvUserFlag = False
		End If
		If EnvUserFlag = True Then
			TeWindow("TeWindow").TeScreen("TeScreen_Login").SetText SplitArr(0),SplitArr(1),Environment.Value("MF_UserName")
		End If		
		 
		''objControl.Select strVariable
		
	      If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micError,"MF_UserName","Item: " & strVariable & " was not set in the text field" & objKey )
		  Else
			Call AR_AddExecuteLinetoReport(micPass,"MF_UserName","Item: " & strVariable & " was set in the text field " & objKey )
		  End If
'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"MF_UserName")	
			End If
		Set objControl = Nothing
'	    End If
End Function

'#############################################################################
'Function:		    MF_Password
'Date:				02-05-2016
'Author:			Prachi Malviya
'
'Purpose:           Set Password in  Mainframe screen based on rows and columns
'Parameters:	    TestScript Array, TestScript Row number
'#############################################################################
Function MF_Password(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim strVariable
Dim objKey
Dim strScreenshot
Dim SplitArr
Dim EnvPassFlag
EnvPassFlag = True


MF_Password = False
'Get the variables from the array.
strVariable = Data(arrTestScriptArray(strRow,4))
strScreenshot = arrTestScriptArray(strRow,7)

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)
	 
		'Set objControl = Eval(objControl)
		
'		If Err.Number <> 0 Then
'		MF_Password = False
'	    Else
'		'Perform the required operation on the object.
		SplitArr = Split(objControl,",")
		
		
		If Environment.Value("MF_Password") = "" Then
			Window("title:=HP Unified Functional Testing.*").Activate
			pwd = EncryptedPassword
			EnvPassFlag = False
			Environment.Value("MF_Password")=inputpassword 
		End If
		
		If EnvPassFlag = True Then
			TeWindow("TeWindow").TeScreen("TeScreen_Login").SetText SplitArr(0),SplitArr(1),Environment.Value("MF_Password")
		End If
	
		''objControl.Select strVariable
		
	      If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micError,"MF_Password","Item: " & strVariable & " was not set in the text field" & objKey )
		  Else
			Call AR_AddExecuteLinetoReport(micPass,"MF_Password","Item: " & strVariable & " was set in the text field " & objKey )
		  End If
'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"MF_Password")	
			End If
		Set objControl = Nothing
'	    End If
End Function


'#############################################################################
'Function:		    EncryptedPassword
'Date:				02-05-2016
'Author:			Prachi Malviya
'
'Purpose:           Encrypts the password in input box
'Parameters:	    
'#############################################################################
Public Function EncryptedPassword()
    Dim dialogForm, dialogTextBox, dialogAcceptButton, dialogStartPosition, dialogBorderStyle, ResultEnum
    
    Set dialogForm = DotNetFactory.CreateInstance("System.Windows.Forms.Form", "System.Windows.Forms")
    Set dialogTextBox = DotNetFactory.CreateInstance("System.Windows.Forms.TextBox", "System.Windows.Forms")
    Set dialogAcceptButton = DotNetFactory.CreateInstance("System.Windows.Forms.Button", "System.Windows.Forms")
    Set dialogStartPosition = DotNetFactory.CreateInstance("System.Windows.Forms.FormStartPosition", "System.Windows.Forms")
    Set dialogBorderStyle = DotNetFactory.CreateInstance("System.Windows.Forms.FormBorderStyle", "System.Windows.Forms")
    Set ResultEnum = DotNetFactory.CreateInstance("System.Windows.Forms.DialogResult", "System.Windows.Forms")
    
    dialogForm.Text = "Enter Password"   
    dialogForm.Width = 250
    dialogForm.Height = 100
    dialogForm.MinimizeBox = False
    dialogForm.MaximizeBox = False
    dialogForm.StartPosition = dialogStartPosition.CenterScreen
    dialogForm.FormBorderStyle = dialogBorderStyle.FixedDialog
    
    dialogTextBox.UseSystemPasswordChar = True
    dialogTextBox.Width = 220
    dialogTextBox.Top = 15
    dialogTextBox.Left = 15
    
    dialogAcceptButton.Text = "OK"
    dialogAcceptButton.Top = 45
    dialogAcceptButton.Left = 90
    
    dialogForm.AcceptButton = dialogAcceptButton
    dialogForm.AcceptButton.DialogResult = ResultEnum.OK
    dialogForm.Controls.Add dialogTextBox
    dialogForm.Controls.Add dialogAcceptButton
    
    Do
       'Window("title:=HP Unified Functional Testing.*").Minimize
       dialogForm.ShowDialog(GetQtpNativeWindow)
       'dialogForm.Activate
        dialogForm.Text = "Enter Password - CANNOT BE BLANK"   
    Loop While dialogTextBox.Text = ""
        
    EncryptedPassword = Crypt.Encrypt(dialogTextBox.Text)
    inputpassword = dialogTextBox.Text
    
    dialogAcceptButton.Dispose
    dialogTextBox.Dispose
    dialogForm.Dispose
    
    Set dialogBorderStyle = Nothing
    Set dialogStartPosition = Nothing
    
    Set dialogAcceptButton = Nothing
    Set dialogTextBox = Nothing
    Set dialogForm = Nothing
End Function


'#####################################################################
'Function:		    MF_CloseBrowser
'Date:				14-03-2016
'Author:			Prachi Malviya
'
'Purpose:           Closes Browser
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################
Function MF_CloseBrowser(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim strVariable
Dim objKey
Dim strScreenshot
Dim arrVariables
Dim strBrowser
Dim strApp
Dim WshShell


MF_CloseBrowser = False
'strScreenshot = arrTestScriptArray(strRow,7)
'URL = Environment("MF_URL")
'Username = Environment("MF_USER")
'Password = Environment("MF_PASSWORD")
'logoncmd = Environment("MF_LogonCommand")
'Get the variables from the array.
	'Close the IE browser except the ALM browser
	'Create Description Object with Browser class  
		Set oBrDes=Description.Create  
		oBrDes.Add "micclass","Browser"  
  
		'Get Browser Objects from Desktop  
		Set oBrObjList=Desktop.ChildObjects(oBrDes)  
  
		'Use For Loop to close each browser  
		'Use Count-1 because Object Indexing starts from "0"  
			For objIndex=0 to oBrObjList.count-1  
				'Close the Browser  
				oBrObjList(objIndex).close  
			Next  
			
			'Release Variables  
			Set oBrObjList=Nothing  
			Set oBrDes=Nothing  
    

'	 Browser("Browser_Mainframes").Sync
'	 Wait(5)
'	 If Browser("Browser_Mainframes").InsightObject("InsightObject_MainframesIcon").Exist Then
'		Browser("Browser_Mainframes").InsightObject("InsightObject_MainframesIcon").DblClick
'	 End If
'	 Wait(4)
'	 TeWindow("TeWindow").TeScreen("TeScreen_Login").TeField("TsField_Login").Set logoncmd
'	 Set WshShell  = CreateObject ("WScript.Shell")
'	 WshShell.SendKeys("{ENTER}")
'	 'TeWindow("short name:=A").TeScreen("Class Name:=TeScreen").TeField("start row:=8","start column:=15").Set "C20635"
'	 InputUserid = InputBox("Please enter your UserId") 
'	 TeWindow("TeWindow").TeScreen("TeScreen_Login").TeField("TeField_User_ID").Set Username
' 	 Set WshShell  = CreateObject ("WScript.Shell")
'	 WshShell.SendKeys("{TAB}")
'	 Wait(1)
'	 TeWindow("TeWindow").TeScreen("TeScreen_Login").TeField("TeField_Password").Set Password
'	 Set WshShell  = CreateObject ("WScript.Shell")
'	 WshShell.SendKeys("{ENTER}")
'	 Wait(1)
'	 If Err.Number <> 0 Then
'			Call AR_AddExecuteLinetoReport(micError,"MF_OpenBrowser" ,"Error in opening the application.Please enter correct URL. UFT error :- "&Err.Description)
'	Else
'			Call AR_AddExecuteLinetoReport(micPass,"MF_OpenBrowser" ,"The browser with URL '" & URL & "' has been launched" )
'	End If
			
'Take screenshot if required
'		  	If  strScreenshot <> "" Then
'				Call GEN_CreateScreenShot(micDone,"MF_OpenBrowser")	
'			End If
		  
	
End Function 



'#####################################################################
'Function:		    MF_Validate
'Date:				14-03-2016
'Author:			Prachi Malviya
'
'Purpose:           Validates the text
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################
Function MF_Validate(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim strValProperty
Dim strVariable
Dim strActualValue
Dim objKey
Dim strScreenshot
Dim arrVariable
Dim arrValProperty
Dim i
Dim SplitArr

MF_Validate = False
'Get the variables from the array.
strVariable = Data(arrTestScriptArray(strRow,4)) 'Expected property value
strScreenshot = arrTestScriptArray(strRow,7) 
strValOperator = arrTestScriptArray(strRow,6) ' Operation to be performed

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)
		'msgbox objControl
	If Err.Number <> 0 Then
		MF_Validate = False
	Else
'		Perform the required operation on the object.
		Get_Action_Name = "ActionGetText"
		Get_Action_Path = Environment("ProjectPath") & "ATAF Driver\ATAF_Driver"
		Environment("Get_Action_Obj") = objControl
		GetTextFlag = True
		
		loadandrunaction Get_Action_Path,Get_Action_Name   'Getting the text from mainframes screen
		
		'msgbox Environment("Get_Text")
		
     	strActualValue = Environment("Get_Text")
     	
If instr(1,strValOperator,"|")>0 Then
	splarr = split(strValOperator,"|")

	If cint(strVariable) & splarr(1) & cint(strActualValue) Then
	        If Environment("ErrorMessage") <>"" and Environment("ErrorMessage") <> "|"Then
		       Environment("ErrorMessage") = temp
		       Environment("ErrorMessage") = temp&"|"&""
	        Else
		       Environment("ErrorMessage") = ""
	        End If
	           Call AR_AddExecuteLinetoReport(micPass,"MF_Validate","Item: " & strVariable & " was successfully validated")
	           
	Else
	       		temp = Environment("ErrorMessage")
				error_msg = "Expected Value: "&strVariable& " " &"Does not matches with " & "Actual Value: "&strActualValue
				Environment("ErrorMessage") = temp&"|"&error_msg
				'Updating test data file for validations
'				sQuery = "Update [" & TEST_DATA_FILE & "$] Set [Status] = 'FAIL' where [TEST_SCENARIO_NAME]='" & Environment.Value("TEST_SCENARIO_NAME") & "' AND [Component_Name]='"& Component &"'"   
'			   	Call Update_XL(Environment("TestDataFileName"),sQuery)			
    End if
Else

	If (Strcomp(strVariable,strActualValue))=0 Then
			If Environment("ErrorMessage") <> "" and Environment("ErrorMessage") <> "|"Then
				Environment("ErrorMessage") = temp
				Environment("ErrorMessage") = temp&"|"&""
			Else
				Environment("ErrorMessage") = ""
			End If
				Call AR_AddExecuteLinetoReport(micPass,"MF_Validate","Item: " & strVariable & " was successfully validated")
				'Data("Status") = "PASS"				
		'GetText = cstr(Environment("Get_Text"))			
'			sQuery = "Update ["& Component &"$] Set [Status] = 'Pass' where [Step]='MF_Validate' AND [Nr] = " & strRow-1 & ""			
'	    	Call Update_XL(Environment("ApllicationSnippet"),sQuery)			
	Else
'			If Environment("ErrorMessage") <>"" and Environment("ErrorMessage") <> "|"Then
				temp = Environment("ErrorMessage")
				error_msg = "Expected Value: "&strVariable& " " &"Does not matches with " & "Actual Value: "&strActualValue
				Environment("ErrorMessage") = temp&"|"&error_msg
'			Else
'				Environment("ErrorMessage") = "Expected Value: "&strVariable& " " &"Does not matches with " & "Actual Value: "&strActualValue
'			End If
			'Call Read_XL(Environment("TestSuite"),sQuery)
'			'Query
'			sQuery= "Update [" & Environment("Module_Name") & "$] Set [Status] = 'FAIL' where [TEST_SCENARIO_NAME]='" & Environment.Value("TEST_SCENARIO_NAME") & "'"   
'			Call Update_XL(Environment("TestSuite"),sQuery)	
			
	End If
	
End If
	
'Take screenshot if required
		  	If  strScreenshot <> "" Then
					Call GEN_CreateScreenShot(micDone,"MF_SetText")	
			End If
		Set objControl = Nothing
	End If
	
End Function 


'#####################################################################
'Function:				ExecuteQuery
'Description			This is a generic function used to execute read queries. Input includes query and location of excel.
'Date:					31-05-2016
'Author:				Prachi Malviya
'Version				V1.0
'Parameters:            sPath - Path of the excel sheet which needs to be updated.
'                       sQuery - Read query which needs to be executed
'						sCol - Column which needs to get read from sheet
'#####################################################################

Public Function Read_XL(sPath,sQuery,sCol)

'msgbox "Update_XL : " & sQuery

On error resume next
   For mError=1 to 1
	   Dim objAdodbConnection, objAdodbRecordSet
	   Dim mADODB_Con,mRecordSet	
	   Dim mResult
	   mResult=""
	   Const adOpenKeyset=1
	   Const adLockOptimistic=3
	   Set mADODB_Con=Createobject("ADODB.Connection")	
	   Set mRecordSet=Createobject("ADODB.Recordset")
'	   sADODB_Con.Open "Provider=Microsoft.ACE.OLEDB.12.0;" &_
'       "Data Source=" & sPath & ";" & _
'       "Extended Properties=""Excel 12.0;HDR=Yes;Mode=ReadWrite;ReadOnly=false';"';IMEX=1 
       mADODB_Con.ConnectionString="Provider=Microsoft.Jet.OLEDB.4.0;" _ 
	   & "Data Source=" & sPath & ";" _  
	   & "Extended Properties='Excel 8.0;HDR=Yes;Mode=ReadWrite;ReadOnly=false';"';IMEX=1
	   mADODB_Con.Open
	   mRecordSet.Open sQuery,sADODB_Con,adOpenKeyset,adLockOptimistic
	   
	   Do While Not mRecordSet.EOF
	   	For i = 0 To mRecordSet.Fields.Count - 1
		   	If mRecordSet.Fields(i).Name = sCol Then
		   		sParam = mRecordSet.Fields(i).Value 
		   	End If
	   	Next
  			mRecordSet.MoveNext
	   Loop
	   'sRecordSet.Save
	   mADODB_Con.Close
	   If Err.Number<>0 Then
		  Call Error_Handller("UpdateExcel", "Error Number :" & Err.Number &VBNewLine& "Error Description :" & Err.Description &VBNewLine& "Database Path :" & sPath &VBNewLine& "Query : " & sQuery)
		  'Msgbox "Error Number :" & Err.Number &VBNewLine& "Error Description :" & Err.Description &VBNewLine& "Database Path :" & sPath &VBNewLine& "Query : " & sQuery
		  'Err.Clear
		Else 
		  Reporter.ReportEvent micpass , "Update Excel" , "Successful for following query :" & vbNewLine & sQuery
		  Exit For
		End If
   Next
End Function

## MQFeries
'###########################################################
' General functions for MQ Series
' Version 1.0 
' Created by:     Harold van Geenhuizen
' Date created:   23-05-2016
'
' Functions included:
' - Public Function MQ_PutMQMessage(strQMgr, strQueue, intOptions, strMessage)
' - Public Function MQ_GetMQMessage(strQMgr, strQueue, intOptions, strMessageId)
' - Sub MQ_ReportError(Err)
'
'############################################################
Option Explicit

'############################################################
' Constants
'############################################################
Const ERRMQ_NO_ERROR = 0
Const ERRMQ_NOT_OPEN = 101

Const MQCC_OK = 0
Const MQCC_WARNING = 1
Const MQCC_FAILED = 2


'############################################################
'  MQ Executor
'
'  Created by: Harold van Geenhuizen
'  Date created: 31-05-2016
'############################################################
Public Function MQ_Execute(strTestDataFile, strComponent, strTestScenarioName)

	Dim strMessage
	Dim strMessageId
	Dim strResponseMessage

	Call AR_AddExecuteLinetoReport (micDone, "MQ message call started", strTestScenarioName)
	
 	'Send the request
 	strMessageId = MQ_PutMQMessage(Data("QueueManager"), Data("QueueName"), Data("MQ_Options"), Data("MQ_Message"))
 	
 	'Get the response
 	If gintError = NoError Then
 		strResponseMessage = MQ_GetMQMessage(strQMgr, strQueue, intOptions, strMessageId)
 	End If
 	'Validate the response
 
End Function

'############################################################
'  Put a MQ message on Queue
'
'  Created by: Harold van Geenhuizen
'  Date created: 23-05-2016
'############################################################
Public Function MQ_PutMQMessage(strQMgr, strQueue, intOptions, strMessage)

  Dim objMqSession
  Dim objQueueMgr
  Dim objMqQueue
  Dim objPutMsg
  Dim objPutOptions
  Dim strPutMsgStr
  Dim blnStatus
	Dim intReturnCode
	Dim strMessageId

  On Error Resume Next
	
  'Create new MQ session
  Set objMqSession = CreateObject("MQAX200.MQSession")

  ' Create Queuemanager for the queue
  Set objQueueMgr = CreateObject("MQAX200.MQQueueManager")
  objQueueMgr.Name = strQMgr 
  objQueueMgr.Connect
	MQ_ReportError Err

  'Connect to the queue
  Set objMqQueue = CreateObject("MQAX200.MQQueue")

  'Open the queue
  objMqQueue.Name = strQueue 
  objMqQueue.OpenOptions = intOptions
  Set objMqQueue.ConnectionReference = objQueueMgr
  objMqQueue.Open
	MQ_ReportError Err
  blnStatus = objMqQueue.OpenStatus
  If not blnStatus Then
		gintError = ERRMQ_NOT_OPEN
	End If

	If gintError = ERRMQ_NO_ERROR Then
    'Put the Message to the Queue
    Set objPutMsg = objMqSession.AccessMessage()
    objPutMsg.MessageData = strMessage
    Set objPutOptions = objMqSession.AccessPutMessageOptions()
    objMqQueue.Put objPutMsg, objPutOptions
		MQ_ReportError Err
		intReturnCode = objMqQueue.CompletionCode
		If intReturnCode = MQCC_OK Then
      Call AR_AddExecuteLinetoReport (micPass, "Message Queued", sMessage)
			strMessageId = objPutMsg.MessageId
		End If

    'Close and disconnect from queue 
    objMqQueue.Close
    objQueueMgr.Disconnect
  End If

  Call ReportResults
  Set objMqQueue = Nothing
  
	PutMQMessage = strMessageId

End Function

'############################################################
'  Get a MQ message from Queue
'
'  Created by: Harold van Geenhuizen
'  Date created: 23-05-2016
'############################################################
Public Function MQ_GetMQMessage(strQMgr, strQueue, intOptions, strMessageId)

  Dim objMqSession
  Dim objQueueMgr
  Dim objMqQueue
  Dim objGetMsg
  Dim objGetOptions
  Dim strGetMsgStr
  Dim blnStatus
	Dim intReturnCode
	Dim strMessage

  On Error Resume Next
	
  'Create new MQ session
  Set objMqSession = CreateObject("MQAX200.MQSession")

  ' Create Queuemanager for the queue
  Set objQueueMgr = CreateObject("MQAX200.MQQueueManager")
  objQueueMgr.Name = strQMgr 
  objQueueMgr.Connect
	MQ_ReportError Err


  'Open the queue
  Set objMqQueue = CreateObject("MQAX200.MQQueue")
  objMqQueue.Name = strQueue 
  objMqQueue.OpenOptions = intOptions
  Set objMqQueue.ConnectionReference = objQueueMgr
  objMqQueue.Open
	MQ_ReportError Err
  blnStatus = objMqQueue.OpenStatus

  'Check if Queue is open
  If not blnStatus Then
		gintError = ERRMQ_NOT_OPEN
	End If

	If gintError = ERRMQ_NO_ERROR Then
    ' Read the Message from the Queue
    Set objGetMsg = objMqSession.AccessMessage()
    objGetMsg.MessageId = strMessageId
    Set objGetOptions = objMqSession.AccessGetMessageOptions()
    objMqQueue.Get objGetMsg, objGetOptions
		MQ_ReportError Err
    intReturnCode = objMqQueue.CompletionCode
		If intReturnCode = MQCC_OK Then
			strMessage = objGetMsg.MessageData
      Call AR_AddExecuteLinetoReport (micPass, "Message retrieved", sMessage)
		End If 

    'Close and disconnect from queue 
    objMqQueue.Close
    objQueueMgr.Disconnect
  End If

	Select Case gintError
	  Case ERRMQ_NO_ERROR
      Call AR_AddExecuteLinetoReport (micPass, "MQSeries reported no error", "MQ message processed.")
	  Case ERRMQ_NOT_OPEN
      Call AR_AddExecuteLinetoReport (micFail, "MQSeries Error", "Queue was not opened.")
	End Select
	
	Set objMqQueue = Nothing
  
	GetMQMessage = strMessage
	
End Function

'############################################################
'  MQ error handling
'
'  Created by: Harold van Geenhuizen
'  Date created: 23-05-2016
'############################################################
Sub MQ_ReportError(Err)
	If Err <> 0 Then
  	Call AR_AddExecuteLinetoReport (micFail, "MQ Error", "Error = " & CStr(Err.Number) & " " & Err.Description)
	End If
	Err.Clear
	gintError = MQ_Error
End Sub


