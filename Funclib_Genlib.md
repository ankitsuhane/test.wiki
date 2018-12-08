## Function_birary

'#####################################################################
' Keyword Library
'
' Created 27-01-2016 by Deepak Parari
'
' Functions Included
' - Function GetObjectvalue
' - Function Web_ButtonClick
' - Function Web_ListSelect
' - Function Web_ImageClick
' - Function Web_LinkClick
' - Function Web_LinkExist
' - Function Web_OpenBrowser
' - Function Web_ElementClick
' - Function Web_AreaClick
' - Function Web_RadioButtonSelect
' - Function Web_FillText
' - Function Web_FillSecureText
' - Function Web_CheckboxON
' - Function Web_CheckboxOFF
' - Function Web_VerifySelectedListValue
' - Function Web_VerifyButtonEnabled
' - Function Web_VerifyButtonDisabled
' - Function Web_VerifyTextValue
' - Function Web_ListExtendedSelect
' - Function Web_VerifyTextInWebTable
' - Function Web_VerifyPartialTextInWebTable
' - Function Web_VerifyWebElement
' - Function CloseWindowOrBrowser
' - Function Web_VerifyObjectProperties
' - Function WaitPropertyForObject
' - Function StoreRunTimeData
' - Function Web_FillTextRunTime
' - Function Web_FillEdResponseRunTime
' - Function FUN_Response
' - Function Web_OpenTab
' - Function Wait_Time
' - Function Web_ForWhomSelect
' - Function Web_OpenTab_cust
'Changes:
'#####################################################################
Option Explicit

'#####################################################################
' Declarations
'#####################################################################

'#####################################################################
' Constants
'#####################################################################


'#####################################################################
'Function:		    GetObjectvalue
'Date:				12-02-2016
'Author:			Deepak Parari
'
'Purpose:           Gets the Object description from the Object Disctionary
'Parameters:	    Key - Unique Object identifier.
'#####################################################################

Public Function GetObjectvalue(Key)

Dim Control 'Store the dictionary item 
Dim obControl 'To set the object control.

'Check if the Key exists in the dictioanry object.
If GEN_ORM_dict_obj.Exists(Key) Then
   Control = GEN_ORM_dict_obj.Item(Key)
Else
   gintError = ObjectVariableNotFoundError		
End If		

'##########Updated for Mainframes - Prachi Malviya ########
'Eval(Control) doesnt work in case of Mainframes screens hence if condition	
If left(Key,3) = "MF_" Then
	GetObjectvalue = Control
Else
	Set ObControl = Eval(Control)
	'Check if the object is available.	
	
	If ObControl.Exist = False Then
   		Call AR_AddExecuteLinetoReport(micFail,"GetObject" ,"Object was not found: " & Key)	
   		' Call to be taken to stop the test or proceed with next step.
   	Else 
  		 'Set the fuction output
   		GetObjectvalue = Control
	End If

End If

End Function

'#####################################################################
'Function:		    Web_ButtonClick
'Date:				27-01-2016
'Author:			Deepak Parari
'
'Purpose:           Perform Click on a Web Button.
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################

Function Web_ButtonClick(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim objKey
Dim strScreenshot


Web_ButtonClick = False
'Get the variables from the array.
strScreenshot = arrTestScriptArray(strRow,7)

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
	 
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)	
	
		Set objControl = Eval(objControl)
		
		If Err.Number <> 0 Then
		   Web_ButtonClick = False
		   Call AR_AddExecuteLinetoReport(micFail,"Web_ButtonClick" ,"Following error occured : " & Err.Description)
	    Else
		'Perform the required operation on the object.
		   'objControl.highlight
		   'wait(5)
		   objControl.Click

	     If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micFail,"Web_ButtonClick" ,"Button " & objKey & " was not clicked." )	
		 Else
			Call AR_AddExecuteLinetoReport(micPass,"Web_ButtonClick" ,"Button " & objKey & " was clicked." )
			Web_ButtonClick = True
		 End If
		 'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_ButtonClick")	
			End If
		 Set objControl = Nothing
		 
	    End If
		
End Function	
'#####################################################################
'Function:		    Web_ListSelect
'Date:				27-01-2016
'Author:			Deepak Parari
'
'Purpose:           Select from a Web List.
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################
Function Web_ListSelect(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim strVariable
Dim objKey
Dim strScreenshot


Web_ListSelect = False
'Get the variables from the array.
strVariable = Data(arrTestScriptArray(strRow,4))
strScreenshot = arrTestScriptArray(strRow,7)

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)
		
		Set objControl = Eval(objControl)
		
		If Err.Number <> 0 Then
		Web_ListSelect = False
		Call AR_AddExecuteLinetoReport(micFail,"Web_ListSelect" ,"Following error occured : " & Err.Description)
	    Else
		'Perform the required operation on the object.
		objControl.Select strVariable
		
	      If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micFail,"Web_ListSelect","Item: " & strVariable & " was not selected within the list box" & objKey )
		  Else
			Call AR_AddExecuteLinetoReport(micPass,"Web_ListSelect","Item: " & strVariable & " was selected in the list box" & objKey )
		    Web_ListSelect = True
		  End If
'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_ListSelect")	
			End If
		Set objControl = Nothing		
	    End If
		
End Function	
'#####################################################################
'Function:		    Web_ImageClick
'Date:				27-01-2016
'Author:			Deepak Parari
'
'Purpose:           Click on an Web Image
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################
Function Web_ImageClick(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim objKey
Dim strScreenshot


Web_ImageClick = False
'Get the variables from the array.
strScreenshot = arrTestScriptArray(strRow,7)

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)
		
		Set objControl = Eval(objControl)
		
		If Err.Number <> 0 Then
		Web_ImageClick = False
		Call AR_AddExecuteLinetoReport(micFail,"Web_ImageClick" ,"Following error occured : " & Err.Description)
	    Else
		'Perform the required operation on the object.
		objControl.Highlight
		objControl.Click
		
	      If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micFail,"Web_ImageClick" ,"Image " & objKey & " was not clicked.")
		  Else
			Call AR_AddExecuteLinetoReport(micPass,"Web_ImageClick" ,"Image " & objKey & " was clicked." )
			Web_ImageClick = True
		  End If
		  'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_ImageClick")	
			End If
		Set objControl = Nothing		
	    End If
		
	End Function
	
'#####################################################################
'Function:		    Web_LinkClick
'Date:				27-01-2016
'Author:			Deepak Parari
'
'Purpose:           Click on an Web Link.
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################
Function Web_LinkClick(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim objKey
Dim strScreenshot


Web_LinkClick = False
'Get the variables from the array.
strScreenshot = arrTestScriptArray(strRow,7)

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)
		
		Set objControl = Eval(objControl)
		
		If Err.Number <> 0 Then
		Web_LinkClick = False
		Call AR_AddExecuteLinetoReport(micFail,"Web_LinkClick" ,"Following error occured : " & Err.Description)
	    Else
		'Perform the required operation on the object.
		objControl.Click
		'objControl.Click
		
	      If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micFail,"Web_LinkClick" ,"Link " & objKey & " was not clicked.")
		  Else
			Call AR_AddExecuteLinetoReport(micPass,"Web_LinkClick" ,"Link " & objKey & " was clicked." )
		    Web_LinkClick = True
		  End If
'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_LinkClick")	
			End If		  
		Set objControl = Nothing
	    End If
End Function

'#####################################################################
'Function:		    Web_LinkExist
'Date:				27-01-2016
'Author:			Deepak Parari
'
'Purpose:           Check if Web Link is present.
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################
Function Web_LinkExist(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim objKey
Dim strScreenshot


Web_LinkExist = False
'Get the variables from the array.
strScreenshot = arrTestScriptArray(strRow,7)

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)
		
		Set objControl = Eval(objControl)
		
		If Err.Number = 0 Then
		Web_LinkExist = True
		    If (objControl.Exist = 0) Or (objControl.Exist = False) Then
			  Call AR_AddExecuteLinetoReport(micFail,"Web_LinkExist" ,"Link " & objKey & " does not exist.")
	        Else		 
			  Call AR_AddExecuteLinetoReport(micPass,"Web_LinkExist" ,"Link " & objKey & " exists." )
		    End If
'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_LinkExist")	
			End If
		Set objControl = Nothing
		Else
		Call AR_AddExecuteLinetoReport(micFail,"Web_LinkExist" ,"Following error occured : " & Err.Description)
	    End If
End Function
		
'#####################################################################
'Function:		    Web_OpenBrowser
'Date:				27-01-2016
'Author:			Deepak Parari
'
'Purpose:           Open Browser
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################
Function Web_OpenBrowser(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim strVariable
Dim objKey
Dim strScreenshot
Dim arrVariables
Dim strBrowser
Dim strApp


Web_OpenBrowser = False
'Get the variables from the array.
strVariable = Data(arrTestScriptArray(strRow,4))
arrVariables = Split(strVariable,"|")
strBrowser = arrVariables(0)
strApp = arrVariables(1)
strScreenshot = arrTestScriptArray(strRow,7)
	
Select Case strBrowser
	 Case "IE"
	 SystemUtil.Run "iexplore.exe", strApp
	   If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micFail,"Web_OpenBrowser" ,"Error in opening the application.Please enter correct URL. UFT error :- "&Err.Description)
	   Else
			Call AR_AddExecuteLinetoReport(micPass,"Web_OpenBrowser" ,"The browser with URL '" & strApp & "' has been launched" )
	   End If			
'Take screenshot if required
	   If  strScreenshot <> "" Then
			Call GEN_CreateScreenShot(micDone,"Web_OpenBrowser")	
	   End If
		  
	 Case "FF"
	 SystemUtil.Run "firefox.exe", strApp
	   If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micFail,"Web_OpenBrowser" ,"Error in opening the application.Please enter correct URL. UFT error :- "&Err.Description)
	   Else
			Call AR_AddExecuteLinetoReport(micPass,"Web_OpenBrowser" ,"The browser with URL '" & strApp & "' has been launched" )
	   End If			
'Take screenshot if required
	   If  strScreenshot <> "" Then
			Call GEN_CreateScreenShot(micDone,"Web_OpenBrowser")	
	   End If
	 
	 Case "GC"
	 SystemUtil.Run "chrome.exe", strApp
	   If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micFail,"Web_OpenBrowser" ,"Error in opening the application.Please enter correct URL. UFT error :- "&Err.Description)
	   Else
			Call AR_AddExecuteLinetoReport(micPass,"Web_OpenBrowser" ,"The browser with URL '" & strApp & "' has been launched" )
	   End If
'Take screenshot if required
	   If  strScreenshot <> "" Then
			Call GEN_CreateScreenShot(micDone,"Web_OpenBrowser")	
	   End If
	   
     Case Else
            Call AR_AddExecuteLinetoReport(micFail,"Web_OpenBrowser" ,"Error in Snippet usage. Please check usage of Keyowrd.")       
'Take screenshot if required
	   If  strScreenshot <> "" Then
		    Call GEN_CreateScreenShot(micDone,"Web_OpenBrowser")	
	   End If
	   gintError = KeywordError
	   
End Select
Web_OpenBrowser = True		
End Function 
'#####################################################################
'Function:		    Web_ElementClick
'Date:				27-01-2016
'Author:			Deepak Parari
'
'Purpose:           Click on an Web Element.
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################
Function Web_ElementClick(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim objKey
Dim strScreenshot


Web_ElementClick = False
'Get the variables from the array.
strScreenshot = arrTestScriptArray(strRow,7)

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)
		
		Set objControl = Eval(objControl)
		
		If Err.Number <> 0 Then
		Web_ElementClick = False
		Call AR_AddExecuteLinetoReport(micFail,"Web_ElementClick" ,"Following error occured : " & Err.Description)
	    Else
		'Perform the required operation on the object.
		objControl.Click
		
	      If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micFail,"Web_ElementClick" ,"Web Element " & objKey & " was not clicked.")
		  Else
			Call AR_AddExecuteLinetoReport(micPass,"Web_ElementClick" ,"Web Element " & objKey & " was clicked." )
		    Web_ElementClick = True
		  End If
'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_ElementClick")	
			End If
		Set objControl = Nothing		
	    End If
End Function
'#####################################################################
'Function:		    Web_AreaClick
'Date:				27-01-2016
'Author:			Deepak Parari
'
'Purpose:           Click on an Web Area.
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################
Function Web_AreaClick(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim objKey
Dim strScreenshot


Web_AreaClick = False
'Get the variables from the array.
strScreenshot = arrTestScriptArray(strRow,7)

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)
		
		Set objControl = Eval(objControl)
		
		If Err.Number <> 0 Then
		Web_AreaClick = False
		Call AR_AddExecuteLinetoReport(micFail,"Web_AreaClick" ,"Following error occured : " & Err.Description)
	    Else
		'Perform the required operation on the object.
		objControl.Click
		
	      If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micFail,"Web_AreaClick" ,"Web Area " & objKey & " was not clicked.")
		  Else
			Call AR_AddExecuteLinetoReport(micPass,"Web_AreaClick" ,"Web Area " & objKey & " was clicked." )
		    Web_AreaClick = True
		  End If
'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_AreaClick")	
			End If		  
		Set objControl = Nothing
	    End If
End Function

'#####################################################################
'Function:		    Web_RadioButtonSelect
'Date:				27-01-2016
'Author:			Deepak Parari
'
'Purpose:           Select an Web Radio button.
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################
Function Web_RadioButtonSelect(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim strVariable
Dim objKey
Dim strScreenshot

Web_RadioButtonSelect = False
'Get the variables from the array.
strVariable = Data(arrTestScriptArray(strRow,4))
strScreenshot = arrTestScriptArray(strRow,7)

If strVariable = "" Then
	Web_RadioButtonSelect = True
	Call AR_AddExecuteLinetoReport(micWarning,"Web_RadioButtonSelect" ,"Radio Button option was not mentioned in data sheet.")
	Exit Function
End If

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)
		
		Set objControl = Eval(objControl)
		
		objControl.Highlight
		
If Err.Number = 0 Then 
		objControl.Select strVariable
		If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micFail,"Web_RadioButtonSelect" ,"Radio Button option " & objKey & " was not selected.")
		Else
			Call AR_AddExecuteLinetoReport(micPass,"Web_RadioButtonSelect" ,"Radio Button option " & objKey & " was selected." )
			Web_RadioButtonSelect = True
		End If
Else
		Web_RadioButtonSelect = False
		Call AR_AddExecuteLinetoReport(micFail,"Web_RadioButtonSelect" ,"Following error occured : " & Err.Description)
End If
'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_RadioButtonSelect")	
			End If
Set objControl = Nothing		
		
		
End Function

'#####################################################################
'Function:		    Web_FillText
'Date:				27-01-2016
'Author:			Deepak Parari
'
'Purpose:           Enter text in an WebEdit text field
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################
Function Web_FillText(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim strVariable
Dim objKey
Dim strScreenshot


Web_FillText = False
'Get the variables from the array.
strVariable = Data(arrTestScriptArray(strRow,4))

strScreenshot = arrTestScriptArray(strRow,7)
'Check if variable is present.
'If strVariable = "" Then
'	Web_FillText = True
'	Exit Function
'End If

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)	

Set objControl = Eval(objControl)
			
If Err.Number = 0 Then
		objControl.Set strVariable
		Web_FillText = True
		If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micFail,"Web_FillText" ,"The value :" & strVariable & " was not entered in the Textbox: " & objKey)
		Else
			Call AR_AddExecuteLinetoReport(micPass,"Web_FillText" ,"The value : " & strVariable & " is entered in the textbox: " & objKey )
		End If
Else
		Web_FillText = False
		Call AR_AddExecuteLinetoReport(micFail,"Web_FillText" ,"Following error occured : " & Err.Description)
End If
'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_FillText")	
			End If
Set objControl = Nothing		
		
		
End Function

'#####################################################################
'Function:		    Web_FillSecureText
'Date:				27-01-2016
'Author:			Deepak Parari
'
'Purpose:           Enter secure text in an WebEdit text field
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################
Function Web_FillSecureText(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim strVariable
Dim objKey
Dim strScreenshot


Web_FillSecureText = False
'Get the variables from the array.
strVariable = Data(arrTestScriptArray(strRow,4))
strScreenshot = arrTestScriptArray(strRow,7)

'If strVariable = "" Then
	'Web_FillSecureText = True
	'Exit Function
'End If

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)
		
		Set objControl = Eval(objControl)

		
If Err.Number = 0 Then
'        strVariable=Crypt.Encrypt(strVariable)
		objControl.SetSecure strVariable
		Web_FillSecureText = True
		If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micFail,"Web_FillSecureText" ,"The value :" & strVariable & " was not entered in the Textbox: " & objKey)
		Else
			Call AR_AddExecuteLinetoReport(micPass,"Web_FillSecureText" ,"The value : " & strVariable & " is entered in the textbox: " & objKey)
		End If
Else
		Web_FillSecureText = False
		Call AR_AddExecuteLinetoReport(micFail,"Web_FillSecureText" ,"Following error occured : " & Err.Description)
End If
'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_FillSecureText")	
			End If
Set objControl = Nothing		
		
		
End Function

'#####################################################################
'Function:		    Web_CheckboxON
'Date:				27-01-2016
'Author:			Deepak Parari
'
'Purpose:           To select the checkbox
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################
Function Web_CheckboxON(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim objKey
Dim strScreenshot
Dim intCheckResult


Web_CheckboxON = False
'Get the variables from the array.
strScreenshot = arrTestScriptArray(strRow,7)

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)
		
		Set objControl = Eval(objControl)

		
If Err.Number = 0 Then
        intCheckResult = objControl.GetROProperty("checked")
		
		If intCheckResult = 1 Then
			Web_CheckboxON = True
		Else
			objControl.Set("ON")
			Web_CheckboxON = True
		End If
		
		If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micFail,"Web_CheckboxON" ,"Checkbox option " & objKey & " was not checked as expected.")
			Web_CheckboxON = False
		Else
			Call AR_AddExecuteLinetoReport(micPass,"Web_CheckboxON" ,"Check ON the checkbox: " & objKey)
		End If
Else
		Web_CheckboxON = False
		Call AR_AddExecuteLinetoReport(micFail,"Web_CheckboxON" ,"Following error occured : " & Err.Description)
End If
'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_CheckboxON")	
			End If
Set objControl = Nothing		
		
		
End Function

'#####################################################################
'Function:		    Web_CheckboxOFF
'Date:				27-01-2016
'Author:			Deepak Parari
'
'Purpose:           To unselect the checkbox
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################
Function Web_CheckboxOFF(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim objKey
Dim strScreenshot
Dim intCheckResult


Web_CheckboxOFF = False
'Get the variables from the array.
strScreenshot = arrTestScriptArray(strRow,7)

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)
		
		Set objControl = Eval(objControl)

		
	If Err.Number = 0 Then
		intCheckResult = objControl.GetROProperty("checked")
		'If not checked then the check box is in the correct state.
		If intCheckResult = 0 Then
			Web_CheckboxOFF = True
		Else
			objControl.Set("OFF")
			Web_CheckboxOFF = True
		End If
		
		If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micFail,"Web_CheckboxOFF" ,"Checkbox option " & objKey & " was not unchecked as expected.")
			Web_CheckboxOFF = False
		Else
			Call AR_AddExecuteLinetoReport(micPass,"Web_CheckboxOFF" ,"Check OFF the checkbox: " & objKey)
		End If
Else
		Web_CheckboxOFF = False
		Call AR_AddExecuteLinetoReport(micFail,"Web_CheckboxOFF" ,"Following error occured : " & Err.Description)
End If
'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_CheckboxOFF")	
			End If
Set objControl = Nothing		
		
		
End Function

'#####################################################################
'Function:		    Web_VerifySelectedListValue
'Date:				27-01-2016
'Author:			Deepak Parari
'
'Purpose:           To validate the List box value.
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################
Function Web_VerifySelectedListValue(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim strVariable
Dim objKey
Dim strScreenshot
Dim strActualValue


Web_VerifySelectedListValue = False
'Get the variables from the array.
strVariable = Data(arrTestScriptArray(strRow,4))
strScreenshot = arrTestScriptArray(strRow,7)

'Check if value to be verfied is not given or BLANK.
If strVariable = "" Then
		Web_VerifySelectedListValue = True
		Call AR_AddExecuteLinetoReport(micWarning,"Web_VerifySelectedListValue" ,"No data mentioned in data sheet.")
		Exit Function
ElseIf UCase(strVariable) = "BLANK" Then
		strVariable = ""
End If

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)
		
		Set objControl = Eval(objControl)

		
If Err.Number = 0 Then
	strActualValue = objControl.GetROProperty("value")
		
		If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micFail,"Web_VerifySelectedListValue" ,"Error in retrieving the text from the label")	
		    Web_VerifySelectedListValue = False
		Else
		    Web_VerifySelectedListValue = True
		    If Trim(strActualValue) <> Trim(strVariable) Then			
			 Call AR_AddExecuteLinetoReport(micFail,"Web_VerifySelectedListValue" ,"Value in the list box " & objKey & ": '" & strActualValue & "' does not match the expected value : " & strVariable )			 
            Else
			 Call AR_AddExecuteLinetoReport(micPass,"Web_VerifySelectedListValue" ,"Value in the list box " & objKey & ": '" & strActualValue & "' matches the expected value : " & strVariable )
			End If
		End If
Else
		Web_VerifySelectedListValue = False
		Call AR_AddExecuteLinetoReport(micFail,"Web_VerifySelectedListValue" ,"Following error occured : " & Err.Description)
End If
'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_VerifySelectedListValue")	
			End If
Set objControl = Nothing		
				
End Function

'#####################################################################
'Function:		    Web_VerifyButtonEnabled
'Date:				27-01-2016
'Author:			Deepak Parari
'
'Purpose:           Validate if Button is enabled
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################

Function Web_VerifyButtonEnabled(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim objKey
Dim strScreenshot
Dim strResult


Web_VerifyButtonEnabled = False
'Get the variables from the array.
strScreenshot = arrTestScriptArray(strRow,7)

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
	 
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)	
	
		Set objControl = Eval(objControl)
		
		If Err.Number = 0 Then
		'Perform the required operation on the object.
		strResult = objControl.GetROProperty("disabled")

	      If strResult <> 0 Then
			Call AR_AddExecuteLinetoReport(micFail,"Web_VerifyButtonEnabled" ,"The button "& objKey &" is not enabled as expected." )
		  Else
			Call AR_AddExecuteLinetoReport(micPass,"Web_VerifyButtonEnabled" ,"The button "& objKey &" is enabled as expected." )
		  End If
'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_VerifyButtonEnabled")	
			End If
		Set objControl = Nothing
		Web_VerifyButtonEnabled = True
		Else
			Call AR_AddExecuteLinetoReport(micFail,"Web_VerifyButtonEnabled" ,"Following error occured : " & Err.Description)
	    End If
End Function

'#####################################################################
'Function:		    Web_VerifyButtonDisabled
'Date:				27-01-2016
'Author:			Deepak Parari
'
'Purpose:           Validate if Button is disabled
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################

Function Web_VerifyButtonDisabled(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim objKey
Dim strScreenshot
Dim strResult


Web_VerifyButtonDisabled = False
'Get the variables from the array.
strScreenshot = arrTestScriptArray(strRow,7)

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
	 
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)	
	
		Set objControl = Eval(objControl)
		
		If Err.Number = 0 Then
		'Perform the required operation on the object.
		strResult = objControl.GetROProperty("disabled")

	      If strResult <> 0 Then
			Call AR_AddExecuteLinetoReport(micPass,"Web_VerifyButtonDisabled" ,"The button "& objKey &" is disabled as expected." )
		  Else
			Call AR_AddExecuteLinetoReport(micFail,"Web_VerifyButtonDisabled" ,"The button "& objKey &" is not disabled as expected." )
		  End If
'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_VerifyButtonDisabled")	
			End If
		Set objControl = Nothing
		Web_VerifyButtonDisabled = True
		Else
			Call AR_AddExecuteLinetoReport(micFail,"Web_VerifyButtonDisabled" ,"Following error occured : " & Err.Description)
	    End If
End Function

'#####################################################################
'Function:		    Web_VerifyTextValue
'Date:				27-01-2016
'Author:			Deepak Parari
'
'Purpose:           To validate the List box value.
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################
Function Web_VerifyTextValue(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim strVariable
Dim objKey
Dim strScreenshot
Dim strActualValue


Web_VerifyTextValue = False
'Get the variables from the array.
strVariable = Data(arrTestScriptArray(strRow,4))
strScreenshot = arrTestScriptArray(strRow,7)

'Check if value to be verfied is not given or BLANK.
If strVariable = "" Then
		Web_VerifyTextValue = True
		Call AR_AddExecuteLinetoReport(micwarning,"Web_VerifyTextValue" ,"No data mentioned in data sheet.")	
		Exit Function
ElseIf UCase(strVariable) = "BLANK" Then
		strVariable = ""
End If

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)
		
		Set objControl = Eval(objControl)
		
If Err.Number = 0 Then
	strActualValue = objControl.GetROProperty("value")
	Web_VerifyTextValue = True	
		If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micFail,"Web_VerifyTextValue" ,"Error in retrieving the text from the label")	
		    Web_VerifyTextValue = False
		Else		
		    If Trim(strActualValue) <> Trim(strVariable) Then			
			 Call AR_AddExecuteLinetoReport(micFail,"Web_VerifyTextValue" ,"Object : "& objKey & " with text value : "  & strActualValue & " does not match the expected value : " & strVariable )			 
            Else
			 Call AR_AddExecuteLinetoReport(micPass,"Web_VerifyTextValue" ,"Object : "& objKey & " with text value : "  & strActualValue & " matches the expected value : " & strVariable )
			End If
		End If
Else
		Web_VerifyTextValue = False
		Call AR_AddExecuteLinetoReport(micFail,"Web_VerifyTextValue" ,"Following error occured : " & Err.Description)
End If
'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_VerifyTextValue")	
			End If
Set objControl = Nothing		
		
		
End Function	

'#####################################################################
'Function:		    Web_ListExtendedSelect
'Date:				27-01-2016
'Author:			Deepak Parari
'
'Purpose:           Select multiple from a Web List.
'Parameters:	    TestScript Array, TestScript Row number, Variable will have the list of WebList items to be selected seperated by ';'
'#####################################################################
Function Web_ListExtendedSelect(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim strVariable
Dim objKey
Dim strScreenshot


Web_ListExtendedSelect = False
'Get the variables from the array.
strVariable = Data(arrTestScriptArray(strRow,4))
strScreenshot = arrTestScriptArray(strRow,7)

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)
		
		Set objControl = Eval(objControl)
			
	If (Err.Number = 0) Then
	    Web_ListExtendedSelect = True
		'Perform the required operation on the object.
		strValueArray = Split(strVariable, "|")
		counter = 0
		For Each strValueItems in strValueArray
			If strValueItems <> "" Then
				If counter = 0 Then
					objControl.Select strValueItems
				Else
					objControl.ExtendSelect strValueItems
				End If
				counter = 1
			End If
		Next
		
	      If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micFail,"Web_ListExtendedSelect","Item: " & strVariable & " was not selected within the list box" & objKey )
		    Web_ListExtendedSelect = False
		  Else
			Call AR_AddExecuteLinetoReport(micPass,"Web_ListExtendedSelect","Item: " & strVariable & " was selected in the list box" & objKey )						
		  End If
	    		
	Else
		Web_ListExtendedSelect = False
		Call AR_AddExecuteLinetoReport(micFail,"Web_ListExtendedSelect" ,"Following error occured : " & Err.Description)
	End If	
'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_ListExtendedSelect")	
			End If	
		Set objControl = Nothing

End Function

'#####################################################################
'Function:		    Web_VerifyTextInWebTable
'Date:				27-01-2016
'Author:			Deepak Parari
'
'Purpose:           Verify the value in WebTable Cell.
'Parameters:	    TestScript Array, TestScript Row number, Variable should have table row number, Column number and expected text value seperated by ';'
'#####################################################################
Function Web_VerifyTextInWebTable(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim strVariable
Dim objKey
Dim strScreenshot
Dim strValueArray
Dim strRowNo
Dim strColNo
Dim strExpectedText
Dim strActualText


Web_VerifyTextInWebTable = False
'Get the variables from the array.
strVariable = Data(arrTestScriptArray(strRow,4))
strScreenshot = arrTestScriptArray(strRow,7)

strValueArray = Split(strVariable, "|")
strRowNo = strValueArray(0)
strColNo = strValueArray(1)
strExpectedText = strValueArray(2)

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)
		
		Set objControl = Eval(objControl)
			
	If Err.Number = 0 Then
		'Perform the required operation on the object.
		 Web_VerifyTextInWebTable = True
		 strActualText = objControl.GetCellData(strRowNo, strColNo)
	      If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micFail,"Web_VerifyTextInWebTable","Error in retrieving the text from the table " & objKey & ", Row: " & strRowNo & "Column: " & strColNo )
		    Web_VerifyTextInWebTable = False
		  Else
		    If Trim(strActualText) <> Trim(strExpectedText) Then
			    Call AR_AddExecuteLinetoReport(micFail,"Web_VerifyTextInWebTable","Value in the table " & objKey & ", Row: " & strRowNo & "Column: " & strColNo & " : '" & strActualText & "' does not match the expected value : " & strExpectedText )
			Else
			     Call AR_AddExecuteLinetoReport(micPass,"Web_VerifyTextInWebTable","Value in the table " & objKey & ", Row: " & strRowNo & "Column: " & strColNo & " : '" & strActualText & "' matches the expected value : " & strExpectedText )
			End If
		 End If
	Else
		Web_VerifyTextInWebTable = False
		Call AR_AddExecuteLinetoReport(micFail,"Web_VerifyTextInWebTable" ,"Following error occured : " & Err.Description)
	End If
'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_VerifyTextInWebTable")	
			End If	
		Set objControl = Nothing

End Function

'#####################################################################
'Function:		    Web_VerifyPartialTextInWebTable
'Date:				27-01-2016
'Author:			Deepak Parari
'
'Purpose:           Verify the partial value in WebTable Cell.
'Parameters:	    TestScript Array, TestScript Row number, Variable should have table row number, Column number and expected text value seperated by ';'
'#####################################################################
Function Web_VerifyPartialTextInWebTable(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim strVariable
Dim objKey
Dim strScreenshot
Dim strValueArray
Dim strRowNo
Dim strColNo
Dim strExpectedText
Dim strActualText


Web_VerifyPartialTextInWebTable = False
'Get the variables from the array.
strVariable = Data(arrTestScriptArray(strRow,4))
strScreenshot = arrTestScriptArray(strRow,7)

strValueArray = Split(strVariable, "|")
strRowNo = strValueArray(0)
strColNo = strValueArray(1)
strExpectedText = strValueArray(2)

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)
		
		Set objControl = Eval(objControl)
			
	If Err.Number = 0 Then
		'Perform the required operation on the object.
		 Web_VerifyPartialTextInWebTable = True
		 strActualText = objControl.GetCellData(strRowNo, strColNo)
		 strActualText = Ucase(strActualText)		
		 strExpectedText = Ucase(strExpectedText)
	      If Err.Number <> 0 Then
		    Web_VerifyPartialTextInWebTable = False
			Call AR_AddExecuteLinetoReport(micFail,"Web_VerifyPartialTextInWebTable","Error in retrieving the text from the table " & objKey & ", Row: " & strRowNo & "Column: " & strColNo )
		  Else
		    If Instr(strActualText,strExpectedText) > 0 Then
			    Call AR_AddExecuteLinetoReport(micPass,"Web_VerifyPartialTextInWebTable","Value in the table " & objKey & ", Row: " & strRowNo & "Column: " & strColNo & " : '" & strActualText & "' matches the expected value : " & strExpectedText )
			Else
			     Call AR_AddExecuteLinetoReport(micFail,"Web_VerifyPartialTextInWebTable","Value in the table " & objKey & ", Row: " & strRowNo & "Column: " & strColNo & " : '" & strActualText & "' does not match the expected value : " & strExpectedText )
			End If	 
		  End If	
	Else
		Web_VerifyPartialTextInWebTable = False
		Call AR_AddExecuteLinetoReport(micFail,"Web_VerifyPartialTextInWebTable" ,"Following error occured : " & Err.Description)
	End If
'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_VerifyPartialTextInWebTable")
			End If	
		Set objControl = Nothing

End Function
'#####################################################################
'Function:		    Web_VerifyWebElement
'Date:				07-03-2016
'Author:			Deepak Parari
'
'Purpose:           Validate if Web Element is found.
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################

Function Web_VerifyWebElement(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim objKey
Dim strScreenshot


Web_VerifyWebElement = False
'Get the variables from the array.
strScreenshot = arrTestScriptArray(strRow,7)

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
	 
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)	
	
		Set objControl = Eval(objControl)

	     If Err.Number = 0 Then
		     Web_VerifyWebElement = True
		     If (objControl.Exist=0) Or (objControl.Exist=False) Then		     
			    Call AR_AddExecuteLinetoReport(micFail,"Web_VerifyWebElement" ,"WebElement" & objKey & " does not exist." )	
		    Else
			    Call AR_AddExecuteLinetoReport(micPass,"Web_VerifyWebElement" ,"WebElement " & objKey & " exists." )			    
		    End If
		Else
		Web_VerifyWebElement = False
		Call AR_AddExecuteLinetoReport(micFail,"Web_VerifyWebElement" ,"Following error occured : " & Err.Description)
	    End If
		
		 'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_VerifyWebElement")	
			End If
		Set objControl = Nothing
	    
End Function
'#####################################################################
'Function:		    CloseWindowOrBrowser
'Date:				08-03-2016
'Author:			Deepak Parari
'
'Purpose:           Close the mentioned Window or Browser.
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################
Function CloseWindowOrBrowser(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim objKey
Dim strScreenshot
Dim strWinName


CloseWindowOrBrowser = False
'Get the variables from the array.
strScreenshot = arrTestScriptArray(strRow,7)

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)
		
		Set objControl = Eval(objControl)
		
If err.Number = 0 Then
   strWinName = objControl.GetRoProperty("title")
   If Trim(strWinName) <> "HP Application Lifecycle Management 12.01" Then
   'Close the window/browser.
     'objControl.close
     SystemUtil.CloseProcessByName("IEXPLORE.EXE")
	  'Unable to close window/browser
			If (Err.Number <> 0) Then
			Call AR_AddExecuteLinetoReport(micFail,"CloseWindowOrBrowser" ,"Unable to close the window" & objKey & " ." )
			Else
			Call AR_AddExecuteLinetoReport(micPass,"CloseWindowOrBrowser" ,"The window" & objKey & " has been closed." )
			CloseWindowOrBrowser = True
            End If
	Else
    CloseWindowOrBrowser = False
	Call AR_AddExecuteLinetoReport(micFail,"CloseWindowOrBrowser" ,"Following error occured : " & Err.Description)
	End If
	'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_VerifyWebElement")	
			End If
	Set objControl = Nothing
	
 End If	
 End Function

'#####################################################################
'Function:		    Web_VerifyObjectProperties
'Date:				14-03-2016
'Author:			Deepak Parari
'
'Purpose:           To validate the run time Object Properties.
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################
Function Web_VerifyObjectProperties(arrTestScriptArray, strRow)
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

Web_VerifyObjectProperties = False
'Get the variables from the array.
strVariable = Data(arrTestScriptArray(strRow,4)) 'Expected property value
strScreenshot = arrTestScriptArray(strRow,7) 
strValProperty = arrTestScriptArray(strRow,6) ' Property to be validated like text/visible/enabled etc

'Check if value to be verfied is not given or BLANK.
If strVariable = "" Or strValProperty = "" Then
		Web_VerifyObjectProperties = True
		Call AR_AddExecuteLinetoReport(micWarning,"Web_VerifyObjectProperties" ,"Expected value or property to be validated not given.")
		Exit Function
ElseIf UCase(strVariable) = "BLANK" or UCase(strValProperty) = "BLANK" Then
		strVariable = ""
End If

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)
		
		Set objControl = Eval(objControl)

arrVariable = Split(strVariable,"|")
arrValProperty = Split(strValProperty,"|")

If UBound(arrVariable) = Ubound(arrValProperty) Then
   For i = 0 to  UBound(arrValProperty)  
     strActualValue = objControl.GetROProperty(arrValProperty(i))  
     If err.Number = 0 Then
		If Len(strActualValue) <> 0 Then	  
			If strActualValue = arrVariable(i) Then		   
				Call AR_AddExecuteLinetoReport(micPass,"Web_VerifyObjectProperties" ,"Value retrieved from object property: " & strActualValue & "matches with the expected value: " & arrVariable(i) & " for property: " & arrValProperty(i) & "for object " & objKey)
				Web_VerifyObjectProperties = True
			Else
				Call AR_AddExecuteLinetoReport(micFail,"Web_VerifyObjectProperties" ,"Value retrieved from object property: " & strActualValue & "does not match with the expected value: " & arrVariable(i) & " for property: " & arrValProperty(i) & "for object " & objKey)
				Web_VerifyObjectProperties = True
			End If
		Else
			Call AR_AddExecuteLinetoReport(micWarning,"Web_VerifyObjectProperties" ,"No value retrieved from the object property:  " & arrValProperty(i) )
			Web_VerifyObjectProperties = True
		End If
	Else
		Call AR_AddExecuteLinetoReport(micFail,"Web_VerifyObjectProperties" ,"Following error occured : " & Err.Description)
		Web_VerifyObjectProperties = False
	End If	
   Next  
Else
	Call AR_AddExecuteLinetoReport(micWarning,"Web_VerifyObjectProperties" ,"Please check the order of properties to be validated and its expected values" )
	Web_VerifyObjectProperties = False
End If

'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_VerifyObjectProperties")	
			End If
Set objControl = Nothing		
		
		
End Function 

'#####################################################################
'Function:		    WaitPropertyForObject
'Date:				17-03-2016
'Author:			Deepak Parari
'
'Purpose:           Wait for the object for a specifed amount of time.
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################

Public Function WaitPropertyForObject(arrTestScriptArray, strRow)

Dim Control 'Store the dictionary item 
Dim obControl 'To set the object control.
Dim strValProperty
Dim strVariable
Dim strExpValue
Dim objKey
Dim strScreenshot
Dim arrVariable
Dim strActualResult

WaitPropertyForObject = False
'Get the variables from the array.
strVariable = arrTestScriptArray(strRow,4) 'Expected property value and time out 
strScreenshot = arrTestScriptArray(strRow,7) 
strValProperty = arrTestScriptArray(strRow,6) ' Property to be validated

'Check if value to be verfied is not given or BLANK.
If strVariable = "" Or strValProperty = "" Then
		WaitPropertyForObject = True
		Call AR_AddExecuteLinetoReport(micWarning,"WaitPropertyForObject" ,"Expected value or property to be validated not given.")
		Exit Function
ElseIf UCase(strVariable) = "BLANK" or UCase(strValProperty) = "BLANK" Then
		strVariable = ""
End If

arrVariable = Split(strVariable,"|")
strExpValue = arrVariable(0)
intTimeout = arrVariable(1)

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
'Check if the Key exists in the dictioanry object.
If GEN_ORM_dict_obj.Exists(objKey) Then
   Control = GEN_ORM_dict_obj.Item(objKey)
Else
   gintError = ObjectVariableNotFoundError		
End If		
Set ObControl = Eval(Control)

strActualResult = ObControl.WaitProperty(strValProperty, strExpValue, intTimeout)

WaitPropertyForObject = True
If Ucase(strActualResult) = "TRUE" Then
   Call AR_AddExecuteLinetoReport(micDone,"WaitPropertyForObject" ,"WaitProperty for Object " & objKey & " verified with following parameters :" & "Property to be validated: " & strValProperty & " with expected value: " & strExpValue)   
Else
  Call AR_AddExecuteLinetoReport(micWarning,"WaitPropertyForObject" ,"WaitProperty for Object " & objKey & " failed with following parameters :" & "Property to be validated: " & strValProperty & " with expected value: " & strExpValue)
End If
'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"WaitPropertyForObject")	
			End If
Set objControl = Nothing
End Function

'#####################################################################
'Function:		    StoreRunTimeData
'Date:				17-03-2016
'Author:			Deepak Parari
'
'Purpose:           To store RunTimeData into an env variable.
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################
Public Function StoreRunTimeData(arrTestScriptArray, strRow)
On Error Resume Next
StoreRunTimeData = False

strColumnName = arrTestScriptArray(strRow,4) 'Env variable name.
strValProperty = arrTestScriptArray(strRow,6) 'Object property value to be stored in the Env variable.

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)
		
	 Set objControl = Eval(objControl)
'Get the value to be stored in env variable from the object. 
	objControl.Highlight
	 SetValue = objControl.GetROProperty(strValProperty)
	 Environment.Value(strColumnName) = trim(SetValue) 'Store the value in an env variable.
		
If err.Number <> 0 Then
    Call AR_AddExecuteLinetoReport(micFail,"StoreRunTimeData" ,"The value :" & strColumnName & " could not be stored as Env Variable due to the following error: " & Err.Description & ".")
Else
   Call AR_AddExecuteLinetoReport(micPass,"StoreRunTimeData" ,"The value :" & trim(SetValue) & " is stored as Env Variable: " & strColumnName & ".")
End If

StoreRunTimeData = True

End Function

'#####################################################################
'Function:		    Web_FillTextRunTime
'Date:				17-03-2016
'Author:			Deepak Parari
'
'Purpose:           To enter RunTimeData into an text field.
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################

Public Function Web_FillTextRunTime(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim strVariable
Dim objKey
Dim strScreenshot

Web_FillTextRunTime = False
'Get the variables from the env variable.
strVariable = Environment.Value(arrTestScriptArray(strRow,4))

strScreenshot = arrTestScriptArray(strRow,7)
'Check if variable is present.
If strVariable = "" Then
	Web_FillTextRunTime = True
	Call AR_AddExecuteLinetoReport(micWarning,"Web_FillTextRunTime" ,"Environemnt variable value not present.")
	Exit Function
End If

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)	

Set objControl = Eval(objControl)
			
If Err.Number = 0 Then
		objControl.Set strVariable
		Web_FillTextRunTime = True
		If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micFail,"Web_FillTextRunTime" ,"The value :" & strVariable & " was not entered in the Textbox: " & objKey)
		Else
			Call AR_AddExecuteLinetoReport(micPass,"Web_FillTextRunTime" ,"The value : " & strVariable & " is entered in the textbox: " & objKey )
		End If
Else
		Web_FillTextRunTime = False
		Call AR_AddExecuteLinetoReport(micFail,"Web_FillTextRunTime" ,"Following error occured : " & Err.Description)
End If
'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_FillTextRunTime")	
			End If
Set objControl = Nothing		
				
End Function

'#####################################################################
'Function:		    FUN_Response
'Date:				17-03-2016
'Author:			Deepak Parari
'
'Purpose:           Example function to modify and store back a env variable.
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################
Function FUN_Response(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim strVariable
Dim objKey
Dim strScreenshot

FUN_Response = True

'Get the variables from the Env Variable.
strVariable = Environment.Value(arrTestScriptArray(strRow,4))

'Code to modify the value and store back the value.
strVariable = Replace(strVariable,".","")
strVariable = Trim(strVariable)
Environment.Value(arrTestScriptArray(strRow,4)) = strVariable

strScreenshot = arrTestScriptArray(strRow,7)

Call AR_AddExecuteLinetoReport(micDone,"FUN_Response" ,"The value :" & strVariable & " is stored back in Env Variable: " & arrTestScriptArray(strRow,4)& ".")

'Take screenshot if required
    If  strScreenshot <> "" Then
		Call GEN_CreateScreenShot(micDone,"FUN_Response")	
	End If

End Function
'#####################################################################
'Function:		    Web_OpenTab
'Date:				16-04-2016
'Author:			Suryakant Prasad
'Reviewer           Deepak Parari
'Purpose:           Open URL in new Tab
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################
Function Web_OpenTab(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim strVariable
Dim objKey
Dim strScreenshot
Dim arrVariables
Dim strBrowser
Dim strApp


Web_OpenTab = False
'Get the variables from the array.
strVariable = Data(arrTestScriptArray(strRow,4))
arrVariables = Split(strVariable,"|")
strBrowser = arrVariables(0)
strApp = arrVariables(1)
strScreenshot = arrTestScriptArray(strRow,7)
	
Select Case strBrowser
	 Case "IE"
	 Set WshShell = CreateObject("WScript.Shell") 
	 WshShell.Run strApp
	   If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micFail,"Web_OpenTab" ,"Error in opening the application.Please enter correct URL. UFT error :- "&Err.Description)
	   Else
			Call AR_AddExecuteLinetoReport(micPass,"Web_OpenTab" ,"The browser with URL '" & strApp & "' has been launched" )
	   End If			
'Take screenshot if required
	   If  strScreenshot <> "" Then
			Call GEN_CreateScreenShot(micDone,"Web_OpenTab")	
	   End If
		  
	 Case "FF"
	 'Set WshShell = CreateObject("WScript.Shell") 
	 'WshShell.Run strApp
	 SystemUtil.Run "firefox.exe",strApp
	   If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micFail,"Web_OpenTab" ,"Error in opening the application.Please enter correct URL. UFT error :- "&Err.Description)
	   Else
			Call AR_AddExecuteLinetoReport(micPass,"Web_OpenTab" ,"The browser with URL '" & strApp & "' has been launched" )
	   End If			
'Take screenshot if required
	   If  strScreenshot <> "" Then
			Call GEN_CreateScreenShot(micDone,"Web_OpenTab")	
	   End If
	 
	 Case "GC"
	 Set WshShell = CreateObject("WScript.Shell") 
	 WshShell.Run strApp
	   If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micFail,"Web_OpenTab" ,"Error in opening the application.Please enter correct URL. UFT error :- "&Err.Description)
	   Else
			Call AR_AddExecuteLinetoReport(micPass,"Web_OpenTab" ,"The browser with URL '" & strApp & "' has been launched" )
	   End If
'Take screenshot if required
	   If  strScreenshot <> "" Then
			Call GEN_CreateScreenShot(micDone,"Web_OpenTab")	
	   End If
	   
     Case Else
            Call AR_AddExecuteLinetoReport(micFail,"Web_OpenTab" ,"Error in Snippet usage. Please check usage of Keyword.")       
'Take screenshot if required
	   If  strScreenshot <> "" Then
		    Call GEN_CreateScreenShot(micDone,"Web_OpenTab")	
	   End If
	   gintError = KeywordError
	   
End Select
Web_OpenTab = True		
End Function 

'#####################################################################
'Function:		    Wait_Time
'Date:				16-04-2016
'Author:			Suryakant Prasad
'Reviewer			Deepak Parari
'Purpose:           Provides wait to execution
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################
Function Wait_Time(arrTestScriptArray, strRow)
On Error Resume Next

Dim waitTime
Dim strScreenshot

Wait_Time = False
'Get the variables from the array.
waitTime = arrTestScriptArray(strRow,4)
strScreenshot = arrTestScriptArray(strRow,7)

wait(waitTime)
Call AR_AddExecuteLinetoReport(micPass,"Wait_Time" ,"The browser waited for " & waitTime & " seconds" )

'Take screenshot if required
    If  strScreenshot <> "" Then
		Call GEN_CreateScreenShot(micDone,"Wait_Time")	
	End If

Wait_Time = True		
End Function 

'#####################################################################
'Function:		    Web_FillEdResponseRunTime
'Date:				24-04-2016
'Author:			Suryakant Prasad
'Reviewer			Deepak Parari
'Purpose:           To enter Edentifier Response RunTimeData into an text field.
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################

Public Function Web_FillEdResponseRunTime(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim strVariable
Dim objKey
Dim strScreenshot
Dim response

Web_FillEdResponseRunTime = False
'Get the variables from the env variable.
strVariable = Environment.Value(arrTestScriptArray(strRow,4))
response = Split(strVariable,"...")

strScreenshot = arrTestScriptArray(strRow,7)
'Check if variable is present.
If strVariable = "" Then
	Web_FillEdResponseRunTime = True
	Exit Function
End If

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)	

Set objControl = Eval(objControl)
			
If Err.Number = 0 Then
		objControl.Set response(1)
		Web_FillEdResponseRunTime = True
		If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micFail,"Web_FillEdResponseRunTime" ,"The value :" & strVariable & " was not entered in the Textbox: " & objKey)
		Else
			Call AR_AddExecuteLinetoReport(micPass,"Web_FillEdResponseRunTime" ,"The value : " & strVariable & " is entered in the textbox: " & objKey )
		End If
Else
		Web_FillEdResponseRunTime = False
		Call AR_AddExecuteLinetoReport(micFail,"Web_FillEdResponseRunTime" ,"Following error occured : " & Err.Description)
End If
'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_FillEdResponseRunTime")	
			End If
Set objControl = Nothing		
				
End Function

'#####################################################################
'Function:		    Web_ForWhomSelect
'Date:				01-05-2016
'Author:			Suryakant Prasad
'Reviewer			Deepak Parari
'Purpose:           To select a Given name from FromWhom dropdown.
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################

Public Function Web_ForWhomSelect(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim strVariable
Dim objKey
Dim strScreenshot
Dim index
Dim actualName
Dim object

Web_ForWhomSelect = False
'Get the variables from the array.
strVariable = Data(arrTestScriptArray(strRow,4))
strScreenshot = arrTestScriptArray(strRow,7)

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)	

Set objControl = Eval(objControl)
			
If Err.Number = 0 Then
		index = 0
		Do 
			Set object = Description.Create			
			object("class").value = "mcf-tl mcf-string-truncation"
			object("index").value = index			
			object("html tag").value = "H4"
			actualName = objControl.WebElement(object).GetROProperty("innertext")
			index = index + 1			
		Loop Until Instr(actualName,strVariable)>0 or index>100
		
		If objControl.WebElement(object).Exist Then
	           	objControl.WebElement(object).Click
	    End If
				
		Web_ForWhomSelect = True
		If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micFail,"Web_ForWhomSelect" ,"The name :" & strVariable & " was not selected from: " & objKey)
		Else
			Call AR_AddExecuteLinetoReport(micPass,"Web_ForWhomSelect" ,"The name : " & strVariable & " is selected from: " & objKey )
		End If
Else
		Web_ForWhomSelect = False
		Call AR_AddExecuteLinetoReport(micFail,"Web_ForWhomSelect" ,"Following error occured : " & Err.Description)
End If
'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_ForWhomSelect")	
			End If
Set objControl = Nothing		
				
End Function
'---------------------------------------------------------------------------------------
Function Web_Fill_Usr_Pswd(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim strVariable
Dim objKey
Dim strScreenshot
Dim userName
Dim passWord
Dim wshell


Web_Fill_Usr_Pswd = False
'Get the variables from the array.
strVariable = arrTestScriptArray(strRow,4)
strVariable = Split(strVariable,",")
userName = Data(strVariable(0))
passWord = Data(strVariable(1))

strScreenshot = arrTestScriptArray(strRow,7)

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)	

Set objControl = Eval(objControl)


If Err.Number = 0 Then
		objControl.Click
		Set wshell = CreateObject("WScript.Shell")
		wshell.SendKeys(userName)
		wshell.SendKeys("{TAB}")
		wshell.SendKeys(passWord)
		wshell.SendKeys("{TAB}")
		wshell.SendKeys("{ENTER}")
		Web_Fill_Usr_Pswd = True
		If Err.Number <> 0 Then
			Call AR_AddExecuteLinetoReport(micFail,"Web_Fill_Usr_Pswd" ,"The value :" & strVariable & " was not entered in the Textbox: " & objKey)
		Else
			Call AR_AddExecuteLinetoReport(micPass,"Web_Fill_Usr_Pswd" ,"The value : " & strVariable & " is entered in the textbox: " & objKey )
		End If
Else
		Web_Fill_Usr_Pswd = False
End If
'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_Fill_Usr_Pswd")	
			End If
Set objControl = Nothing		


End Function

'#####################################################################
'Function:		    Web_VerifyWebElement_Custom
'Date:				07-03-2016
'Author:			Pranoy Prabhakar
'
'Purpose:           Validate if Web Element is found.
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################

Function Web_VerifyWebElement_Custom(arrTestScriptArray, strRow)
On Error Resume Next

Dim objControl
Dim objKey
Dim strScreenshot


Web_VerifyWebElement_Custom = False
'Get the variables from the array.
strScreenshot = arrTestScriptArray(strRow,7)

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)

' Call the function to get the object control 	 
	 objControl = GetObjectvalue_Custom(objKey)	

		Set objControl = Eval(objControl)

	     If Err.Number = 0 Then
		     Web_VerifyWebElement_Custom = True
		     If (objControl.Exist=0) Or (objControl.Exist=False) Then		     
			    Call AR_AddExecuteLinetoReport(micFail,"Web_VerifyWebElement_Custom" ,"WebElement" & objKey & " does not exist." )	
		    Else
			    Call AR_AddExecuteLinetoReport(micPass,"Web_VerifyWebElement_Custom" ,"WebElement " & objKey & " exists." )			    
		    End If
		Else
		Web_VerifyWebElement_Custom = False
		Call AR_AddExecuteLinetoReport(micPass,"Web_VerifyWebElement_Custom" ,"Following error occured : " & Err.Description)
	    End If

		 'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_VerifyWebElement_Custom")	
			End If
		Set objControl = Nothing

End Function


'#####################################################################
'Function:		    GetObjectvalue_Custom
'Date:				12-02-2016
'Author:			Pranoy Prabhakar
'
'Purpose:           Gets the Object description from the Object Disctionary
'Parameters:	    Key - Unique Object identifier.
'#####################################################################

Public Function GetObjectvalue_Custom(Key)

Dim Control 'Store the dictionary item 
Dim obControl 'To set the object control.

'Check if the Key exists in the dictioanry object.
If GEN_ORM_dict_obj.Exists(Key) Then
   Control = GEN_ORM_dict_obj.Item(Key)
Else
   gintError = ObjectVariableNotFoundError		
End If		

'##########Updated for Mainframes - Prachi Malviya ########
'Eval(Control) doesnt work in case of Mainframes screens hence if condition	
If left(Key,3) = "MF_" Then
	GetObjectvalue_Custom = Control
Else
	Set ObControl = Eval(Control)
	'Check if the object is available.	

	If ObControl.Exist = False Then
   		Call AR_AddExecuteLinetoReport(micPass,"GetObjectvalue_Custom" ,"Object was not found: " & Key)	
   		' Call to be taken to stop the test or proceed with next step.
   	Else 
  		 'Set the fuction output
   		GetObjectvalue_Custom = Control
	End If

End If

End Function

'#####################################################################
'Function:		    Web_OpenTab_cust
'Date:				16-04-2016
'Author:			Suryakant Prasad
'Reviewer           Deepak Parari
'Purpose:           Open URL in new Tab
'Parameters:	    TestScript Array, TestScript Row number
'#####################################################################
'Function Web_OpenTab_cust(arrTestScriptArray, strRow)
'On Error Resume Next
'
'Dim objControl
'Dim strVariable
'Dim objKey
'Dim strScreenshot
'Dim arrVariables
'Dim strBrowser
'Dim strApp
'
'
'Web_OpenTab_cust = False
''Get the variables from the array.
'strVariable = Data(arrTestScriptArray(strRow,4))
'arrVariables = Split(strVariable,"|")
'strBrowser = arrVariables(0)
'strApp = arrVariables(1)
'strScreenshot = arrTestScriptArray(strRow,7)
'	
'Select Case strBrowser
'	 Case "IE"
'	 Set WshShell = CreateObject("WScript.Shell") 
'	 WshShell.Run strApp
'	   If Err.Number <> 0 Then
'			Call AR_AddExecuteLinetoReport(micFail,"Web_OpenTab_cust" ,"Error in opening the application.Please enter correct URL. UFT error :- "&Err.Description)
'	   Else
'			Call AR_AddExecuteLinetoReport(micPass,"Web_OpenTab_cust" ,"The browser with URL '" & strApp & "' has been launched" )
'	   End If			
''Take screenshot if required
'	   If  strScreenshot <> "" Then
'			Call GEN_CreateScreenShot(micDone,"Web_OpenTab_cust")	
'	   End If
'		  
'	 Case "FF"
'	 'Set WshShell = CreateObject("WScript.Shell") 
'	 'WshShell.Run "firefox.exe -setDefaultBrowser" , strApp
'	 SystemUtil.Run "firefox.exe" , strApp
''	 WshShell.Run strApp
'	 'Set WshShell = Nothing 
'	   If Err.Number <> 0 Then
'			Call AR_AddExecuteLinetoReport(micFail,"Web_OpenTab_cust" ,"Error in opening the application.Please enter correct URL. UFT error :- "&Err.Description)
'	   Else
'			Call AR_AddExecuteLinetoReport(micPass,"Web_OpenTab_cust" ,"The browser with URL '" & strApp & "' has been launched" )
'	   End If			
''Take screenshot if required
'	   If  strScreenshot <> "" Then
'			Call GEN_CreateScreenShot(micDone,"Web_OpenTab")	
'	   End If
'	 
'	 Case "GC"
'	 Set WshShell = CreateObject("WScript.Shell") 
'	 WshShell.Run strApp
'	   If Err.Number <> 0 Then
'			Call AR_AddExecuteLinetoReport(micFail,"Web_OpenTab" ,"Error in opening the application.Please enter correct URL. UFT error :- "&Err.Description)
'	   Else
'			Call AR_AddExecuteLinetoReport(micPass,"Web_OpenTab" ,"The browser with URL '" & strApp & "' has been launched" )
'	   End If
''Take screenshot if required
'	   If  strScreenshot <> "" Then
'			Call GEN_CreateScreenShot(micDone,"Web_OpenTab")	
'	   End If
'	   
'     Case Else
'            Call AR_AddExecuteLinetoReport(micFail,"Web_OpenTab" ,"Error in Snippet usage. Please check usage of Keyword.")       
''Take screenshot if required
'	   If  strScreenshot <> "" Then
'		    Call GEN_CreateScreenShot(micDone,"Web_OpenTab")	
'	   End If
'	   gintError = KeywordError
'	   
'End Select
'Web_OpenTab = True		
'End Function 

Function Web_VerifyObjectProperties_Cust(arrTestScriptArray, strRow)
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

Web_VerifyObjectProperties_Cust = False
'Get the variables from the array.
strVariable = Data(arrTestScriptArray(strRow,4)) 'Expected property value
strScreenshot = arrTestScriptArray(strRow,7) 
strValProperty = arrTestScriptArray(strRow,6) ' Property to be validated like text/visible/enabled etc

'Check if value to be verfied is not given or BLANK.
If strVariable = "" Or strValProperty = "" Then
		Web_VerifyObjectProperties = True
		Call AR_AddExecuteLinetoReport(micWarning,"Web_VerifyObjectProperties_Cust" ,"Expected value or property to be validated not given.")
		Exit Function
ElseIf UCase(strVariable) = "BLANK" or UCase(strValProperty) = "BLANK" Then
		strVariable = ""
End If

'Get Object from Dictionary
	 objKey = arrTestScriptArray(strRow,5)
' Call the function to get the object control 	 
	 objControl = GetObjectvalue(objKey)
		
		Set objControl = Eval(objControl)

arrVariable = Split(strVariable,"|")
arrValProperty = Split(strValProperty,"|")

If UBound(arrVariable) = Ubound(arrValProperty) Then
   For i = 0 to  UBound(arrValProperty)  
     strActualValue = objControl.GetROProperty(arrValProperty(i))  
     If err.Number <> 0 Then
		If Len(strActualValue) <> 0 Then	  
			If strActualValue = arrVariable(i) Then		   
				Call AR_AddExecuteLinetoReport(micPass,"Web_VerifyObjectProperties_Cust" ,"Value retrieved from object property: " & strActualValue & "matches with the expected value: " & arrVariable(i) & " for property: " & arrValProperty(i) & "for object " & objKey)
				Web_VerifyObjectProperties = True
			Else
				Call AR_AddExecuteLinetoReport(micPass,"Web_VerifyObjectProperties_Cust" ,"Value retrieved from object property: " & strActualValue & "does not match with the expected value: " & arrVariable(i) & " for property: " & arrValProperty(i) & "for object " & objKey)
				Web_VerifyObjectProperties = True
			End If
		Else
			Call AR_AddExecuteLinetoReport(micWarning,"Web_VerifyObjectProperties_Cust" ,"No value retrieved from the object property:  " & arrValProperty(i) )
			Web_VerifyObjectProperties = True
		End If
	Else
		Call AR_AddExecuteLinetoReport(micPass,"Web_VerifyObjectProperties_Cust" ,"Following error occured : " & Err.Description)
		Web_VerifyObjectProperties = False
	End If	
   Next  
Else
	Call AR_AddExecuteLinetoReport(micWarning,"Web_VerifyObjectProperties_Cust" ,"Please check the order of properties to be validated and its expected values" )
	Web_VerifyObjectProperties = False
End If

'Take screenshot if required
		  	If  strScreenshot <> "" Then
						Call GEN_CreateScreenShot(micDone,"Web_VerifyObjectProperties")	
			End If
Set objControl = Nothing		
		
		
End Function 

## GEn_function

'#####################################################################
' General function Library
'
' Created 12-10-2015 by Harold van Geenhuizen
'
' Functions Included
' - Public Function GEN_WaitForObject (objObjectToWaitFor, intTimeOut, blnScreenshot, intError)
' - Public Function GEN_CreateScreenShot
' - Public Function GEN_LaunchBrowserIE(strURL)
' - Public Function GEN_LaunchBrowserFF(strURL)
' - Public Function GEN_LaunchBrowserGC(strURL)
' - Public Function GEN_GetTodayDateTime
' - Sub GEN_GetResourceFromALMAndStoreLocal(strResourceName,strSaveLocation)
' - Sub GEN_SaveResourceToALM(strALMResourceName,strFileResourceName,strFileLocation,strResourceType,strOpt)
' - Public Function GEN_LaunchVugen(strScript)
'
'Changes:
' Deleted - Public Function GEN_InitializeTest on 09-03-2016 by Deepak P
' Deleted - Public Function GEN_ReadTestDataFile on 09-03-2016 by Deepak P
' Deleted - Public Function GEN_LoadObjectSheet on 09-03-2016 by Deepak P
'
'#####################################################################
Option Explicit

'#####################################################################
' Declarations
'#####################################################################
Dim gintError 											'Global error variable
Dim gintBitMapCounter								'Global for screenshots counter
Dim gstrPath												'Global for path
Dim gobjCurrentScenarioName					'Global for test scenario name
Dim gobjCurrentTestName							'Global for test set name
Dim gstrReport											'Global for test report format
Dim gintReportLineCount							'Global for reports line counter
Dim gobjXLSFile 										'Global for Excel report file
Dim gobjXLSSheet										'Global for Excel report worksheet
Dim gobjXLSWorkBook									'Global for Excel report workbook
Dim gstrResultFileName							'Global for report file name	
Dim gblnALMSource										'Global to indicate ALM sources
Dim gstrBrowser											'Global for browser usage
Dim gblnSnippetProcessing						'Global to indicate snippet processing
Dim gstrApplicationFile							'Global for application file name
Dim gstrObjectFile									'Global for application object file name
Dim gstrTestDataFile								'Global for test data file name
Dim garrTestData()									'Global for the testdata array
Dim gintIteration										'Global for the iteration count

'#####################################################################
' Constants
'#####################################################################
Public Const BrowserIE 						= "IE"
Public Const BrowserFirefox 			= "FF"
Public Const BrowserChrome 				= "GC"

'#####################################################################
'Function:			Wait for Object
'Date:					12-09-2015
'Author:				Harold van Geenhuizen
'
'Parameters:
' objObjectToWaitFor 	- The object to wait for
'	intTimeOut					-	Maximal waiting time
'	blnScreenshot				-	Yes or No a screenshot when the object is
'												found
'	intError						-	Errorcode if object not found,
'												other NoError
'#####################################################################
Public Function GEN_WaitForObject (objObjectToWaitFor, intTimeOut, blnScreenshot, intObjectError)

Dim bFound
Dim intTimeOutCounter

GEN_WaitForObject = False 
bFound = False

Do While bFound = False
	'If	the object exists
	If objObjectToWaitFor.Exist(1) Then
		bfound = True
		Reporter.ReportEvent MicDone, "Object found", "The " &  objObjectToWaitFor.ToString & "object is found"
		'If a screenshot is requested
		If blnScreenshot Then
			Call GEN_CreateScreenShot(micDone, "The " &  objObjectToWaitFor.ToString & "object is found")
		End If
		GEN_WaitForObject = True 
	Else
		Wait(0.5)	
		intTimeOutCounter = intTimeOutCounter + 1
		If intTimeOutCounter = intTimeOut Then
			gintError = intObjectError
			If blnScreenshot Then
				Call GEN_CreateScreenShot(MicWarning, "The " &  objObjectToWaitFor.ToString & " object is not found")
			End If
			Reporter.ReportEvent MicWarning, "Object not found", "The " &  objObjectToWaitFor.ToString & " object is not found"
			'step out of loop
			Exit Do
		End If		
	End If
Loop 

End Function

'#####################################################################
'Function:			Create a screenshot
'Date:					12-09-2015
'Author:				Harold van Geenhuizen
'
'Parameters:
' gobjCurrentTSTestSetTestName 	- The test  name
'#####################################################################
Public Function GEN_CreateScreenShot(strStatus, strScreenShotText)

'If mid(TEST_SCENARIO_NAME,1,3) <> "MF_" Then
'GEN_CreateScreenShot = False ' assume Fail

'TODO put screenshot location in report when not Event reporter
'TODO location dir

'Create the screenshot
'gintBitMapCounter = gintBitMapCounter + 1
'Desktop.CaptureBitmap gobjCurrentTestName & gintBitMapCounter & ".bmp",True
'Reporter.ReportEvent strStatus, strScreenShotText,"Screenshot = " & gobjCurrentTestName & "_" & gintBitMapCounter &".bmp", gobjCurrentTestName & gintBitMapCounter & ".bmp" 

'GEN_CreateScreenShot = True

'Else

GEN_CreateScreenShot = False ' assume Fail

'Create the screenshot
gintBitMapCounter = gintBitMapCounter + 1
Desktop.CaptureBitmap Environment.Value("ResultsFolderName") & "\" & gintBitMapCounter & ".png",True
Reporter.ReportEvent strStatus, strScreenShotText,"Screenshot = " &  gintBitMapCounter &".png"

GEN_CreateScreenShot = True
	
'End If
End Function

'#####################################################################
'Function:			Launch Browser Internet Explorer
'Date:					12-09-2015
'Author:				Harold van Geenhuizen
'
'Parameters:
' strURL				The URL to navigate to
'#####################################################################
Public Function GEN_LaunchBrowserIE(strURL)
Dim objIExplorer

GEN_LaunchBrowserIE = False ' assume Fail

If Trim(strURL)="" Then
	strURL = "about:Blank"
End If

SystemUtil.Run "iexplore.exe", strURL

gstrBrowser = BrowserIE

GEN_LaunchBrowserIE = True

End Function

'#####################################################################
'Function:			Launch Browser Mozilla Firefox
'Date:					30-11-2015
'Author:				Harold van Geenhuizen
'
'Parameters:
' strURL				The URL to navigate to
'#####################################################################
Public Function GEN_LaunchBrowserFF(strURL)

GEN_LaunchBrowserFF = False ' assume Fail

If Trim(strURL)="" Then
	strURL = "about:Blank"
End If

SystemUtil.Run "firefox.exe", strURL

gstrBrowser = BrowserFirefox

GEN_LaunchBrowserFF = True

End Function

'#####################################################################
'Function:			Launch Browser Google Chrome
'Date:					27-11-2015
'Author:				Harold van Geenhuizen
'
'Parameters:
' strURL				The URL to navigate to
'#####################################################################
Public Function GEN_LaunchBrowserGC(strURL)

GEN_LaunchBrowserGC = False ' assume Fail

If Trim(strURL)="" Then
	strURL = "about:Blank"
End If

SystemUtil.Run "chrome.exe", strURL, , , 3

gstrBrowser = BrowserChrome

GEN_LaunchBrowserGC = True

End Function

'#####################################################################
'Function:			GetTodayDateTime
'Date:					04-11-2015
'Author:				Harold van Geenhuizen
'
'Parameters:	None
'Returns Date and time 
'#####################################################################
Public Function GEN_GetTodayDateTime

Dim dateToday
Dim timeToday
Dim strMonth
Dim strDay
Dim strHour
Dim strMinute
Dim strSecond

dateToday = Now()
strMonth = Month(dateToday)
strDay = Day(dateToday)
strHour = Hour(dateToday)
strMinute = Minute(dateToday)
strSecond = Second(dateToday)

If Len(strMonth) = 1 Then
	strMonth = "0" & strMonth
End If
If Len(strDay) = 1 Then
	strDay = "0" & strDay
End If
If Len(strHour) = 1 Then
	strHour = "0" & strHour
End If
If Len(strMinute) = 1 Then
	strMinute = "0" & strMinute
End If
If Len(strSecond) = 1 Then
	strSecond = "0" & strSecond
End If

dateToday = Cstr(YEAR(dateToday)) & "_" & strMonth & "_" & strDay
timeToday = strHour & "_" & strMinute & "_" & strSecond

GEN_GetTodayDateTime = dateToday & "|" & timeToday

End Function


'#####################################################################
'Function:			QCGetResourceAndStoreLocal
'Date:					27-11-2015
'Author:				Harold van Geenhuizen
'
'Parameters:		- strResourceName
' 							- strSaveLocation
'#####################################################################
Sub GEN_GetResourceFromALMAndStoreLocal(strResourceName,strSaveLocation)

	Dim objALMConn
	Dim objResource
	Dim objFilter
	Dim objResourceList
	Dim objFile
	Dim FSO
	Dim strRename
	
	Set objALMConn = QCUtil.QCConnection
	Set objResource = objALMConn.QCResourceFactory
	Set objFilter = objResource.Filter
	objFilter.Filter("RSC_FILE_NAME") = strResourceName
	Set objResourceList = objFilter.NewList

	If objResourceList.Count = 1 Then
		Set objFile = objResourceList.Item(1)
		objFile.FileName = strResourceName
  	objFile.DownloadResource strSaveLocation, True
 	End If
		
	Set objALMConn = Nothing
	Set objResource = Nothing
	Set objFilter = Nothing
	Set objResourceList = Nothing
	Set objFile = Nothing
	
End Sub

'#####################################################################
'Function:			Save Resource To ALM
'Date:					27-11-2015
'Author:				Harold van Geenhuizen
'
'Parameters:		- strALMResourceName
'								- strFileResourceName
' 							- strFileLocation
'								- strResourceType
'								- strOpt
'#####################################################################
Sub GEN_SaveResourceToALM(strALMResourceName,strFileResourceName,strFileLocation,strResourceType,strOpt)

	Dim objALMConn
	Dim objResourceFolderFactory
	Dim objResourceFactory
	Dim objResourceFolder
	Dim objCurrentResources
	Dim objResourceItem
	Dim intResourceCount
	Dim intNowResourceNum
	Dim strNowResource
	Dim blnResourceFound
	
	msgbox strFileLocation
	msgbox strFileResourceName
	msgbox strResourceType
			
	
	Set objALMConn = QCUtil.QCConnection
	Set objResourceFolderFactory = objALMConn.QCResourceFolderFactory
	Set objResourceFolder = objResourceFolderFactory.Item(1022)	
	Set objResourceFactory = objResourceFolder.QCResourceFactory
	Set objCurrentResources = objResourceFactory.NewList("")
	'Set objResourceItem = Nothing
	intResourceCount = objCurrentResources.Count
	For intNowResourceNum = 1 To intResourceCount
		strNowResource = objCurrentResources.Item(intNowResourceNum).Name	
   	If UCase(strNowResource) = UCase(strALMResourceName) then
   		Set objResourceItem = objCurrentResources.Item(intNowResourceNum)
   		blnResourceFound = "True"	
   		Exit For
		End If
	Next

If blnResourceFound Then  
	objResourceItem.Filename = strFileResourceName
	objResourceItem.ResourceType = strResourceType 
	objResourceItem.Post   
	objResourceItem.UploadResource strFileLocation, True 
Else  
	'First create new resource
	Set ObjResourceItem = objResourceFactory.AddItem(strFileResourceName)
	objResourceItem.ResourceType = strResourceType
  objResourceItem.fileName = strFileResourceName
  objResourceItem.Post
  
  'Check if the resources added successfully
	Set objCurrentResources =objResource.NewList("")
	For intNowResourceNum = 1 To intResourceCount
		strNowResource = objCurrentResources.Item(intNowResourceNum).Name	
   	If UCase(strNowResource) = UCase(strFileResourceName) then
   		Set objResourceItem = objCurrentResources.Item(intNowResourceNum)
   		blnResourceFound = "True"	
   		Exit For
		End If
  Next
 
 	'Upload file
  If blnResourceFound Then
  	objResourceItem.Filename = strFileResourceName
		objResourceItem.ResourceType = strResourceType 
		objResourceItem.Post   
		objResourceItem.UploadResource strFileLocation, True 
	Else
  	reporter.ReportEvent micFail,"Did not find a resource in the Test Resource module named " & strALMResourceName,"Verify that a resource exist in the QC Test Resource module!"
  End If
End If

Set objALMConn = Nothing
Set objResource = Nothing

End Sub

'#####################################################################
'Function:			Launch Vugen
'Date:					27-11-2015
'Author:				Harold van Geenhuizen
'
'Parameters:
' strURL				The URL to navigate to
'#####################################################################
Public Function GEN_LaunchVugen(strScript)

GEN_LaunchVugen = False ' assume Fail

If Trim(strScript)="" Then
 gintError = VuGenScript_Error
Else 
	SystemUtil.Run "C:\Program Files\HP\Virtual User Generator\bin\mdrv.exe", "-usr " & strScript & " -host localhost -out C:\Users\C36145\AppData\Local\Temp\vuser"
End If

If gintError = NoError Then
	GEN_LaunchVugen = True
End If


End Function
