'****************************************************
'Object Decleration
'This Section gives the details of the Parent and Child Windows references used in the functions
'****************************************************
'Decleration
Public Window_BOSSInterfaceOptions,Window_BOSSLoginOptions,Window_BOSSShipmentOptions, Window_AdvancedSearch,Window_MainMenu,_
       Window_SelectCustomer, Window_Login,Window_CommentType,Window_Remarks,Window_ShipmentComment ,Window_Shipper,_
       Window_ShipmentDetails, Window_InvoiceInformation,Window_BOSSMessage, Window_Shipment,Window_BOSSScanLoad,Window_Packages,_
	   Window_MassUpdate,Window_OpsView,Window_EU_DataLoader,Window_DeclarationSearch,Window_BrokerageStatus,Window_ShipmentSearch
'Main Window
Set Window_BOSSInterfaceOptions = SwfWindow("Window_BOSSInterfaceOptions")
Set Window_BOSSLoginOptions = SwfWindow("Window_BOSSLoginOptions")
Set Window_BOSSShipmentOptions = SwfWindow("Window_BOSSShipmentOptions")
Set Window_BOSSScanLoad = SwfWindow("Window_BOSSScanLoad")
Set Window_OpsView = SwfWindow("Window_OpsView")
Set Window_EU_DataLoader = SwfWindow("Window_EU_DataLoader")
Set Window_EditDocument = SwfWindow("Window_EditDocument")

'SubWindow
Set Window_AdvancedSearch = Window_BOSSInterfaceOptions.SwfWindow("Window_AdvancedSearch")
Set Window_MainMenu = Window_BOSSInterfaceOptions.SwfWindow("Window_MainMenu")
Set Window_SelectCustomer = Window_BOSSInterfaceOptions.SwfWindow("Window_SelectCustomer")
Set Window_Login = Window_BOSSLoginOptions.SwfWindow("Window_Login")
Set Window_CommentType = Window_BOSSShipmentOptions.SwfWindow("Window_CommentType")
Set Window_ConsolidatedComments = Window_BOSSShipmentOptions.SwfWindow("Window_ConsolidatedComments")
Set Window_Remarks = Window_BOSSShipmentOptions.SwfWindow("Window_Remarks")
Set Window_ShipmentComment = Window_BOSSShipmentOptions.SwfWindow("Window_ShipmentComment")
Set Window_Shipper = Window_BOSSShipmentOptions.SwfWindow("Window_Shipper")
Set Window_DataEditor = Window_BOSSInterfaceOptions.SwfWindow("Window_DataEditor")
Set Window_SearchWordType = Window_BOSSInterfaceOptions.SwfWindow("Window_SearchWordType")
Set Window_SearchWords =  Window_BOSSInterfaceOptions.SwfWindow("Window_SearchWord")
Set Window_ShipmentDetails = Window_BOSSShipmentOptions.SwfWindow("Window_ShipmentDetails")
Set Window_InvoiceInformation = Window_BOSSShipmentOptions.SwfWindow("Window_InvoiceInformation")
Set Window_BOSSMessage = Window_BOSSShipmentOptions.SwfWindow("Window_BOSSMessage")
Set Window_Shipment = SwfWindow("Window_BOSSShipmentOptions").SwfWindow("Window_Shipment")
Set Page_BOSSMessage  = Window_BOSSMessage.Page("Page_BOSSMessage")
Set Window_SaveWarning = Window_BOSSShipmentOptions.SwfWindow("Window_SaveWarning")
Set Window_AdminMainMenu = Window_BOSSInterfaceOptions.SwfWindow("Window_AdminMainMenu")
Set Window_SaveMsgBox = Window_BOSSInterfaceOptions.SwfWindow("Window_SaveMsgBox")
Set Window_Packages = Window_BOSSInterfaceOptions.SwfWindow("Window_Packages")
Set Window_MassUpdate = Window_BOSSInterfaceOptions.SwfWindow("Window_MassUpdate")
Set Window_EUBossAudit = Window_EU_DataLoader.SwfWindow("Window_EUBossAudit")
Set Window_DeclarationSearch = Window_BOSSInterfaceOptions.SwfWindow("Window_DeclarationSearch")
Set Window_BrokerageStatus = Window_BOSSInterfaceOptions.SwfWindow("Window_BrokerageStatus")
Set Window_RatingList = Window_BOSSInterfaceOptions.SwfWindow("Window_RatingList")
Set Window_ShipmentSearch = Window_BOSSInterfaceOptions.SwfWindow("Window_ShipmentSearch")
Set Window_Declaration = SwfWindow("Window_BOSSShipmentOptions").SwfWindow("Window_Declaration")
Set Window_BOSSRules = SwfWindow("Window_BOSSShipmentOptions").SwfWindow("Window_BOSSRules")
Set Window_GenericTable = SwfWindow("Window_BOSSShipmentOptions").SwfWindow("Window_GenericTable")
Set Window_DeclarationComments = SwfWindow("Window_BOSSShipmentOptions").SwfWindow("Window_DeclarationComments")
Set Window_CommodityRatingDetails = SwfWindow("Window_BOSSShipmentOptions").SwfWindow("Window_CommodityRatingDetails")
Set Window_Document = SwfWindow("Window_BOSSShipmentOptions").SwfWindow("Window_Document")
Set Window_Commodity = SwfWindow("Window_BOSSShipmentOptions").SwfWindow("Window_Commodity")


Public iWaitType1 : iWaitType1 = 15
Public iWaitType2 : iWaitType2 = 25
Public iWaitType3 : iWaitType3 = 35
Public iWaitType4 : iWaitType4 = 30


'***************************************************
'Function Name: Fn_SetSelectClick
'Author: Prem/Sheik
'Description: This function is to perfom set , select and click action with objects
'***************************************************
Function Fn_SetSelectClick(obj,val)	
'	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_SetSelectClick"
	
	'strObjName = obj.GetTOProperty("TestObjName")
	
	If Fn_VerifyObjectExists(obj,True)  Then
		
		objclassval = obj.GetROProperty("micclass")
	
		Select Case lcase(objclassval)
			Case "swfbutton"
				obj.Click
	
			Case "swfedit" 
				obj.Set val
				
			Case "swfeditor"
				obj.Type val
				
			Case "swfcombobox"
				obj.Select val
		
			Case "swftab","swflist"
				obj.Select val
				
			Case "swftoolbar"
				obj.Press val
				
			Case "swflistview"
				Obj.Select val
				Obj.Activate val
				
			Case "swftreeview"
				Obj.Select val					
						
			Case Else
				Reporter.ReportEvent micFail,"Object", "Object:" &strObjName& " is not defined"
		End Select	
	End If
			
'	Reporter.ReportEvent micDone,"End of Function" ,"Fn_SetSelectClick"

End Function

'***************************************************
'Function Name: Fn_SetValueMeasurement
'Author: Prem/Sheik
'Description: This function is to perfom set , select and click action with objects
'***************************************************
Function Fn_SetValueMeasurement(obj,val)	

 strvalue = split(val, " ")
   
  obj.Click
  Fn_SetSelectClick obj, strvalue(0)
 Window_Shipment.SwfComboBox("BossComboBox1").Click
  If strvalue(1) = "{EMPTY}" Then
  	Window_Shipment.SwfComboBox("BossComboBox1").Select 0
  Else
   Window_Shipment.SwfComboBox("BossComboBox1").Select strvalue(1)
  End If
End Function


'***************************************************
'Function Name: Fn_SelectCheckBox
'Author: Prem/Sheik
'Description: This function is to select a check box which has the specified label text
'***************************************************
Function Fn_SelectCheckBox(Label)

'	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_SelectCheckBox"
	
	SwfWindow("Main").SwfLabel("COD").SetTOProperty "text", Label
	
	If SwfWindow("Main").SwfLabel("COD").Exist Then
		SwfWindow("Main").SwfCheckBox("CheckBox1").Set
	Else
		Reporter.ReportEvent micFail,"Object", "Object is not defined"	
	End If
'	Reporter.ReportEvent micDone,"End of Function" ,"Fn_SelectCheckBox"
End Function

'***************************************************
'Function Name: Fn_SelectRadioButton
'Author: Prem/Sheik
'Description: This function is to select a radiobutton which has the specified label text
'***************************************************
Function Fn_SelectRadioButton(Label)
	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_SelectRadioButton"
	SwfWindow("Main").SwfLabel("COD").SetTOProperty "text", Label
	SwfWindow("Main").SwfRadioButton("RadioButton1").SetTOProperty "swfname path", ".*"&Label&".*"
	
	If SwfWindow("Main").SwfRadioButton("RadioButton1").Exist Then
		SwfWindow("Main").SwfRadioButton("RadioButton1").Set 
	Else
		Reporter.ReportEvent micFail,"Object", "Object is not defined"	
	End If
	
End Function


'***************************************************
'Function Name: Fn_VerifyObjectExists
'Author: Prem/Sheik
'Description: This function is to verify if an object is present in the application
'***************************************************
Function Fn_VerifyObjectExists(obj,bFlag)
	
	Fn_VerifyObjectExists = False	
	strObjName = obj.GetTOProperty("TestObjName")
	
	If bFlag Then
		If obj.Exist(iWaitType4) Then
			Fn_VerifyObjectExists = True
			Reporter.ReportEvent micPass,"Object", "Object:" &strObjName& " is displayed"
		Else
			Reporter.ReportEvent micFail,"Object", "Object:" &strObjName& " is not displayed"
		End If
	Else
		If obj.Exist(iWaitType1) Then
			
			Reporter.ReportEvent micFail,"Object", "Object:" &strObjName& " is not displayed"
		Else
			Reporter.ReportEvent micPass,"Object", "Object:" &strObjName& " is displayed"
			Fn_VerifyObjectExists = True			
		End If
		
	End If
	
End Function

'***************************************************
'Function Name: Fn_GetVisibleValue
'Author: Prem/Sheik
'Description: This function is to verify the current value of an object
'***************************************************

Function Fn_GetVisibleValue(obj)
'	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_GetVisibleValue"

	If Fn_VerifyObjectExists(obj,True) Then
		
		objclassval = obj.GetROProperty("micclass")
		
		Select Case objclassval
		
			Case "WinEdit", "SwfComboBox", "SwfEdit", "SwfEditor"
				Fn_GetVisibleValue = obj.GetROProperty("text")
				
			Case Else
				Reporter.ReportEvent micFail,"Object", "Object is not defined"
				
		End Select
	
	End If
	
'	Reporter.ReportEvent micDone,"Stop of Function" ,"Fn_GetVisibleValue"
	
End Function


'***************************************************
'Function Name: Fn_SetSecurePassword	
'Author: Prem/Sheik
'Description: This function is to verify the current value of an object
'***************************************************
Function Fn_SetSecurePassword(obj, val)
	
'	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_SetSecurePassword"
	If Fn_VerifyObjectExists(obj,True) Then
		obj.SetSecure val
	Else
		Reporter.ReportEvent micFail,"Object", "Object is not defined"
	End If
	
'	Reporter.ReportEvent micDone,"Stop of Function" ,"Fn_SetSecurePassword"
End Function

'***************************************************
'Function Name: Fn_SelectDropDown_ToolBar	
'Author: Prem/Sheik
'Description: Function to select a option in menu (Select Main Option & Select SubOption)
'***************************************************

Function Fn_SelectDropDown_ToolBar(obj, MainOption, SubOption)
 
 If obj.Exist(5) Then
 	obj.ShowDropdown MainOption
    obj.Select SubOption
 Else
	Reporter.ReportEvent micFail,"Object", "Object NOT found"
 	
 End If
	
End Function

'***************************************************
'Function Name: Fn_SelectCell	
'Author: Prem/Sheik
'Description: Function to select required cell in table
'***************************************************

Function Fn_SelectCell (obj, Headerpos, val)

If Fn_VerifyObjectExists(obj, True) Then
	
 iRowCount = obj.RowCount
 bFlag = False
 
 For i = 0 To iRowCount
 	
 	strTemp = obj.GetCellData(i, Headerpos)
 	
 	If strTemp = val Then
 	bFlag = True
 	Exit for	
 	End If	
 	
 Next 
  
 If bFlag = True Then
  obj.ClickCell i, Headerpos
 Else
  LogErrorMessage "Failed to Click Cell", "Cell Data not Found", True 	
 End If 

Else   
  Reporter.ReportEvent micFail,"Object", "Object NOT found" 
End If
  
	
End Function

Function Fn_BOSS_UpdateTable(TableObject, Summary, KeytoUpdate, KeyHeader, UpdateValue)
	
	If Fn_VerifyObjectExists(TableObject, True) Then
	iRowCount = obj.RowCount
	 bFlag = False
 
 	 If iRowCount = 0 Then
 	 LogErrorMessage "No Data Found in "&Summary&" table", "Expected Parameter : "&KeytoUpdate&" NOT present in "&Summary&" table", True		
	 End If

	 For i = 0 To iRowCount-1
	 	
	 	strTemp = obj.GetCellData(i, KeyHeader)
	 	If strTemp = KeytoUpdate Then
	 		bFlag = True
	 		Exit for	
	 	End If	
	 	
	 Next 
	  
	 If bFlag = True Then		
	  obj.ActivateCell i, KeyHeader 
	  Fn_SelectCell Window_GenericTable.SwfTable("Table_RefData"), 0, UpdateValue
	  Fn_SetSelectClick Window_GenericTable.SwfButton("Window_OK"), ""
	  bFlag = False
	 Else
	  LogErrorMessage "Unable to find the Text "&strTemp&" in Table", "Expected Parameter : "&KeytoUpdate&" NOT Updated in table", True		
	 End If 	
	Else   
	Reporter.ReportEvent micFail,"Object", "Object NOT found" 
	End If
	
	SwfWindow("Window_BOSSShipmentOptions").SwfWindow("Window_GenericTable").SwfTable("Table_RefData").SelectCell

	SwfWindow("Window_BOSSShipmentOptions").SwfWindow("Window_GenericTable").Click

End Function
'***************************************************
'Function Name: Fn_VerifyCellData	
'Author: Prem/Sheik
'Description: Function to validate whther required data is present in table
'***************************************************

Function Fn_VerifyCellData (obj, Headerpos, val, Summary)

If Fn_VerifyObjectExists(obj, True) Then
	
 iRowCount = obj.RowCount
 bFlag = False
 
 If iRowCount = 0 Then
 	 LogErrorMessage "No Data Found in "&Summary&" table", "Expected Value : "&strval(j)&" NOT present in "&Summary&" table", True		
 End If

 strval = split(val, "|")
 
 For j = 0 To ubound(strval)
 	
	 For i = 0 To iRowCount-1
	 	
	 	strTemp = obj.GetCellData(i, Headerpos)
	 	If trim(strTemp) = trim(strval(j)) Then
	 		bFlag = True
	 		Exit for	
	 	End If	
	 	
	 Next 
	  
	 If bFlag = True Then
	  LogMessage "Compare Result", "Expected Value : "&strval(j)&" is present in "&Summary&" table"	
	  bFlag = False
	 Else
	  LogErrorMessage "Compare Result", "Expected Value : "&strval(j)&" NOT present in "&Summary&" table", True		
	 End If 
 
Next 

Else   
  Reporter.ReportEvent micFail,"Object", "Object NOT found" 
End If
  
	
End Function
'***************************************************
'Function Name: Fn_VerifyObjectIsEnabled	
'Author: Prem/Sheik
'Description: Function to return if the object is enabled
'***************************************************
Function Fn_VerifyObjectIsEnabled(Obj)
	
	Dim bEnable_Property
	
	If Fn_VerifyObjectExists(obj, True) Then
	
	bEnable_Property = obj.GetROProperty("enabled")
	If bEnable_Property <> 0  Then
		Reporter.ReportEvent micPass, "Fn_VerifyObjectIsEnabled Succeeded", "The test object is enabled"
		Fn_VerifyObjectIsEnabled = True
	Else
		Reporter.ReportEvent micFail, "Fn_VerifyObjectIsEnabled Failed", "The test object is NOT enabled"
		Fn_VerifyObjectIsEnabled = False
	End If	
   Else   
	Reporter.ReportEvent micFail,"Object", "Object NOT found"
   End If
	
	
End Function
'***************************************************
'Function Name: Fn_VerifyObjectIsDisabled
'Author: Prem/Sheik
'Description: Function to return if the object is disabled
'***************************************************
Function Fn_VerifyObjectIsDisabled(obj)
	
	Dim bEnable_Property
	
	If Fn_VerifyObjectExists(obj, True) Then
	
	bEnable_Property = obj.GetROProperty("enabled")
	If bEnable_Property = 0  Then
		Reporter.ReportEvent micPass, "Fn_VerifyObjectIsEnabled Succeeded", "The test object is diabled"
		Fn_VerifyObjectIsEnabled = True
	Else
		Reporter.ReportEvent micFail, "Fn_VerifyObjectIsEnabled Failed", "The test object is enabled"
		Fn_VerifyObjectIsEnabled = False
	End If	
   Else   
	Reporter.ReportEvent micFail,"Object", "Object NOT found"
   End If
	
End Function
'***************************************************
'Function Name: Fn_CompareResult	
'Author: Prem/Sheik
'Description: Function to return compare results based on expected and actual value
'***************************************************
Function Fn_CompareResult (Summary, Expected, Actual)
	
	Dim strExp : strExp = Expected
	Dim strAct : strAct = Actual
	
	If Expected="{EMPTY}" Then 
	strExp = ""
	End If 
	
	If strcomp(Trim(strExp), Trim(strAct)) = 0 Then
	
	  LogMessage Summary&" Matches", "Compare Results (Expected :"&strExp&") and (Actual :"&strAct&")"
		
	Else
	
	  LogErrorMessage Summary&" MisMatches", "Compare Results (Expected :"&strExp&") and (Actual :"&strAct&")", True
	
	End If

	
End Function
'***************************************************
'Function Name: Fn_TextIsPresent	
'Author: Prem/Sheik
'Description: Function to return if a substring present in actual string
'***************************************************
Function Fn_TextIsPresent (Summary, Expected, Actual)
	
	Dim strExp : strExp =split(Expected, "|")
	Dim strAct : strAct = Actual
	Fn_TextIsPresent= False
	
	For i = 0 To ubound(strExp)
		wait 2
		If strExp(i) <>"" Then
			If Instr(Trim(strAct), strExp(i)) > 0 Then	
		  		LogMessage Summary&" Present", "Compare Results (Expected :"&strExp(i)&") and (Actual :"&strAct&")"
		  		Fn_TextIsPresent = True 	
			Else
			  LogErrorMessage Summary&" NOT Present", "Compare Results (Expected :"&strExp(i)&") and (Actual :"&strAct&")", True
			End If
		End If


	Next
	

	
End Function

'***************************************************
'Function Name: Fn_CheckboxIsChecked	
'Author: Prem/Sheik
'Description: Function to return the status of checkbox if it is checked
'***************************************************
Function Fn_CheckboxIsChecked (Label)
	
'	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_CheckboxIsChecked"
	
	Label = split(Label, "|")
	
	For i = 0 To ubound(Label)
	
	SwfWindow("Main").SwfLabel("COD").SetTOProperty "text", Label(i)
	
	If SwfWindow("Main").SwfLabel("COD").Exist Then
		strStatus = SwfWindow("Main").SwfCheckBox("CheckBox1").GetROProperty("checked")
	If strStatus Then
  	 LogMessage Label(i)&" is Checked", Label(i)&" is in checked state"	
  	Else  		
  	 LogErrorMessage Label(i)&" is not Checked", Label(i)&" is found to be NOT Selected", True			
	End If	
		
	Else
		Reporter.ReportEvent micFail,"Object", "Object is not defined"	
	End If
		
		
	Next	
	
'	Reporter.ReportEvent micDone,"End of Function" ,"Fn_CheckboxIsChecked"
		
End Function


'***************************************************
'Function Name: LogMessage	
'Author: Prem/Sheik
'Description: This function is to Report pass events with dashboard screenshots
'***************************************************

Function LogMessage (Summary, Test_details)

'	Reporter.ReportEvent micDone,"Start of Function" ,"LogMessage"
	Dim Filename
	
	Filename= Summary&"_"&Right("0" & Day(Date), 2) &"_"& Right("0" & Month(Date), 2) & "_" & Right(Year(Date), 2) &"_"&Right("0" & hour(time), 2) & "_" & Right("0" & minute(time), 2) & "_" & Right(second(time), 2)
	Desktop.CaptureBitmap (Environment.Value("ResultDir")&Filename&".png")
	
	Reporter.ReportEvent micPass, Summary,Test_details, Environment.Value("ResultDir")&Filename&".png"
'	Reporter.ReportEvent micDone,"End of Function" ,"LogMessage"
	
End Function 
'***************************************************
'Function Name: LogErrorMessage	
'Author: Prem/Sheik
'Description: This function is to Report Fail events with dashboard screenshots
'***************************************************

Function LogErrorMessage (Summary, Test_details, StatusFlag)

'	Reporter.ReportEvent micDone,"Start of Function" ,"LogErrorMessage"
	Dim Filename
	
	Filename= Summary&"_"&Right("0" & Day(Date), 2) &"_"& Right("0" & Month(Date), 2) & "_" & Right(Year(Date), 2) &"_"&Right("0" & hour(time), 2) & "_" & Right("0" & minute(time), 2) & "_" & Right(second(time), 2)
	Desktop.CaptureBitmap (Environment.Value("ResultDir")&Filename&".png")
	If StatusFlag = True Then
		Reporter.ReportEvent micFail,  Summary,Test_details, Environment.Value("ResultDir")&Filename&".png"
	Else
		Reporter.ReportEvent micWarning,  Summary,Test_details, Environment.Value("ResultDir")&Filename&".png"
	End If
'	Reporter.ReportEvent micDone,"End of Function" ,"LogErrorMessage"
End Function 
'***************************************************
'Function Name: getData	
'Author: Prem/Sheik
'Description: This function is to read a variable from test data dictionary environment file
'***************************************************
Function getData(strFieldName)
     'Setting Exception Handling Behavior
'     Reporter.ReportEvent micDone,"Start of Function" ,"getData"
     'On Error Resume Next 
     If Environment.Value("DataSet").Exists(lcase(strFieldName)) Then
        getData=Environment.Value("DataSet").item(lcase(strFieldName))
     Else
         getData=""
         
	End If
     'Default Sub/Function Level Error Handling
     If Err.Number <> 0 Then
        ' logErrorMsg "Critical error encountered: Err Number " & cstr(Err.Number) & " , Description " & cstr(Err.Description), True            
     End If
     On Error Goto 0 
'	Reporter.ReportEvent micDone,"End of Function" ,"getData"     
End Function

'***************************************************
'Function Name: getEnvData	
'Author: Prem/Sheik
'Description: This function is to read a variable from Environment value data dictionary
'***************************************************
Function getEnvData(strFieldName)
	
'	 Reporter.ReportEvent micDone,"Start of Function" ,"getEnvData"     
	
     'Setting Exception Handling Behavior
     'On Error Resume Next 
     If Environment.Value("DataFuncSet").Exists(lcase(strFieldName)) Then
         getEnvData=Environment.Value("DataFuncSet").item(lcase(strFieldName))
     Else
         getEnvData=""
        ' logErrorMsg "Field " & strFieldName & " name not present in data dictionary object. Please check test data file", , True  
     End If
     'Default Sub/Function Level Error Handling
     If Err.Number <> 0 Then
        ' logErrorMsg "Critical error encountered: Err Number " & cstr(Err.Number) & " , Description " & cstr(Err.Description)  , True             
     End If
     On Error Goto 0  

'	Reporter.ReportEvent micDone,"Start of Function" ,"getEnvData"   
End Function

'Function getObj(strFieldName)
'	  'Setting Exception Handling Behavior
'     'On Error Resume Next 
'     Dim strVal
'    If Environment.Value("OR").Exists(lcase(strFieldName)) Then
'       strVal=split(Environment.Value("OR").item(lcase(strFieldName)), "~~")	
'		If strVal(1)<>"" AND strVal(2)<>"" AND strVal(3)<> ""  Then
'		   getObj = "SwfWindow("&chr(34)&strVal(1)&chr(34)&").SwfWindow("&chr(34)&strVal(2)&chr(34)&")."&strVal(0)&"("&chr(34)&strVal(3)&chr(34)&")"
'		ElseIf strVal(1)="" Then
'		   getObj = "SwfWindow("&chr(34)&strVal(2)&chr(34)&")."&strVal(0)&"("&chr(34)&strVal(3)&chr(34)&")"	
'		ElseIf strVal(2) = "" Then
'			getObj = "SwfWindow("&chr(34)&strVal(1)&chr(34)&")."&strVal(0)&"("&chr(34)&strVal(3)&chr(34)&")"		
'		ElseIf strVal(0) = "" Then
'		getObj = "SwfWindow("&chr(34)&strVal(1)&chr(34)&").SwfWindow("&chr(34)&strVal(2)&chr(34)&")."&strVal(0)&"("&chr(34)&strVal(3)&chr(34)&")"	
'		If strVal(1)= "" Then
'		getObj = "SwfWindow("&chr(34)&strVal(2)&chr(34)&")"	
'		End If
'		ElseIf strVal(2) = "" Then
'		getObj = "SwfWindow("&chr(34)&strVal(1)&chr(34)&")"
'		End If	
'    Else
'     	getObj=""
'         'logErrorMsg "Field " & strFieldName & " name not present in data dictionary object. Please check test data file"
'    End If
'     'Default Sub/Function Level Error Handling
'     If Err.Number <> 0 Then
'         'logErrorMsg "Critical error encountered: Err Number " & cstr(Err.Number) & " , Description " & cstr(Err.Description)             
'     End If
'     On Error Goto 0   
'     
'End Function


'****************************************************************************************
'Function Name: Fn_BOSS_SelectCheckBoxinTable ()
'Author: TCS Automation Team
'Description: This function is to Select the checkbox in table
'****************************************************************************************	

Function Fn_BOSS_SelectCheckBoxinTable (Obj, Key, TexttoFind, Headerpos,  Action)


' Reporter.ReportEvent micDone,"Start of Function" ,"Fn_BOSS_SelectCheckBoxinTable"
 
 If Fn_VerifyObjectExists(obj, True) Then
	
 iRowCount = obj.RowCount
 bFlag = False
 
 If iRowCount = 0 Then
 	 LogErrorMessage "No Data Found in "&Summary&" table", "Expected Value : "&strval(j)&" NOT present in "&Summary&" table", True		
 End If

 strval = split(TexttoFind, "|")
 
 For j = 0 To ubound(strval)
 	
	 For i = 0 To iRowCount-1
	 	
	 	strTemp = obj.GetCellData(i, Headerpos)
	 	If strTemp = strval(j) Then
	 		bFlag = True
	 		Exit for	
	 	End If	
	 	
	 Next 
	  
	 If bFlag = True Then		
	  obj.SetCellData i, Key, Action
	  bFlag = False
	 Else
	  LogErrorMessage "Unable to find the Text "&strTemp&" in Table", "Expected Value : "&strval(j)&" NOT Selected in table", True		
	 End If 
 
Next 

Else   
  Reporter.ReportEvent micFail,"Object", "Object NOT found" 
End If
 
' Reporter.ReportEvent micDone,"End of Function" ,"Fn_BOSS_SelectCheckBoxinTable"
 
 
 End Function
 
 
 
Function Fn_BOSS_SetValuefromMultiTable (OptionObj, PressKey, Key, value, headerpos)

'Reporter.ReportEvent micDone,"Start of Function" ,"Fn_BOSS_SelectValuefromTable"

If Fn_VerifyObjectExists(OptionObj, True) Then
	Fn_SetSelectClick OptionObj, PressKey
 	Fn_SelectCell Window_BrokerageStatus.SwfTable("Table_RefData") , Headerpos, Key
	Fn_SetSelectClick Window_BrokerageStatus.SwfButton("Button_OK"), ""
 	Fn_SelectCell Window_BrokerageStatus.SwfTable("Table_RefData"), Headerpos, value
	Fn_SetSelectClick Window_BrokerageStatus.SwfButton("Button_OK"), ""
Else   
	Reporter.ReportEvent micFail,"Object", "Object NOT found" 
End If
 
 
'Reporter.ReportEvent micDone,"Start of Function" ,"Fn_BOSS_SelectValuefromTable"
 
End Function


Function Fn_Common_ReturnDate (DateKey, Format)


Dim strKey :strKey = Mid(DateKey, 2, Len(DateKey)-2)


If Instr(1, strKey, "+") > 0 Then
	strTemp = split(strKey, "+")
	iDayAdd = strTemp(1)	
End If  

If Instr(1, strKey, "-") > 0 Then
	strTemp = split(strKey, "-")
	iDayAdd = strTemp(1)*-1	
End If

If Instr(1, strKey, "CURRENTDATE") > 0 Then
	strDate = DateAdd("d", iDayAdd, Date) 
	strDate = split(strDate, "/")
	strday = strDate(1)
	strMonth= strDate(0)
	strYear = strDate(2)
Else
 
End If

Select Case Format
	Case "M/D/YYYY"
	Fn_Common_ReturnDate = strMonth&"/"&strday&"/"&strYear
	Case "MM/DD/YYYY"
	If strday < 10 Then
	strday = "0"&strday	
	End If
	If strMonth < 10 Then
	strday = "0"&strMonth
	End If
	Fn_Common_ReturnDate = strMonth&"/"&strday&"/"&strYear
End Select

	
End Function

'***************************************************
'Function Name: setData	
'Author: Prem/Sheik
'Description: This function is to set a variable to test data dictionary environment file
'***************************************************
Function setData(strFieldName, strValue)

	Environment.Value("OP_TestData").Add strFieldName,strValue
	Reporter.ReportEvent micDone,"Output Value added to Dictonary", strFieldName&" has been updated with value"&strValue	
	
End Function

'***************************************************
'Function Name: UpdateInputData	
'Author: Prem/Sheik
'Description: This function is to update a variable to test data dictionary environment file
'***************************************************
Function UpdateInputData(strFieldName, strValue, intRow)
	
	strHdr = Environment.Value("TestData").item("Field_"&intRow)
	strVal = Environment.Value("TestData").item("Data_"&intRow)
	If Instr(strHdr,strFieldName) > 0 Then
		aryHdr = Split(strHdr,"~~")
		aryVal = Split(strVal,"~~")
		For arycnt = 0 To Ubound(aryHdr)
			If strFieldName = aryHdr(arycnt) Then
				strVal = Replace(strVal,aryVal(arycnt),strValue)
				Exit For
			End If		
		Next
	Else
		strHdr = strHdr&"~~"&strFieldName
		strVal = strVal&"~~"&strValue
	End If

	Environment.Value("TestData").item("Field_"&intRow) = strHdr
    Environment.Value("TestData").item("Data_"&intRow) = strVal
    
    'reset the input data variables with new value
    Fn_Common_SetDataRow intRow
    
    Reporter.ReportEvent micDone,"Value added to Input Datadictonary", strFieldName&" has been updated with value"&strValue	
	
End Function