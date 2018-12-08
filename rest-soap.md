## REst
'#####################################################################
' ATAF REST Execute Function
'
' Created 31-05-2016 by Pavankumar Kulkarni
' Purpose: 	This function is used to trigger REST Service. There are 3 major blocks to automate REST Service Request creator, Executer and
' Response Validator. This Function in turn calls an API block, which actually takes care of execution.
'
' Functions Included
' - SOAP_Execute(TEST_DATA_FILE,Component,TEST_SCENARIO_NAME)
' - CreateXML(XMLRef_Path,DataFile_Path,Testcaseid,Flow_ID,Xpath_Row)
' - ValidateXML(vOp_XML_Path,vDataFile_Path,vTab,vTEST_SCENARIO_NAME,vFlow_ID)
' - Genericupdate(ixmlpath,oxmlpath,idatasheetpath,itab,iTestScenario,iFlowID)
' - ExecuteQuery(iPath,iQuery,oExldata,oCcount,oRcount) 
' - Update_XL(sPath,sQuery)
' - Error_Handller(CallingFunction, Error_Details)
'
'Changes:
'#####################################################################
Option Explicit
'#####################################################################

Public REST_Generic_Call_Ind
'Public API_Path
'Public Action_Name
Public Ip_JSON_Path
Public Op_JSON_Path
Public Res_Url
Public Res_Method_Name
Public strComponentNameItr
'Public Ip_XML_Path
'Public Op_XML_Path

Public Function REST_Execute(Res_Testdatafile,Res_Component,Res_TEST_SCENARIO_NAME,Res_ComponentItrset)
	
		Res_Req_Resp_Path=Environment("ProjectPath")&"Request-Responses\"
		strComponentNameItr = Res_ComponentItrset +1 & "_" & Res_Component
		ComponentList = Split(Component,"_")
		Service_Name = Trim(ComponentList(1))
		Method_Name = Trim(ComponentList(2))
		Version = Trim(ComponentList(3))
		If UBound(ComponentList) = 4 Then
			strIsXML = Trim(ComponentList(4))
		End If  
		API_Path = Environment("TestDir")
		Action_Name ="Generic SOAP Action"
		SOAP_Action_API_Path = "REST_CALL_XML"	
		REST_Generic_Call_Ind = True
		Url = Data("URL")
		
		If uCase(strIsXML) = "XML" Then
			'Handeling of REST call with XML input.
			'Assign variables to form datassheet path, sample XML paths and other required variabless
			DataFile_Path = Res_Testdatafile
			Req_Resp_Path=Environment("ProjectPath")&"Request-Responses\"
			Ip_XML_Path = Req_Resp_Path & Res_TEST_SCENARIO_NAME & "\" & Res_ComponentItrset + 1 & "_Ip_" & Res_Component & ".xml"
			Op_XML_Path = Req_Resp_Path & Res_TEST_SCENARIO_NAME & "\" & Res_ComponentItrset + 1 & "_Op_" & Res_Component & ".xml"			
			Worksheet=Data("Test_Data_Tab")
			XMLRef_Path=Environment("ProjectPath") & "Sample Requests\" & Service_Name & "_" & Method_Name & "_" & Version &  "_" & strIsXML & ".xml"
			Xpath_Row = 2
			'Generate the input xml, based on the sample request xml and test data sheet
			If Method_Name <> "GET" Then
				Set Generated_XML = CreateXML(XMLRef_Path,DataFile_Path,TEST_SCENARIO_NAME,Worksheet,Xpath_Row)
				'Save the generated xml in request-response folder which can be used to trigger the webservice
				Set SOAP_fso = CreateObject("Scripting.FileSystemObject")
				If SOAP_fso.FolderExists(Req_Resp_Path & TEST_SCENARIO_NAME) AND Not Generated_XML is nothing Then
					Generated_XML.Save(Ip_XML_Path)
					REporter.ReportEvent micDone, "XML Generated", "Generated XML saved in : " & Ip_XML_Path
				ElseIf Not Generated_XML is nothing Then
					Set oFolder = SOAP_fso.CreateFolder(Req_Resp_Path & TEST_SCENARIO_NAME)
					Generated_XML.Save(Ip_XML_Path)
					REporter.ReportEvent micDone, "XML Generated", "Generated XML saved in : " & Ip_XML_Path
				End If
            Else
				Set SOAP_fso = CreateObject("Scripting.FileSystemObject")
					If SOAP_fso.FolderExists(Req_Resp_Path & TEST_SCENARIO_NAME) Then				
					Else
						Set oFolder = SOAP_fso.CreateFolder(Req_Resp_Path & TEST_SCENARIO_NAME)
					End If
			End If	
'			loadandrunaction API_Path,Action_Name,Ip_XML_Path,Op_XML_Path,Url,Method_Name,API_Path
            loadandrunaction API_Path,Action_Name,Ip_XML_Path,Op_XML_Path,Url,strComponentNameItr,API_Path			
			'Function to validate the output xml based on the validations provided in the data sheet
			Call ValidateXML(Op_XML_Path,DataFile_Path,Component,TEST_SCENARIO_NAME,Worksheet)	
			'Function to update the next flow from the current output/Input
			Call Genericupdate(Ip_XML_Path,Op_XML_Path,DataFile_Path,"Validations-GenericUpdates",TEST_SCENARIO_NAME,Worksheet)
		Else
			'Handling of REST call with Json input.	
			'API_Path = Environment("ProjectPath") & "ATAF Driver\ATAF_Driver_COE"
			Ip_JSON_Path = Res_Req_Resp_Path & TEST_SCENARIO_NAME & "\" & Res_ComponentItrset & "_Ip_" & Res_Component & ".txt"
			Op_JSON_Path = Res_Req_Resp_Path & TEST_SCENARIO_NAME & "\" & Res_ComponentItrset & "_Op_" & Res_Component & ".txt"		
'			This statement loads the GUI action during run time and executes it.
			loadandrunaction API_Path,Action_Name,Ip_JSON_Path,Op_JSON_Path,Url,Method_Name,API_Path 
	    End If
	
End Function
## SOAP

'#####################################################################
' ATAF SOAP Execute Function
'
' Created 24-02-2016 by Pavankumar Kulkarni
' Purpose: 	This function is used to trigger webservice. Webservice can be of generic nature or customised service. There are multiple sub functions 
' for validations and updating varibales from one flow to other.
'
' Functions Included
' - SOAP_Execute(TEST_DATA_FILE,Component,TEST_SCENARIO_NAME)
' - CreateXML(XMLRef_Path,DataFile_Path,Testcaseid,Flow_ID,Xpath_Row)
' - ValidateXML(vOp_XML_Path,vDataFile_Path,vTab,vTEST_SCENARIO_NAME,vFlow_ID)
' - Genericupdate(ixmlpath,oxmlpath,idatasheetpath,itab,iTestScenario,iFlowID)
' - ExecuteQuery(iPath,iQuery,oExldata,oCcount,oRcount) 
' - Update_XL(sPath,sQuery)
' - Error_Handller(CallingFunction, Error_Details)
'
'Changes:
'#####################################################################
Option Explicit
'#####################################################################
Public Ip_XML_Path
Public Op_XML_Path
Public API_Path
Public Action_Name
Public Url
Public Method_Name
Public DataFile_Path
Public DriverFile_Path
Public Datasheet
Public ComponentList
Public Driversheet
Public XMLRef_Path
Public Testcaseid
Public xmldoc
Public Xpath_Row
Public Req_Resp_Path
Public SOAP_fso
Public BSI_name
Public Version
Public SOAP_Generic_Call_Ind
Public SOAP_Custom_Call_Ind
Public validationresult
Public iTestScenario
Public iFlowID
Public oExldata
Public oCcount
Public oRcount
Public Custom_API_Path
Public Generic_API_Path 
Public SOAP_Action_API_Path
Public Custom_Var(99)
Public Custom_Flow_ID
Public Custom_Test_Scenario

'#####################################################################
'Function:				SOAP_Execute
'Description			This function is the main function in the SOAP execution which based on input data sheet and test scenario will trigger the 
'                       the SOAP webservice, validate the service and also provide inputs to the upcoming flows
'Date:					09-03-2016
'Author:				Pavankumar KUlkarni
'Version				V1.0
'Parameters:            TEST_DATA_FILE - Data sheet path as mentioned in scenario sheet
'                       Component - Component which is configured in scenario sheet
'                       TEST_SCENARIO_NAME - Scenario ID for which execution needs to be done
'#####################################################################

Public Function SOAP_Execute(TEST_DATA_FILE,Component,TEST_SCENARIO_NAME,ComponentItrset)
	
'	msgbox TEST_DATA_FILE & Component & TEST_SCENARIO_NAME & ComponentItrset
	
	'Assign variables to form datassheet path, sample XML paths and other required variabless
	DataFile_Path = TEST_DATA_FILE
	Req_Resp_Path=Environment("ProjectPath")&"Request-Responses\"
	'Ip_XML_Path = Req_Resp_Path & TEST_SCENARIO_NAME & "\Ip_" & Component & "-" & Day(Now) & "-" & Month(Now) & "-" & Year(Now) & "_" & Hour(Time) & "." & Minute(Time) & "." & Second(Time) &".xml"
	'Op_XML_Path = Req_Resp_Path & TEST_SCENARIO_NAME & "\Op_" & Component & "-" & Day(Now) & "-" & Month(Now) & "-" & Year(Now) & "_" & Hour(Time) & "." & Minute(Time) & "." & Second(Time) &".xml"
	Ip_XML_Path = Req_Resp_Path & TEST_SCENARIO_NAME & "\" & ComponentItrset + 1 & "_Ip_" & Component & ".xml"
	Op_XML_Path = Req_Resp_Path & TEST_SCENARIO_NAME & "\" & ComponentItrset + 1 & "_Op_" & Component & ".xml"
	API_Path = Environment("ProjectPath") & "ATAF Driver\ATAF_Driver"
	
'	msgbox Ip_XML_Path
'	msgbox Op_XML_Path
	ComponentList = Split(Component,"_")
	Method_Name = ComponentList(1)
	Version = ComponentList(2)
	Worksheet=Data("Test_Data_Tab")
    strSOAPAction = Data("SOAPAction")
'	msgbox Worksheet
	'BSI_name = ComponentList(2)
	XMLRef_Path=Environment("ProjectPath") & "Sample Requests\" & Method_Name & "_" & Version & ".xml"
	Xpath_Row = 2
	
	
	'Generate the input xml, based on the sample request xml and test data sheet
	Set Generated_XML = CreateXML(XMLRef_Path,DataFile_Path,TEST_SCENARIO_NAME,Worksheet,Xpath_Row)
	
	'Save the generated xml in request-response folder which can be used to trigger the webservice
	Set SOAP_fso = CreateObject("Scripting.FileSystemObject")
	
	If SOAP_fso.FolderExists(Req_Resp_Path & TEST_SCENARIO_NAME) AND Not Generated_XML is nothing Then
		Generated_XML.Save(Ip_XML_Path)
	ElseIf Not Generated_XML is nothing Then
		Set oFolder = SOAP_fso.CreateFolder(Req_Resp_Path & TEST_SCENARIO_NAME)
		Generated_XML.Save(Ip_XML_Path)
	End If
	

	
'	Check if the data mentioned is a url for generic flow. In case of custom flow this check is bypassed
	Url = Data("URL")
	
	
'		Call API via GUI Action
		'API_Path = Environment("ProjectPath") & "ATAF Driver\" & Environment ("TestName") 
		API_Path = Environment("TestDir")
		
		Action_Name ="Generic SOAP Action"
		SOAP_Action_API_Path = "SOAP_CALL"	
		SOAP_Generic_Call_Ind = True
		'Code added on 22-Feb-2017 by Deepak P to handle SOAP Action containing /
		If IsEmpty(strSOAPAction) or Isnull(strSOAPAction) or Len(strSOAPAction) = 0 Then
	
		Else
			Method_Name = strSOAPAction	
		End If
'		This statement loads the GUI action during run time and executes it.
		loadandrunaction API_Path,Action_Name,Ip_XML_Path,Op_XML_Path,Url,Method_Name,API_Path                                                                        

	
	'Function to validate the output xml based on the validations provided in the data sheet
	Call ValidateXML(Op_XML_Path,DataFile_Path,Component,TEST_SCENARIO_NAME,Worksheet)
	
	'Function to update the next flow from the current output/Input
	Call Genericupdate(Ip_XML_Path,Op_XML_Path,DataFile_Path,"Validations-GenericUpdates",TEST_SCENARIO_NAME,Worksheet)


End Function

'#####################################################################
'Function:				CreateXML
'Description			This function will create an input xml based on the sample xml present in the sample XML folder. It referes to the test data  
'                       sheet and generates input XML
'Date:					09-03-2016
'Author:				Pavankumar KUlkarni
'Version				V1.0
'Parameters:            XMLRef_Path - location of the sample xml.
'                       DataFile_Path - Location of the data sheet
'                       Testcaseid - Scenario ID for which execution needs to be done
'                       Flow_ID - Tab or worksheet which needs to be reffered.
'                       Xpath_Row - The row in the data sheet where xpath is present.For now it will be on 2nd row.
'#####################################################################

Public Function CreateXML(XMLRef_Path,DataFile_Path,Testcaseid,Flow_ID,Xpath_Row)

'msgbox "CreateXML " & XMLRef_Path & " " & Flow_ID & " " & Testcaseid

'Open datasheet
'SystemUtil.CloseProcessByName("EXCEL.EXE")
Set Datasheet = CreateObject("Excel.Application")

Datasheet.Workbooks.Open(DataFile_Path)
Datasheet.Visible = False
Datasheet.DisplayAlerts = False
'Datasheet.EnableEvents = False

Set FoundCell = Datasheet.Worksheets(Flow_ID).Range("A1:A20000").Find(Testcaseid)
If Not FoundCell Is Nothing Then
  	Rowid = FoundCell.Row
'Load the sample request XML

	Set xmldoc = CreateObject("Microsoft.XMLDOM")
	If xmldoc.Load(XMLRef_Path) then
		Set  mysheet1=Datasheet.Sheets(Flow_ID)	
			 mysheet1.Activate	
			 Colcnt=mysheet1.UsedRange.columns.Count
		
		
		For i = 2 To Colcnt 
		
			NodeVal = Trim(Datasheet.Cells(Xpath_Row, i).Value)
			intnode  = Instr(1,NodeVal,"//",1)
			If intnode <> 0 Then
			
			If not xmldoc.SelectSingleNode(NodeVal) is nothing Then
			   Set nNode = xmldoc.SelectSingleNode(NodeVal)
			   nNode.Text = Trim(Datasheet.Cells(Rowid, i).Value)
			Else
			   Call Error_Handller("CreateXML", "Node not found in sample XML. " & NodeVal) 
			End If
           End If
			
'		msgbox NodeVal & "  " & Trim(Datasheet.Cells(Rowid, i).Value)
			
		Next
'		msgbox "outside next"		
		Set CreateXML = xmldoc
'		msgbox "after set"
	Else
   		Call Error_Handller("CreateXML", "No sample XML found for generic flow. XML path formed : " & XMLRef_Path)
	End IF
	
'	msgbox "Before close"
	
	Datasheet.DisplayAlerts = True
'	Datasheet.EnableEvents = True
	Datasheet.ActiveWorkbook.Save
	Datasheet.Workbooks.Close
	Datasheet.Quit
	Set Datasheet = Nothing
'	msgbox "after close"
	
'ElseIf Ucase(mid(Flow_ID,1,4)) = "CSTM" Then
'  Reporter.ReportEvent micWarning , "CreateXML", "No test case found for custom flow: " & Testcaseid & " For Flow ID : " & Flow_ID  
'  Set CreateXML = Nothing
Else
   Call Error_Handller("CreateXML", Testcaseid & " not found")
End If

End Function

'#####################################################################
'Function:				ValidateXML
'Description			This function will validate the output reponse of the service with the values provided in the validation tab of the data sheet. 
'Date:					09-03-2016
'Author:				Pavankumar KUlkarni
'Version				V1.0
'Parameters:            vOp_XML_Path - Location of the response xml
'                       vDataFile_Path - Location of the data sheet
'                       Testcaseid - Scenario ID for which execution needs to be done
'                       vTab - Tab or worksheet which needs to be reffered.
'                       vTEST_SCENARIO_NAME - Scenario ID for which execution needs to be done
'                       vFlow_ID -  The flow id for which validations are to be made
'#####################################################################

Public Function ValidateXML(vOp_XML_Path,vDataFile_Path,vcomponent,vTEST_SCENARIO_NAME,vFlow_ID)

'MSgbox "In validate XML " & vTEST_SCENARIO_NAME & vFlow_ID

Dim Group_Xpath
Dim Group_Flowid
Dim vXPath
Dim vFlowid
Dim XPath_ID(99)
Dim Val_XPath(99)
Dim Group_Value
Dim Group_ValueID
Dim Ind_ValueID
Dim Ind_Value
Dim ValueID_Array(99)
Dim Value_Array(99)
Xpath_ID_Count = 0
XPath_Count = 0
ValueID_Count = 0
Value_Count = 0
Error_Message = "Validation failed for below validation IDs"


'If there are any validations present for the flow then proceed

If Data("Validate_Xpath") <> "" Then

'msgbox Data("Validate_Xpath")

'For loop  to get individual Xpaths.
	Validate_Xpath=ATAF_Trimmer(Data("Validate_Xpath"))
'	oExldata(oRcount,2) = ATAF_Trimmer(oExldata(oRcount,2))
	Group_Xpath = Split(Validate_Xpath,"$")
	For Each vXPath in Group_Xpath
		If vXPath <> "" Then
				Group_Flowid = Split(vXPath,"*")
				For Each vFlowid in Group_Flowid
					If vFlowid <> "" Then				
						If ISNumeric(vFlowid) Then
							XPath_ID(Xpath_ID_COunt) = vFlowid
							Xpath_ID_Count = Xpath_ID_Count + 1
						Else
							Val_XPath(XPath_Count) = vFlowid	
							XPath_Count = XPath_Count + 1						
						End If 
					End If	
				Next			
		End If	
	Next
	
	'For loop  to get individual values.
	Validate_Value=ATAF_Trimmer(Data("Validate_Value"))
	Group_Value = Split(Validate_Value,"$")
	For Each Ind_Value in Group_Value
		If Ind_Value <> "" Then
		   		Group_ValueID = Split(Ind_Value,"*")
				For Each ValueID in Group_ValueID
					If ValueID <> "" Then				
						If ISNumeric(ValueID) Then
							ValueID_Array(ValueID_Count) = ValueID
							ValueID_Count = ValueID_Count + 1
						ElseIf mid(ValueID,3,1) = "{" Then				
							Value_Array(Value_Count) = Get_Dynamic_Value(ValueID)	
							Value_Count = Value_Count + 1		
						Else
							Value_Array(Value_Count) = ValueID	
							Value_Count = Value_Count + 1						
						End If 
					End If			
				Next			
		End If
	Next
	

'msgbox "before load"

	
	validationresult="True"
	'Load the ressponse XML which needs to be validated
	Set Valxmldoc = CreateObject("Microsoft.XMLDOM")
	IF Valxmldoc.Load(vOp_XML_Path) Then
		For i=0 to (Xpath_ID_Count - 1)
			
'			msgbox XPath_ID(i) & " " & ValueID_Array(i) & Val_XPath(i)
			
			If XPath_ID(i) = ValueID_Array(i) Then
				IF NOT Valxmldoc.selectsingleNode(trim(Val_XPath(i))) is Nothing Then			
				   ValNode = Valxmldoc.selectsingleNode(trim(Val_XPath(i))).text
	'			   msgbox ValNode
	'			   msgbox "outside if			
						
					ValNode_Temp = Trim(ValNode)
					'Compare_Value = Trim(Replace(mid(Value_Array(i),3),Chr(10),""))
					Compare_Value = ATAF_Trimmer(mid(Value_Array(i),3))
	
					
					If Isnumeric(ValNode_Temp) and Isnumeric(Compare_Value) Then
						Numeric_Value = True
'When the value of the node was double integer, in order to avoid overflow error below hendeling was done. 						
						If Len (ValNode_Temp) > 9 Then
						   ValNode_Temp = Cdbl(ValNode_Temp) 
						else
						   ValNode_Temp = Clng(ValNode_Temp)
						End If
						
						If Len (Compare_Value) > 9 Then
						   Compare_Value = Cdbl(Compare_Value) 
						else
						   Compare_Value = Clng(Compare_Value)
						End If					
'						ValNode_Temp = Clng(ValNode_Temp)
'						Compare_Value = Clng(Compare_Value)
					Else
						String_Value = True
						ValNode_Temp = Cstr(ValNode_Temp)
						Compare_Value = Cstr(Compare_Value)		
					End If
					
					
					If Numeric_Value = True Then
						Select Case Mid(Value_Array(i),1,2)
						Case "=="
							'msgbox "inside ="
							If ValNode_Temp = Compare_Value Then
								'msgbox "inside = IF"
								validationresult = "True"
							Else  
								validationresult = "False"				
							End If
					
						Case ">>"
							If ValNode_Temp > Compare_Value Then
								validationresult = "True"
							Else  
								validationresult = "False"				
							End If
					
						Case "<<"
							If ValNode_Temp < Compare_Value Then
								validationresult = "True"
							Else  
								validationresult = "False"				
							End If
						Case "<>"
							If ValNode_Temp <> Compare_Value Then
								validationresult = "True"
							Else  
								validationresult = "False"				
							End If	
						Case ">="
							If ValNode_Temp >= Compare_Value Then
								validationresult = "True"
							Else  
								validationresult = "False"				
							End If
						Case "<="
							If ValNode_Temp <= Compare_Value Then
								validationresult = "True"
							Else  
								validationresult = "False"				
							End If					
						End Select	
					ElseIf String_Value = True Then	
							Compare_Result = Strcomp(ValNode_Temp,Compare_Value)
							
	'				Assumption is that for string values the comparison will be only for "equal to" operator and "not equal to" operator..
							Select Case Mid(Value_Array(i),1,2)
								   Case "=="
										If Compare_Result = 0 Then
										   validationresult = "True"
										Else 
										   validationresult = "False"	
										End If	
									 Case "<>"
							
										 If Not Compare_Result = 0 Then
										    validationresult = "True"
										 Else 
											   validationresult = "False"	
										 End If
							End Select	
					End If
					
	'				msgbox validationresult
					If validationresult = "False" and Ucase(Trim(Data("Continue_Flag"))) = "N" Then
						Warning = True
						Error_Message = Error_Message & vbNewLine & XPath_ID(i)
'						sQuery= "Update [" & Environment("Module_Name") & "$] Set [Status] = 'FAIL', [Error_Message] = '" & Error_Message & "'" & "where [TEST_SCENARIO_NAME]='" & Environment.Value("TEST_SCENARIO_NAME") & "'"   
'						Call Update_XL(Environment("TestSuite"),sQuery)	
						Call Error_Handller("ValidateXML " & XPath_ID(i), "Validation Failed. "  & vbNewLine & "Response Value :" & ValNode & vbNewLine & "Operator :" & mid(Value_Array(i),1,2) & vbNewLine & "Input Value: " & mid(Value_Array(i),3))
					ElseIf validationresult = "False" and Ucase(Trim(Data("Continue_Flag"))) = "Y" Then
						Warning = True
						Error_Message = Error_Message & " " & XPath_ID(i)
						Reporter.ReportEvent micWarning , "ValidateXML " & XPath_ID(i), "Validation Failed." & vbNewLine & "Response Value :" & ValNode & vbNewLine & "Operator :" & mid(Value_Array(i),1,2) & vbNewLine & "Input Value: " & mid(Value_Array(i),3)
					Else
						Reporter.ReportEvent micpass , "ValidateXML " & XPath_ID(i), "Validation Successful." & vbNewLine & "Response Value :" & ValNode & vbNewLine & "Operator :" & mid(Value_Array(i),1,2) & vbNewLine &  " Input Value: " & mid(Value_Array(i),3)
					End If
				ElseIf Ucase(Trim(Data("Continue_Flag"))) = "Y" Then
					Warning = True
					Error_Message = Error_Message & " " & XPath_ID(i)
					Reporter.ReportEvent micWarning , "ValidateXML " & XPath_ID(i), "Following XML Node not found." & vbNewLine & Val_XPath(i)					
'					msgbox "node not found " & Val_XPath(i)
				Else
					Warning = True
					Error_Message = Error_Message & " " & XPath_ID(i)
					call Error_Handller("ValidateXML " & XPath_ID(i), "Following XML Node not found." & vbNewLine & Val_XPath(i))
				End If
			ELSE
				Call Error_Handller("ValidateXML", "Validations provided are in sorted order. Falied for " & XPath_ID(i))		
			End If	
			
		Next	
	Else
		Warning = True
		Error_Message = "Input XMl @path "  & vOp_XML_Path & " Could not be loaded"
		Call Error_Handller("ValidateXML", "Input XMl @path "  & vOp_XML_Path & " Could not be loaded")
	End IF
End If


If Warning = True Then
	Environment("FailedComponent") = Trim(Environment("FailedComponent") & ";" & vcomponent)
'	sQuery= "Update [" & Environment("Module_Name") & "$] Set [Status] = 'FAIL', [Error_Message]='" & Error_Message & "' where [TEST_SCENARIO_NAME]='" & Environment.Value("TEST_SCENARIO_NAME") & "'"   
	sQuery= "Update [" & Environment("Module_Name") & "$] Set [Status] = 'FAIL', [Error_Message]='" & Error_Message & "', [Failed_Component]='" & mid(Environment("FailedComponent"),2) &  "' where [TEST_SCENARIO_NAME]='" & Environment.Value("TEST_SCENARIO_NAME") & "'"   
	Call Update_XL(Environment("TestSuite"),sQuery)	
	Warning = False
End If

End Function

Public Function Get_Dynamic_Value(ValueID)
				
		Dyn_Group_Value = Split(mid(ValueID,4),";")
		Dyn_Input_From = Dyn_Group_Value(0)
		Dyn_Xpath = Dyn_Group_Value(1)
		
'		As there is a closing bracket at the end of the xpath, it needs to be trimmed
		Dyn_Xpath = Mid(Dyn_Xpath,1,(Len(Dyn_Xpath) - 1))
		Dyn_XML_Path = Req_Resp_Path & TEST_SCENARIO_NAME & "\" & Dyn_Input_From & ".xml"
		
'		Load xml 
		Set Dynxmldoc = CreateObject("Microsoft.XMLDOM")
		IF Dynxmldoc.Load(Dyn_XML_Path) Then
			If NOT Dynxmldoc.selectsingleNode(trim(Dyn_Xpath)) is Nothing Then
				
			
				Dynamic_Value = Dynxmldoc.selectsingleNode(trim(Dyn_Xpath)).text
	'			Since in the modification we have skipped the operator(first 2 bytes), below step concatinates operator with the determined value
				Get_Dynamic_Value = Mid(ValueID,1,2) & Dynamic_Value
			ElseIf Ucase(Trim(Data("Continue_Flag"))) = "Y" Then
					Reporter.ReportEvent micWarning , "Dynamic Validation", "Following XML Node not found." & vbNewLine & Dyn_Xpath					
'					msgbox "node not found " & Val_XPath(i)
			Else
				   Call Error_Handller("ValidateXML ", "Following XML Node not found." & vbNewLine & Dyn_Xpath)
			End If
		Else			
			Call Error_Handller("ValidateXML,Get_Dynamic_Value", "XMl @path "  & Dyn_XML_Path & " Could not be loaded")

		End If
		
End Function
	

'#####################################################################
'Function:				Genericupdate
'Description			This function will update data from output XML or input XML into next which is configured in the "GenericUpdates" tab.This way
'                       any variables which need to be passed to next flow can be configured here
'Date:					09-03-2016
'Author:				Pavankumar KUlkarni
'Version				V1.0
'Parameters:            ixmlpath - Location of input xml
'                       oxmlpath - Location of output xml
'                       idatasheetpath - Location of the data sheet
'                       itab - Tab or worksheet which needs to be reffered.
'                       iTestScenario - Scenario ID for which execution needs to be done
'                       vFlow_ID -  The flow id for which validations are to be made
'#####################################################################

Public Function Genericupdate(ixmlpath,oxmlpath,idatasheetpath,itab,iTestScenario,iFlowID)

'MSgbox "In Generic update " & idatasheetpath

Dim Get_From_Group
Dim Get_From_Ind
Dim Get_From_Temp
Dim Get_From
Dim Get_From_ID(99)
Dim Get_From_Val(99)
Dim Get_From_ID_COunt
Dim Get_From_Val_Count
Dim Update_To_Group
Dim Update_To_Ind
Dim Update_To_Temp
Dim Update_To
Dim Update_To_ID(99)
Dim Update_To_Flow(99)
Dim Update_To_Val(99)
Dim	Update_To_ID_Count
Dim Update_To_Flow_Count
Dim Update_To_Val_Count




If Data("UpdateType") <> "" Then
   Get_From_ID_Count = 0
   Get_From_Val_Count = 0

		'For loop  to get individual Xpaths.
'		oExldata(oRcount,6) = ATAF_Trimmer(oExldata(oRcount,6))
		Get_From_Group = Split(Data("Get_From"),"$")
		For Each Get_From_Ind in Get_From_Group
			If Get_From_Ind <> "" Then
					Get_From_Temp = Split(Get_From_Ind,"*")
					For Each Get_From in Get_From_Temp
						If Get_From <> "" Then						
							If ISNumeric(Get_From) Then
								Get_From_ID(Get_From_ID_Count) = Get_From
'								msgbox Get_From_ID(Get_From_ID_Count)
								Get_From_ID_Count = Get_From_ID_Count + 1
							Else
								Get_From_Val(Get_From_Val_Count) = Get_From	
'								msgbox Get_From_Val(Get_From_Val_Count)
								Get_From_Val_Count = Get_From_Val_Count + 1						
						    End If 
						 End If 
					 Next
			End If	
		Next			
		
		
		Update_To_ID_Count = 0
		Update_To_Flow_Count = 0
		Update_To_Val_Count = 0
		'For loop  to get individual values.
'		oExldata(oRcount,7)=ATAF_Trimmer(oExldata(oRcount,7))
		Update_To_Group = Split(Data("Update_To"),"$")
		For Each Update_To_Ind in Update_To_Group
			If Update_To_Ind <> "" Then
			   		Update_To_Temp = Split(Update_To_Ind,"*")
			   		Update_To_ID(Update_To_ID_Count) = Update_To_Temp(0)
			   		Update_To_ID_Count = Update_To_ID_Count + 1
			   		Update_To_Flow(Update_To_Flow_Count) = Update_To_Temp(1)	
					Update_To_Flow_Count = Update_To_Flow_Count + 1
			   		Update_To_Val(Update_To_Val_Count) = Update_To_Temp(2)
					Update_To_Val_Count = Update_To_Val_Count + 1		   		
			   		
'					For Each Update_To in Update_To_Temp
'						If Update_To <> "" Then							
'							If ISNumeric(Update_To) Then
'								Update_To_ID(Update_To_ID_Count) = Update_To
''								msgbox Update_To_ID(Update_To_ID_Count)
'								Update_To_ID_Count = Update_To_ID_Count + 1
'							ElseIf Ucase(Mid(Update_To,1,4)) = "FLOW" Then
'								Update_To_Flow(Update_To_Flow_Count) = Update_To	
'								Update_To_Flow_Count = Update_To_Flow_Count + 1
'							Else
'								Update_To_Val(Update_To_Val_Count) = Update_To	
'								Update_To_Val_Count = Update_To_Val_Count + 1
'							End If 
'						End If			
'					Next			
			End If
		Next
		
		If UCase(Data("UpdateType")) = "FROM_OUTPUT_XML"  Then
			loadxml = oxmlpath
		ElseIf UCase(Data("UpdateType")) = "FROM_INPUT_XML" Then
			loadxml = ixmlpath
		ELSE
			Call Error_Handller("GenericUpdate", "Updates can be done either from output XML or Input XML. Falied for " & iTestScenario & vbNewLine & iFlowid)	
		End If
		
		Set Valxmldoc = CreateObject("Microsoft.XMLDOM")
		IF Valxmldoc.Load(loadxml) Then		
			For i=0 to (Get_From_ID_Count - 1)
				If Get_From_ID(i) = Update_To_ID(i) Then
'					msgbox Get_From_ID(i)  &   Get_From_Val(i)  & Update_To_ID(i)  &  Update_To_Flow(i)  &  Update_To_Val(i)
					ValNode = Valxmldoc.selectsingleNode(trim(Get_From_Val(i))).text
					'Check for enter key in the input, if found remove enter key
					Update_To_Val(i) = Trim(Replace(Update_To_Val(i),Chr(10),""))
					
					'Form the update query and execute it
					sQuery = "Update [" & Cstr(Trim(Update_To_Flow(i))) & "$] Set [" & Cstr(Trim(Update_To_Val(i))) & "] = '" & Cstr(Trim(ValNode)) & "' where [Test_Scenarios]='" & Cstr(Trim(iTestScenario)) & "'"
		    		Call Update_XL(idatasheetpath,sQuery)									   
				ELSE
					Call Error_Handller("GenericUpdate", "Updates to be done are not in sorterd order. Falied for " & Get_From_ID(i))	
				End If
			Next
		Else
		   Call Error_Handller("GenericUpdate", "XML @path "  & loadxml & " Could not be loaded")
		End IF
End If


End Function

'#####################################################################
'Function:				ExecuteQuery
'Description			This is a generic function used to execute select queries. Input includes query and location of excel output includes row count,
'                       column count and data fetched in form of array.
'Date:					09-03-2016
'Author:				Pavankumar KUlkarni
'Version				V1.0
'Parameters:            iPath - Path of the excel sheet which needs to be queried.
'                       iQuery - Select query which needs to be executed
'                       oExldata - Output data returned in the form of two dimensional array
'                       oCcount - Count of the columns which were eligible after running the query.
'                       oRcount - Count of the rows which were eligible after running the query.
'#####################################################################

Public Function ExecuteQuery(iPath,iQuery,oExldata,oCcount,oRcount)  	''Function to Read from excel database
'msgbox "ExecuteQuery : " & iQuery

oExldata = "          "
oCcount = 0
oRcount = 0
Dim dataarray(1000,1000)                              											''Array to store the contents from database
Dim temp_colcount
 
Set objCon = CreateObject("ADODB.Connection")         											''set up database connection. MS excel is a database here
Set objRecordSet = CreateObject("ADODB.Recordset")                      

On Error Resume Next
objCon.Open  "Provider=Microsoft.JET.OLEDB.4.0;" _ 
			& "Data Source=" & iPath & ";" _  
			& "Extended Properties='Excel 8.0;HDR=Yes;IMEX=1';"
			
''Error handelling		
If err.number <> 0 Then   																		''If opening of database fails                         
Msgbox "Error Number :" & Err.Number &VBNewLine& "Error Description :" & Err.Description &VBNewLine& "Database Path :" & iPath
errorcount=0
	For ec = 1 To 4    																			''Retry opening for 4 more times
	   	   err.clear
   		   Set objCon = CreateObject("ADODB.Connection")    
   		   Set objRecordSet = CreateObject("ADODB.Recordset") 
   		   objCon.Open  "Provider=Microsoft.JET.OLEDB.4.0;" _ 
				& "Data Source=" & iPath & ";" _  
				& "Extended Properties='Excel 8.0;HDR=Yes;IMEX=1';"
   		If err.number <> 0 Then
		   Msgbox "Error Number :" & Err.Number &VBNewLine& "Error Description :" & Err.Description &VBNewLine& "Database Path :" & iPath 	
		Else 
	  	   Exit For
		End If
	errorcount = errorcount + 1
	Next
End If
	
If errorcount =4 Then   																		''If maximum number of errors reached terminate the program
   Call Error_Handller("Execute_Query", "Error Number :" & Err.Number &VBNewLine& "Error Description :" & Err.Description &VBNewLine& "Database Path :" & iPath )	
End If
      
' Execute Query       
objRecordSet.Open iQuery, objCon     

'Number of  columns in the table    
colCount= objRecordSet.Fields.Count  


temp_colcount = colcount - 1
rowcount=0



While objRecordSet.EOF=false
'   msgbox "in while"
	If temp_colcount > 0 Then
		For i=0 to temp_colcount
	        dataarray(rowcount,i) = objRecordSet.fields(i)
			'msgbox dataarray(rowcount,i)
		Next  
			objRecordSet.moveNext
			rowcount=rowcount+1
	End If
Wend	
   	oExldata = dataarray
	oCcount=colcount - 1
	oRcount=rowcount-1
'	objRecordSet.save
   	Set objRecordSet = Nothing
   	objCon.Close
	Set objCon = Nothing

End Function

'#####################################################################
'Function:				ExecuteQuery
'Description			This is a generic function used to execute update queries. Input includes query and location of excel.
'Date:					09-03-2016
'Author:				Pavankumar KUlkarni
'Version				V1.0
'Parameters:            sPath - Path of the excel sheet which needs to be updated.
'                       sQuery - Update query which needs to be executed
'#####################################################################

Public Function Update_XL(sPath,sQuery)

'msgbox "Update_XL : " & sPath & sQuery

On error resume next
   For sError=1 to 1
	   Dim objAdodbConnection, objAdodbRecordSet
	   Dim sADODB_Con,sRecordSet	
	   Dim sResult
	   sResult=""
	   Const adOpenKeyset=1
	   Const adLockOptimistic=3
	   Set sADODB_Con=Createobject("ADODB.Connection")	
	   Set sRecordSet=Createobject("ADODB.Recordset")
       sADODB_Con.ConnectionString="Provider=Microsoft.Jet.OLEDB.4.0;" _ 
	   & "Data Source=" & sPath & ";" _  
	   & "Extended Properties='Excel 8.0;HDR=Yes;Mode=ReadWrite;ReadOnly=false';"';IMEX=1
	   sADODB_Con.Open
	   sRecordSet.Open sQuery,sADODB_Con,adOpenKeyset,adLockOptimistic
	   'sRecordSet.Save
	   sADODB_Con.Close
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

'#####################################################################
'Function:				Error_Handller
'Description			This is a generic function invoked when flow is in error.Also some repeated action like closig excel sheet are included in func.
'Date:					09-03-2016
'Author:				Pavankumar KUlkarni
'Version				V1.0
'Parameters:            CallingFunction - Function in which error occured.
'                       Error_Details - Detailed error message
'#####################################################################


Public Function Error_Handller(CallingFunction, Error_Details)

  Reporter.ReportEvent micFail, CallingFunction,Error_Details
'  SystemUtil.CloseProcessByName("EXCEL.EXE")
'  ExitAction
  
  End Function
