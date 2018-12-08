## ATF_Execu
'#####################################################################
' ATAF Executor Library
'
' Created 12-10-2015 by Harold van Geenhuizen
' Purpose: 	Builds the reports for the test
'
' Functions Included
' - Public Function AE_ExecuteScriptLine(arrTestScriptArray,intCount)
' - Public Function ATAF_Execute_Snippet(arrTestScript,RowCounter)
'Changes:
' Deleted Function AE_ExecuteScriptLine 09-03-2016 by Deepak P
'#####################################################################
Option Explicit

'#####################################################################
' Declarations
'#####################################################################

'#####################################################################
' Constants
'#####################################################################

'#####################################################################
' Main
'#####################################################################


'#####################################################################
'Function:				ATAF_Execute_Snippet
'Description			This Function executes the rows of the snippet sheet.
'						
'Date:					08-02-2016
'Author:				Deepak Parari
'Version				V2.0
'Parameters:			arrTestScript(Elements of the snippet row in an array),RowCounter (Row number in the snippet sheet.)
'Comment 				V1.0 DP 0802 Basic function is created
'Comment 				V2.0 DP 2905 Conditional statement handeling.
'#####################################################################
Public Function ATAF_Execute_Snippet(arrTestScript,RowCounter)

Dim strFunctionName
Dim strSnippetResult
Dim strNextStep
Dim strErrorHandling
Dim arrNextStep
Dim NextStep

On Error Resume Next

'Get the Keyword name for the script line to be executed.
Set strFunctionName = GetRef(trim(arrTestScript(RowCounter,3)))

If err.number <> 0 Then
	gintError = FunctionError
	On Error GoTo 0
	Call ERR_HandleError(gintError)
End If
'Call the Keyword function to perform the operation. Values to be passed are the Script array and Row counter.
strSnippetResult = strFunctionName(arrTestScript,RowCounter)
Set strFunctionName = Nothing
        
strNextStep = Datatable.GetSheet("Snippet").GetParameter(2).ValueByRow(RowCounter)
strErrorHandling = Ucase(Datatable.GetSheet("Snippet").GetParameter(8).ValueByRow(RowCounter))

If Len(strNextStep) = 0 Then
	strCurStep = Datatable.GetSheet("Snippet").GetParameter(1).ValueByRow(RowCounter)
	NextStep = strCurStep + 1
	ATAF_Execute_Snippet = Trim(NextStep)
	If strSnippetResult <> "True" and strErrorHandling = "YES"  Then
	 gintError = KeywordError
	End If
	Exit Function
End If
arrNextStep = Split(strNextStep, "|")
If strSnippetResult = True Then	
	NextStep = arrNextStep(0)
ElseIf strSnippetResult = False Then	   
	If UBound(arrNextStep) = 0 Then
		NextStep = arrNextStep(0)
	Else
		NextStep = arrNextStep(1)
	End If
	If strSnippetResult <> "True" and strErrorHandling = "YES"  Then
	gintError = KeywordError
	End If		
End If
ATAF_Execute_Snippet = Trim(NextStep)
	
End Function

## ATAF_Planner

'#####################################################################
' ATAF Planner Library
'
' Created 12-02-2016 by kapil Gupta
' Purpose: 	This library contains the core driver functions of the ATAF to initialize the script and execute components
'
' Functions Included
' - Public Function ATAF_Driver(ScenarioName,ModuleName)
' - Public Function ATAF_ApplicationObjectDescriptionMap
' - Public Function ATAF_LoadApplicationEnvVariable
' - Public Function ATAF_Trimmer
' - Public Function ATAF_Read_ScenarioComponent(TEST_DATA_FILE, TEST_SCENARIO_COMPONENT_FLOW, ModuleName, TEST_SCENARIO_NAME)
' - Public Function ATAF_Read_Test_Scripts(strScriptToExecute)
' - Public Function ATAF_ApplicationObjectDescriptionMapXML()
'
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
'Function:				ATAF_Driver
'Description			DAT_Driver function is used as a driver to handle Test  Automation Execution.
'						Initializes and Declares all the required Global and Local variables for test execution
'						Close all open browser and excel process by name except the IE browser process as it can be used for ALM
'						Load Test Resources as per the Test requirement using config file
'						Initialize DAT_TestSuite variables
'						Created a new result folder update the full path in result environment variables
'						Assign the path data sheet, object map sheet, snippet to the environment variable
'						Create the class for project data
'						Load the object repository based on Object repositiry type, provided in Config file
'						Read the component name in sequence and execute.
'						Identify the component type.
'Date:					22-01-2016
'Author:				Kapil Gupta
'Version				V1.3
'Parameters:
'Comment 				V1.0 KG 200116 Basic function is created
'Comment 				V1.1 KG assign the valus to the env variable (Data sheet, snippet, Object Map etc.) based on input provided in config file for project path
'Comment        		V1.2 DP Change done in Scenario name setting when only one scenario is run.
'Comment				V1.3 HvG Added XML Object sheet handling
'#####################################################################

'@ Declaration of variables for the Functions in "Lib_Global_DAT_API" file

Dim oBrDes 
Dim oBrObjList
Dim objIndex
Dim ScenarioName
Dim ModuleName
Dim ReportXMLfile
Dim EXECUTION_FLAG
Dim TEST_SCENARIO_DESCRIPTION
Dim TEST_SCENARIO_NAME
Dim TEST_SCENARIO_COMPONENT
Dim TEST_SCENARIO_COMPONENT_FLOW
Dim TEST_DATA_FILE
Dim TEST_SNIPPET_FILE
Dim App_BROWSER
Dim ComponentStatus
Dim Associate_IntOR
Dim arrAssociate_IntOR
Dim orSheet
Dim RowCount
Dim TotalTestCases

ComponentStatus = True

Public Function ATAF_Driver(ScenarioName,ModuleName)
	'If Environment("TestIteration") = "1" Then
	
	'Kill the existing browser process except IE if any
    SystemUtil.CloseProcessByName("CHROME.EXE")
	SystemUtil.CloseProcessByName("FIREFOX.EXE")
  SystemUtil.CloseProcessByName("IEXPLORE.EXE")
	'Kill the existing runnning process for excel.
	SystemUtil.CloseProcessByName("EXCEL.EXE")
	
	On error resume next
	If UCASE(Environment("IS_ALM_RUNNING_ON_SAME_SYSTEM")) <> "NO" Then
		Err.Clear 'Clearing error generated if Env variable not present.
		'Disabled the reporter event.
		reporter.Filter = 3
		'Updated VBS code to close the IE 11 browser 
		'commenting the code as there is issue with IE11
		'Close the IE browser except the ALM browser
		Dim iCnt :iCnt = 0
		'Incase Occur occurs move to next step
		'On Error Resume Next
		'Using Descriptive Programming in UFT to create the browser object
		Set objBrowser = Description.Create
		objBrowser("micclass").Value = "Browser"
		'Creating the Page Desription
		Set objPage = Description.Create
		objPage("micclass").Value = "Page"
		'Get all browsers which are opened
		Set allBrowser = Desktop.ChildObjects(objBrowser)
		'Taking the count of browsers
		iCntBrowser = allBrowser.Count - 1
		'if no browsers were found, exit
 	 	If iCntBrowser < 0 Then     
			'Do Nothing
		Else
			'Looping untiL the last opened browser
			For iCnt = 0 To iCntBrowser
				'Get the page object from the browser
				Set objPg = allBrowser(iCnt).ChildObjects(objPage)(0)
				'exit if the last open browser is ALM  (as we don't want to close this)
				If iCntBrowser=0 AND InStr(objPg.GetROProperty("title"), "HP Application Lifecycle Management") > 0 AND InStr(objPg.GetROProperty("title"), "3270d.html") > 0 Then
					If objPg.exist Then	
						If iCntBrowser=0 AND InStr(objPg.GetROProperty("title"), "HP Application Lifecycle Management") > 0 and InStr(objPg.GetROProperty("title"), "3270d.html") > 0 Then
							On Error GoTo 0
						End If
					End If
				End If	
				'Close the browser
				If InStr(objPg.GetROProperty("title"), "HP Application Lifecycle Management") = 0 and InStr(objPg.GetROProperty("title"), "3270d.html") = 0 Then
					If objPg.exist Then
						If InStr(objPg.GetROProperty("title"), "HP Application Lifecycle Management") = 0 and InStr(objPg.GetROProperty("title"), "3270d.html") = 0 Then
							allBrowser(iCnt).Close  
						End If
					End If
				End If	
			Next 
		End If	
 	
		'Destroying the objects
		Set objBrowser = Nothing
		Set objPg = Nothing 
		Set objPage = Nothing 
	
		reporter.Filter = 0	
	Else 
		'SystemUtil.CloseProcessByName("IEXPLORE.EXE")
    End If
         
 
	'Load Test Resources as per the Test requirement
	If UCase(Environment("LoadTestResources")) = "TRUE" Then
		'To track the Transaction time of the DAT_Driver
		Services.StartTransaction Environment("TestName")
		
		'Load  DAT_EnvironmentFile
	On Error Resume Next	
    If (Environment.ExternalFileName  = "") Then
    	Environment.LoadFromFile(Environment("Environment_Settings"))
    End If
    
     
        		
    'assign the value for environment variable based on project path in confir file
		Environment("TestSuite") = 	Environment("ProjectPath") & "Test Scenarios\" & Environment("Test_Suite")
		Environment("ApllicationSnippet") = 	Environment("ProjectPath") & "Snippets\" & Environment("Apllication_Snippet")
		Environment("TestDataFileName") = 	Environment("ProjectPath") & "Test Data\" & Environment("Test_DataFileName")
		Environment("ORM_Excel_File_Path") = 	Environment("ProjectPath") & "Object Repository\" & Environment("ORM_Excel_FilePath")
		Environment("TestResults") = Environment("ProjectPath") & "Result"
		Environment("TestObjects_TSR_Path") = 	Environment("ProjectPath") & "Object Repository"
		Environment("Module_Name") = ModuleName		
		
		
		'Load  DAT_Testscenarios for the particular module 
		DataTable.ImportSheet Environment("TestSuite"),ModuleName,"Global"
	End if
	
	If UCase(Environment("ReportType")) = "ALM" or (Environment("ReportType")) = "" Then
      	'Creates DAT Report files
				gstrReport = "ALM"
	'End if
	'If UCase(Environment("ReportType")) = "XML" or UCase(Environment("ReportType")) = "HTML" Then
		'*********  Results Folder creation if user need result in local folder and particular format ************
    ' Created a new result folder update the full path in result environment variables
    Dim fso, FolderName, oFolder
    Set fso = CreateObject("Scripting.FileSystemObject")
    	'FolderName = Environment("ProjectName") & "-" & ModuleName & "-" & Environment("TestName") & "-" & "Test Execution - " & Day(Now) & "-" & Month(Now) & "-" & Year(Now) & "_" & Hour(Time) & "." & Minute(Time) & "." & Second(Time)
    	'FolderName = Environment("TEST_SCENARIO_NAME")
    	''FolderName = DataTable("TEST_SCENARIO_NAME") & "_" & Day(Now) & "-" & Month(Now) & "-" & Year(Now) & "_" & Hour(Time) & "." & Minute(Time) & "." & Second(Time) 
    	
    	If mid(DataTable("TEST_SCENARIO_NAME"),1,3) = "MF_" Then
    		FolderName = DataTable("TEST_SCENARIO_NAME")
			Dim screenfolder
			screenfolder = "Screens"
			If fso.FolderExists(Environment("TestResults")&"\"& FolderName&"\"&screenfolder) Then
      		Else
			Set oScreenFolder = fso.CreateFolder(Environment("TestResults")&"\"& FolderName&"\"&screenfolder)
      		End If
    	Else 
    		FolderName = ScenarioName & "_" & Day(Now) & "-" & Month(Now) & "-" & Year(Now) & "_" & Hour(Time) & "." & Minute(Time) & "." & Second(Time)
    	End If
    	
      If fso.FolderExists(Environment("TestResults")&"\"& FolderName) Then
      	Environment("ResultsFolderName") = Environment("TestResults")&"\"& FolderName
      Else
				Set oFolder = fso.CreateFolder(Environment("TestResults")&"\"& FolderName)
				Environment("ResultsFolderName") = Environment("TestResults")&"\"& FolderName
      End If
      
        			
      If UCase(Environment("ReportType")) = "XML" Then
      	'Creates DAT Report XML files
				gstrReport = "XML"
        ReportXMLfile = Environment("ResultsFolderName")  & "\" & Environment("TestName") & ".xml"
        'Function to create XML file is pending
        'Call function
      End If
        			
      If UCase(Environment("ReportType")) = "HTML" Then
      	'Creates DAT Report HTML files
        ReportXMLfile = Environment("ResultsFolderName")  & "\" & Environment("TestName") & ".html"
        'Function to create HTXML file is pending
        'Call function
      End If
		End If
		
    Set oFolder = Nothing
    Set fso = Nothing
    'Import Object Repositories related to Test
		Select Case UCase(Environment("Object_Repository_Type"))
			'if all the object needs to read from the map file
			Case "OBJ_XML_FILE"
				'Read the map file and assign unique dictonary key to each object
				Call ATAF_ApplicationObjectDescriptionMapXML()
				
			Case "OBJ_EXL_FILE"
				'Read the map file and assign unique dictonary key to each object
				Call ATAF_ApplicationObjectDescriptionMap ()
									
			'if all the object which are used in the application in TSR file		
			Case "OBJ_TSR_FILE"            
				Associate_IntOR  = Environment("OR_TSR_FILES_Name")
				'Split the tsr files names and keep them in array
				arrAssociate_IntOR = Split(Associate_IntOR,";")
				RepositoriesCollection.RemoveAll() 
				For orSheet = 0 to UBound(arrAssociate_IntOR)
					'associate the object repository
					RepositoriesCollection.Add(Environment("TestObjects_TSR_Path")&"\"&arrAssociate_IntOR(orSheet))     'Associate Internal Object Repositories
					Wait 1
				Next
					
			'If object needs to refer from object map excel file as well as tsr file	
			Case "BOTH_OBJ_TSR_EXL_FILE"        
				Associate_IntOR  = Environment("OR_TSR_FILES_Name")
				'Split the tsr files names and keep them in array
				arrAssociate_IntOR = Split(Associate_IntOR,";")
				RepositoriesCollection.RemoveAll() 
				For orSheet = 0 to UBound(arrAssociate_IntOR)
					'associate the object repository
					RepositoriesCollection.Add(Environment("TestObjects_TSR_Path")&"\"&arrAssociate_IntOR(orSheet))     'Associate Internal Object Repositories
					Wait 1
				Next
					
				'Read the map file and assign unique dictonary key to each object
				Call ATAF_ApplicationObjectDescriptionMap ()
				
		End Select
        
    'Load environment variable 
    Call ATAF_LoadApplicationEnvVariable ()
    Environment("LoadTestResources") =  "FALSE"
		
		'Read the variable form test suite
		EXECUTION_FLAG = DataTable("EXECUTION_FLAG")
		TEST_SCENARIO_DESCRIPTION = DataTable("TEST_SCENARIO_DESCRIPTION")
		TEST_SCENARIO_NAME = DataTable("TEST_SCENARIO_NAME")
		Environment.Value("TEST_SCENARIO_NAME") = TEST_SCENARIO_NAME
		TEST_SCENARIO_COMPONENT_FLOW = DataTable("TEST_SCENARIO_COMPONENT_FLOW")
		TEST_DATA_FILE = DataTable("TEST_DATA_FILE")
		TEST_SNIPPET_FILE = DataTable("TEST_SNIPPET_FILE")
		App_BROWSER = DataTable("BROWSER")
						
		'Initialize the test suite and check if need to execute in file system or one scenario in one time
		'If scenario name passed as FileSystem will execute all the scenarios one by one
		'Excution flag will check only in case of file system
		'if particular scenario name is passed it will execute the particular scenario
			
		If UCase(Trim(ScenarioName)) = UCase(Trim("FileSystem")) Then
			DataTable.GetSheet("Global").SetCurrentRow Environment("TestIteration")
			'Check execution flag
			If UCase(Trim(EXECUTION_FLAG)) = "Y"  Then
				'Execute the scenario
					
				'Start transaction for the scenario
				call AR_StartReport("scenario",TEST_SCENARIO_NAME)
					
				'Execute the scenario
				call ATAF_Read_ScenarioComponent(TEST_DATA_FILE, TEST_SCENARIO_COMPONENT_FLOW, ModuleName, TEST_SCENARIO_NAME)
					
				'End transaction for the scenario
				call AR_EndReport("scenario",TEST_SCENARIO_NAME)
					
			ElseIf UCase(Trim(EXECUTION_FLAG)) = "N"  Then
				'report the message in report that scenario needs to execute manually
				Reporter.ReportEvent micDone, DataTable("TEST_SCENARIO_NAME",DtGlobalSheet),"Need to Execute Manually to know the Test Status since the Test is not Flaged for Execution through Test Automation"				
				
			Else
				'report the message in report that execution flag is wrong
				Reporter.ReportEvent micWarning, DataTable("TEST_SCENARIO_NAME",DtGlobalSheet),"Need to Execute Manually to know the Test Status as provided flag is other than Y or N"				
				
			End if 	
				
		Else
				
			RowCount = DataTable.GetSheet("Global").GetRowCount
    		For TotalTestCases = 1 To RowCount Step 1
    			DataTable.GetSheet("Global").SetCurrentRow(TotalTestCases)
					TEST_SCENARIO_DESCRIPTION = DataTable("TEST_SCENARIO_DESCRIPTION")
			    TEST_SCENARIO_NAME = DataTable("TEST_SCENARIO_NAME")
			    Environment.Value("TEST_SCENARIO_NAME") = TEST_SCENARIO_NAME
			    TEST_SCENARIO_COMPONENT_FLOW = DataTable("TEST_SCENARIO_COMPONENT_FLOW")
			    TEST_DATA_FILE = DataTable("TEST_DATA_FILE")
			    TEST_SNIPPET_FILE = DataTable("TEST_SNIPPET_FILE")
			    App_BROWSER = DataTable("BROWSER")
					If UCase(Trim(ScenarioName)) = Ucase(Trim(TEST_SCENARIO_NAME))Then
						'Start transaction for the scenario
						call AR_StartReport("scenario",TEST_SCENARIO_NAME)
								
						'Execute the scenario
						call ATAF_Read_ScenarioComponent(TEST_DATA_FILE, TEST_SCENARIO_COMPONENT_FLOW, ModuleName, TEST_SCENARIO_NAME)
						
						'End transaction for the scenario
						call AR_EndReport("scenario",TEST_SCENARIO_NAME)
						strScenarioMatch = "Y"
						Exit For						
					End if
					strScenarioMatch = "N"
				Next
					If strScenarioMatch = "N" Then
						'report the message in report that execution flag is wrong
						Reporter.ReportEvent micWarning,ScenarioName,"scenario name is not available in the scenario sheet"
					End If
			End If 

End Function


'#####################################################################
'Function:				ATAF_ApplicationObjectDescriptionMap
'Description			This Function will load all the  object from the object map file to Dictionary object with Items and Keys from  a worksheet. 
'Date:					22-01-2016
'Author:				Kapil Gupta
'Version				V1.1
'Parameters:
'Comment 				V1.0 KG 2001 Basic function is created
'Comment 				V1.1 KG 2201 Added validation if Key is missing 
'#####################################################################
	Dim GEN_ORM_DicKey,GEN_ORM_Dicitem,GEN_ORM_dict_obj
	
Public Function ATAF_ApplicationObjectDescriptionMap

	
	'Creating the Excel Object
	set GEN_ORM_objExcel = createobject("excel.application")
	'Creating the Workbooks object
	set GEN_ORM_objWB = GEN_ORM_objExcel.workbooks.open (Environment("ORM_Excel_File_Path"))
	'Creating the sheet object
	set GEN_ORM_objsheet = GEN_ORM_objWB.worksheets(Environment("ORM_Excel_Sheet_Name"))
	'Creating dictonary object
	Set GEN_ORM_dict_obj = CreateObject("Scripting.Dictionary")
		'Initiating the loop for object map sheet from row no two to end of file
		For i= 2 to GEN_ORM_objsheet.usedrange.rows.count
		'Assign the object name to the varible
		GEN_ORM_DicKey= trim(GEN_ORM_objsheet.Cells(i,1))
		'Assign the object Description to the varible		
		GEN_ORM_Dicitem= trim(GEN_ORM_objsheet.Cells(i,2))


			' Ensure function should display error message if there is no object name for any available Object description  
			If (GEN_ORM_DicKey = null) then
				'Sending test fail details in case of object name is not provided. 
    			Reporter.ReportEvent micFail, "Object repository Map file" , "Object key is missing for " & GEN_ORM_DicKey & "excel row no " & i
			End If


			' Ensure function should display error message if there is no object description for any available Object name  
			If (GEN_ORM_Dicitem = "") then
     			'Sending test fail details in case of object description is not provided. 
     			Reporter.ReportEvent micFail, "Object repository Map file" , "Object description is missing for " & GEN_ORM_Dicitem & "excel row no " & i
     		End If


			' In case of duplicate keyword
 			If GEN_ORM_dict_obj.exists(GEN_ORM_DicKey) then
 				'test will be stopped if the duplicate key exist in the object map file
 		    	'Sending test fail details in case of object description is not provided. 
				Reporter.ReportEvent micFail, "Object repository Map file" , "test stopped as Duplicate Object name exist for " & GEN_ORM_DicKey & "excel row no " & i
				'Exit test as duplicate key exists.
				ExitTest
			End If
		
		
		'Add the object name as dictonary object key and object description as dictonary object item for each row of object map sheet
		GEN_ORM_dict_obj.Add GEN_ORM_DicKey,GEN_ORM_Dicitem 

	'Release GEN_ORM_DicKey and GEN_ORM_Dicitem variable for next row
	Set GEN_ORM_DicKey = nothing
	Set GEN_ORM_Dicitem = nothing
		
		Next
	'Quit and Release excel application once dictonary object is created for the object map file	
	GEN_ORM_objExcel.Quit
	set GEN_ORM_objExcel=nothing
	
End Function


'#####################################################################
'Function:				ATAF_LoadApplicationEnvVariable
'Description			This Function will load all the application specific data 
'Date:					08-02-2016
'Author:				Kapil Gupta
'Version				V1.0
'Parameters:
'Comment 				V1.0 KG 0802 Basic function is created
'Comment 				
'#####################################################################

Public Function ATAF_LoadApplicationEnvVariable
	
	Dim GEN_APP_ENV_objExcel
	Dim GEN_APP_ENV_objWB
	Dim GEN_APP_ENV_objsheet
	Dim GEN_APP_ENV_NAME
	Dim GEN_APP_ENV_VALUE
	Dim intCount
	Dim sQuery
	Dim xmlDoc
	Dim objNodesList
	Dim strName
	Dim strValue
	Dim strTemp
	
	If Instr(Ucase(Environment("TestDataFileName")),".XML") <> 0 Then			
		'Create the Query
		sQuery = "//Environments/Variable"
	
		'Load the XML
		Set xmlDoc = CreateObject("Microsoft.XMLDOM")
		xmlDoc.Async = False
		xmlDoc.Load(Environment("TestDataFileName"))	
		    
		'Select the objects to import	
 		Set objNodesList = xmlDoc.SelectNodes(sQuery)
 
 		'If any found
 		If objNodesList.length > 0 then
			For intCount = 0 to objNodesList.length - 1
				strName = objNodesList(intCount).getattribute("Name")	
				strValue = objNodesList(intCount).getattribute("Value")
				If Instr(strValue,"$") <> 0 Then
					strTemp = AT_ReplaceDynamicVariable(strValue)
					strValue = strTemp
				End If	
				'Assign the variable name to the environment variable
				GEN_APP_ENV_NAME = strName 	 
				'Assign the variable value to the environment variable	
				GEN_APP_ENV_VALUE =	strValue	
				'assign the environment variable name and value
				Environment.Value(GEN_APP_ENV_NAME) = GEN_APP_ENV_VALUE

				'Release GEN_APP_ENV_NAME and GEN_APP_ENV_VALUE variable for next row
				Set GEN_APP_ENV_NAME = nothing
				Set GEN_APP_ENV_VALUE = nothing				
			Next  
  	End If
  
  	'Clear objects
  	Set objNodesList = Nothing
		Set xmlDoc = Nothing	
			
		'report error
		If Err.Number > 0 Then
			Reporter.ReportEvent micFail, "Environment Variable error", Err.Description
			Err.Clear 
		End If	
	Else
		On Error Resume Next
		'Creating the Excel Object
		set GEN_APP_ENV_objExcel = createobject("excel.application")
		'Creating the Workbooks object
		set GEN_APP_ENV_objWB = GEN_APP_ENV_objExcel.workbooks.open (Environment("TestDataFileName"))
		'Creating the sheet object
		set GEN_APP_ENV_objsheet = GEN_APP_ENV_objWB.worksheets("Environments")
		
'		If "Environments" tab is not available in data sheet, an error is returned and the sheet is left open resulting in issues later.
'		Below peice of code ensures closing of the excel sheet gracefully. 
		If err.number<>0 Then
			GEN_APP_ENV_objWB.Save
			GEN_APP_ENV_objWB.Close
			GEN_APP_ENV_objExcel.Quit
			Set GEN_APP_ENV_objWB = nothing
			set GEN_APP_ENV_objExcel=nothing
			err.clear
		End If
		
		For intCount= 2 to GEN_APP_ENV_objsheet.usedrange.rows.count
			'Assign the variable name to the variable
			GEN_APP_ENV_NAME= trim(GEN_APP_ENV_objsheet.Cells(intCount,1))
			'Assign the variable value to the environment variable		
			GEN_APP_ENV_VALUE= trim(GEN_APP_ENV_objsheet.Cells(intCount,2))
		
			'assign the environment variable name and value
			Environment.Value(GEN_APP_ENV_NAME) = GEN_APP_ENV_VALUE
        Next
			'Release GEN_APP_ENV_NAME and GEN_APP_ENV_VALUE variable for next row
			GEN_APP_ENV_objWB.Save
			GEN_APP_ENV_objWB.Close
			GEN_APP_ENV_objExcel.Quit
			Set GEN_APP_ENV_objWB = nothing
			set GEN_APP_ENV_objExcel=nothing
		
'		Next
		'Quit and Release excel application once all environment variable is added	
'		GEN_APP_ENV_objExcel.Quit
'		set GEN_APP_ENV_objExcel=nothing
	
	End If
	
End Function




	'#####################################################################
'Function:				ATAF_Trimmer
'Description			This Function replaces the carriage return and trim the string if any spaces exists on the left hand side or right hand side of the string.
'Date:					08-02-2016
'Author:				Kapil Gupta
'Version				V1.0
'Parameters:			strKeyword
'Comment 				V1.0 KG 0802 Basic function is created
'Comment 				
'#####################################################################

public Function ATAF_Trimmer(strKeyword)
	strKeyword=Replace(strKeyword,vbNewLine,"")
	strKeyword=Replace(strKeyword,vblf,"")
	strKeyword=Replace(strKeyword,VbCrLf,"")
	strKeyword=Replace(strKeyword,VbCr,"")
	strKeyword=Trim(strKeyword)
	ATAF_Trimmer=strKeyword
End Function


'#####################################################################
'Function:				ATAF_Read_ScenarioComponent
'Description			This Function read the component flow and execute.
'						It will also initializ the data class for the partuicular component.
'Date:					08-02-2016
'Author:				Kapil Gupta
'Version				V1.0
'Parameters:			TEST_DATA_FILE, TEST_SCENARIO_COMPONENT_FLOW, ModuleName, TEST_SCENARIO_NAME
'Comment 				V1.0 KG 0802 Basic function is created
'Comment 				
'#####################################################################

Dim ComponentItr, arrTEST_SCENARIO_COMPONENT,Component,Data
public Function ATAF_Read_ScenarioComponent(TEST_DATA_FILE, TEST_SCENARIO_COMPONENT_FLOW, ModuleName, TEST_SCENARIO_NAME)

'		Initialize the faliled component list per scenario
		'Initialize the faliled component list per scenario
		Environment("FailedComponent") = " "  
		Environment("ErrorMessage") = ""
		temp = ""      
        'Read the Component Name from the Test in Sequencial Order
        ComponentStatus = True
        ComponentItr = 0
        TEST_SCENARIO_COMPONENT = Split(TEST_SCENARIO_COMPONENT_FLOW,"$")
        For Each Component in TEST_SCENARIO_COMPONENT
            If Component <> "" Then
            	ComponentItr = ComponentItr + 1
            	'remove the unwanted spaces from the component name
            	Component =ATAF_Trimmer(Component)
                    If ComponentStatus = True Then                                 
                    	
                    	Select Case UCase(Left(Trim(Component),3))
                    	
                    		'case for function wihch needs to execute
                        	Case "FNC"
                        		'Start transaction for the Component
								call AR_StartReport("Component",Component)
                        		''New instance
'                        		Load the data class for the particular component
								ComponentItrset = ComponentItr - 1
								Set Data = DataBuilder.Load((Environment("TestDataFileName")), TEST_DATA_FILE, ComponentItrset, Component)
'                        		Execute the finction which is mentioned in the component flow								
								ExecuteGlobal Component
								'End transaction for the Component
								call AR_EndReport("Component",Component)
                            
							' case for Snippet wihch needs to execute 
                       		Case "SNP"
                       			'Start transaction for the scenario
								call AR_StartReport("Component",Component)
'                        		Load the data class for the particular component
                       			ComponentItrset = ComponentItr - 1
								Set Data = DataBuilder.Load((Environment("TestDataFileName")), TEST_DATA_FILE, ComponentItrset, Component)
'                        		Execute the Snippet which is mentioned in the component flow								
								Call ATAF_Read_Test_Scripts(Component)
								'End transaction for the Component
								call AR_EndReport("Component",Component)
								
							'' case for API component or custom flow wihch needs to execute 
                       		Case "CST"
                       			'Start transaction for the scenario
								call AR_StartReport("Component",Component)
'                        		Load the data class for the particular component
                       			ComponentItrset = ComponentItr - 1
								Set Data = DataBuilder.Load((Environment("TestDataFileName")), TEST_DATA_FILE, ComponentItrset, Component)
'                        		Execute the Snippet which is mentioned in the component flow
								Environment("API_SELECT_RUN") = Environment("ProjectPath") & "Custom Flows\API_SELECT_RUN"
								LoadAndRunAction Environment("API_SELECT_RUN"), "API_SELECT_RUN", oneIteration,Component
								'End transaction for the Component
								call AR_EndReport("Component",Component)
	

							' case for SOP services wihch needs to execute 
                        	Case "SOP"
                            	'Start transaction for the scenario
                        		call AR_StartReport("component",Component)
                        		'Load the data class for the particular component
                       			ComponentItrset = ComponentItr - 1
								Set Data = DataBuilder.Load((Environment("TestDataFileName")), TEST_DATA_FILE, ComponentItrset, Component)
'								Call the SOAP execute function
                        		Call SOAP_Execute(Environment("TestDataFileName"),Component,TEST_SCENARIO_NAME,ComponentItrset)
                        		'End transaction for the Component
                        		call AR_EndReport("component",Component) 
                        	Case "RES"
                            	'Start transaction for the scenario
                        		call AR_StartReport("component",Component)
                        		'Load the data class for the particular component
                       			ComponentItrset = ComponentItr - 1
								Set Data = DataBuilder.Load((Environment("TestDataFileName")), TEST_DATA_FILE, ComponentItrset, Component)
'								Call the REST execute function
                        		Call REST_Execute(Environment("TestDataFileName"),Component,TEST_SCENARIO_NAME,ComponentItrset)
                        		'End transaction for the Component
                        		call AR_EndReport("component",Component) 
                    	End Select
                	Else
                    	Exit For
                	End If
			End if	
                
		Next
	
End Function

'#####################################################################
'Function:				ATAF_Read_Test_Scripts
'Description			This Function reads the snippet file to be executed. Sets the snippet sheet and puts the data into an array and calls the execute line function.
'						
'Date:					08-02-2016
'Author:				Deepak Parari
'Version				V4.0
'Parameters:			strScriptToExecute
'Comment 				V1.0 KG 0802 Basic function is created
'Comment 				V2.0 Error handling added.
'Comment                V3.0 Added logic to create data table
'Comment                V4.0 Addded logic for error and conditional flow handling
'#####################################################################
Public Function ATAF_Read_Test_Scripts(strScriptToExecute)

Dim IRow
Dim ICol
Dim arrTestScript()
Dim iRowCounter
Dim iColCounter
Dim strCurrentStep
Dim intRowID


On error resume next
	'Create a data sheet for snippet and import the same from snippet excel file.
	DataTable.AddSheet("Snippet")
	DataTable.ImportSheet Environment("ApllicationSnippet"),strScriptToExecute,"Snippet"
	
	IRow = DataTable.GetSheet("Snippet").GetRowCount
	ICol = DataTable.GetSheet("Snippet").GetParameterCount
	
	'Logic to check if specified snippet sheet is loaded.
	If err.Number <> 0 Then
		Call AR_AddExecuteLinetoReport(micFail,"Snippet sheet is not loaded.","Failed: The Snippet sheet:"& "'" & strScriptToExecute & "'"& " is not imported. Please verify.")
		Exit Function
	End If
	
	ReDim arrTestScript(IRow,ICol)
    'Read the rows in the snippet sheet and put them into an array.
     For iRowCounter = 1 to IRow
        For iColCounter = 1 To ICol
         arrTestScript(iRowCounter,iColCounter) = Datatable.GetSheet("Snippet").GetParameter(iColCounter).ValueByRow(iRowCounter)      
        Next	
     Next
     Set iRowCounter = Nothing

	'Get the first step to be executed from snippet sheet. 
	strCurrentStep = Datatable.GetSheet("Snippet").GetParameter(1).ValueByRow(1)
    gintError = NoError
    'Code to get the row number from each step and call the execute snippet function
    'get the next step to be executed and continue till END is reached.
    Do
		intRowID = GetRowNumber(strCurrentStep)

    	If intRowID <> "StepNotFound"  Then		
    		GoToStep = ATAF_Execute_Snippet(arrTestScript,intRowID)
    		On error goto 0
    		Call ERR_HandleError(gintError)
			'Reseting the Error counter
			gintError = NoError
    		strCurrentStep = GoToStep
    	Else    		
    		Exit Do
    	End If
   	Loop While GoToStep <> "END"
	
End Function

'#####################################################################
'Function:				GetRowNumber
'Description			This function get the row number in the snippet sheet for the corresponding test step.
'						
'Date:					18-04-2016
'Author:				Deepak Parari
'Version				V1.0
'Parameters:			strStepNo
'Comment 				V1.0 DP 1804 Basic function is created
'Comment 				V2.0 DP 1606 Error Handling and Conditional Handling
'Comment                
'#####################################################################
Function GetRowNumber(strStepNo)

Dim IRow
Dim iRowCounter
Dim strGetStepNo


IRow = DataTable.GetSheet("Snippet").GetRowCount
'Get the row number from the snippet sheet after iteratting through all rows.
For iRowCounter = 1 to IRow
	strGetStepNo = Datatable.GetSheet("Snippet").GetParameter(1).ValueByRow(iRowCounter)
	If strGetStepNo = strStepNo Then
		GetRowNumber = iRowCounter
		Exit For
	End If
	GetRowNumber = "StepNotFound"
Next  	
If GetRowNumber = "StepNotFound" Then
	Reporter.ReportEvent micWarning, "Execute Snippet Row", "StepNo : " & strStepNo & " not found."
	gintError = StepNotFound
	Call ERR_HandleError(gintError)
	'Reseting the Error counter
	gintError = NoError
End If
   	
End Function

'#####################################################################
'Function:			ATAF_ApplicationObjectDescriptionMapXML
'Description		This Function will load all the  object from the objectXML file to Dictionary object with Items and Keys 
'Date:					14-04-2016
'Author:				Harold van Geenhuizen
'Version				V1.2
'Parameters:
'Comment 				V1.0 KG 2001 Basic function is created
'Comment 				V1.1 KG 2201 Added validation if Key is missing 
'#####################################################################
Public Function ATAF_ApplicationObjectDescriptionMapXML()

	Dim strSheetName
	Dim strQuery
	Dim xmlDoc
	Dim objNodesList
	Dim intCount
	Dim strObjectName
	Dim strObjectValue
	
	'Create the Query
	strSheetName = Environment("ORM_Excel_Sheet_Name")
	strQuery = "//ObjectRepository/ObjectSheet[@ObjectSheetName='" & strSheetName & "']/Object"
	
	'Load the XML
	Set xmlDoc = CreateObject("Microsoft.XMLDOM")
	xmlDoc.Async = False
	xmlDoc.Load(Environment("ORM_Excel_File_Path"))
	
	'Creating dictonary object
	Set GEN_ORM_dict_obj = CreateObject("Scripting.Dictionary")
		
	'Select the objects to import	
  Set objNodesList = xmlDoc.SelectNodes(strQuery)
 
 	'If any found
 	If objNodesList.length > 0 then
 
  	For intCount = 0 to objNodesList.length -1
   		GEN_ORM_DicKey = objNodesList(intCount).getattribute("ObjectName")
  		GEN_ORM_Dicitem = objNodesList(intCount).getattribute("ObjectIdentification")
  		
			' Ensure function should display error message if there is no object name or description  
			If (GEN_ORM_DicKey = null) Then
				'Sending test fail details in case of object name is not provided. 
    		Reporter.ReportEvent micFail, "Object repository Map XML" , "Object key is missing for line " & intCount
			ElseIf (GEN_ORM_Dicitem = "")  Then			 
     		'Sending test fail details in case of object description is not provided. 
     		Reporter.ReportEvent micFail, "Object repository Map XML" , "Object description is missing for " & GEN_ORM_DicKey 
     	End If

			' In case of duplicate keyword
 			If GEN_ORM_dict_obj.exists(GEN_ORM_DicKey) then
 				'test will be stopped if the duplicate key exist in the object map file
	    	'Sending test fail details in case of object description is not provided. 
				Reporter.ReportEvent micFail, "Object repository Map file" , "test stopped as Duplicate Object name exist for " & GEN_ORM_DicKey
				'Exit test as duplicate key exists.
				ExitTest
			End If
				
			'Add the object name as dictonary object key and object description as dictonary object item for each row of object map sheet
			GEN_ORM_dict_obj.Add GEN_ORM_DicKey,GEN_ORM_Dicitem 
					
		Next
  
  End If
  
  Set objNodesList = Nothing
	Set xmlDoc = Nothing
	
	
End Function

## Reporter

'#####################################################################
' ATAF Reporter Library
'
' Created 12-10-2015 by Harold van Geenhuizen
' Purpose: 	Builds the reports for the test
'
' Functions Included
' - Public Sub AR_StartReport(strType,strTestScriptName)
' - Public Sub AR_EndReport(strType,strTestScriptName)
' - Public Sub AR_AddExecuteLinetoReport(strStatus,strTest,strReportLine)
' - Public Function AR_HandleExcelReportSheet(strAction, strReportLine)
' - Public Function AR_HandleXMLReportSheet(strAction, strReportLine) 
'
'Changes:
'#####################################################################
Option Explicit

'#####################################################################
' Declarations
'#####################################################################

'#####################################################################
' Constants
'#####################################################################
Public Const FileOpen									= "open"
Public Const FileClose								= "close"
Public Const FileAdd									= "add" 
Public Const ReportPath								= "Report\"
Public Const FileTypeXLS							= ".xlsx"
Public Const FileTypeXML							= ".xml"
'#####################################################################
' Main
'#####################################################################

'#####################################################################
'Function:			Start Report
'Date:					19-09-2015
'Author:				Harold van Geenhuizen
'
'Purpose:				Starts the reporting
'
'Parameters:
' - strTestScriptName 	- the test script name
'#####################################################################
Public Sub AR_StartReport(strType,strTestScriptName)

	Dim arrNow
	
	arrNow = Split(GEN_GetTodayDateTime, "|")

	If gstrReport = "ALM" Then
		If Lcase(strType) = "component" Then
			Reporter.ReportEvent micDone, "Start Component", "Component " & strTestScriptName & " has started"
		ElseIf Lcase(strType) = "scenario" Then
			Reporter.ReportEvent micDone, "Start Scenario", "Scenario " & strTestScriptName & " has started"
		End If
	ElseIf Lcase(gstrReport) = "xls" Then	
		If Lcase(strType) = "scenario" Then
			If gblnALMSource Then
				gstrResultFileName = gstrPath & Left(strTestScriptName, (Len(strTestScriptName)-4)) & "_" & arrNow(0) & FileType
			Else
				gstrResultFileName = gstrPath & ReportPath & Left(strTestScriptName, (Len(strTestScriptName)-4)) & "_" & arrNow(0) & FileTypeXLS
			End If			
			Reporter.ReportEvent micDone, "Start XLS Report", "File " & gstrResultFileName & " has been created"
			Call AR_HandleExcelReportSheet(FileOpen,"Scenario " & strTestScriptName & " has started")
		ElseIf Lcase(strType) = "test" Then	
			Call AR_HandleExcelReportSheet(FileAdd,"Testscript " & strTestScriptName & " has started")		
		ElseIf Lcase(strType) = "component" Then	
			Call AR_HandleExcelReportSheet(FileAdd,"Component " & strTestScriptName & " has started")		
		End If
	ElseIf Lcase(gstrReport) = "xml" Then	
		If Lcase(strType) = "scenario" Then
			Reporter.ReportEvent micDone, "Start XML Report", "File " & gstrResultFileName & " has been created"
			Call AR_HandleXMLReportSheet(FileOpen,"Scenario " & strTestScriptName & " has started")
		ElseIf Lcase(strType) = "test" Then	
			Call AR_HandleXMLReportSheet(FileAdd,"Testscript " & strTestScriptName & " has started")		
		ElseIf Lcase(strType) = "component" Then
				Call AR_HandleXMLReportSheet(FileAdd,"Component " & strTestScriptName & " has started")
		End If	
	End If
	
End Sub

'#####################################################################
'Function:			End Report
'Date:					19-09-2015
'Author:				Harold van Geenhuizen
'
'Purpose:				End the reporting
'
'Parameters:
' - strTestScriptName 	- the test script name
'#####################################################################
Public Sub AR_EndReport(strType,strTestScriptName)
	
	If gstrReport = "ALM" Then
		If Lcase(strType) = "component" Then
			Reporter.ReportEvent micDone, "End Component", "Component " & strTestScriptName & " has ended"
		ElseIf Lcase(strType) = "scenario" Then
			Reporter.ReportEvent micDone, "End Scenario", "Scenario " & strTestScriptName & " has ended"
		End If
	ElseIf Lcase(gstrReport) = "xls" Then
    If Lcase(strType) = "scenario" Then	
			Call AR_HandleExcelReportSheet(FileClose,"Scenario " & strTestScriptName & " has ended")
			Reporter.ReportEvent micDone, "End XLS Report", "Scenario " & strTestScriptName & " has ended"
		End If
		If Lcase(strType) = "test" Then	
			Call AR_HandleExcelReportSheet(FileAdd,"Testscript " & strTestScriptName & " has ended")
		End If
		If Lcase(strType) = "component" Then	
			Call AR_HandleExcelReportSheet(FileAdd,"Component " & strTestScriptName & " has ended")
		End If	
	ElseIf Lcase(gstrReport) = "xml" Then
    If Lcase(strType) = "scenario" Then	
			Call AR_HandleXMLReportSheet(FileClose,"Scenario " & strTestScriptName & " has ended")
			Reporter.ReportEvent micDone, "End XML Report", "Scenario " & strTestScriptName & " has ended"
		End If
		If Lcase(strType) = "test" Then	
			Call AR_HandleXMLReportSheet(FileAdd,"Testscript " & strTestScriptName & " has ended")
		End If	
		If Lcase(strType) = "component" Then	
			Call AR_HandleXMLReportSheet(FileAdd,"Component " & strTestScriptName & " has ended")
		End If	
	End If
	
End Sub

'#####################################################################
'Function:			Add line to Report
'Date:					19-09-2015
'Author:				Harold van Geenhuizen
'
'Purpose:				End the reporting
'
'Parameters:
' - strStatus			- the status(micPass, micFail, micDone, micWarning)
' - strTest				-	the test step description
' - strReportLine	- the actual report line
'#####################################################################
Public Sub AR_AddExecuteLinetoReport(strStatus,strTest,strReportLine)

	Dim strReportXLSLine
	
	If gstrReport = "ALM" Then
		Reporter.ReportEvent strStatus,strTest,strReportLine
	ElseIf Lcase(gstrReport) = "xls" Then	
		strReportXLSLine = strStatus & "##" & strTest & "##" & strReportLine
		Call AR_HandleExcelReportSheet(FileAdd,strReportXLSLine)
	ElseIf Lcase(gstrReport) = "xml" Then	
		strReportXLSLine = strStatus & "##" & strTest & "##" & strReportLine
		Call AR_HandleXMLReportSheet(FileAdd,strReportXLSLine)	
	End If
	
End Sub

'#####################################################################
'Function:			Handle Excel report
'Date:					19-09-2015
'Author:				Harold van Geenhuizen
'
'Parameters:
' - strAction 		- the action to be done (open, close, add)
' - strReportLine	- the actual report line
'#####################################################################
Public Function AR_HandleExcelReportSheet(strAction, strReportLine)

	Dim fso
	Dim strSheetName
	Dim arrNow
	Dim arrReportLine
	Dim objRange
	Dim strALMResourceName
	Dim strFileResourceName
	Dim strFileLocation
	Dim strResourceType
	
	Set fso = CreateObject("Scripting.FileSystemObject")
		
	If strAction = FileOpen Then
		If not fso.FileExists(gstrResultFileName) then
			gobjXLSFile.Workbooks.Add
			Set gobjXLSSheet = gobjXLSFile.ActiveWorkbook.Worksheets(1)
		Else
			set gobjXLSWorkBook = gobjXLSFile.workbooks.open(gstrResultFileName)
			Set gobjXLSSheet = gobjXLSWorkBook.Worksheets.Add 
		End If
		
		gobjXLSFile.Visible=False
			
		arrNow = Split(GEN_GetTodayDateTime, "|")
			
		strSheetName = "TestDetails_" & arrNow(1)
			
		gobjXLSSheet.Name = strSheetName
		gobjXLSSheet.Cells(1, 1).Value = "Step Status"
		gobjXLSSheet.Cells(1, 2).Value = "Test"
		gobjXLSSheet.Cells(1, 3).Value = "Report line"
		gobjXLSSheet.Cells(1, 1).Style = "Check Cell"
		gobjXLSSheet.Cells(1, 2).Style = "Check Cell"
		gobjXLSSheet.Cells(1, 3).Style = "Check Cell"
		gintReportLineCount = gintReportLineCount + 1
		gobjXLSSheet.Cells(gintReportLineCount,1).Value = strReportLine
		gobjXLSSheet.Cells(gintReportLineCount,1).Style = "Input"
		gobjXLSSheet.Cells(gintReportLineCount,2).Value = ""
		gobjXLSSheet.Cells(gintReportLineCount,2).Style = "Input"
		gobjXLSSheet.Cells(gintReportLineCount,3).Value = ""
		gobjXLSSheet.Cells(gintReportLineCount,3).Style = "Input"
		gintReportLineCount = gintReportLineCount + 1
	End If
	
	If strAction = FileAdd  Then
		arrReportLine = Split(strReportLine,"##")
		If IsNumeric(arrReportLine(0)) Then
			Select Case arrReportLine(0)
				Case 0
					gobjXLSSheet.Cells(gintReportLineCount,1).Value = "Passed"
					gobjXLSSheet.Cells(gintReportLineCount,1).Style = "Good"
					gobjXLSSheet.Cells(gintReportLineCount,2).Value = arrReportLine(1)
					gobjXLSSheet.Cells(gintReportLineCount,2).Style = "Good"
					gobjXLSSheet.Cells(gintReportLineCount,3).Value = arrReportLine(2)
					gobjXLSSheet.Cells(gintReportLineCount,3).Style = "Good"
				Case 1
					gobjXLSSheet.Cells(gintReportLineCount,1).Value = "Failed"
					gobjXLSSheet.Cells(gintReportLineCount,1).Style = "Bad"
					gobjXLSSheet.Cells(gintReportLineCount,2).Value = arrReportLine(1)
					gobjXLSSheet.Cells(gintReportLineCount,2).Style = "Bad"
					gobjXLSSheet.Cells(gintReportLineCount,3).Value = arrReportLine(2)
					gobjXLSSheet.Cells(gintReportLineCount,3).Style = "Bad"
				Case 2
					gobjXLSSheet.Cells(gintReportLineCount,1).Value = "Done"
					gobjXLSSheet.Cells(gintReportLineCount,1).Style = "Neutral"
					gobjXLSSheet.Cells(gintReportLineCount,2).Value = arrReportLine(1)
					gobjXLSSheet.Cells(gintReportLineCount,2).Style = "Neutral"
					gobjXLSSheet.Cells(gintReportLineCount,3).Value = arrReportLine(2)
					gobjXLSSheet.Cells(gintReportLineCount,3).Style = "Neutral"
				Case 3
					gobjXLSSheet.Cells(gintReportLineCount,1).Value = "Warning"
					gobjXLSSheet.Cells(gintReportLineCount,1).Style = "Note"	
					gobjXLSSheet.Cells(gintReportLineCount,2).Value = arrReportLine(1)
					gobjXLSSheet.Cells(gintReportLineCount,2).Style = "Note"
					gobjXLSSheet.Cells(gintReportLineCount,3).Value = arrReportLine(2)
					gobjXLSSheet.Cells(gintReportLineCount,3).Style = "Note"					
			End Select 
		Else	
			gobjXLSSheet.Cells(gintReportLineCount,1).Value = strReportLine
			gobjXLSSheet.Cells(gintReportLineCount,1).Style = "Calculation"
			gobjXLSSheet.Cells(gintReportLineCount,2).Style = "Calculation"
			gobjXLSSheet.Cells(gintReportLineCount,3).Style = "Calculation"	
		End If
		gintReportLineCount = gintReportLineCount + 1
	End If
	
	If strAction = FileClose Then
		If gblnALMSource Then
			gobjXLSFile.displayAlerts = False 
			gobjXLSFile.ActiveWorkbook.SaveAs gstrResultFileName
			gobjXLSFile.ActiveWorkbook.Close
			gobjXLSFile.Application.Quit
		
			'gstrResultFileName = gstrPath & Left(strTestScriptName, (Len(strTestScriptName)-4)) & "_" & arrNow(0) & FileType
			strFileLocation = gstrPath 
			strFileResourceName = Right(gstrResultFileName,Len(gstrResultFileName) - Len(gstrPath))
			strALMResourceName = strFileResourceName
			strResourceType = "Data table"
			
			Call GEN_SaveResourceToALM(strALMResourceName,strFileResourceName,strFileLocation,strResourceType,"")		
		
		Else
			gobjXLSSheet.Cells(gintReportLineCount,1).Value = strReportLine
			gobjXLSSheet.Cells(gintReportLineCount,1).Style = "Input"
			gobjXLSSheet.Cells(gintReportLineCount,2).Value = ""
			gobjXLSSheet.Cells(gintReportLineCount,2).Style = "Input"
			gobjXLSSheet.Cells(gintReportLineCount,3).Value = ""
			gobjXLSSheet.Cells(gintReportLineCount,3).Style = "Input"
			gintReportLineCount = gintReportLineCount + 1
			Set objRange = gobjXLSSheet.UsedRange
    	objRange.EntireColumn.Autofit()
	
			If not fso.fileexists(gstrResultFileName) then
				gobjXLSFile.displayAlerts = False 
				gobjXLSFile.ActiveWorkbook.SaveAs gstrResultFileName
				gobjXLSFile.ActiveWorkbook.Close
				gobjXLSFile.Application.Quit
			Else
		 		gobjXLSFile.displayAlerts = False 
				gobjXLSWorkBook.Save
				gobjXLSWorkBook.Close
				gobjXLSFile.Application.Quit
			End If
		
		End If
	  Set fso = Nothing ' Release fso object
	
	End If
	
End Function


'#####################################################################
'Function:			Handle XML report
'Date:					19-09-2015
'Author:				Harold van Geenhuizen
'
'Parameters:
' - strAction 		- the action to be done (open, close, add)
' - strReportLine	- the actual report line
'#####################################################################
Public Function AR_HandleXMLReportSheet(strAction, strReportLine)

	Dim xmlDoc
	Dim objRoot
	Dim objRecord
	Dim objReport
	Dim objIntro
	Dim objName
	Dim strActualLine
	Dim objAddReport
	
  Set xmlDoc = CreateObject("Microsoft.XMLDOM")
	xmlDoc.Async = True
	'xmlDoc.Load(gstrResultFileName)
  If not xmlDoc.Load(gstrResultFileName) Then
  	Set objRoot = xmlDoc.createElement("TestRun")  
		xmlDoc.appendChild objRoot	
	Else 
		'set root element
		Set objRoot = xmlDoc.documentElement
		Set objRecord = xmlDoc.selectSingleNode("//TestReport")
  End If
  
	'FileOpen
	If strAction = FileOpen Then
			
		'add first record
		Set objRecord = xmlDoc.createElement("StartTest") 
		objRecord.Text = strReportLine
		objRoot.appendChild objRecord 
		
		'Report Layer
		Set objReport = xmlDoc.createElement("TestReport") 
		objRoot.appendChild objReport 
		
		'Add intro
		Set objIntro = xmlDoc.createProcessingInstruction("xml","version='1.0'")  
		xmlDoc.insertBefore objIntro,xmlDoc.childNodes(0)  
		
		'Save file
		xmlDoc.Save gstrResultFileName 

	'FileAdd
	ElseIf strAction = FileAdd Then
		arrReportLine = Split(strReportLine,"##")  
		If IsNumeric(arrReportLine(0)) Then
			'get last component line
			Set objAddReport = objRecord.LastChild
		
			'Create the report line
			Select Case arrReportLine(0)
				Case 0
					strActualLine = "Passed; " &  arrReportLine(1) &": " & arrReportLine(2)
				Case 1
					strActualLine = "Failed; " & arrReportLine(1) & ": " & arrReportLine(2)
				Case 2
					strActualLine = "Done; " & arrReportLine(1) & ": " & arrReportLine(2)
				Case 3
					strActualLine = "Warning; " & arrReportLine(1) & ": " & arrReportLine(2)				
			End Select 
			Set objName = xmlDoc.createElement("ReportLine")
			objName.Text = strActualLine
			objAddReport.appendChild objName
			
		Else	
		'It is a component line
			Set objName = xmlDoc.createElement("Component")
			objName.Text = strReportLine
			objRecord.appendChild objName
		End If
						
		'Save the message
		xmlDoc.Save gstrResultFileName 		
		
	'FileClose
	ElseIf strAction = FileClose Then
  	Set objName = xmlDoc.createElement("EndTest")  
		objName.Text = strReportLine
		objRoot.appendChild objName  
		xmlDoc.Save gstrResultFileName 
	
	'Error situation
	Else
		Reporter.ReportEvent micFail, "XML Report Line", strReportLine
	End If
	
	Set xmlDoc = Nothing
	
End Function
