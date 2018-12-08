## Translator

'#####################################################################
' ATAF Translator Library
'
' Created 12-10-2015 by Harold van Geenhuizen
' Purpose:	- translate the script line to actions
'						- strips the data in the line
'						- replaces variable data
'						- reacts to errors
'
' Functions Included
' - Public Function AT_ReplaceDynamicVariable(strDynamicVariable)
' - Function AT_GetVariableValue(strVariableName)
' - Private Function Week(dteValue)
'Changes:
' Deleted Public Function AT_ReplaceDynamicVariable on 09-03-2016 by Deepak P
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
'Function:			Replace Dynamic Variable
'Date:					19-09-2015
'Author:				Harold van Geenhuizen
'
'Parameters:
' - strDynamicVariable 	- variable to be translated
'#####################################################################
Public Function AT_ReplaceDynamicVariable(strDynamicVariable)

	Dim strTempParam
	Dim strReplaced
	
	strTempParam = Mid(strDynamicVariable, 2, (Len(strDynamicVariable)) - 2)
	
	Select Case Lcase(strTempParam)
		Case "today"
			strReplaced = Date
		Case "tomorrow"
			strReplaced = DateAdd("d",1,Date)	
		Case "yesterday"
			strReplaced = DateAdd("d",-1, Date)
		Case "nextmonth"
			strReplaced = DateAdd("m",1, Date)	
		Case "lastmonth"
			strReplaced = DateAdd("m",-1, Date)	
		Case "nextyear"
			strReplaced = DateAdd("yyyy",1, Date)
		Case "lastyear"
			strReplaced = DateAdd("yyyy",-1, Date)
		Case "time"
			strReplaced = Time
		Case "weeknr"
			strReplaced = CStr(Week(Date))
		Case "nextweeknr"
			strReplaced = CStr(Week(Date) + 1)
		Case "lastweeknr"
			strReplaced = CStr(Week(Date) - 1)
		Case "empty"
    	strReplaced = ""
		Case Else	
			strReplaced = strTempParam
	End Select
	
	'print strReplaced
	
	AT_ReplaceDynamicVariable = strReplaced
 	
End Function


Private Function Week(dteValue)
   'Monday is set as first day of week
   Dim lngDate
   Dim intWeek
   
   'If january 1. is later then thursday, january 1. is not in week 1
   If Not Weekday("01/01/" & Year(dteValue), vbMonday) > 4 Then
      intWeek = 1
   Else
      intWeek = 0
   End If
   'Sets long-value for january 1.
   lngDate = CLng(CDate("01/01/" & Year(dteValue)))
   
   'Finds the first monday of year
   lngDate = lngDate + (8 - Weekday("01/01/" & Year(dteValue), vbMonday))
   'Increases week by week until set date is passed
   While Not lngDate > CLng(CDate(dteValue))
      intWeek = intWeek + 1
      lngDate = lngDate + 7
   Wend
   'If the date set is not in week 1, this finds latest week previous year
   If intWeek = 0 Then
      intWeek = Week("31/12/" & Year(dteValue) - 1)
   End If
   Week = intWeek
   
End Function
## Data Handler



Class DataClass

	'#region Public variables

	Public FileName     'Excel WorkBook
	Public vSheet       'Excel WorkSheet
	Public iRow         'Excel Row where test data is contained
	Public strCompon		'Name of Component for Data

	'#region Public/Private getters
	'------------------------------------------------------
	' Name: Function Load
	'
	' Purpose: This function makes the TestData dictionary available
	'    to the test.	
	'
	' Input:
	'    FileName: Path to the Workbook where test data is stored
	'    vSheet   : Name of the Worksheet where the data is stored
	'    iRow     : Row where the data is retrieved from	
	'
	' Output:
	'     Object- Scripting.Dictionary
	'------------------------------------------------------
	Public Default Property Get Load(FileName, vSheet, iRow, Component)

	If Not CreateObject("Scripting.FileSystemObject").FileExists(FileName) Then
		Reporter.ReportEvent micFail, "Load", "The speficied file '" & FileName & "' does not exist."
		Exit Property
	End If

	With Me
		.FileName = FileName
		.vSheet = vSheet
		.iRow = iRow
		.strCompon = Component
	End With

	Set Load = BuildHashTable

	End Property

	'------------------------------------------------------
	' Name: Function BuildHashTable
	'
	' Purpose: This function does the core operation of building the
	'    test data dictionary.	
	'
	' Input:
	'    None
	'
	' Output:
	'     None
	'------------------------------------------------------
	Private Property Get BuildHashTable
	
		Dim oConn, oRS, arrData, x, oDict, sQuery, strTemp, strName, strValue, objNodesList, intCount

		Set BuildHashTable = Nothing

		If Instr(Ucase(Me.FileName),".XML") <> 0 Then
			
			'Set the ScriptDir
			Set oDict = CreateObject("Scripting.Dictionary")
		
			'Create the Query
		  sQuery = "//ApplicationName[@ApplName='" & Me.vSheet & "']/LineNumber[@Component_Name='" & Me.strCompon & "']/Variable"
	
		  'Load the XML
		  Set xmlDoc = CreateObject("Microsoft.XMLDOM")
		  xmlDoc.Async = False
		  xmlDoc.Load(Me.FileName)	
		    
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
					oDict.Add strName,strValue 
				Next  
  		End If
  
  		'Clear objects
  		Set objNodesList = Nothing
			Set xmlDoc = Nothing	
			
			'report error
			If Err.Number > 0 Then
				Reporter.ReportEvent micFail, "BuildHashTable", Err.Description
				Err.Clear : Exit Property
			End If
	
		Else
			
			CONST adOpenStatic = 3
			CONST adLockOptimistic = 3
			CONST adCmdText = "&H0001"

			On Error Resume Next
			Set oConn = CreateObject("ADODB.Connection")
			Set oRS = CreateObject("ADODB.RecordSet")

			'Open Connection
			oConn.Open "Provider=Microsoft.Jet.OLEDB.4.0;" &_
			"Data Source=" & Me.FileName & ";" & _
			"Extended Properties=""Excel 8.0;HDR=Yes;IMEX=1"";"

			'Query
			TCID = "'" & Environment("TEST_SCENARIO_NAME") & "'"
			' TCID = "SEPAIB1a_TS002"
			sQuery = "Select * From [" & Me.vSheet & "$] " & "where TEST_SCENARIO_NAME = " & TCID

			'Run query against WorkBook
			oRS.Open sQuery, oConn, 3, 3, 1

			If Err.Number > 0 Then
				Reporter.ReportEvent micFail, "BuildHashTable", Err.Description
				Err.Clear : Exit Property
			End If

			'Move RecordSet to the target Row
			For x = 1 to Me.iRow : oRS.MoveNext : Next

			Set oDict = CreateObject("Scripting.Dictionary")

			'Use a For..Loop to Build Scripting.Dictionary
			For x = 0 to oRS.Fields.Count - 1
				With oDict
					If Instr(oRS(x).Value,"$")<> 0 Then
						strTemp = AT_ReplaceDynamicVariable(oRS(x).Value)
						oRS(x).Value = strTemp
					End If	
					.Add "" & oRS(x).Name, "" & oRS.Fields(x)
				End With
			Next
		
			'Error here generally occurs if there is an invalid character
			'in the Heading -> (oRS(x).Name)
			If Err.Number > 0 Then
				Reporter.ReportEvent micFail, "BuildHashTable", Err.Description
				Err.Clear : Exit Property
			End If
		End If
	
		Set BuildHashTable = oDict
		On Error Goto 0    
	End Property

End Class


'New instance
Function DataBuilder

Set DataBuilder = New DataClass

End Function

## Error library

'#####################################################################
' General Error Library
'
' Created 12-10-2015 by Harold van Geenhuizen
'
' Functions Included
' - Public Function ERR_HandleError(intError)
' - Sub ERR_KillExcel
' - Sub ERR_KillBrowser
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
'General Errors			0000 to 0999
Const NoError														= 0000
Const ALM_Connection_Error							= 0001
Const Login_Error												= 0002
Const PageNotFound_Error								= 0003
Const ParameterTranslate_Error					= 0004
Const Initalisation_Error								= 0005
Const ActionWord_Error									= 0006
Const LogOut_Error											= 0007
Const PageNotSet_Error									= 0008
Const BrowserNotLaunched_Error					= 0009
Const ApplicationNotDefined_Error				= 0010
Const InputFormatNotFound_Error					=	0011
Const NoScriptNameFound_Error						= 0012
Const VuGenScript_Error									= 0013
Const SnippetError											=	0014
Const ConfigFileError										=	0015
Const VariableNotFoundError							= 0016
Const ObjectVariableNotFoundError				= 0017
Const ValidationObjectNotFoundError			= 0018
Const KeywordError                        =0019
Const StepNotFound                        =0020
Const FunctionError                       =0021



'ATR Errors					1000 to 1050
Const SheetNotFound_Error								= 1001
Const SheetNotSaved_Error  							= 1002

'CFE Errors	        1050 to 1100

'Siebel Errors			1101 to 1150



'#####################################################################
'Functie:			Handle Error
'Datum:				12-10-2015
'Auteur:			Harold van Geenhuizen
'
'Parameters:
' 	intError	-	Errorcode 
'#####################################################################
Public Function ERR_HandleError(gintError)
	
	'General Errors
	If gintError = NoError Then '0000
'		AR_AddExecuteLinetoReport micPass, "Error Handling General", "No errors during this part"
		
		
	ElseIf gintError = ALM_Connection_Error Then '0001
		AR_AddExecuteLinetoReport micFail, "Error Handling General", "ALM Connection Error"
		Call ERR_KillExcel	
		Call ERR_KillBrowser
		ExitTestIteration
	ElseIf gintError = Login_Error Then	'0002
		AR_AddExecuteLinetoReport micFail, "Error Handling General", "Cannot Log In To Application"
		Call ERR_KillExcel	
		Call ERR_KillBrowser
		ExitTestIteration
	ElseIf gintError = PageNotFound_Error Then	'0003
		AR_AddExecuteLinetoReport micFail, "Error Handling General", "Page not found"
		ExitTestIteration	
	ElseIf gintError = ParameterTranslate_Error Then '0004	
		AR_AddExecuteLinetoReport micFail, "Error Handling General", "Parameters not translated"
		ExitTestIteration
	ElseIf gintError = Initalisation_Error Then '0005	
		AR_AddExecuteLinetoReport micFail, "Error Handling General", "Initalisation Error"
		ExitTestIteration
	ElseIf gintError = ActionWord_Error Then	'0006
		AR_AddExecuteLinetoReport micFail, "Error Handling General", "Actionword not Known"
		ExitTestIteration
	ElseIf gintError = LogOut_Error Then '0007
		AR_AddExecuteLinetoReport micFail, "Error Handling General", "Log out error"
		ExitTestIteration
	ElseIf gintError = PageNotSet_Error Then '0008 
		AR_AddExecuteLinetoReport micFail, "Error Handling General", "Page not defined in application"
		ExitTestIteration
		ElseIf gintError = BrowserNotLaunched_Error Then '0009
		AR_AddExecuteLinetoReport micFail, "Error Handling General", "Browser not launched"
		Call KillExcel
		ExitTestIteration
	ElseIf gintError = ApplicationNotDefined_Error Then '0010
		AR_AddExecuteLinetoReport micFail, "Error Handling General", "Application is not defined"
		Call ERR_KillExcel	
		Call ERR_KillBrowser
		ExitTestIteration
	ElseIf gintError = InputFormatNotFound_Error Then '0011
		AR_AddExecuteLinetoReport micFail, "Error Handling General", "Input format is not defined"
		Call ERR_KillExcel	
		Call ERR_KillBrowser
		ExitTestIteration
	ElseIf gintError = NoScriptNameFound_Error Then '0012
		AR_AddExecuteLinetoReport micFail, "Error Handling General", "No testscript name found in Scenario"
		Call ERR_KillExcel	
		ExitTestIteration
	ElseIf gintError = VuGenScript_Error Then '0013	
		AR_AddExecuteLinetoReport micFail, "Error Handling General", "No Testscript name given"
		Call ERR_KillExcel	
		Call ERR_KillBrowser
		ExitTestIteration
	ElseIf gintError = SnippetError Then '0014
		AR_AddExecuteLinetoReport micFail, "Error Handling General", "Error during Snippet processing"
'		Call ERR_KillExcel	
'		Call ERR_KillBrowser
		ExitTestIteration	
	ElseIf gintError = ConfigFileError Then	'0015
		AR_AddExecuteLinetoReport micFail, "Error Handling General", "Error during config file processing"
		Call ERR_KillExcel	
		Call ERR_KillBrowser
		ExitTestIteration	
	ElseIf gintError = VariableNotFoundError Then	'0016
		AR_AddExecuteLinetoReport micFail, "Error Handling General", "Variable not found"
		Call ERR_KillExcel	
		Call ERR_KillBrowser
		ExitTestIteration	
	ElseIf gintError = ObjectVariableNotFoundError Then	'0017
		AR_AddExecuteLinetoReport micFail, "Error Handling General", "Variable not found"
		Call ERR_KillExcel	
		Call ERR_KillBrowser
		ExitTestIteration			
	ElseIf gintError = ValidationObjectNotFoundError Then	'0018
		AR_AddExecuteLinetoReport micFail, "Error Handling General", "Validation Object not found"
		Call ERR_KillExcel	
		Call ERR_KillBrowser
		ExitTestIteration			
    ElseIf gintError = KeywordError Then '0019
	    AR_AddExecuteLinetoReport micFail, "Error Handling Snippet", "Exiting test iteration due to errors in Snippet component: " & Component
	    Call AR_EndReport("Component",Component)
		ExitTestIteration
	ElseIf gintError = StepNotFound Then '0020
		AR_AddExecuteLinetoReport micFail, "Error in Getting Next Step", "Exiting test iteration due to errors in getting next step from snippet component: " & Component
		Call AR_EndReport("Component",Component)
		ExitTestIteration
	ElseIf gintError = FunctionError Then '0020
		AR_AddExecuteLinetoReport micFail, "Snippet Function not found", "Exiting test iteration as Snippet Function in " &Component & " is not found. "
		Call AR_EndReport("Component",Component)
		ExitTestIteration		
		
		
	'ATR Errors	
	ElseIf gintError = SheetNotFound_Error Then	'1001
		AR_AddExecuteLinetoReport micFail, "Error Handling ATR Application", "Time sheet not found"
		Call ERR_KillExcel	
		Call ERR_KillBrowser
		ExitTestIteration
	ElseIf gintError = SheetNotSaved_Error Then	'1002
		AR_AddExecuteLinetoReport micFail, "Error Handling ATR Application", "Time sheet not saved"
		Call ERR_KillExcel	
		Call ERR_KillBrowser
		ExitTestIteration
		
	'unknown error	
	Else
		AR_AddExecuteLinetoReport micFail, "Error Handling General", "An unknown error has occurred"
		Call ERR_KillExcel	
		Call ERR_KillBrowser
		ExitTestIteration
	End If
	

	
End Function
 
 
'#####################################################################
'Functie:			Kill Excel
'Datum:				18-11-2015
'Auteur:			Harold van Geenhuizen
'
'Parameters:
' 
'#####################################################################
Sub ERR_KillExcel
	
	Dim WshShell
	Dim oExec
	
	Set WshShell = CreateObject("WScript.Shell")
 
	Set oExec=WshShell.Exec("taskkill /F /IM EXCEL.EXE")
 
	Set oExec= Nothing
 
	Set WshShell =Nothing
 	AR_AddExecuteLinetoReport micFail, "Error Handling General", "Excel closed down"
 	
End Sub 
 
'#####################################################################
'Functie:			Kill Internet Explorer Browser
'Datum:				18-11-2015
'Auteur:			Harold van Geenhuizen
'
'Parameters:
' 
'#####################################################################
Sub ERR_KillBrowser
	
	Dim WshShell
	Dim oExec
	
	Set WshShell = CreateObject("WScript.Shell")
 
 	Select Case gstrBrowser
		Case BrowserIE	
			Set oExec=WshShell.Exec("taskkill /F /IM iexplore.exe")
		Case BrowserFirefox	
			Set oExec=WshShell.Exec("taskkill /F /IM firefox.exe")
		Case BrowserChrome	
			Set oExec=WshShell.Exec("taskkill /F /IM chrome.exe")
 	End Select
 	
	Set oExec= Nothing
 
	Set WshShell =Nothing
	
	AR_AddExecuteLinetoReport micFail, "Error Handling General", "Internet Explorer closed down"
 	
 
End Sub 
