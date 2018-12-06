'***************************************************
'Function Name: Fn_Common_MainDriver
'Author: Prem/Sheik
'Description: This function is to trigger the script with all the required components
'***************************************************
Function Fn_Common_MainDriver()
	
	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_Common_MainDriver"
	
	Fn_Common_PrepareInitialSetup
	
	Fn_Common_InitializeData
	
	Fn_Common_ExecuteTestStep

	Fn_Common_ReturnBase	
	
	Reporter.ReportEvent micDone,"End of Function" ,"Fn_Common_MainDriver"
End Function

'***************************************************
'Function Name: Fn_Common_PrepareInitialSetup
'Author: Prem/Sheik
'Description: This function is to download the asserts/components from QC to local folder
'***************************************************
Function Fn_Common_PrepareInitialSetup()
	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_Common_PrepareInitialSetup"
	
 	'create local folder
 	Fn_Common_CreateLocalFolder
 	
 	Fn_Common_InitializeResources
 	
 	Fn_Common_InitializeALMAssets
 	
 	Fn_Common_SetVariables
 	
	Reporter.ReportEvent micDone,"End of Function" ,"Fn_Common_PrepareInitialSetup"
	
End Function

'***************************************************
'Function Name: Fn_Common_InitializeResources
'Author: Prem/Sheik
'Description: This function is to setup all data required to for the script
'***************************************************
Function Fn_Common_InitializeResources
'	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_Common_InitializeResources"
	
	RepositoriesCollection.Add Environment.Value("AlmResourceRoot") & "\ObjectRepository\BOSS_SharedRepository.tsr"
	RepositoriesCollection.Add Environment.Value("AlmResourceRoot") & "\ObjectRepository\BOSS_Default.tsr"
	LoadFunctionLibrary Environment.Value("AlmResourceRoot") & "\Libraries\Framework\BOSS_Common_FunctionLibrary"
	LoadFunctionLibrary Environment.Value("AlmResourceRoot") & "\Libraries\Business Libraries\BOSS_Application_FunctionLibrary"
	
	
	
'	Reporter.ReportEvent micDone,"End of Function" ,"Fn_Common_InitializeResources"
End Function
'***************************************************
'Function Name: Fn_Common_InitializeData
'Author: Prem/Sheik
'Description: This function is to setup all data required to for the script
'***************************************************
Function Fn_Common_InitializeData
	
''	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_Common_InitializeData"
	
	Fn_Common_InitializeTestDataDict

	Call Fn_Common_PrepareTestDataDict("Business_Flow", Environment.Value("Keyword"))
	Call Fn_Common_PrepareTestDataDict("Test_Data", Environment.Value("TestData"))
	Call Fn_Common_PrepareEnvDataDict("Environment", Environment.Value("EnvDetails"))
	'Call Fn_Common_PrepareObjectDataDict("ObjectRepository", Environment.Value("OR"))

'	Reporter.ReportEvent micDone,"End of Function" ,"Fn_Common_InitializeData"
End Function
'***************************************************
'Function Name: Fn_Common_CreateLocalFolder
'Author: Prem/Sheik
'Description: This function is to create local folder if not exists
'***************************************************
Function Fn_Common_CreateLocalFolder()

'	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_Common_CreateLocalFolder"
	
	'Setting Exception Handling Behavior
	On Error Resume Next
	
	Set objFSO=CreateObject("Scripting.FileSystemObject")
	
	'Creating base local framework folder if not present
    Fn_Common_CreateFolderIfNotExit Environment.Value("FrameworkLocalPath")
    
    'Create Archive Folder
    Fn_Common_CreateFolderIfNotExit Environment.Value("FrameworkLocalPath") & "\Environment"    
    Fn_Common_CreateFolderIfNotExit Environment.Value("FrameworkLocalPath") & "\TestData"
    Fn_Common_CreateFolderIfNotExit Environment.Value("FrameworkLocalPath") & "\Tracker"
   
    Set objFSO = Nothing
    
    'Default Sub/Function Level Error Handling
    If Err.Number <> 0 Then
       LogErrorMsg "Critical error encountered during Fn_Common_CreateLocalFolder call", "Err Number " & cstr(Err.Number) & " , Description " & cstr(Err.Description), False
	End If
    On Error Goto 0
         
'     Reporter.ReportEvent micDone,"End of Function" ,"Fn_Common_CreateLocalFolder"
End Function

'***************************************************
'Function Name: Fn_Common_InitializeALMAssets
'Author: Prem/Sheik
'Description: This function is to download ALM asserts to the local folder
'***************************************************
Function Fn_Common_InitializeALMAssets()
	
'	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_Common_InitializeALMAssets"
 	On Error Resume Next
 	
    Set objFso=CreateObject("Scripting.FileSystemObject")    
     
     'Get the attachments file name with path 
     
   	 Fn_Common_DownloadALMAssets Environment.Value("AlmResourceRoot")&"\Environment" , Environment.Value("FrameworkLocalPath")&"\Environment", "BOSS_EnvironmentDataSheet"   
   	 Fn_Common_DownloadALMAssets Environment.Value("AlmResourceRoot")&"\Tracker" , Environment.Value("FrameworkLocalPath")&"\Tracker", "BOSS_Tracker"   
 
 
 	Select Case Environment.Value("IP_Application_Type")
		
		Case "BOSSLITE"		
		Fn_Common_DownloadALMAssets Environment.Value("AlmResourceRoot")&"\TestData" , Environment.Value("FrameworkLocalPath")&"\TestData", "TD_BOSS_CZ_Export"
		Environment.Value("RunFile") = Environment.Value("FrameworkLocalPath") & "\TestData\TD_BOSS_CZ_Export.xls"
		Case "BOSS_CH_EXPORT"
		Fn_Common_DownloadALMAssets Environment.Value("AlmResourceRoot")&"\TestData" , Environment.Value("FrameworkLocalPath")&"\TestData", "TD_BOSS_CH_Export"
		Environment.Value("RunFile") = Environment.Value("FrameworkLocalPath") & "\TestData\TD_BOSS_CH_Export.xls"
		Case Else		
		LogErrorMessage "Test Data"&Environment.Value("IP_Application_Type")&" NOT present", "Test Data is not available", True	
		
	End Select 
	
     Set objFso= Nothing  
	
	'Default Sub/Function Level Error Handling
    If Err.Number <> 0 Then
       LogErrorMsg "Critical error encountered during Fn_Common_InitializeALMAssets call", "Err Number " & cstr(Err.Number) & " , Description " & cstr(Err.Description), False
	End If
    On Error Goto 0     
'     Reporter.ReportEvent micDone,"End of Function" ,"Fn_Common_InitializeALMAssets"
End Function

'***************************************************
'Function Name: Fn_Common_SetVariables
'Author: Prem/Sheik
'Description: This function is to read the keyword from dictionary object
'***************************************************
Function Fn_Common_SetVariables
'	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_Common_SetVariables"
	On Error Resume Next
	
	Environment.Value("Env_Details") = Environment.Value("FrameworkLocalPath")&"\Environment\BOSS_EnvironmentDataSheet.xls"
	Environment.Value("Tracker")  = Environment.Value("FrameworkLocalPath")&"\Tracker\BOSS_Tracker.xls"	
	
	If Err.Number <> 0 Then
       LogErrorMsg "Critical error encountered during Fn_Common_SetVariables call", "Err Number " & cstr(Err.Number) & " , Description " & cstr(Err.Description), False
	End If
    On Error Goto 0
'	Reporter.ReportEvent micDone,"End of Function" ,"Fn_Common_SetVariables"	
End Function

'***************************************************
'Function Name: Fn_Common_ExecuteTestStep
'Author: Prem/Sheik
'Description: This function is to read the keyword from dictionary object
'***************************************************

Function Fn_Common_ExecuteTestStep
	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_Common_ExecuteTestStep"
	 On Error Resume Next
	Dim objDict, objTestStepDict, objKeywordDict, objKeywordStatusDict, objConn,objReportFileConn, objKeywordRecSet, objStatusRecSet, objQueueRecSet
    Dim arrKeyword, bFlag
	
	Set objDict              = CreateObject("Scripting.Dictionary")
    Set objKeywordDict       = CreateObject("Scripting.Dictionary")
    
    Set objKeywordDict = Environment.value("Keyword")
   
    bFlag = False
    
    Fn_Common_SetDataRow(0)
    
    arrKeyword = Split(objKeywordDict("Data_0"), "~~")   
    
    If Instr(arrKeyword(0),Environment.Value("TestName")) >0 Then
    	
    	For iKeyCount = 1 To  ubound(arrKeyword)
    	
	  		If arrKeyword(iKeyCount) = "" Then
	  			Exit for
	  		End If
  		
	  		If Instr(arrKeyword(iKeyCount), ":") > 0 Then
		  		arrTemp = split(arrKeyword(iKeyCount), ":")
		  		Fn_Common_SetDataRow(arrTemp(1)) 		  
		  		bFlag = True
	  		ElseIf bFlag = True Then  		
	  			Fn_Common_SetDataRow(0)
	  			bFlag = false  			
	  		End If  	  	 	
    		
	    	If Instr(arrKeyword(iKeyCount), ":") > 0 Then
	    		Fn_Common_ExecuteKeyword arrTemp(0)
	    	Else
	    		Fn_Common_ExecuteKeyword arrKeyword(iKeyCount) 
	    	End If
    		
    	Next
    	
    Else
    
   	   LogErrorMessage "Business Flow Keyword row not valid for current test case.", "There should be one valid business flow row for each test cases"  , True     
    		
    End If
    
    If Err.Number <> 0 Then
       LogErrorMsg "Critical error encountered during Fn_Common_ExecuteTestStep call", "Err Number " & cstr(Err.Number) & " , Description " & cstr(Err.Description), False
	End If
    On Error Goto 0
    
    Reporter.ReportEvent micDone,"End of Function" ,"Fn_Common_ExecuteTestStep"
	
End Function


'***************************************************
'Function Name: Fn_Common_ExecuteKeyword
'Author: Prem/Sheik
'Description: This function is to execute the Keywords
'***************************************************

Function Fn_Common_ExecuteKeyword(strKeyID)
		
'	  Reporter.ReportEvent micDone,"Start of Function" ,"Fn_Common_ExecuteKeyword"
       On Error Resume Next
    
     Dim objConn        : Set objConn      = CreateObject("ADODB.Connection")        
     Dim objTDRecSet    : Set objTDRecSet   = CreateObject("ADODB.Recordset")        
     Set objConn        = Fn_Common_ConnectToExcelDb(Environment.Value("Tracker"))
          
     Set objTDRecSet   = Fn_Common_ExecuteQuery("Select FunctionName from [Param_Mapping$] where BusinessName = '" &strKeyID& "'", objConn)
											
	 If Err.Number =0 Then            
         'Storing Test Data in dict object
        If objTDRecSet.RecordCount<>0 Then
             objTDRecSet.MoveFirst
             strVal = Cstr(objTDRecSet.Fields(0).Value)
              objTDRecSet.Close
    		  objConn.Close
     		  Set objTDRecSet = Nothing
              Set objConn = Nothing
             
             Execute strVal	
            	 
         Else
             logErrorMsg "Tracker", "Function Name for Business Name NOT present in the Tracker Sheet" , True      
              objTDRecSet.Close
    		  objConn.Close
     		  Set objTDRecSet = Nothing
              Set objConn = Nothing
             Err.Clear
         End If
     End If  
     
      
     
     'Default Sub/Function Level Error Handling
     If Err.Number <> 0 Then
         LogErrorMessage "Critical error encountered during Fn_Common_ExecuteKeyword call", "Err Number " & cstr(Err.Number) & " , Description " & cstr(Err.Description)        
         Err.Clear
     End If
     On Error Goto 0
       

'	Reporter.ReportEvent micDone,"End of Function" ,"Fn_Common_ExecuteKeyword"	
End Function


'***************************************************
'Function Name: Fn_Common_ReturnBase
'Author: Prem/Sheik
'Description: This function is to set up exit criteria for the execution
'***************************************************
Function Fn_Common_ReturnBase
	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_Common_ReturnBase"
	'FN_BOSS_Close
	Reporter.ReportEvent micDone,"End of Function" ,"Fn_Common_ReturnBase"
End Function
'***************************************************
'Function Name: Fn_Common_CreateFolderIfNotExit
'Author: Prem/Sheik
'Description: This function is to create folder if it does not exists
'**************************************************
Function Fn_Common_CreateFolderIfNotExit(IP_FolderName)
	
'	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_Common_CreateFolderIfNotExit"
     'Setting Exception Handling Behavior
    On Error Resume Next 
     
    Dim objFso: Set objFso = CreateObject("Scripting.FileSystemObject")                    
	If Not objFso.FolderExists(IP_FolderName) then
    	objFso.CreateFolder IP_FolderName        
    End if
    Set objFso=Nothing
   
   'Default Sub/Function Level Error Handling
   
   If Err.Number <> 0 Then
       LogErrorMsg "Critical error encountered during Fn_Common_CreateFolderIfNotExit call", "Err Number " & cstr(Err.Number) & " , Description " & cstr(Err.Description), False
	End If
    On Error Goto 0


'	Reporter.ReportEvent micDone,"End of Function" ,"Fn_Common_CreateFolderIfNotExit"
End Function

'***************************************************
'Function Name: Fn_Common_DownloadALMAssets
'Author: Prem/Sheik
'Description: This function is to donwload specific asset from ALM
'**************************************************
 Function Fn_Common_DownloadALMAssets (IP_AlmFolderPath, IP_FolderPath, IP_FileName)
 
'     Reporter.ReportEvent micDone,"Start of Function" ,"Fn_Common_DownloadALMAssets"
      On Error Resume Next
     Dim objAlmConn: Set objAlmConn= QCutil.TDConnection 
     Dim objALMRes: Set objALMRes=objALMConn.QCResourceFactory
     
     'Reference to the main Resource folder to access Run_Manager & Execution_Result File
     Dim objAlmResFolder: Set objAlmResFolder=Fn_Common_GetALMResourceFolderByPath(IP_AlmFolderPath)
     
     'Filter to access respective files    
     Set objFilter=objALMRes.Filter
     objFilter.Filter("RSC_PARENT_ID") = objAlmResFolder.id
     objFilter.Filter("RSC_NAME") = "'" & IP_FileName & "'"
     
     Dim objAlmResList: Set objAlmResList = objFilter.NewList()
     If objAlmResList.Count = 1 Then
         Dim objAlmResFile: Set objAlmResFile = objAlmResList.Item(1)
         objAlmResFile.DownloadResource IP_FolderPath, True        
     Else
         Reporter.ReportEvent micFail, "Critical Error : Test asset " & IP_FileName & " missing in the folder mentioned in description" , "Folder location : "  & IP_FolderPath
         ExitTest 
     End If
     
     Set objAlmConn=Nothing
     Set objALMRes=Nothing    
     Set objAlmResFolder=Nothing
     Set objFilter=Nothing
     Set objAlmResList=Nothing
     Set objAlmResFile=Nothing
     
     If Err.Number <> 0 Then
       LogErrorMsg "Critical error encountered during Fn_Common_DownloadALMAssets call", "Err Number " & cstr(Err.Number) & " , Description " & cstr(Err.Description), False
	End If
    On Error Goto 0
'	 Reporter.ReportEvent micDone,"End of Function" ,"Fn_Common_DownloadALMAssets"
End Function

'***************************************************
'Function Name: Fn_Common_GetALMResourceFolderByPath
'Author: Prem/Sheik
'Description: This function is to get the details of the resources from QC from a specific folder path
'**************************************************
Function Fn_Common_GetALMResourceFolderByPath(IP_FolderPath)
'     Reporter.ReportEvent micDone,"Start of Function" ,"Fn_Common_GetALMResourceFolderByPath"
      On Error Resume Next
     'Initialize ALM root resource folder to initiate Search within
     Dim objAlmConnection      : Set objAlmConnection       = QCUtil.QCConnection
     Dim objAlmResFolderFactory: Set objAlmResFolderFactory = objAlmConnection.QCResourceFolderFactory
     Dim objAlmResFolder       : Set objAlmResFolder        = objAlmResFolderFactory.Root
     
     'Navigate the resources tree to locate the datatable resource
     Dim intCurrentFolder, intCurrentResourceFolder
     intCurrentResourceFolder = 0
     Dim arrFolders
     arrFolders = Split(IP_FolderPath, "\")
     For intCurrentFolder = 0 To UBound(arrFolders)
         'Skip over empty strings caused by leading/trailing "\"s as well as multiple "\"s
         If Len(arrFolders(intCurrentFolder)) > 0 Then 
             'Iterate over the children of the current folder
             For intCurrentResourceFolder = 1 To objAlmResFolder.Count 
                 If objAlmResFolder.Child(intCurrentResourceFolder).Type = 10 _
                 And objAlmResFolder.Child(intCurrentResourceFolder).Name = arrFolders(intCurrentFolder) Then
                     Set objAlmResFolder = objAlmResFolder.Child(intCurrentResourceFolder)
                     Exit For
                 End If
             Next
         End If
     Next
     
     Set Fn_Common_GetALMResourceFolderByPath = objAlmResFolder
     
     If objAlmResFolder.Name = objAlmResFolderFactory.Root.Name Then
         Err.Raise 5002, "ALMUtility", "The given folder was not found in the test resources module!"
     End If
     
     'Release all objects
     Set objAlmResFolder = Nothing
     Set objAlmResFolderFactory = Nothing
     Set objAlmConnection = Nothing
'     Reporter.ReportEvent micDone,"End of Function" ,"Fn_Common_GetALMResourceFolderByPath"
	If Err.Number <> 0 Then
       LogErrorMsg "Critical error encountered during Fn_Common_GetALMResourceFolderByPath call", "Err Number " & cstr(Err.Number) & " , Description " & cstr(Err.Description), False
	End If
    On Error Goto 0

End Function

'***************************************************
'Function Name: Fn_Common_InitializeTestDataDict
'Author: Prem/Sheik
'Description: This function is to initialize dictionary objects required for the script
'**************************************************
Function Fn_Common_InitializeTestDataDict
	
'	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_Common_InitializeTestDataDict"
    'Setting Exception Handling Behavior
     On Error Resume Next 
     Dim objDict:       Set objDict = CreateObject("Scripting.Dictionary")
     Dim objDict1:      Set objDict1 = CreateObject("Scripting.Dictionary")
     Dim objDict2:      Set objDict2 = CreateObject("Scripting.Dictionary")
     Dim objDict3:      Set objDict3 = CreateObject("Scripting.Dictionary")
  	 Dim objDict4:      Set objDict4 = CreateObject("Scripting.Dictionary")
  	' Dim objDict5: 		Set objDict5 = CreateObject("Scripting.Dictionary")


  	objDict.Add "Col", ""
  	objDict1.Add "Col", ""
  	objDict3.Add "Col", ""
  	'objDict5.Add "ObjectNames", ""

     For iCol = 0 To 10
     	objDict.Add "Data_"&iCol,""
     	objDict1.Add "Data_"&iCol,""
     	objDict3.Add "Data_"&iCol,""
     '	objDict5.Add "Data_"&iCol,""
     Next
     
      For iCol = 0 To 10
     	objDict.Add "Field_"&iCol,""
     	objDict1.Add "Field_"&iCol,""
     	objDict3.Add "Field_"&iCol,""
     '	objDict5.Add "Data_"&iCol,""
     Next
     
 
       
     Environment.Value("TestData")    = objDict
     Environment.Value("Keyword")    = objDict1
     Environment.Value("DataSet")    = objDict2
     Environment.Value("EnvDetails")    = objDict3
     Environment.Value("DataFuncSet") = objDict4
     'Environment.Value("OR") = objDict5

      
     'Destroy variables
     Set objDict     = Nothing
     Set objDict1    = Nothing
     Set objDict2    = Nothing
     Set objDict3    = Nothing 
     Set objDict4    = Nothing
     Set objDict5    = Nothing
     
    If Err.Number <> 0 Then
       LogErrorMsg "Critical error encountered during Fn_Common_InitializeTestDataDict call", "Err Number " & cstr(Err.Number) & " , Description " & cstr(Err.Description), False
	End If
    On Error Goto 0

'	Reporter.ReportEvent micDone,"End of Function" ,"Fn_Common_InitializeTestDataDict"
End Function

'***************************************************
'Function Name: Fn_Common_PrepareTestDataDict
'Author: Prem/Sheik
'Description: This function is to collect all the test data values in a dictionary object
'**************************************************

Function Fn_Common_PrepareTestDataDict(strSheetName, oDict)

'	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_Common_PrepareTestDataDict"
 	 'resetDictValues(oDict)
' 	 On Error Resume Next
 	 Fn_Common_ResetDataValues(oDict)

	 Dim objConn        : Set objConn      = CreateObject("ADODB.Connection")        
     Dim objTDRecSet    : Set objTDRecSet   = CreateObject("ADODB.Recordset")        
     Set objConn        = Fn_Common_ConnectToExcelDb(Environment.Value("RunFile"))
     
     Set objTDRecSet   = Fn_Common_ExecuteQuery("Select * from [" & strSheetName & "$] where Test_Name = '" & Environment.Value("TestName") & "'", objConn)
	
	 If Err.Number =0 Then
         Environment.Value("TestData").item("Sheet")=strSheetName
         Environment.Value("TestData").item("RowCount")=objTDRecSet.RecordCount    
         
         'Storing Test Data in dict object
         strField=""
         If objTDRecSet.RecordCount<>0 Then
             objTDRecSet.MoveFirst
             For intRowCounter = 1 To objTDRecSet.RecordCount
                 strValue=""
                 strField=""
                 For intCounter = 1 To objTDRecSet.Fields.Count
                    If objTDRecSet.Fields(intCounter-1).Value <> "" Then
                     
                     strField= strField & objTDRecSet.Fields(intCounter-1).Name & "~~"                                                          
                    
                     If isNull(objTDRecSet.Fields(intCounter-1)) Then
                         strValue = strValue & "" & "~~"        
                     Else
                         strValue = strValue & Cstr(objTDRecSet.Fields(intCounter-1).Value) & "~~"        
                     End If
                    End If 
                 Next
                 If strValue<>"" Then
                     strValue=left(strValue,len(strValue)-2)
                 End If
                 
                 oDict.Item("Data_"&intRowCounter-1)=strValue
                
                If strField<>"" Then
                 strField=left(strField,len(strField)-2)
	            End If
	            
	            oDict.Item("Field_"&intRowCounter-1)=strField
	          
                 objTDRecSet.MoveNext 

 			 
             Next
            
         Else
             LogErrorMessage "Test Data for test case id no present in the test data sheet", Environment.Value("TestName"),True
             ExitTest            
         End If
     End If
     objTDRecSet.Close
     objConn.Close
     Set objTDRecSet = Nothing
     Set objConn = Nothing
     
     'Default Sub/Function Level Error Handling
     If Err.Number <> 0 Then
         LogErrorMessage "Critical error encountered during Fn_Common_PrepareTestDataDict Call", "Err Number " & cstr(Err.Number) & " Description " & cstr(Err.Description), False        
         Err.Clear
     End If
     On Error Goto 0
    
'    Reporter.ReportEvent micDone,"End of Function" ,"Fn_Common_PrepareTestDataDict"
	
End Function

'***************************************************
'Function Name: Fn_Common_PrepareEnvDataDict
'Author: Prem/Sheik
'Description: This function is to initialize dictionary objects required for the script
'**************************************************

Function Fn_Common_PrepareEnvDataDict(strSheetName, oDict)

'	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_Common_PrepareEnvDataDict"
 	 On Error Resume Next
 	Fn_Common_ResetDataValues(oDict)

	 Dim objConn        : Set objConn      = CreateObject("ADODB.Connection")        
     Dim objTDRecSet    : Set objTDRecSet   = CreateObject("ADODB.Recordset")        
     Set objConn        = Fn_Common_ConnectToExcelDb(Environment.Value("Env_Details"))
     
     Set objTDRecSet   = Fn_Common_ExecuteQuery("Select * from [" & strSheetName & "$] where Environment = '" & Environment.Value("Env") & "'", objConn)
	
	 If Err.Number =0 Then
         Environment.Value("TestData").item("Sheet")=strSheetName
         Environment.Value("TestData").item("RowCount")=objTDRecSet.RecordCount    
         
         'Storing Test Data in dict object
         strField=""
         If objTDRecSet.RecordCount<>0 Then
             objTDRecSet.MoveFirst
             For intRowCounter = 1 To objTDRecSet.RecordCount
                 strValue=""
                 For intCounter = 1 To objTDRecSet.Fields.Count
                     If intRowCounter = 1  Then
                         strField= strField & objTDRecSet.Fields(intCounter-1).Name & "~~"                    
                     End If
                     If isNull(objTDRecSet.Fields(intCounter-1)) Then
                         strValue = strValue & "" & "~~"        
                     Else
                         strValue = strValue & Cstr(objTDRecSet.Fields(intCounter-1).Value) & "~~"        
                     End If
                             
                 Next
                 If strValue<>"" Then
                     strValue=left(strValue,len(strValue)-2)
                 End If
                 oDict.Item("Data_"&intRowCounter-1)=strValue
                 objTDRecSet.MoveNext    
             Next
             If strField<>"" Then
                 strField=left(strField,len(strField)-2)
             End If
             oDict.item("Col")=strField
         Else
             'logErrorMsg "Test Data for test case id no present in the test data sheet"        
             Err.Clear
         End If
     End If
     
     Fn_Common_SetFuncData(0)
     
     
     objTDRecSet.Close
     objConn.Close
     Set objTDRecSet = Nothing
     Set objConn = Nothing
     
   If Err.Number <> 0 Then
       LogErrorMsg "Critical error encountered during Fn_Common_PrepareEnvDataDict call", "Err Number " & cstr(Err.Number) & " , Description " & cstr(Err.Description), False
	End If
    On Error Goto 0
    
'	Reporter.ReportEvent micDone,"End of Function" ,"Fn_Common_PrepareEnvDataDict"
	
End Function

'***************************************************
'Function Name: Fn_Common_PrepareObjectDataDict
'Author: Prem/Sheik
'Description: This function is to initialize dictionary objects required for the script
'**************************************************

Function Fn_Common_PrepareObjectDataDict(strSheetName, oDict)

'	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_Common_PrepareObjectDataDict"
	 On Error Resume Next
	oDict.RemoveAll
	
	 Dim objConn        : Set objConn      = CreateObject("ADODB.Connection")        
     Dim objTDRecSet    : Set objTDRecSet   = CreateObject("ADODB.Recordset")        
     Set objConn        = Fn_Common_ConnectToExcelDb(Environment.Value("Env_Details"))
     
     Set objTDRecSet   = Fn_Common_ExecuteQuery("Select * from [" & strSheetName & "$]", objConn)
     
     If Err.Number =0 Then
	  strField=""
        If objTDRecSet.RecordCount<>0 Then
             objTDRecSet.MoveFirst
             For intRowCounter = 1 To objTDRecSet.RecordCount
                 strValue=""
                 For intCounter = 1 To objTDRecSet.Fields.Count
                     If intRowCounter = 1  Then
                         strField= strField & objTDRecSet.Fields(intCounter-1).Name & "~~"                    
                     End If
                     If isNull(objTDRecSet.Fields(intCounter-1)) Then
                         strValue = strValue & "" & "~~"        
                     Else
                         strValue = strValue & Cstr(objTDRecSet.Fields(intCounter-1).Value) & "~~"        
                     End If
                             
                 Next
                 If strValue<>"" Then
                     strValue=left(strValue,len(strValue)-2)
                 End If
                 oDict.Item("Data_"&intRowCounter-1)=strValue
                 objTDRecSet.MoveNext    
             Next
             If strField<>"" Then
                 strField=left(strField,len(strField)-2)
             End If
             oDict.item("ObjectNames")=strField
         Else
             'logErrorMsg "Test Data for test case id no present in the test data sheet"        
             Err.Clear
         End If
     End If
     
     Fn_Common_SetORData 
          
     objTDRecSet.Close
     objConn.Close
     Set objTDRecSet = Nothing
     Set objConn = Nothing
     
    If Err.Number <> 0 Then
       LogErrorMsg "Critical error encountered during Fn_Common_PrepareObjectDataDict call", "Err Number " & cstr(Err.Number) & " , Description " & cstr(Err.Description), False
	End If
    On Error Goto 0
     
'     Reporter.ReportEvent micDone,"End of Function" ,"Fn_Common_PrepareObjectDataDict"
             
End Function

'***************************************************
'Function Name: Fn_Common_ResetDataValues
'Author: Prem/Sheik
'Description: This function is to reset dictionary object values
'***************************************************

Function Fn_Common_ResetDataValues(objDict)
'	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_Common_ResetDataValues"     
     'Setting Exception Handling Behavior
     On Error Resume Next 
     
     'Dim objDict: Set objDict=CreateObject("Scripting.Dictionary")
     'Iterating for all keys within dict    
     For intCounter = 0 To 10
         objDict.Item("Data_"&intCounter)=""
     Next
     Set Fn_Common_ResetDataValues=objDict    
     
     'Default Sub/Function Level Error Handling
     If Err.Number <> 0 Then
       LogErrorMsg "Critical error encountered during Fn_Common_ResetDataValues call", "Err Number " & cstr(Err.Number) & " , Description " & cstr(Err.Description), False
	End If
    On Error Goto 0
     
'	Reporter.ReportEvent micDone,"End of Function" ,"Fn_Common_ResetDataValues" 
	
End Function


'***************************************************
'Function Name: Fn_Common_SetORData
'Author: Prem/Sheik
'Description: This function is to set the OR data to dictionary values
'***************************************************
Function Fn_Common_SetORData
'	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_Common_SetORData"
	
	strCol=Environment.Value("OR").item("ObjectNames")
	aryCol =Split(strCol,"~~")
    aryVal_0 = split(Environment.Value("OR").item("Data_0"),"~~")
  	aryVal_1 = split(Environment.Value("OR").item("Data_1"),"~~")
  	aryVal_2 = split(Environment.Value("OR").item("Data_2"),"~~")
  	aryVal_3 = split(Environment.Value("OR").item("Data_3"),"~~")
  	

	Environment.Value("OR").RemoveAll
	 
	For intCounter = 0 To Ubound(aryCol)
         Environment.Value("OR").Add Lcase(aryCol(intCounter)), aryVal_0(intCounter)&"~~"&aryVal_1(intCounter)&"~~"&aryVal_2(intCounter)&"~~"&aryVal_3(intCounter)
    Next
	
'	Reporter.ReportEvent micDone,"End of Function" ,"Fn_Common_SetORData"
End Function


'***************************************************
'Function Name: Fn_Common_SetDataRow
'Author: Prem/Sheik
'Description: This function is to set the data row in dataset
'***************************************************
Function Fn_Common_SetDataRow(intRow)
'     Reporter.ReportEvent micDone,"Start of Function" ,"Fn_Common_SetDataRow"
     'Setting Exception Handling Behavior
     On Error Resume Next 
     
     'remove previous key value pair    
     Environment.Value("DataSet").RemoveAll
     
     'Storing Test Data in dict object
     strCol=Environment.Value("TestData").item("Field_"&intRow)
     strVal=Environment.Value("TestData").item("Data_"&intRow)
     aryCol=Split(strCol,"~~")
     aryVal=Split(strVal,"~~")
     
     'For intCounter = 0 To Ubound(aryCol)-1 'Commented by nnaik01 on 11/28
     For intCounter = 0 To Ubound(aryCol)
         Environment.Value("DataSet").Add Lcase(aryCol(intCounter)), aryVal(intCounter)    
     Next
     
     Environment.Value("DataSet").Add "Row",intRow
     Environment.Value("DataSet").Add "Sheet", Environment.Value("TestData").item("Sheet")
     
     'Default Sub/Function Level Error Handling
     If Err.Number <> 0 Then
       LogErrorMsg "Critical error encountered during Fn_Common_SetDataRow call", "Err Number " & cstr(Err.Number) & " , Description " & cstr(Err.Description), False
	End If
    On Error Goto 0
'     Reporter.ReportEvent micDone,"End of Function" ,"Fn_Common_SetDataRow"
End Function

'***************************************************
'Function Name: Fn_Common_SetFuncData
'Author: Prem/Sheik
'Description: This function is to 
'***************************************************

Function Fn_Common_SetFuncData(intRow)
     
     'Setting Exception Handling Behavior
      On Error Resume Next
     'remove previous key value pair    
     Environment.Value("DataFuncSet").RemoveAll
     
     'Storing Test Data in dict object
     strCol=Environment.Value("EnvDetails").item("Col")
     strVal=Environment.Value("EnvDetails").item("Data_"&intRow)
     aryCol=Split(strCol,"~~")
     aryVal=Split(strVal,"~~")
     
     'For intCounter = 0 To Ubound(aryCol)-1 'Commented by nnaik01 on 11/28
     For intCounter = 0 To Ubound(aryCol)
         Environment.Value("DataFuncSet").Add Lcase(aryCol(intCounter)), aryVal(intCounter)    
     Next
     
     Environment.Value("DataFuncSet").Add "Row",intRow
       
     'Default Sub/Function Level Error Handling
      If Err.Number <> 0 Then
       LogErrorMsg "Critical error encountered during Fn_Common_SetFuncData call", "Err Number " & cstr(Err.Number) & " , Description " & cstr(Err.Description), False
	End If
    On Error Goto 0
     On Error Goto 0
     
End Function

'***************************************************
'Function Name: Fn_Common_ExecuteQuery
'Author: Prem/Sheik
'Description: This function is to run a sql query
'***************************************************

Function Fn_Common_ExecuteQuery(strSQL, objDbConn)
'	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_Common_ExecuteQuery"
	
     'On Error Resume Next 
     Set objRecSet = CreateObject("ADODB.Recordset")
     objRecSet.Open strSQL,objDbConn,1,1
     Set Fn_Common_ExecuteQuery=objRecSet
     Set objRecSet=Nothing
     
'     Reporter.ReportEvent micDone,"End of Function" ,"Fn_Common_ExecuteQuery"
End Function 

'***************************************************
'Function Name: Fn_Common_ConnectToExcelDb
'Author: Prem/Sheik
'Description: This function is to establish ExcelDb connection
'***************************************************

Function Fn_Common_ConnectToExcelDb(strExcelPath)
     
'     Reporter.ReportEvent micDone,"Start of Function" ,"Fn_Common_ConnectToExcelDb"
     On Error Resume Next
     Dim objDBConn:    Set objDBConn = CreateObject("ADODB.Connection")
     
     If UCase(Right(strExcelPath,4))=".XLS" Then
         objDBConn.Provider = "Microsoft.Jet.OLEDB.4.0"
         objDBConn.Properties("Extended Properties").Value = "Excel 8.0"
     else
         objDBConn.Provider = "Microsoft.ACE.OLEDB.12.0"
         objDBConn.Properties("Extended Properties").Value = "Excel 12.0"
     End If
     
     objDBConn.Open strExcelPath
     Set Fn_Common_ConnectToExcelDb = objDBConn
     Set objDBConn=Nothing
     
      If Err.Number <> 0 Then
       LogErrorMsg "Critical error encountered during Fn_Common_ConnectToExcelDb call", "Err Number " & cstr(Err.Number) & " , Description " & cstr(Err.Description), False
	  End If
     On Error Goto 0
'     Reporter.ReportEvent micDone,"End of Function" ,"Fn_Common_ConnectToExcelDb"
End Function
'***************************************************
'Function Name: setData	
'Author: Prem/Sheik
'Description: This function is to set a variable to test data dictionary environment file
'***************************************************
Function setData(strFieldName, strValue)

	Environment.Value("DataSet").Item(Lcase(strFieldName)) = strValue

	Reporter.ReportEvent micDone,"Output Value added to Dictonary", strFieldName&" has been updated with value"&strValue	
End Function