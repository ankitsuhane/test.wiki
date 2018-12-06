<Environment>
	<Variable>
		<Name>AlmResourceRoot</Name>
		<Value><![CDATA[[ALM\Resources] Resources\BOSS_Automation]]></Value>
	</Variable>
	<Variable>
		<Name>ApplicationLoc</Name>
		<Value><![CDATA[C:\Users\jyh1psy\AppData\Local\Apps\2.0\JJ6Y4KAE.J52\AZWKBVAW.WHJ\nlbo..tion_61f8cef534d88b7a_0008.0003_58cd68b82fac1623\]]></Value>
	</Variable>
	<Variable>
		<Name>Env</Name>
		<Value><![CDATA[NL_Dev Test 1]]></Value>
	</Variable>
	<Variable>
		<Name>FrameworkLocalPath</Name>
		<Value><![CDATA[D:\BOSS_Automation_Temp]]></Value>
	</Variable>
	<Variable>
		<Name>IP_DriverFunctionPath</Name>
		<Value><![CDATA[[ALM\Resources] Resources\BOSS_Automation\Libraries\Framework\BOSS_Driver_FunctionLibrary]]></Value>
	</Variable>
</Environment>


FUNC_BOSS.txt

****************************************************************************************
'Function Name: FN_SOSS_Close ()
'Author: TCS Automation Team
'Description: This function is used to close all the process related to SOSS/GSPS App.
'****************************************************************************************
Function FN_SOSS_Close
Reporter.ReportEvent micDone,"Start of Function" ,"FN_SOSS_Close" 
	SystemUtil.CloseProcessByName("SOSSInterface.exe")
	SystemUtil.CloseProcessByName("SOSSMasterWaybill.exe")
	SystemUtil.CloseProcessByName("SOSSTestScanLoad.exe")
	SystemUtil.CloseProcessByName("GSPMainInterface.exe")
	SystemUtil.CloseProcessByName("SOSSAdmin.exe")
	SystemUtil.CloseProcessByName("GSPAdmin.exe")
	SystemUtil.CloseProcessByName("GSPManifest.exe")
	SystemUtil.CloseProcessByName("GSPTariffLoader.exe")
	SystemUtil.CloseProcessByName("EUOperationsView.exe")
	SystemUtil.CloseProcessByName("EUDataLoader.exe")
	Reporter.ReportEvent micDone,"End of Function" ,"FN_SOSS_Close" 
End Function


'****************************************************************************************
'Function Name: Fn_Common_Login ()
'Author: TCS Automation Team
'Description: This function is used to log into the SOSS/GSPS application
'****************************************************************************************
Function Fn_Common_Login

Reporter.ReportEvent micDone,"Start of Function" ,"Fn_Common_Login" 

FN_SOSS_Close

Dim IP_strModule, IP_strUsername, IP_strPassword, IP_strAppPath, IP_objParentWin

IP_strModule = getData("IP_Module")

Select Case LCase(IP_strModule)

	Case "interface"
	
	IP_strUsername = getEnvData("Interface_UserName")
	IP_strPassword = getEnvData("Interface_Password")
	
	IP_strAppPath = Environment.value("ApplicationLoc")& "SOSSInterface.exe"	
	
	'SystemUtil.Run IP_strAppPath
	InvokeApplication  IP_strAppPath, Environment.value("ApplicationLoc") 
	
	
		Fn_SetSelectClick Window_Login.SwfEdit("Edit_Username"),IP_strUsername
		Fn_SetSecurePassword Window_Login.SwfEdit("Edit_Password"),IP_strPassword

		Fn_SetSelectClick Window_Login.SwfButton("Button_OK"), ""

		Window_SOSSInterfaceOptions.Activate

		If Fn_VerifyObjectExists(Window_SOSSInterfaceOptions, True) Then 
			LogMessage "SOSS Interface", "Launch Sucess"
		Else
		 	LogErrorMessage "SOSS Interface", "Launch Not Sucess", True
		End if
	    

	Case "SOSS_masterwaybill"
	
		strUsername = getEnvData("MW_UserName")
		strPassword = getEnvData("MW_Pwd")
		
		
		SOSSMasterWaybill = Environment.Value("SOSS_APPLocalPath") & "SOSSMasterWaybill.exe"

		strAppPath = Environment.value("ApplicationLoc")& "SOSSInterface.exe"
		
		'SystemUtil.Run IP_strAppPath
		InvokeApplication  IP_strAppPath, Environment.value("ApplicationLoc") 
		
	    Set oWin = SwfWindow("MW_Login").SwfWindow("Login")
		oWin.SwfEdit("PasswordTextBox").Set strUsername
		oWin.SwfEdit("UsernameTextBox").SetSecure strPassword
		oWin.SwfButton("OK").Click
	
	    If CheckApplicationsStatus(SwfWindow("MW_MainMenu")) Then 
		  GE_ScreenShot_Capture "Passed", "MasterWayBill", "Launch Sucess"
		Else
		  GE_ScreenShot_Capture "Failed", "MasterWayBill", "Launch Not Sucess"
		  Exittest
		End if
	  
	    Set oWin = nothing
	    
		
	Case "SOSS_testscanloader"
		
		
		SOSSTestScanLoader = "http://SOSSutilityservices.inside.ups.com/Installs/DevTools/SOSSTestScanLoad/SOSSTestScanLoad.application"

		SystemUtil.Run "iexplore.exe", SOSSTestScanLoader 
		'InvokeApplication "C:/Program Files/Internet Explorer/IEXPLORE.EXE",  SOSSTestScanLoader
		
		Wait 10

		If CheckApplicationsStatus(SwfWindow("SOSSTest ScanLoad")) Then 
			 GE_ScreenShot_Capture "Passed", "Test Scan Loader", "Launch Sucess"
		Else
		  GE_ScreenShot_Capture "Failed", "Test Scan Loader", "Launch Not Sucess"
		  Exittest
		End if
	
	Case "admin"
		IP_strUsername = getEnvData("Admin_UserName")
		IP_strPassword = getEnvData("Admin_Password")
	
		IP_strAppPath = Environment.value("ApplicationLoc")& "SOSSAdmin.exe"	
	
		'SystemUtil.Run IP_strAppPath
		InvokeApplication  IP_strAppPath, Environment.value("ApplicationLoc") 
	
		Fn_SetSelectClick Window_Login.SwfEdit("Edit_Username"),IP_strUsername
		Fn_SetSecurePassword Window_Login.SwfEdit("Edit_Password"),IP_strPassword

		Fn_SetSelectClick Window_Login.SwfButton("Button_OK"), ""

		Window_SOSSInterfaceOptions.Activate

		If Fn_VerifyObjectExists(Window_SOSSInterfaceOptions, True) Then 
			LogMessage "SOSS Admin", "Launch Sucess"
		Else
		 	LogErrorMessage "SOSS Admin", "Launch Not Sucess", True
		End if
		
	
	Case "eu_opsview"
	
		IP_strUsername = getEnvData("Interface_UserName")
		IP_strPassword = getEnvData("Interface_Password")
	
		IP_strAppPath = Environment.value("ApplicationLoc")& "EUOperationsView.exe"
		
		'SystemUtil.Run IP_strAppPath
		InvokeApplication  IP_strAppPath, Environment.value("ApplicationLoc") 
	
		Fn_SetSelectClick Window_Login.SwfEdit("Edit_Username"),IP_strUsername
		Fn_SetSecurePassword Window_Login.SwfEdit("Edit_Password"),IP_strPassword

		Fn_SetSelectClick Window_Login.SwfButton("Button_OK"), ""

		Window_OpsView.Activate

		If Fn_VerifyObjectExists(Window_OpsView, True) Then 
			LogMessage "EU OpsView", "Launch Sucess"
		Else
		 	LogErrorMessage "EU OpsView", "Launch Not Sucess", True
		End If    
	
	Case "eu_dataloader"
	
		IP_strUsername = getEnvData("Interface_UserName")
		IP_strPassword = getEnvData("Interface_Password")
	
		IP_strAppPath = Environment.value("ApplicationLoc")& "EUDataLoader.exe"
		
		'SystemUtil.Run IP_strAppPath
		InvokeApplication  IP_strAppPath, Environment.value("ApplicationLoc") 
	
		Fn_SetSelectClick Window_Login.SwfEdit("Edit_Username"),IP_strUsername
		Fn_SetSecurePassword Window_Login.SwfEdit("Edit_Password"),IP_strPassword

		Fn_SetSelectClick Window_Login.SwfButton("Button_OK"), ""

		Window_EU_DataLoader.Activate

		If Fn_VerifyObjectExists(Window_EU_DataLoader, True) Then 
			LogMessage "EU DataLoader", "Launch Sucess"
		Else
		 	LogErrorMessage "EU DataLoader", "Launch Not Sucess", True
		End If    

End Select

Reporter.ReportEvent micDone,"End of Function" ,"Fn_Common_Login" 

End Function

Function Fn_SOSS_LaunchApplication (strAppPath)

dim objShell
set objShell = CreateObject("WScript.Shell")
objShell.Run strAppPath, 1, true
set objShell = nothing

	
End Function


'****************************************************************************************
'Function Name: Fn_SOSS_SelectOperation ()
'Author: TCS Automation Team
'Description: This function is used to Select the operation (eg :- Import/Export etc)
'****************************************************************************************
Function Fn_SOSS_SelectOperation

 Reporter.ReportEvent micDone,"Start of Function" ,"Fn_SOSS_SelectOperation"  
  
  	Dim IP_arySelectionCriteria_Task  
    
   	IP_arySelectionCriteria_Task = split(getData("IP_SelectionCriteria_Task"), "_")
   	
   	IP_strModule = getData("IP_Module")
   	Window_SOSSInterfaceOptions.Maximize
	Window_SOSSInterfaceOptions.Activate

   	Select Case LCase(IP_strModule)
   	
   		Case "interface"
		
				
				If lcase(IP_arySelectionCriteria_Task(0)) = "miscellaneous" Then			
					Fn_SetSelectClick Window_MainMenu.SwfTab("Tab_MainMenu"), "Miscellaneous"
					Select Case IP_arySelectionCriteria_Task(1)
						Case "Customer"
							Fn_SetSelectClick Window_MainMenu.SwfButton("Button_Customer"), ""
						Case "Reports"
							Fn_SetSelectClick Window_MainMenu.SwfButton("Button_Reports"), ""				
						Case "shipmenthistory"
							Fn_SetSelectClick Window_MainMenu.SwfButton("Button_ShipmentHistory"), ""				
						Case "virtualshipment"
							Fn_SetSelectClick Window_MainMenu.SwfButton("Button_Reports"), ""
						Case "consolidate"
							Fn_SetSelectClick Window_MainMenu.SwfButton("Button_Consolidate"), ""
						Case "consolidatefreight"
							Fn_SetSelectClick Window_MainMenu.SwfButton("Button_ConsolidateFreight"), ""
					End Select
				Else
					Fn_SetSelectClick Window_MainMenu.SwfTab("Tab_MainMenu"), "Shipments"
					Fn_SetSelectClick Window_MainMenu.SwfComboBox("ComboBox_SelectionCriteria"), IP_arySelectionCriteria_Task(0)
					Fn_SetSelectClick Window_MainMenu.SwfListView("ListView_Task"), IP_arySelectionCriteria_Task(1)					
					Fn_SetSelectClick Window_MainMenu.SwfButton("Button_Go"), ""
				End If			
			
		Case "admin"
				
				If lcase(IP_arySelectionCriteria_Task(0)) = "administration" Then			
					Fn_SetSelectClick Window_AdminMainMenu.SwfTab("Tab_tabMain"), "Administration"
					Select Case lcase(IP_arySelectionCriteria_Task(1))
						
						Case "reference"
							Fn_SetSelectClick Window_AdminMainMenu.SwfButton("Button_Reference"),""
							
					End Select
					
				End If

				If lcase(IP_arySelectionCriteria_Task(0)) = "general" Then			
					Fn_SetSelectClick Window_AdminMainMenu.SwfTab("Tab_tabMain"), "General"
					Select Case lcase(IP_arySelectionCriteria_Task(1))
						
						Case "repair shipments"
							Fn_SetSelectClick Window_AdminMainMenu.SwfButton("Button_RepairShipments"),""
							
					End Select
					
				End If			
			
				
			
	End Select
		
 Reporter.ReportEvent micDone,"End of Function" ,"Fn_SOSS_SelectOperation"  

End Function
