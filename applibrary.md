


'****************************************************************************************
'Function Name: FN_BOSS_Close ()
'Author: TCS Automation Team
'Description: This function is used to close all the process related to BOSS/ESPS App.
'****************************************************************************************
Function FN_BOSS_Close
Reporter.ReportEvent micDone,"Start of Function" ,"FN_BOSS_Close" 
	SystemUtil.CloseProcessByName("BossInterface.exe")
	SystemUtil.CloseProcessByName("BossMasterWaybill.exe")
	SystemUtil.CloseProcessByName("BossTestScanLoad.exe")
	SystemUtil.CloseProcessByName("ESPMainInterface.exe")
	SystemUtil.CloseProcessByName("BOSSAdmin.exe")
	SystemUtil.CloseProcessByName("ESPAdmin.exe")
	SystemUtil.CloseProcessByName("ESPManifest.exe")
	SystemUtil.CloseProcessByName("ESPTariffLoader.exe")
	Reporter.ReportEvent micDone,"End of Function" ,"FN_BOSS_Close" 
End Function


'****************************************************************************************
'Function Name: Fn_Common_Login ()
'Author: TCS Automation Team
'Description: This function is used to log into the BOSS/ESPS application
'****************************************************************************************
Function Fn_Common_Login

Reporter.ReportEvent micDone,"Start of Function" ,"Fn_Common_Login" 

FN_BOSS_Close

Dim IP_strModule, IP_strUsername, IP_strPassword, IP_strAppPath, IP_objParentWin

IP_strModule = getData("IP_Module")

Select Case IP_strModule

	Case "Interface"
	
	IP_strUsername = getEnvData("Interface_UserName")
	IP_strPassword = getEnvData("Interface_Password")
	
	IP_strAppPath = Environment.value("ApplicationLoc")& "BossInterface.exe"	
	
	SystemUtil.run (IP_strAppPath)
	
		Fn_SetSelectClick Window_Login.SwfEdit("Edit_Username"),IP_strUsername
		Fn_SetSecurePassword Window_Login.SwfEdit("Edit_Password"),IP_strPassword

		Fn_SetSelectClick Window_Login.SwfButton("Button_OK"), ""

		Window_BOSSInterfaceOptions.Activate

		If Fn_VerifyObjectExists(Window_BOSSInterfaceOptions, True) Then 
			LogMessage "BOSS Interface", "Launch Sucess"
		Else
		 	LogErrorMessage "BOSS Interface", "Launch Not Sucess", True
		End if
	    

	Case "Boss_MasterWaybill"
	
		strUsername = getEnvData("MW_UserName")
		strPassword = getEnvData("MW_Pwd")
		
		
		BOSSMasterWaybill = Environment.Value("BOSS_APPLocalPath") & "BossMasterWaybill.exe"

		strAppPath = Environment.value("ApplicationLoc")& "BossInterface.exe"
		
		SystemUtil.run(strAppPath)
		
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
	    
		
	Case "BOSS_TestScanLoader"
		
		
		BOSSTestScanLoader = "http://bossutilityservices.inside.ups.com/Installs/DevTools/BossTestScanLoad/BossTestScanLoad.application"

		SystemUtil.Run "iexplore.exe", BOSSTestScanLoader 
		'InvokeApplication "C:/Program Files/Internet Explorer/IEXPLORE.EXE",  BOSSTestScanLoader
		
		Wait 10

		If CheckApplicationsStatus(SwfWindow("BossTest ScanLoad")) Then 
			 GE_ScreenShot_Capture "Passed", "Test Scan Loader", "Launch Sucess"
		Else
		  GE_ScreenShot_Capture "Failed", "Test Scan Loader", "Launch Not Sucess"
		  Exittest
		End if
	
	Case "Admin"
		IP_strUsername = getEnvData("Admin_UserName")
		IP_strPassword = getEnvData("Admin_Password")
	
		IP_strAppPath = Environment.value("ApplicationLoc")& "BossAdmin.exe"	
	
		SystemUtil.run (IP_strAppPath)
	
		Fn_SetSelectClick Window_Login.SwfEdit("Edit_Username"),IP_strUsername
		Fn_SetSecurePassword Window_Login.SwfEdit("Edit_Password"),IP_strPassword

		Fn_SetSelectClick Window_Login.SwfButton("Button_OK"), ""

		Window_BOSSInterfaceOptions.Activate

		If Fn_VerifyObjectExists(Window_BOSSInterfaceOptions, True) Then 
			LogMessage "BOSS Admin", "Launch Sucess"
		Else
		 	LogErrorMessage "BOSS Admin", "Launch Not Sucess", True
		End if
	    
	
End Select

Reporter.ReportEvent micDone,"End of Function" ,"Fn_Common_Login" 

End Function

'****************************************************************************************
'Function Name: Fn_BOSS_SelectOperation ()
'Author: TCS Automation Team
'Description: This function is used to Select the operation (eg :- Import/Export etc)
'****************************************************************************************
Function Fn_BOSS_SelectOperation

 Reporter.ReportEvent micDone,"Start of Function" ,"Fn_BOSS_SelectOperation"  
  
  	Dim IP_arySelectionCriteria_Task  
    
   	IP_arySelectionCriteria_Task = split(getData("IP_SelectionCriteria_Task"), "_")
   	
   	IP_strModule = getData("IP_Module")
   	Window_BOSSInterfaceOptions.Maximize
	Window_BOSSInterfaceOptions.Activate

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
			
	End Select
		
 Reporter.ReportEvent micDone,"End of Function" ,"Fn_BOSS_SelectOperation"  

End Function

'****************************************************************************************
'Function Name: Fn_BOSS_Shipment_QuickSearch ()
'Author: TCS Automation Team
'Description: This function is used to search shipment using shipment number
'****************************************************************************************
Function Fn_BOSS_Shipment_QuickSearch
	
 Reporter.ReportEvent micDone,"Start of Function" ,"Fn_BOSS_Shipment_QuickSearch"  	
	
	Dim strShipmentNum
	
	IP_strShipmentNum = getData("IP_ShipmentNumber")
		
				
		Fn_SetSelectClick Window_AdvancedSearch.SwfButton("Button_ClearCriteria"), ""
		Fn_SetSelectClick Window_AdvancedSearch.SwfTab("Tab_ShipmentSelect"), "Quick Search"
		Fn_SetSelectClick Window_AdvancedSearch.SwfEdit("Edit_QuickSearchNumber"), IP_strShipmentNum
		Fn_SetSelectClick Window_AdvancedSearch.SwfButton("Button_OK"), ""
		

		Fn_BOSS_CloseShipmentPopUpMsg
	
	Reporter.ReportEvent micDone,"End of Function" ,"Fn_BOSS_Shipment_QuickSearch"  

End Function

'****************************************************************************************
'Function Name: Fn_BOSS_CloseShipmentPopUp ()
'Author: TCS Automation Team
'Description: This function is validate Shipment Remark is Closed
'****************************************************************************************

Function Fn_BOSS_CloseShipmentPopUpMsg
	
	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_BOSS_CloseShipmentPopUpMsg"  
	
	Fn_SetSelectClick Window_BOSSMessage.SwfButton("Button_OK"), "" 
	
	If Fn_VerifyObjectExists(Window_BOSSMessage.SwfButton("Button_OK"), False) Then
	 	LogMessage "Shipment Message Window", "Shipment Message is Closed"	
	Else
		LogErrorMessage "Shipment Message Window", "Shipment Message is not Closed", True	
	End if 	

	Reporter.ReportEvent micDone,"End of Function" ,"Fn_BOSS_CloseShipmentPopUpMsg" 
	
End Function


'****************************************************************************************
'Function Name: Fn_BOSS_UpdateShipmentComments ()
'Author: TCS Automation Team
'Description: This function is update the comments for the shipment
'****************************************************************************************
Function Fn_BOSS_UpdateShipmentComments

 Reporter.ReportEvent micDone,"Start of Function" ,"Fn_BOSS_UpdateComments"  
	
	strCommentdata = getData("IP_Type_Comment")
 	IP_strType_Comment = split(strCommentdata,"_")
	
	Fn_SelectDropDown_ToolBar Window_BOSSShipmentOptions.SwfToolbar("ToolBar_MainMenu"), "ToolStripButton8", "Comments"
	Fn_SetSelectClick Window_ConsolidatedComments.SwfTab("Tab_Comments"), "Shipment Comments"
	Fn_SetSelectClick Window_ConsolidatedComments.SwfButton("Button_Add"), ""
	Fn_SetSelectClick Window_ShipmentComment.SwfComboBox("ComboBox_CommentType"), IP_strType_Comment(0)
	Fn_SetSelectClick Window_ShipmentComment.SwfEditor("Editor_CommentText"), IP_strType_Comment(1)
	Fn_SetSelectClick Window_ShipmentComment.SwfButton("Button_OK"), ""
	Window_ConsolidatedComments.Close

Reporter.ReportEvent micDone,"End of Function" ,"Fn_BOSS_UpdateComments" 

End Function

'****************************************************************************************
'Function Name: Fn_BOSS_ShowRemarks ()
'Author: TCS Automation Team
'Description: This function is Open the Shipment Remarks
'****************************************************************************************
Function Fn_BOSS_ShowRemarks
	
	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_BOSS_ShowRemarks"  
	
	Fn_SelectDropDown_ToolBar Window_BOSSShipmentOptions.SwfToolbar("ToolBar_MainMenu"), "ToolStripSplitButton1", "Show Remarks"
	
	If Fn_VerifyObjectExists(Page_BOSSMessage.WebElement("WebElement_BOSSMessage"), True) Then
	 	LogMessage "Shipment Message Window", "Shipment Message is Opened"	
	Else
		LogErrorMessage "Shipment Message Window", "Shipment Message is not Opened", True	
	End if 	
	
	Reporter.ReportEvent micDone,"End of Function" ,"Fn_BOSS_ShowRemarks" 
	
End Function

'****************************************************************************************
'Function Name: Fn_BOSS_SaveShipment
'Author: TCS Automation Team
'Description: This function is to save the shipment
'****************************************************************************************
Function Fn_BOSS_SaveShipment
	
	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_BOSS_SaveShipment"  
	
	If Fn_VerifyObjectIsEnabled(Window_BOSSShipmentOptions.SwfToolbar("ToolBar_MainMenu")) = True Then 
	
		Fn_SetSelectClick Window_BOSSShipmentOptions.SwfToolbar("ToolBar_MainMenu"), "ToolStripButton4"
		
		If Window_SaveWarning.SwfButton("Button_Yes").Exist(iWaitType1) Then
			Fn_SetSelectClick Window_SaveWarning.SwfButton("Button_Yes"), ""
		End If	

	  iWaitType2
	  
	End If
	
	Reporter.ReportEvent micDone,"End of Function" ,"Fn_BOSS_SaveShipment"  	
	
End Function

'****************************************************************************************
'Function Name: Fn_BOSS_Admin_SelectCustomer
'Author: TCS Automation Team
'Description: This function is to Search for Customer with search criteria
'****************************************************************************************

Function Fn_BOSS_Admin_SelectCustomer
	
	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_BOSS_Admin_SelectCustomer"  
	
	IP_strShipperAccount = getData("IP_ShipperAccount")
	IP_strCustomerType	= getData("IP_CustomerType")
	
	Select Case Lcase(IP_strCustomerType)
		
		Case "shipper"		
		
		 Fn_SelectRadioButton "Shipper"
		 Fn_SetSelectClick Window_SelectCustomer.SwfEdit("Edit_AccountNum"), IP_strShipperAccount
		 Fn_SetSelectClick Window_SelectCustomer.SwfButton("Button_Ok"), ""			

		Case "importer/consigee"
		Fn_SelectRadioButton "Importer/Consigee"		
		
		Case "all"
		Fn_SelectRadioButton "All"
		
	End Select
	Reporter.ReportEvent micDone,"End of Function" ,"Fn_BOSS_Admin_SelectCustomer" 

End Function


'****************************************************************************************
'Function Name: Fn_BOSS_UpdateShipperRemarks
'Author: TCS Automation Team
'Description: This function is to Update the shipper Remarks
'****************************************************************************************
Function Fn_BOSS_UpdateShipperRemarks
	
	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_BOSS_UpdateShipperRemarks" 
	
	IP_strCustCommType = getData("IP_CustomerCommentType")
	IP_strCustComments = getData("IP_CustomerComments")
		

		Fn_SetSelectClick Window_Shipper.SwfTab("Tab_Customer"), "Profile"
		Fn_SetSelectClick Window_Shipper.SwfToolbar("ToolBar_Menu"), "tsbCommentAddItem"
		Fn_SelectCell Window_CommentType.SwfTable("Table_RefData"), 0, IP_strCustCommType
		Fn_SetSelectClick Window_CommentType.SwfButton("Button_OK"), ""
		Fn_SetSelectClick Window_Remarks.SwfEdit("Edit_Remark"), IP_strCustComments
		Fn_SetSelectClick Window_Remarks.SwfButton("Button_OK"), ""


	Reporter.ReportEvent micDone,"End of Function" ,"Fn_BOSS_UpdateShipperRemarks" 
	
End Function


'****************************************************************************************
'Function Name: Fn_BOSS_VerifyExport_TurboRating
'Author: TCS Automation Team
'Description: This function is to validate the shipment information in rating screen
'****************************************************************************************
Function Fn_BOSS_VerifyExport_TurboRating

Reporter.ReportEvent micDone,"Start of Function" ,"Fn_BOSS_VerifyExport_TurboRating" 

	Dim IP_strDecStatusCUS: IP_strDecStatusCUS = getData("IP_CustomsStatus")
	Dim IP_strDecStatusRAT: IP_strDecStatusRAT = getData("IP_RatingStatus")
	Dim IP_strDecStatusCT : IP_strDecStatusCT = getData("IP_ClearanceType")
	Dim IP_strDecStatusShipment : IP_strDecStatusShipment = getData("IP_ShipmentStatus")
	Dim IP_strCOOType : IP_strCOOType		= getData("IP_COOType")	
	Dim IP_ExportPort : IP_ExportPort   = getData ("IP_ExportPort")
	Dim IP_GrossWeight : IP_GrossWeight = getData("IP_GrossWeight")
	Dim IP_NetWeight : IP_NetWeight = getData("IP_NetWeight")
	Dim IP_PkgQnty : IP_PkgQnty = getData("IP_PackageQuantity")
	Dim IP_Tariffcode : IP_Tariffcode = getData ("IP_TariffCode")	
	Dim IP_ShipperAddress : IP_ShipperAddress = getData("IP_ShipperAddress")
	
	
	If IP_strDecStatusCUS <> "" Then Fn_CompareResult "Customs Status", IP_strDecStatusCUS, Fn_GetVisibleValue(Window_Shipment.SwfComboBox("ComboBox_DecStatusCUS"))	
	If IP_strDecStatusRAT <> "" Then Fn_CompareResult "Rating Status", IP_strDecStatusRAT, Fn_GetVisibleValue(Window_Shipment.SwfComboBox("ComboBox_DecStatusRAT"))	
	If IP_strDecStatusCT <> "" Then Fn_CompareResult "Clearance Type", IP_strDecStatusCT, Fn_GetVisibleValue(Window_Shipment.SwfComboBox("ComboBox_DecStatusCT"))	
	If IP_strDecStatusShipment <> "" Then Fn_CompareResult "Shipment Status", IP_strDecStatusShipment, Fn_GetVisibleValue(Window_Shipment.SwfEdit("Edit_ShipmentStatus"))	 
	If IP_strCOOType <> "" Then Fn_CompareResult "COO Type", IP_strCOOType,  Fn_GetVisibleValue(Window_Shipment.SwfComboBox("ComboBox_COOType"))
	If IP_ExportPort <> "" Then Fn_CompareResult "Export Port", IP_ExportPort,  Fn_GetVisibleValue(Window_Shipment.SwfComboBox("ComboBox_ExportPort"))
	If IP_GrossWeight <> "" Then Fn_CompareResult "Gross Weight Port", IP_GrossWeight,  Fn_GetVisibleValue(Window_Shipment.SwfEdit("Edit_GrossWeight"))
	If IP_NetWeight <> "" Then Fn_CompareResult "Net Weight Port", IP_NetWeight,  Fn_GetVisibleValue(Window_Shipment.SwfEdit("Edit_NetWeight"))
	If IP_PkgQnty <> "" Then Fn_CompareResult "Package Quantity", IP_PkgQnty,  Fn_GetVisibleValue(Window_Shipment.SwfEdit("Edit_PackageQuantity"))
	If IP_Tariffcode <> "" Then Fn_CompareResult "Tariff Code", IP_Tariffcode,  Fn_GetVisibleValue(Window_Shipment.SwfEdit("Edit_TariffCode"))
	If IP_ShipperAddress <> "" Then Fn_CompareResult "Shipper Adress", IP_ShipperAddress,  Fn_GetVisibleValue(Window_Shipment.SwfEdit("Edit_ShipperAddress"))

Reporter.ReportEvent micDone,"End of Function" ,"Fn_BOSS_VerifyExport_TurboRating" 


End Function


'****************************************************************************************
'Function Name: Fn_BOSS_ValidateExport_DeclarationMovement()
'Author: TCS Automation Team
'Description: This function is to validate the content in the Movement tab of Declaration
'****************************************************************************************
Function Fn_BOSS_ValidateExport_DeclarationMovement

  Reporter.ReportEvent micDone,"Start of Function" ,"Fn_BOSS_ValidateExport_DeclarationMovement" 
	
  Fn_SelectDropDown_ToolBar Window_BOSSShipmentOptions.SwfToolbar("ToolBar_MenuBar"), "Shipment",  "Shipment;Declaration"
	
  Fn_SetSelectClick Window_Declaration.SwfTab("Tab_Declarations"), "Movement"	
  
  Dim IP_DestCty : IP_DestCty = getData("IP_DestinationCountry")
  Dim IP_ExpCty : IP_ExpCty =  getData ("IP_ExportCountry")

  If IP_DestCty <> "" Then Fn_CompareResult "Destination Country", IP_DestCty, Window_Declaration.SwfComboBox("ComboBox_DestCountry")
  If IP_ExpCty <> "" Then Fn_CompareResult "Export Country", IP_ExpCty, Window_Declaration.SwfComboBox("ComboBox_ExportCountry")
  
  Window_Declaration.Close
  
  Reporter.ReportEvent micDone,"End of Function" ,"Fn_BOSS_ValidateExport_DeclarationMovement" 

End Function



'****************************************************************************************
'Function Name: Fn_BOSS_ValidateExport_DeclarationCustomer()
'Author: TCS Automation Team
'Description: This function is to validate the content in the Movement tab of Declaration
'****************************************************************************************
Function Fn_BOSS_ValidateExport_DeclarationCustomer

  Reporter.ReportEvent micDone,"Start of Function" ,"Fn_BOSS_ValidateExport_DeclarationCustomer" 
	
  Fn_SelectDropDown_ToolBar Window_BOSSShipmentOptions.SwfToolbar("ToolBar_MenuBar"), "Shipment",  "Shipment;Declaration"
	
  Fn_SetSelectClick Window_Declaration.SwfTab("Tab_Declarations"), "Customer"	
  
  Dim IP_ImporterAddress : IP_DestIP_ImporterAddressCty = getData("IP_ImporterAddress")
 
  If IP_ImporterAddress <> "" Then Fn_CompareResult "Importer Address", IP_ImporterAddress, Window_Declaration.SwfEditor("Editor_ImporterAddress")
  
  Window_Declaration.Close
  
  Reporter.ReportEvent micDone,"End of Function" ,"Fn_BOSS_ValidateExport_DeclarationCustomer" 

End Function

'****************************************************************************************
'Function Name: Fn_BOSS_ValidateShowRemarks()
'Author: TCS Automation Team
'Description: This function is to validate the content in the popup window
'****************************************************************************************
Function Fn_BOSS_ValidateShowRemarks
	
	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_BOSS_ValidateShowRemarks" 
	
	Dim IP_strRemarksType :  IP_strRemarksType = getData("IP_BOSSMessageType")
	
	IP_arrType = split(IP_strRemarksType, "|")
	
	Dim OP_strappval : OP_strappval = Page_BOSSMessage.WebElement("WebElement_BOSSMessage").GetROProperty("innertext")
   
    For i = 0 To ubound(IP_arrType)
       
	    Select Case Lcase(IP_arrType (i))
	    	
			Case "remarks"		
			    Fn_TextIsPresent "Remarks in Shipment Popup", getData("IP_CustomerComments"), OP_strappval 
			    
		    Case "shipment remarks"    
			    
			    strTemp1 = split(getData("IP_Type_Comment"), "_")(0) 
			    strTemp2 = split(getData("IP_Type_Comment"), "_")(1)
			    strTemp = strTemp1&" - "&strTemp2
		        Fn_TextIsPresent "Shipment Remarks in Shipment Popup",  strTemp, OP_strappval
		        
		    Case "qualifications"
		         Fn_TextIsPresent "Qualifications in Shipment Popup", getData("IP_ICrisCodes"), OP_strappval
		         
	        Case "shipment ct type"
	        	 
	        	strTempVal = getData("IP_ClearanceType")
	        	strCType = "Shipment CT Type: "&strTempVal
	        	Fn_TextIsPresent "Shipment Clearance Type in Shipment Popup",  strCType, OP_strappval
	        	
        	Case "shipment type description"
        		strTempVal = getData("IP_ClearanceType")
        		strTempVal1 = getData("IP_ShipmentDescription")
        		strDesc = "Shipment type determination "&strTempVal&" due to match on search word "&Chr(147)&strTempVal1&Chr(148)&" for Shipment Description"
				Fn_TextIsPresent "Shipment Type Description and Remarks",  strDesc, OP_strappval   		
		    Case Else   
		    
		       	LogErrorMessage "Message Type", "Message Type NOT found in Remarks Screen", True	  	
	       	
	    End Select
    
    Next
			
	Reporter.ReportEvent micDone,"End of Function" ,"Fn_BOSS_ValidateShowRemarks"
	
End Function

'****************************************************************************************
'Function Name: Fn_ValidateShipper()
'Author: TCS Automation Team
'Description: This function is to validate the information in the shipper screen of shipment
'****************************************************************************************

Function Fn_ValidateExport_ShipperQualification

	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_ValidateExport_ShipperQualification"	
	
	Dim IP_arrICrisCodesDesc : IP_arrICrisCodesDesc = split(getData("IP_ICrisCodes"), "|")
	
	For i = 0 To ubound(IP_arrICrisCodesDesc)	
	Dim arrCode : arrCode = arrCode&"|"&Trim(split(IP_arrICrisCodesDesc(i), ":")(0))
	Dim arrDesc : arrDesc = arrDesc&"|"&Trim(split(IP_arrICrisCodesDesc(i), "-")(1))
	Next
	
	arrCode = Mid(arrCode, 2,  Len(arrCode))
	arrDesc = Mid(arrDesc, 2, Len(arrDesc))	
		
	
		Fn_SelectDropDown_ToolBar Window_BOSSShipmentOptions.SwfToolbar("ToolBar_MenuBar"), "Shipment",  "Shipment;Shipper"
		
		Fn_SetSelectClick Window_Shipper.SwfTab("Tab_Customer"), "Qualifications"	 	
		Fn_VerifyCellData Window_Shipper.SwfTable("Table_Qualifications"), 0, arrCode, "Qualification (Col: Type)"	
		Fn_VerifyCellData Window_Shipper.SwfTable("Table_Qualifications"), 1, arrDesc, "Qualification (Col : Name)"
		Window_Shipper.Close


		
	Reporter.ReportEvent micDone,"End of Function" ,"Fn_ValidateExport_ShipperQualification"			
		
	
End Function


'****************************************************************************************
'Function Name: Fn_VerifyExport_ShipmentSummary()
'Author: TCS Automation Team
'Description: This function is to validate the Summary information in the shipment details screen
'****************************************************************************************

Function Fn_VerifyExport_ShipmentSummary
	
	Reporter.ReportEvent micDone,"Start	of Function" ,"Fn_VerifyExport_ShipmentSummary"	
	
	Dim IP_strShipmentDesc : IP_strShipmentDesc = getData("IP_ShipmentDescription")
	
	Dim IP_strShipmentIndicator : IP_strIndicatorDocuments = getData("IP_ShipmentIndicators")
	
	Dim IP_strIndicatorDocuments : IP_strIndicatorDocuments = getData("IP_IndicatorDocuments")
	
	
	Fn_SelectDropDown_ToolBar Window_BOSSShipmentOptions.SwfToolbar("ToolBar_MenuBar"), "Shipment", "Shipment;Shipment Details"
	Fn_SetSelectClick Window_ShipmentDetails.SwfTab("Tab_Shipments"), "Summary"
	
	
	'''''Validations
	IF IP_strShipmentDesc <> "" Then 
	Dim strActual : strActual = Fn_GetVisibleValue(Window_ShipmentDetails.SwfEdit("Edit_Description"))
	Fn_CompareResult "Shipment Description", IP_strShipmentDesc , strActual
	End If
	If IP_strShipmentIndicator <> "" Then Fn_CheckboxIsChecked IP_strShipmentIndicator
	If IP_strIndicatorDocuments <> "" Then Fn_VerifyCellData Window_ShipmentDetails.SwfTable("Table_Documents"), 0, IP_strIndicatorDocuments, "Indicator Documents"
	
	
	''window Close
	Window_ShipmentDetails.Close

	Reporter.ReportEvent micDone,"End of Function" ,"Fn_VerifyExport_ShipmentSummary"
	
End Function


'****************************************************************************************
'Function Name: Fn_VerifyExport_ShipmentStatus()
'Author: TCS Automation Team
'Description: This function is to validate the Status Information in the shipment details screen
'****************************************************************************************

Function Fn_VerifyExport_ShipmentStatus
	
	Reporter.ReportEvent micDone,"Start	of Function" ,"Fn_VerifyExport_ShipmentStatus"		
	
	Fn_SelectDropDown_ToolBar Window_BOSSShipmentOptions.SwfToolbar("ToolBar_MenuBar"), "Shipment", "Shipment;Shipment Details"
	Fn_SetSelectClick Window_ShipmentDetails.SwfTab("Tab_Shipments"), "Status"
	
    Dim IP_InvoiceStatus: IP_InvoiceStatus = getData("IP_InvoiceStatus")
	
    If IP_InvoiceStatus <> "" Then Fn_CompareResult "Invoice Status", IP_InvoiceStatus,  Fn_GetVisibleValue(Window_ShipmentDetails.SwfComboBox("ComboBox_ScannedInvoiceStatus"))
	
	
	Window_ShipmentDetails.Close
	
	Reporter.ReportEvent micDone,"End of Function" ,"Fn_VerifyExport_ShipmentStatus"	
End Function


'****************************************************************************************
'Function Name: Fn_VerifyExport_InvoiceInfoLines()
'Author: TCS Automation Team
'Description: This function is to validate the information in the shipment details screen
'****************************************************************************************

Function Fn_VerifyExport_InvoiceInfoLines

	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_VerifyExport_InvoiceInfoLines"
	
	Dim IP_strShipmentDesc : IP_strShipmentDesc = getData("IP_ShipmentDescription")
	
	Fn_SelectDropDown_ToolBar Window_BOSSShipmentOptions.SwfToolbar("ToolBar_MenuBar"), "Shipment", "Shipment;Invoice Information"

	Fn_SetSelectClick Window_InvoiceInformation.SwfTab("Tab_InvoiceInformation"), "Lines"
	Fn_VerifyCellData Window_InvoiceInformation.SwfTable("Table_InvLines"), 1, IP_strShipmentDesc, "Invoice Line Description"
	
	
	Window_InvoiceInformation.Close

	Reporter.ReportEvent micDone,"End of Function" ,"Fn_VerifyExport_InvoiceInfoLines"

End Function

'****************************************************************************************
'Function Name: Fn_BOSS_SelectReferenceType()
'Author: TCS Automation Team
'Description: This function is to add, updata and delete SearchType
'****************************************************************************************
Function Fn_BOSS_SelectReferenceType()
	Reporter.ReportEvent micDone,"Start of function", "Fn_BOSS_SelectReferenceType"
	
	strRefTable = getData("IP_CoreReferenceData")
	
	Fn_SetSelectClick Window_DataEditor.SwfList("List_blstRefData"),strRefTable
	Fn_SetSelectClick Window_DataEditor.SwfButton("Button_bbtnView"),""
	
	Reporter.ReportEvent micDone,"End of function", "Fn_BOSS_SelectReferenceType"
End Function

'****************************************************************************************
'Function Name: Fn_BOSS_ValidateSearchType()
'Author: TCS Automation Team
'Description: This function is to add, updata and delete SearchType
'****************************************************************************************
Function Fn_BOSS_ValidateSearchType()
	Reporter.ReportEvent micDone,"Start of function", "Fn_BOSS_ValidateSearchType"
	
	strSearchType = getData("IP_SearchWordType")
		
	strDataValue = 	Split(strSearchType,"|")
	strAddType = Split(strDataValue(0),"-")(0)
	strAddDesc = Split(strDataValue(0),"-")(1)
			
	strSearchWordTypeAction  = getData("IP_SearchWordTypeAction")
		
	Select Case LCase(strSearchWordTypeAction)
	
		Case "add"
			Window_SearchWordType.SwfToolbar("Toolbar_SearchWordType").Press "Add new"
			
			Set ObjEditbox = Description.Create
			ObjEditbox("micclass").Value = "SwfEdit"
			
			Set ObjTblEdit = Window_SearchWordType.SwfTable("Table_SearchWordType").ChildObjects(ObjEditbox)
			ObjTblEdit(0).Set strAddType
			
			Set oshell =CreateObject("WScript.Shell")
			oshell.SendKeys "{TAB}"
			
			Set ObjTblEdit1 = Window_SearchWordType.SwfTable("Table_SearchWordType").ChildObjects(ObjEditbox)
			ObjTblEdit1(0).Set strAddDesc
			
			Fn_SetSelectClick Window_SearchWordType.SwfButton("Button_Save"),""
			
			If Window_SaveMsgBox.Exist(2) Then
				Fn_SetSelectClick Window_SaveMsgBox.SwfButton("Button_Yes"),""
				Fn_SetSelectClick Window_SearchWordType.SwfButton("Button_Save"),""
			End If
			
			Fn_VerifyCellData Window_SearchWordType.SwfTable("Table_SearchWordType"), 0, strAddType, "SearchWord_Type_Verification"
			Fn_VerifyCellData Window_SearchWordType.SwfTable("Table_SearchWordType"), 1, strAddDesc, "SearchWord_Type_Desc_Verification"
			
			Set ObjEditbox = Nothing
			Set ObjTblEdit = Nothing
			Set oshell = Nothing
			Set ObjTblEdit1 = Nothing			
		
					
		Case "update"
			strUptDesc = Split(strDataValue(1),"-")(1)
			Fn_SelectCell Window_SearchWordType.SwfTable("Table_SearchWordType"), 1, strAddDesc
			
			Set ObjEditbox = Description.Create
			ObjEditbox("micclass").Value = "SwfEdit"			
			Set ObjTblEdit1 = Window_SearchWordType.SwfTable("Table_SearchWordType").ChildObjects(ObjEditbox)
			ObjTblEdit1(0).Set strUptDesc
			Fn_SetSelectClick Window_SearchWordType.SwfButton("Button_Save"),""
			Fn_VerifyCellData Window_SearchWordType.SwfTable("Table_SearchWordType"), 1, strUptDesc, "SearchWord_Type_Desc_Verification"
			
		Case "delete"
			Fn_SelectCell Window_SearchWordType.SwfTable("Table_SearchWordType"), 1, strAddDesc
			Window_SearchWordType.SwfToolbar("Toolbar_SearchWordType").Press "Delete"
			Fn_SetSelectClick Window_SearchWordType.SwfButton("Button_Save"),""
			TblrowCount = Window_SearchWordType.SwfTable("Table_SearchWordType").RowCount
			val_Flag = False
			For istart = 0 To TblrowCount
	 			strTemp = obj.GetCellData(istart, 1)
 				If strTemp = strAddDesc Then
	 				val_Flag = True
 					Exit for	
 				End If	
	 		Next 
	  
	 		If val_Flag = True Then
	 			LogErrorMessage "Verify Removed Value", "Expected Value : "&strAddDesc&" present in SearchWordType table", True	
	  		Else
	  			LogMessage "Verify Removed Value", "Expected Value : "&strAddDesc&" Not present in SearchWordType table"	
	 		End If 
			
	End Select
	
	Fn_SetSelectClick Window_SearchWordType.SwfButton("Button_CloseSeachWordType"),""
	
	Reporter.ReportEvent micDone,"End of function", "Fn_BOSS_ValidateSearchType"
	
End Function

'****************************************************************************************
'Function Name: Fn_BOSS_ValidateSearchWords()
'Author: TCS Automation Team
'Description: This function is to add, updata and delete Search Words
'****************************************************************************************

Function Fn_BOSS_ValidateSearchWords()
	Reporter.ReportEvent micDone,"Start of function", "Fn_BOSS_ValidateSearchWords"
	
	strSearchWords = getData("IP_SearchWords")
	strAddWorddesc = Split(strSearchWords,"|")(0)
	strSearchWordsActions  = getData("IP_SearchWordsActions")
			

	Select Case LCase(strSearchWordsActions)
	
		Case "add"		
			Fn_SetSelectClick Window_SearchWords.SwfComboBox("ComboBox_WordType"), 2
			Fn_SetSelectClick Window_SearchWords.SwfButton("Button_AddSearchWord"),""
			Fn_SetSelectClick Window_SearchWords.SwfEdit("Edit_SearchWordDesc"), strAddWorddesc
			Fn_SetSelectClick Window_SearchWords.SwfButton("Button_SaveSearchWord"),""
			Fn_VerifyCellData  Window_SearchWords.SwfTable("Table_SearchWord"),1,strAddWorddesc , "Verify_SearchWord"
			
		Case "update"
			strUpdWorddesc = Split(strSearchWords,"|")(1)
			Fn_SetSelectClick Window_SearchWords.SwfComboBox("ComboBox_WordType"), 2
			Fn_SelectCell Window_SearchWords.SwfTable("Table_SearchWord"),1,strAddWorddesc
			Fn_SetSelectClick Window_SearchWords.SwfEdit("Edit_SearchWordDesc"),strUpdWorddesc
			
			Set oshell =CreateObject("WScript.Shell")
			oshell.SendKeys "{TAB}"
			Set oshell = Nothing
			
			Fn_SetSelectClick Window_SearchWords.SwfButton("Button_SaveSearchWord"),""			
			Fn_VerifyCellData  Window_SearchWords.SwfTable("Table_SearchWord"),1,strUpdWorddesc , "Verify_SearchWord"
			
		Case "delete"
			Fn_SetSelectClick Window_SearchWords.SwfComboBox("ComboBox_WordType"), 2
			Fn_SelectCell Window_SearchWords.SwfTable("Table_SearchWord"),1,strAddWorddesc
			Fn_SetSelectClick Window_SearchWords.SwfButton("Button_DeleteSearchWord"),""			
			
			TblrowCount = Window_SearchWords.SwfTable("Table_SearchWord").RowCount
			val_Flag = False
			For istart = 0 To TblrowCount
	 			strTemp = obj.GetCellData(istart, 1)
 				If strTemp = strAddWorddesc Then
	 				val_Flag = True
 					Exit for	
 				End If	
	 		Next 
	  		
	 		If val_Flag = True Then
	 			LogErrorMessage "Verify Removed Value", "Expected Value : "&strAddWorddesc&" present in SearchWordType table", True	
	  		Else
	  			LogMessage "Verify Removed Value", "Expected Value : "&strAddWorddesc&" Not present in SearchWordType table"	
	 		End If 
			Fn_SetSelectClick Window_SearchWords.SwfButton("Button_SaveSearchWord"),""
			
	End Select
	
	Fn_SetSelectClick Window_SearchWords.SwfButton("Button_CloseSearchWord"), ""
	
	Reporter.ReportEvent micDone,"End of function", "Fn_BOSS_ValidateSearchWords"
	
End Function
'****************************************************************************************
'Function Name: Fn_BOSS_UploadScan()
'Author: TCS Automation Team
'Description: This function is to upload scan using scanloader
'****************************************************************************************

Function Fn_BOSS_UploadScan
	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_BOSS_UploadScan"
	
'	 strVersion = getData("IP_BOSSVersion")
	 strCountry = getData("IP_Country")
	 strdb = getData("IP_Database")
	 strShipmentNumber = getData("IP_ShipmentNumber")
	 
	 strProcessType = getData("IP_ProcessType")
	 strScanLocCode = getData("IP_ScanLocCode")
	 strPort = getData("IP_Port")
	 strMovementID = getData("IP_MovementID")
	 strDataVal = getData("IP_ScheduledDepDate")
	 strScanOption = getData("IP_ScanOption")
	 
	
'	Fn_SetSelectClick Window_BOSSScanLoad.SwfComboBox("ComboBox_BossVersion")
	Fn_SetSelectClick Window_BOSSScanLoad.SwfComboBox("ComboBox_Country"), strCountry
	Fn_SetSelectClick Window_BOSSScanLoad.SwfComboBox("ComboBox_Database"), strdb
	Fn_SetSelectClick Window_BOSSScanLoad.SwfEditor("Editor_ShipmentNumber"),strShipmentNumber
	Fn_SetSelectClick Window_BOSSScanLoad.SwfButton("Button_Load"),""
	 
	strcelVal = Window_BOSSScanLoad.SwfTable("Table_PackageNr").GetCellData(2,5)
	If strcelVal <> "" Then
		LogMessage "PackageNr Table Display", "Package Nr table is displayed with value"&strcelVal
	Else
		LogErrorMessage "PackageNr Table Display", "Package Nr table is displayed with value empty Value",True
	End If

	Fn_SetSelectClick Window_BOSSScanLoad.SwfTab("Tab_tcUpdate"),strScanOption
	Fn_SetSelectClick Window_BOSSScanLoad.SwfComboBox("ComboBox_ProcessType"), strProcessType
	Fn_SetSelectClick Window_BOSSScanLoad.SwfComboBox("ComboBox_ScanLocCode"),strScanLocCode
	Fn_SetSelectClick Window_BOSSScanLoad.SwfComboBox("ComboBox_Port"),strPort
	Fn_SetSelectClick Window_BOSSScanLoad.SwfEdit("Edit_MovementId"), strMovementID
	
	
	strdataval = Window_BOSSScanLoad.SwfCalendar("Calendar_ScanDate").GetROProperty("Text")
	If strdataval <> "" Then
		LogMessage "Scan Data Value", "Scan Data Value is displayed with value"&strcelVal
	Else
		LogErrorMessage "Scan Data Value", "Scan Data Value is displayed with value empty Value",True
	End If

	Window_BOSSScanLoad.SwfCalendar("Calender_SchedDate").SetDate strDataVal
	
	Fn_SetSelectClick Window_BOSSScanLoad.SwfButton("Button_Upload"),""
	
	uploadstatus = Window_BOSSScanLoad.SwfToolbar("ToolBar_Status").GetItem(0)
	Fn_CompareResult "Scan Upload Status", "Upload complete" ,uploadstatus	
	
	Reporter.ReportEvent micDone,"End of Function" ,"Fn_BOSS_UploadScan"
End Function


'****************************************************************************************
'Function Name: Fn_BOSS_LockShipment ()
'Author: TCS Automation Team
'Description: This function is to lock the shipment
'****************************************************************************************

Function Fn_BOSS_LockShipment

	Reporter.ReportEvent micDone,"Start of Function" ,"Fn_BOSS_LockShipment"

	If Fn_VerifyObjectIsEnabled(Window_BOSSShipmentOptions.SwfToolbar("ToolBar_MainMenu")) = True Then 
	
		Fn_SetSelectClick Window_BOSSShipmentOptions.SwfToolbar("ToolBar_MainMenu"), "ToolStripButton5"
	
  	iWaitType2
	  
	End If

	Reporter.ReportEvent micDone,"End of Function" ,"Fn_BOSS_LockShipment"


End Function 
	
	
	
