'Function to login into Classic IB Application based on the Login Type mentioned in the Test Suite

Function FNC_ClassicIB_Login()
     browserType = Environment("browserType")
     EdentifierType = Data("EdentifierType")
     
     Select Case UCase(browserType)
      Case "IE"
       exeBrowser = "iexplore.exe"
      Case "FIREFOX"
       exeBrowser = "firefox.exe"
      Case "CHROME"
       exeBrowser = "chrome.exe"
      End Select  
	Call FNC_clearBrowserCacheAndCookies()  
	wait 2	 
	WebUtil.DeleteCookies()
	wait 2
     SystemUtil.Run exeBrowser,Environment("ABN_IB_ClassicIB_FAT_URL"),"","","3"
     wait 1,500
     
     Select Case UCase(browserType)
      Case "IE"
           If Dialog("Windows Security").Exist Then
            While Dialog("Windows Security").Exist
                Dialog("Windows Security").WinEdit("UserName").Set Environment("ClassicIB_UserName")
                Dialog("Windows Security").WinEdit("Password").SetSecure Environment("ClassicIB_Password")
                Dialog("Windows Security").WinButton("OK").Click
                 wait 4
            Wend
           End If
      Case "FIREFOX"
'      		If Window("Mozilla Firefox").InsightObject("InsightObject_3").Exist Then
'      			Window("Mozilla Firefox").InsightObject("InsightObject_3").Click
'			End If	
			If Window("Mozilla Firefox").Dialog("Confirm Popup").Exist Then
				Window("Mozilla Firefox").Dialog("Confirm Popup").Click 225,65,micLeftBtn
			End If
			wait 2  	
			If Dialog("authorizationConfirm_popup").Exist Then
				Dialog("authorizationConfirm_popup").Click 230,80,micLeftBtn
			End If
			wait 1
	      	If Window("Mozilla Firefox").Dialog("Authentication Required").Exist Then
               While Window("Mozilla Firefox").Dialog("Authentication Required").Exist       
                   Window("Mozilla Firefox").Dialog("Authentication Required").Activate
					If Window("Mozilla Firefox").Dialog("Authentication Required").Exist Then
						Set WshShell = CreateObject("WScript.Shell")  
						WshShell.SendKeys Environment("ClassicIB_UserName")
						WshShell.SendKeys "{TAB}"
						wait 1
						WshShell.SendKeys Environment("ClassicIB_Password")
						WshShell.SendKeys "{TAB}"
						wait 1
						WshShell.SendKeys "{ENTER}"
					End If
               Wend
           End If 
      Case "CHROME"      		
           If Window("Google Chrome").InsightObject("InsightObject").Exist Then
                Set objShell = CreateObject("WScript.Shell")
                While Window("Google Chrome").InsightObject("InsightObject").Exist                
                   objShell.SendKeys Environment("ClassicIB_UserName")
                   objShell.SendKeys "{TAB}"
                   objShell.SendKeys Environment("ClassicIB_Password")
                   objShell.SendKeys "{TAB}"
                   objShell.SendKeys "{ENTER}"               
                Wend
                Set objShell = Nothing
           End If         
     End Select 
     
     If Browser("cbn Browser").Page("cbn Page").Link("ja, accepteer cookies").Exist(2) Then
     	Browser("cbn Browser").Page("cbn Page").Link("ja, accepteer cookies").Click
     End If
     wait 1
     If Browser("Tools").Page("Particuliere klanten -_2").WebElement("log in").exist Then
      Browser("Tools").Page("Particuliere klanten -_2").WebElement("log in").Click
     End If
     Wait 1,500
     If Browser("cbn Browser").Page("cbn Page").WebElement("log in").Exist Then
         Browser("cbn Browser").Page("cbn Page").WebElement("log in").Click
     End If   
	wait 2,500
    If  Browser("cbn Browser").Page("cbn Page").WebElement("Log in Internet Bankieren").Exist Then        
      Browser("cbn Browser").Page("cbn Page").WebElement("log in _Again").Click
    End If
    wait 2,500
     Browser("cbn Browser").Page("cbn Page").Sync
	wait 2,500
	
	If Environment("EdentifierType") = "ED1" Then
      Browser("cbn Browser").Page("cbn Page").WebElement("e.dentifier 1").Click
     ElseIf Environment("EdentifierType") = "ED2" Then
      Browser("cbn Browser").Page("cbn Page").WebElement("e.dentifier 2").Click
     End If
     Wait 2,500
   
     Browser("cbn Browser").Page("cbn Page").WebEdit("AccountNumber").Set Trim(Data("AccountNumber"))
     Wait 1,500
     Browser("cbn Browser").Page("cbn Page").WebEdit("CardNumber").Set Trim(Data("CardNumber"))
     Wait 1,500
     
     If Environment("EdentifierType") = "ED1" Then
      Browser("cbn Browser").Page("cbn Page").WebButton("volgende").Click
      Browser("cbn Browser").Page("cbn Page").Sync
      wait 2,500
      EDCode = Browser("cbn Browser").Page("cbn Page").WebElement("Code").GetROProperty("innertext")
      SystemUtil.Run exeBrowser,Environment("ED1_URL"),"","","3"
      wait 2,500
      Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").Sync
      Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("AccountNumber").Set Trim(Data("AccountNumber"))
      Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("SequenceNumber").Set Trim(Data("CardNumber"))
      Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("Challenge").Set EDCode
      Wait 2,500
      Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebButton("GenerateResponse").Click
      Wait 2,500
      ED_Response = Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebElement("ED1_Response").GetROProperty("innertext")
      ED_Response = Mid(ED_Response,4,6)
      Browser("E.dentifier-1 simulator").Close
     ElseIf Environment("EdentifierType") = "ED2" Then
      
      SystemUtil.Run exeBrowser,Environment("ED2_URL"),"","","3"
      Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebEdit("AccountNumber").Set Trim(Data("AccountNumber"))
      Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebEdit("SequenceNumber").Set Trim(Data("CardNumber"))
      Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebRadioGroup("Unconnected").Select "UNC"
      Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebRadioGroup("Logon").Select "LOGON"
      Wait 2,500
      Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebButton("GenerateResponse").Click
      Wait 2,500
      ED_Response = Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebElement("ED2_Response").GetROProperty("innertext")
      ED_Response = Trim(Mid(ED_Response,11,8))
      Browser("E.dentifier-2 simulator").Close
     End If
     
     Browser("cbn Browser").Page("cbn Page").Sync
     Wait 2,500
     If Environment("EdentifierType") = "ED1" Then
         Browser("cbn Browser").Page("cbn Page").WebEdit("ResponseInput").Set ED_Response
         wait 0,500
         Browser("cbn Browser").Page("cbn Page").WebButton("volgende_response").Click
     ElseIf Environment("EdentifierType") = "ED2" Then
          Wait 0,500
         Browser("cbn Browser").Page("cbn Page").WebEdit("ED2responseInput").Set ED_Response
         Browser("cbn Browser").Page("cbn Page").WebButton("volgende").Click
     End If
        Wait 1,500
	 Browser("cbn Browser").Page("cbn Page").Sync     
     strStep_Desc = "ED1 Login Description"
     Call FNC_logtimeDetails()
     wait 3
     Set WshShell = CreateObject("WScript.Shell")
		WshShell.SendKeys "{F5}"
	wait 4
	If Browser("cbn Browser").Page("cbn Page").Link("Logout").Exist Then        
      	Call FNC_captureScreenShotComponent(true,"Mijn rekeningen Page should open successfully","Mijn rekeningen Page is opened succussfully") 
      	Reporter.ReportEvent micPass ,"Mijn rekeningen Page should open successfully", "Mijn rekeningen Page is opened succussfully"      
     Else
     	Call FNC_captureScreenShotComponent(false,"Mijn rekeningen Page should open successfully","Mijn rekeningen Page is not opened succussfully") 
      	Reporter.ReportEvent micFail ,"Mijn rekeningen Page should open successfully", "Mijn rekeningen Page is not opened succussfully"      
     End If
End Function

'**************************************************************************************************************************************************************
'Description: Trimmer
'This Function replaces the carriage return and trim the string if any spaces exists on the left hand side or right hand side of the string.

'Input Parameters: strKeyword
'This parameter is used to pass the string value which is the Component name.

'Assumptions: 
'The Component passed as strKeyword parameter should exists in the DataTable.
'***************************************************************************************************************************************************************
Function FNC_Trimmer(strKeyword)
	strKeyword=Replace(strKeyword,vbNewLine,"")
	strKeyword=Replace(strKeyword,vblf,"")
	strKeyword=Replace(strKeyword,VbCrLf,"")
	strKeyword=Replace(strKeyword,VbCr,"")
	strKeyword=Trim(strKeyword)
	FNC_Trimmer=strKeyword
End Function

'--------------------------------------------------- Investment starts ---------------------------
'Function to search and click on the Account based on the Overview Type
Function FNC_SeachAccount()
	Dim BasePage, objAcct, AccountList, AcctIdx, AcctTitle, AcctText
	If Browser("Overboeken").Page("Overboeken").WebElement("mijn rekeningen").Exist Then
		Browser("Overboeken").Page("Overboeken").WebElement("mijn rekeningen").Click
		wait 2,500
		Browser("Overboeken").Refresh
	End If
	wait 1,500
	Set BasePage = Browser("cbn Browser").Page("cbn Page")
	Set objAcct = Description.Create() 
	objAcct("micClass").Value = "WebElement"
	objAcct("class").Value = "mcf-subcontent mcf-account mcf-tl mcf-apub" 
	objAcct("html tag").Value = "LI"
	Wait 2,500
	AccountList = BasePage.ChildObjects(objAcct).Count
	For AcctIdx = 0 To AccountList-1
		AcctTitle = BasePage.ChildObjects(objAcct)(AcctIdx).GetROProperty("title")
		AcctText = BasePage.ChildObjects(objAcct)(AcctIdx).GetROProperty("innertext")
		If AcctTitle = Data("OverviewType") and Instr(1, AcctText,Data("SearchAccountNumber"), vbTextCompare) > 0 Then
			objAcct("innertext").Value = AcctText
            Wait 2,500
			BasePage.WebElement(objAcct).Click
			Wait 5
			If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Portefeuille").Exist(10) Then
				Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Portefeuille").WaitProperty "Visible",True,15000
			ElseIf Browser("Bij en Afschrijvingen").Page("Bij en Afschrijvingen").WebElement("Overzicht van uw rekening").Exist(10) Then	
				Browser("Bij en Afschrijvingen").Page("Bij en Afschrijvingen").WebElement("Overzicht van uw rekening").WaitProperty "Visible",True,15000
			End If
			Exit For
		End If
	Next
	If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Portefeuille").Exist Then
		Call FNC_captureScreenShotComponent(true,"The Beleggen - Portefeuille  Page should be displaed","The User is able to see the Beleggen - Portefeuille page successfully")		
	ElseIf Browser("Bij en Afschrijvingen").Page("Bij en Afschrijvingen").WebElement("Overzicht van uw rekening").Exist Then
		Call FNC_captureScreenShotComponent(true,"Bij en Afschrijvinge  Page should be displaed","The User is able to see  Bij en Afschrijvinge page successfully") 
	Else
		Call FNC_captureScreenShotComponent(false,"The Beleggen - Portefeuille  Page should be displaed","The User is not able to see the Beleggen - Portefeuille page successfully") 				
	End If	
End Function	

'Function to click T button 
Function FNC_ClickTButtonFromStatusOrder()
	Dim rowValues,columnNames,objClass,objCol
	Browser("cbn Browser").Page("cbn Page").Sync
	If Data("ClickOnTFrom") = "statusOrders" Then
		Browser("cbn Browser").Page("cbn Page").Link("status orders").Click
	End If
	
    Wait 0,500	
	Set obj = Browser("cbn Browser").Page("cbn Page").WebTable(""&Trim(Data("TableName"))&"")
	rowValues = Data("TableColumnValues")
	columnNames = Data("TableColumnNames")
    ProductName= Data("ProductName")
    If Data("ClickOnTFrom") = "statusOrders" Then	
    	Call FNC_WebTable_Event (obj,1,columnNames,rowValues,"Image","8","","")
   Else
		Call FNC_WebTable_Event (obj,1,columnNames,rowValues,"Image","10","","")
	End If
	Wait 0,500
	If Browser("cbn Browser").Page("cbn Page").WebRadioGroup("KoopVerkoop").Exist Then
		Call FNC_captureScreenShotComponent(true,"T-Button Functionality Should be verified","T-Button Functionality is displayed correctly")
		Reporter.ReportEvent micPass ,"T-Button Functionality Should be verified" , "T-Button Functionality Verified succesfully "
	ElseIf Browser("cbn Browser").Page("cbn Page").WebRadioGroup("Opties_koopverkoop").Exist Then
		Call FNC_captureScreenShotComponent(true,"T-Button Functionality Should be verified","T-Button Functionality is displayed correctly")
		Reporter.ReportEvent micPass ,"T-Button Functionality Should be verified" , "T-Button Functionality Verified succesfully "
	Else	
		Call FNC_captureScreenShotComponent(false,"T-Button Functionality Should be verified","T-Button Functionality is not displayed correctly") 
	    Reporter.ReportEvent micFail ,"T-Button Functionality Should be verified" , "T-Button Functionality Verified succesfully "
	End If	 
End Function

Function FNC_PlaceAnOder_AandelenOrder()
	Dim obj,AmountLimit,arrAmountLimit,arrLimit,limitRate,limitDecimals
	Wait 2
	If Data("ClickOnTFrom") = "statusOrders" Then	
		Browser("cbn Browser").Page("cbn Page").Link("Aandelenorder").Click
		If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Aandelenorder").Exist Then
			If Data("FundName") <> "" Then
				Browser("cbn Browser").Page("cbn Page").WebEdit("Fund Name").Set Data("FundName")
			ElseIf Data("ISINCode") <> "" and Data("FundName") = "" Then
				Browser("cbn Browser").Page("cbn Page").WebEdit("ISIN Code").Set Data("ISINCode")		
			End If
			If InStr(1, UCase(Trim(Browser("cbn Browser").Page("cbn Page").WebList("Land").GetROProperty("default value"))),UCase(Trim(Data("Land")))) = 0 Then
				Browser("cbn Browser").Page("cbn Page").WebList("Land").Select Data("Land")
			End If
			Browser("cbn Browser").Page("cbn Page").Image("zoek").Click
			wait 2
		End If
		If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Aandelenorder").Exist Then
			If Browser("cbn Browser").Page("cbn Page").WebTable("selectieresultaat").Exist(2) Then
				Set obj = Browser("cbn Browser").Page("cbn Page").WebTable("selectieresultaat")
			    Call FNC_WebTable_Event(obj,1,"naam",Data("FundName"),"Link",1,"","")
				wait 1		
			Else
				Call FNC_captureScreenShotComponent(false,"selectieresultaat  should be displayed","Failed to display selectieresultaat  ==> check test data") 
				Reporter.ReportEvent micFail ,"selectieresultaat  should be displayed", "Failed to display selectieresultaat  ==> check test data"			
				Exit Function
			End If	
		End If	
	End If ' End if of 	Data("ClickOnTFrom") = "statusOrders"
		
	If Browser("cbn Browser").Page("cbn Page").WebElement("Aandeelorder").Exist Then
			If Data("KoopVerkoop") <> "" Then
				Browser("cbn Browser").Page("cbn Page").WebRadioGroup("KoopVerkoop").Select Data("KoopVerkoop")
			End If
			If Data("Stuks") <> "" Then
				Browser("cbn Browser").Page("cbn Page").WebEdit("AantalAandelen").Set Data("Stuks")
			End If
			If  Data("bestens") <> "" Then
				Browser("cbn Browser").Page("cbn Page").WebRadioGroup("Bestens").Select Data("bestens")
			End If
			If Data("limitRate") <> "" Then
			    'Update by Mohit
			    Browser("cbn Browser").Page("cbn Page").WebRadioGroup("name:=indicationLimit").select "LIMIT"
				Browser("cbn Browser").Page("cbn Page").WebEdit("limitRate").Set Data("limitRate")
			End If
			If Data("limitDecimals") <> "" Then
				Browser("cbn Browser").Page("cbn Page").WebEdit("limitDecimals").Set Data("limitDecimals")
			End If
			If Data("Looptijd") <> "" Then
				Browser("cbn Browser").Page("cbn Page").WebRadioGroup("looptijd").Select Data("Looptijd")
				If  Data("periodDay") <> "" Then
					Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_periodDay").Set Data("periodDay")
					Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_periodMonth").Set Data("periodMonth")
					Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_periodYear").Set Data("periodYear")
				End If
				wait 1
			End If		
	End If
             
	'further nagivation based on the test data provided
	Select Case Data("NavigateTo")
		Case "Ok & Naar Verzenden"
			Browser("cbn Browser").Page("cbn Page").Image("Ok & Naar Verzenden").Click
			wait 1
			If Window("Mozilla Firefox").Dialog("Authentication Required").Exist Then
		       	While Window("Mozilla Firefox").Dialog("Authentication Required").Exist	       		
				  	Dialog("Authentication Required").Page("Authentication Required").WebEdit("UserName").Set Environment("ClassicIB_UserName")
					Dialog("Authentication Required").Page("Authentication Required").WebEdit("Password").SetSecure Environment("ClassicIB_Password")
					Dialog("Authentication Required").Page("Authentication Required").WebButton("OK").Click
		       	Wend
	        End If		   	
		Case "Negeer Waarschuwingen"
			Browser("cbn Browser").Page("cbn Page").Image("Ok & Naar Verzenden").Click
			wait 1
			Browser("cbn Browser").Page("cbn Page").Image("Negeer Waarschuwingen").WaitProperty "visible", True, 150000
			Browser("cbn Browser").Page("cbn Page").Image("Negeer Waarschuwingen").Click
			wait 1
			If Window("Mozilla Firefox").Dialog("Authentication Required").Exist Then
		       	While Window("Mozilla Firefox").Dialog("Authentication Required").Exist	       		
				  	Dialog("Authentication Required").Page("Authentication Required").WebEdit("UserName").Set Environment("ClassicIB_UserName")
					Dialog("Authentication Required").Page("Authentication Required").WebEdit("Password").SetSecure Environment("ClassicIB_Password")
					Dialog("Authentication Required").Page("Authentication Required").WebButton("OK").Click
		       	Wend
	       End If			
	End Select
	If Browser("cbn Browser").Page("cbn Page").WebElement("Takenlijst").Exist Then
		Reporter.ReportEvent micPass ,"The " & Data("FundName") & " Order should be placed successfully", "The User is able to placed the " & Data("FundName") & " order successfully"		
		Browser("cbn Browser").Page("cbn Page").WebElement("Takenlijst").Click
	Else
		Reporter.ReportEvent micFail ,"The " & Data("FundName") & " Order should be placed successfully ", "The User is not able to placed the " & Data("FundName") & " order successfully" 		
	End If
End Function 

'Function to sign in the orders
Function FNC_Sign_Basket()
	Dim ED1SignOnCode, ED1_SignONResponse
	If Window("Mozilla Firefox").Dialog("Authentication Required").Exist Then
	   	While Window("Mozilla Firefox").Dialog("Authentication Required").Exist	       		
		  	Dialog("Authentication Required").Page("Authentication Required").WebEdit("UserName").Set Trim(Environment("ClassicIB_UserName"))
			Dialog("Authentication Required").Page("Authentication Required").WebEdit("Password").SetSecure Trim(Environment("ClassicIB_Password"))
			Dialog("Authentication Required").Page("Authentication Required").WebButton("OK").Click
	   	Wend
    End If    
    Wait 5

	If Browser("cbn Browser").Page("cbn Page").WebElement("Takenlijst").Exist(8) Then
		Browser("cbn Browser").Page("cbn Page").WebElement("Takenlijst").Click
		wait 2
		If UCase(Trim(Data("SignOnStocks"))) = "ALL" Then
			Browser("cbn Browser").Page("cbn Page").WebCheckBox("SignON_WebCheckBox").Set "on"
			Browser("cbn Browser").Page("cbn Page").WebButton("alles selecteren en verzenden").Click
			Browser("cbn Browser").Page("cbn Page").WebElement("verzenden").WaitProperty "visible",True,10000
		Else
			Set obj = Browser("cbn Browser").Page("cbn Page").WebTable("Naam_1")
			Call FNC_WebTable_Event(obj,1,"Naam",Data("FundName"),"WebCheckBox",1,"","")
			Browser("cbn Browser").Page("cbn Page").WebButton("geselecteerde taken verzenden").Click
		End If
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Takenlijst (samenvatting)").Exist Then
	    Browser("cbn Browser").Page("cbn Page").WebElement("verzenden").Click
	    Browser("cbn Browser").Page("cbn Page").WebElement("Opdracht verzenden").WaitProperty "visible", True, 15000
	    wait 1
		If Browser("cbn Browser").Page("cbn Page").WebElement("Opdracht verzenden").Exist Then
			Wait 3
			ED1SignOnCode = Browser("cbn Browser").Page("cbn Page").WebElement("SignON_code").GetROProperty("innertext")
			SystemUtil.Run "iexplore.exe",Environment("ED1_URL"),"","","3"
			Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").Sync
			Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("AccountNumber").Set Data("AccountNumber")
			Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("SequenceNumber").Set Data("CardNumber")
			Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("Challenge").Set ED1SignOnCode
			Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebButton("GenerateResponse").Click
			ED1_Response = Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebElement("ED1_Response").GetROProperty("innertext")
			wait 2
			ED1_SignONResponse = Mid(ED1_Response,4,6)
			Browser("E.dentifier-1 simulator").Close
			Wait 1
			Browser("cbn Browser").Page("cbn Page").WebEdit("SignON_response").Set ED1_SignONResponse
			Wait 0,750			
			Browser("cbn Browser").Page("cbn Page").WebElement("SignON_Verzenden").Click			
			Wait 1
			Browser("cbn Browser").Page("cbn Page").Link("Rekeningen").Click			
			Wait 0,500
			Browser("Rekeningen Overzicht").Refresh
			Wait 0,500
			If Browser("cbn Browser").Page("cbn Page").WebElement("Mijn rekeningen").Exist Then		
				Call FNC_captureScreenShotComponent(True,"Mijn rekeningen Page should open successfully","Mijn rekeningen Page is opened succussfully")
			Else
				Call FNC_captureScreenShotComponent(False,"Mijn rekeningen Page should open successfully","Mijn rekeningen Page is not opened succussfully")
				Reporter.ReportEvent micFail ,"Mijn rekeningen Page should open successfully", "Mijn rekeningen Page is not opened succussfully"
			End If
		End If
	Else
		Call FNC_captureScreenShotComponent(False,"Mijn rekeningen Page should open successfully","Mijn rekeningen Page is not opened succussfully")
	    Reporter.ReportEvent micFail ,"Mijn rekeningen Page should open successfully", "Mijn rekeningen Page is not opened succussfully"
	End If
End Function

'Function to validate the Status of an Order placed
Function FNC_Validate_StatusOrder()
    Dim rowValues,columnNames,objClass,objCol
    Browser("cbn Browser").Page("cbn Page").Link("status orders").Click
    TableName=Trim(Data("TableName"))
    Set obj = Browser("cbn Browser").Page("cbn Page").WebTable(""&TableName&"")
	rowValues = Data("TableColumnValues")
	columnNames = Data("TableColumnNames")	
	objClass = Data("TableObjectName")
	objCol = Data("TableObjectColumn")
	strStep_Desc = "Status Order Validation"
	If FNC_WebTable_Event(obj,1,columnNames,rowValues,objClass,objCol,"","") <> "" Then
	Call FNC_captureScreenShotComponent(true,"The placed order should be displayed successfully","The placed order is displayed succesfully")
	Reporter.ReportEvent micPass , "The placed order should be displayed successfully","The placed order is displayed succesfully" 	
Else
	Call FNC_captureScreenShotComponent(false,"The placed order should be displayed successfully","The placed order is not displayed succesfully")
	Reporter.ReportEvent micFail ,"The placed order should be displayed successfully","The placed order is not displayed succesfully" 			
	End If
End Function
'Function to perform an event action on the webtable
Function FNC_WebTable_Event(objTable,rowHearder,columnNames,rowValues,objClass,objCol,GetRowData,rowDataValues)
	ColIndx = ""
	DataMatch = False
	arrcolumnNames = Split(columnNames,";")
	arrRowValues = Split(rowValues,";")
	columnCount = objTable.columnCount(1)
	rowCount = objTable.RowCount	
	For Nm = 0 To UBound(arrcolumnNames)
		For col = 1 To ColumnCount
			colName = objTable.GetCellData(rowHearder,col)
			If UCase(Trim(colName)) = UCase(Trim(arrcolumnNames(Nm))) Then
				ColIndx = ColIndx & ";" & col
				Exit For
			End If
		Next
	Next
	ColIndx = Mid(ColIndx,2,Len(ColIndx))
	arrColIndx = Split(ColIndx,";")
	For iRow = 2 To rowCount
		For iCol = 0 To UBound(arrColIndx)
			If iCol = 0 Then
				lenVal = Len(arrRowValues(iCol))
				rowData = Mid(objTable.GetCellData(iRow, arrColIndx(iCol)),1,lenVal)
			Else
				rowData = Trim(objTable.GetCellData(iRow, arrColIndx(iCol)))
			End If
			If FNC_Trimmer(rowData) = FNC_Trimmer(arrRowValues(iCol)) Then
				DataMatch = True				
			Else
				DataMatch = False
				Exit For
			End If
		Next
		If DataMatch = True Then
			RowNumber = iRow
			Exit For
		End If
	Next
	FNC_WebTable_Event = RowNumber
	If GetRowData <> "" Then
		arrGetRowData = Split(GetRowData,";")
		For irow = 0 To UBound(arrGetRowData)
			For col = 1 To ColumnCount
				If UCase(Trim(objTable.GetCellData(rowHearder,col))) = UCase(Trim(arrGetRowData(irow))) Then
					dataColIndx = dataColIndx & ";" & col
					Exit For
				End If
			Next
		Next
		dataColIndx = Mid(dataColIndx,2,Len(dataColIndx))
		arrdataColIndx = Split(dataColIndx,";")
		For idx = 0 To UBound(arrdataColIndx)
			rowDataValues = rowDataValues & ";" & objTable.GetCellData(RowNumber, arrdataColIndx(idx))
		Next
		rowDataValues = Mid(rowDataValues,2,Len(rowDataValues))
	End If
	'Link Click
	If objClass <> "" and objCol <> ""  Then
		Set WebObj = objTable.ChildItem(RowNumber, objCol, objClass, 0)
		Select Case objClass
			Case "WebCheckBox"
				WebObj.Set "ON"
			Case "Link","Image","Button","WebElement"
				WebObj.Click
			Case "WebList"
				WebObj.Select Data("List_Value")
				
		End Select
		wait 1,500
	End If
End Function

Function FNC_Beleggingsfondsorder_PlaceAnOrder()
	Dim obj
	If Data("ClickOnTFrom") = "statusOrders" Then
		Browser("cbn Browser").Page("cbn Page").Link("beleggingsfondsorder").Click
		wait 1
		If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Beleggingsfondsorde").Exist Then
			Browser("cbn Browser").Page("cbn Page").WebEdit("Fund Name").Set Data("FundName")
			Browser("cbn Browser").Page("cbn Page").Image("zoek").Click
			Wait 1
			If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Beleggingsfondsorde").Exist Then
				Set obj = Browser("cbn Browser").Page("cbn Page").WebTable("selectieresultaat")
				Call FNC_WebTable_Event(obj,1,"Naam",Data("FundName"),"Link",1,"","")
			End If
		End If
	End If		
			If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Beleggingsfondsorde").Exist Then
				Browser("cbn Browser").Page("cbn Page").WebRadioGroup("KoopVerkoop").Select Data("KoopVerkoop")
				Select Case LCase(Trim(Data("AantalBedragVerkoop")))
					Case "aantal"
						Browser("cbn Browser").Page("cbn Page").WebRadioGroup("BeleggingsfondsOrder_AantalBedrag").Select "number"
						Browser("cbn Browser").Page("cbn Page").WebEdit("BeleggingsfondsOrder_quantityRate").Set Data("Antalval")					
					Case "bedrag"
						Browser("cbn Browser").Page("cbn Page").WebRadioGroup("BeleggingsfondsOrder_AantalBedrag").Select "amount"
						Browser("cbn Browser").Page("cbn Page").WebEdit("BeleggingsfondsOrder_orderAmount").Set Data("BedragAmount")
					Case "verkoop"
						Browser("cbn Browser").Page("cbn Page").WebRadioGroup("BeleggingsfondsOrder_AantalBedrag").Select "sellall"
				End Select			
				Select Case Data("NavigateTo")
					Case "Ok & Naar Verzenden"
					    Browser("cbn Browser").Page("cbn Page").Image("Ok & Naar Verzenden").Click
					    If Window("Mozilla Firefox").Dialog("Authentication Required").Exist Then
					       	While Window("Mozilla Firefox").Dialog("Authentication Required").Exist	       		
							  	Dialog("Authentication Required").Page("Authentication Required").WebEdit("UserName").Set Trim(Environment("ClassicIB_UserName"))
								Dialog("Authentication Required").Page("Authentication Required").WebEdit("Password").SetSecure Trim(Environment("ClassicIB_Password"))
								Dialog("Authentication Required").Page("Authentication Required").WebButton("OK").Click
					       	Wend
					    End If
					    If Dialog("Windows Security").Exist Then
					       While Dialog("Windows Security").Exist
					       	Dialog("Windows Security").WinEdit("UserName").Set Environment("ClassicIB_UserName")
							Dialog("Windows Security").WinEdit("Password").SetSecure Environment("ClassicIB_Password")
							Dialog("Windows Security").WinButton("OK").Click
							wait 0,500
					       Wend
					    End If
						If Browser("cbn Browser").Page("cbn Page").Image("Error Message").Exist Then
							Reporter.ReportEvent micPass, "The " & Data("FundName") & " Order should be placed successfully", "The User is able to placed the " & Data("FundName") & " order successfully" 
							Exit Function
						End If
					    Browser("cbn Browser").Page("cbn Page").WebElement("Takenlijst").WaitProperty "visible",True,15000								    
						If Browser("cbn Browser").Page("cbn Page").WebElement("Takenlijst").Exist Then
							Reporter.ReportEvent micPass,"Place Order"," Order Placed Succesfully."							
						Else
						    Reporter.ReportEvent micFail,"Error Validation",errActual & " has occured which is not as expected"							
						End If
					Case "Negeer Waarschuwingen"
					    Browser("cbn Browser").Page("cbn Page").Image("Negeer Waarschuwingen").Click
					    Browser("cbn Browser").Page("cbn Page").WebElement("Takenlijst").WaitProperty "visible",True,15000								    
						If Browser("cbn Browser").Page("cbn Page").WebElement("Takenlijst").Exist Then
							Reporter.ReportEvent micPass,"Place Order"," Order Placed Succesfully."							
						Else
						    Reporter.ReportEvent micFail,"Error Validation",errActual & " has occured which is not as expected"							
						End If
				End Select		
			End If		
End Function

'Function to place a stock order for Inschrijvingemissie
Function FNC_Placeanorder_Inschrijvingemissie()
Dim obj,SoortType,rowno
	Browser("cbn Browser").Page("cbn Page").Link("inschrijving emissie").Click
	If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Inschrijving").Exist Then
		Set obj = Browser("cbn Browser").Page("cbn Page").WebTable("emissies")
		rowno = FNC_WebTable_Event(obj,1,"naam",Data("FundName"),"","","","")
		If rowno <>"" Then
		  SoortType=obj.GetCellData(rowno,2)
		Else
		  Reporter.ReportEvent micFail, "The " & Data("FundName") & " is not available"
		  Exit Function
		End If		
		Call FNC_WebTable_Event(obj,1,"naam",Data("FundName"),"Link",1,"","")
		wait 2 
		If SoortType="obligatie" Then
			Browser("cbn Browser").Page("cbn Page").WebEdit("nominalValue").Set Data("limiet")
		ElseIf SoortType="aandeel" Then	
			Browser("cbn Browser").Page("cbn Page").WebEdit("AantalAandelen").Set Data("Stuks")
		End If
		Select Case Data("NavigateTo")
			Case "Ok & Naar Verzenden"
				Browser("cbn Browser").Page("cbn Page").Image("Ok & Naar Verzenden").Click
		End Select
		wait 2
		Browser("cbn Browser").Page("cbn Page").WebElement("Takenlijst").WaitProperty "visible",True,10000
		If Browser("cbn Browser").Page("cbn Page").WebElement("Takenlijst").exist  Then
			Call FNC_captureScreenShotComponent(true,"The " & Data("FundName") & " Order should be placed successfully", "The User is able to placed the " & Data("FundName") & " order successfully")
		Else
			Call FNC_captureScreenShotComponent(false,"The " & Data("FundName") & " Order should be placed successfully ", "The User is not able to placed the " & Data("FundName") & " order successfully")
		End If
	End If
End Function

'Function to place a stock order for Obligatieorder
Function FNC_Obligatieorder_PlaceAnOrder()
	Dim obj,ActualErrDescription		
		If Data("ClickOnTFrom") = "statusOrders" Then	
			Browser("cbn Browser").Page("cbn Page").Link("obligatieorder").Click
			If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Obligatieorder").Exist Then
				If Data("FondsCode")<>"" Then
				   Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_FundCode").Set Data("FondsCode") 
				   Browser("cbn Browser").Page("cbn Page").Image("Obligatieorder_FundCodeZoeken").Click
				Else
				   Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_FundName").Set Data("FundName")
				   Browser("cbn Browser").Page("cbn Page").Image("Obligatieorder_zoek").Click
				End If	
			End If
				
		    Wait 0,500
			If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Obligatieorder").Exist Then
				Set obj = Browser("cbn Browser").Page("cbn Page").WebTable("selectieresultaat")
				Call FNC_WebTable_Event(obj,1,"Naam",Data("FundName"),"Link",1,"","")
			End If		
		End If
		
				If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Obligatieorder").Exist Then
					If Data("KoopVerkoop")<>"" Then
					  Browser("cbn Browser").Page("cbn Page").WebRadioGroup("KoopVerkoop").Select Data("KoopVerkoop")
					End If
					If Data("Stuks")<>"" Then
					  Browser("cbn Browser").Page("cbn Page").WebEdit("AantalAandelen").Set Data("Stuks")
					End If
					If Data("limitRate")<>"" Then
					  Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_limitRateInt").Set Data("limitRate")
					End If
					If Data("limitDecimals")<>"" Then
					  Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_limitRateFraction").Set Data("limitDecimals")
					End If
					If Data("Looptijd")<>""Then
						Select Case Data("Looptijd")
							Case "DG"
								Browser("cbn Browser").Page("cbn Page").WebRadioGroup("Obligatieorder_looptijd").Select Data("Looptijd")
							Case "DR"
								Browser("cbn Browser").Page("cbn Page").WebRadioGroup("Obligatieorder_looptijd").Select Data("Looptijd")
								If Data("Validatelooptijd")<>"" Then
										perioddate=split(DateAdd("m",2,Date),"-")
									If perioddate(0)>30 or perioddate(1)=2 Then
										perioddate=DateAdd("d",-5,Date)
									End If
									periodDay=perioddate(0)
									periodMonth=perioddate(1)
									periodYear=perioddate(2)
									Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_periodDay").Set periodDay
									Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_periodMonth").Set periodMonth
									Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_periodYear").Set periodYear
									Browser("cbn Browser").Page("cbn Page").Image("Ok & Naar Verzenden").Click
									Wait 0,500
									ActualErrDescription=FNC_Trimmer(Browser("cbn Browser").GetDialogText)
									If Trim(UCase(ActualErrDescription)) = Trim(UCase(Data("PoPUpErr")))Then
										Reporter.ReportEvent micPass , "Error Validation" , "Error Message :" & Data("PoPUpErr")
										Browser("cbn Browser").HandleDialog micOK   	  
									Else
										Reporter.ReportEvent micPass , "Error Validation" , "Error Message :" & Data("PoPUpErr")
									End If
									Exit Function
								End If
						End Select
					End If	            
					Select Case Data("NavigateTo")
						Case "Ok & Naar Verzenden"
							Browser("cbn Browser").Page("cbn Page").Image("Ok & Naar Verzenden").Click
							If Window("Mozilla Firefox").Dialog("Authentication Required").Exist Then
								While Window("Mozilla Firefox").Dialog("Authentication Required").Exist	       		
									Dialog("Authentication Required").Page("Authentication Required").WebEdit("UserName").Set Trim(Environment("ClassicIB_UserName"))
									Dialog("Authentication Required").Page("Authentication Required").WebEdit("Password").SetSecure Trim(Environment("ClassicIB_Password"))
									Dialog("Authentication Required").Page("Authentication Required").WebButton("OK").Click
								Wend
							End If
							If Dialog("Windows Security").Exist Then
							   While Dialog("Windows Security").Exist
								Dialog("Windows Security").WinEdit("UserName").Set Environment("ClassicIB_UserName")
								Dialog("Windows Security").WinEdit("Password").SetSecure Environment("ClassicIB_Password")
								Dialog("Windows Security").WinButton("OK").Click
								wait 0,500
							   Wend
							End If
							If Browser("cbn Browser").Page("cbn Page").Image("Error Message").Exist Then
								Reporter.ReportEvent micPass, "The " & Data("FundName") & " Order should be placed successfully", "The User is able to placed the " & Data("FundName") & " order successfully"
								Exit Function
							End If
							Browser("cbn Browser").Page("cbn Page").WebElement("Takenlijst").WaitProperty "visible",True,15000								    
							If Browser("cbn Browser").Page("cbn Page").WebElement("Takenlijst").Exist Then
								Reporter.ReportEvent micPass,"Place Order"," Order Placed Succesfully."							
							Else
								Reporter.ReportEvent micFail,"Error Validation", " NOT as expected"							
							End If
						Case "Negeer Waarschuwingen"
							Browser("cbn Browser").Page("cbn Page").Image("Negeer Waarschuwingen").Click
							Browser("cbn Browser").Page("cbn Page").WebElement("Takenlijst").WaitProperty "visible",True,15000								    
							If Browser("cbn Browser").Page("cbn Page").WebElement("Takenlijst").Exist Then
								Reporter.ReportEvent micPass,"Place Order"," Order Placed Succesfully."							
							Else
								Reporter.ReportEvent micFail,"Place Order"," Order is NOT Placed Succesfully."								
							End If
					End Select		
				End If				
End Function

'Function to validate fields in Obligatie Order
Function FNC_ObligatieOrder_VerifyFields()
	Dim CurrentData,FundDetails,ActualFundName,CurrentISIN,ISINDetails,ActualISINCode
    Browser("cbn Browser").Page("cbn Page").Link("obligatieorder").Click
    Wait 2
	If Data("ISINCode")<>"" Then
		Browser("cbn Browser").Page("cbn Page").WebEdit("ISIN Code").Set Data("ISINCode")
	End If
	If Data("Obligatie_FundCode")<>"" Then
		Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_FundCode").Set Data("Obligatie_FundCode")
	End If	
	If Data("limitDecimals")<>"" Then
	  Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_FundName").Set Data("FundName")  
	  Browser("cbn Browser").Page("cbn Page").Image("Obligatieorder_zoek").Click
	  Wait 0,500
	  Set obj = Browser("cbn Browser").Page("cbn Page").WebTable("selectieresultaat")
	  Call FNC_WebTable_Event(obj,1,"Naam",Data("FundName"),"Link",1,"","")
	  Wait 0,500
	  Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_limitRateFraction").Set Data("limitDecimals")
	  Wait 0,500
	  ActualValue=Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_limitRateFraction").GetROProperty("value")
	  MaxLengh=Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_limitRateFraction").GetROProperty("max length")
	  strStep_Desc="Limit Decimal field Validation"
	  If MaxLengh=2 Then
		Reporter.ReportEvent micPass ,"Limit Decimal field Should accept only 2 digits", "Limit Decimal field Validation " & ActualValue
	  Else
	    Reporter.ReportEvent micFail ,"Limit Decimal field Should accept only 2 digits", "Limit Decimal field Validation " & ActualValue
	  End If
	  Exit Function
	End If
	Browser("cbn Browser").Page("cbn Page").Image("Obligatieorder_FundCodeZoeken").Click	
    Wait 1
    If Data("TableName")<>"" Then
       TableName=Data("TableName")
	    Set obj = Browser("cbn Browser").Page("cbn Page").WebTable(""&TableName&"")
		rowValues = Data("TableColumnValues")
		columnNames = Data("TableColumnNames")
		objClass = Data("TableObjectName")
		objCol = Data("TableObjectColumn")
		strStep_Desc = "ISINCode and Obligatie_FundCode Validation"
		If FNC_WebTable_Event(obj,1,columnNames,rowValues,objClass,objCol,"","") <> "" Then
			Reporter.ReportEvent micPass , strStep_Desc & " ISINCode and Obligatie_FundCode should be displayed successfully" , "ISINCode and Obligatie_FundCode is displayed in row " 
			Call FNC_captureScreenShotComponent(true,strStep_Desc & " ISINCode and Obligatie_FundCode should be displayed successfully" , "ISINCode and Obligatie_FundCode is displayed in row " )
		Else
			Reporter.ReportEvent micFail ,"ISINCode and Obligatie_FundCode should be displayed successfully", "ISINCode and Obligatie_FundCode is not displayed in the selectieresultaat "
			Call FNC_captureScreenShotComponent(false,strStep_Desc & " ISINCode and Obligatie_FundCode should be displayed successfully" , "ISINCode and Obligatie_FundCode is displayed in row " )
		End If
		Exit Function
    End If
    Wait 0,500
    Set obj = Browser("cbn Browser").Page("cbn Page").WebTable("selectieresultaat")
	Call FNC_WebTable_Event(obj,1,"Naam",Data("FundName"),"Link",1,"","")
	Wait 0,500	
	If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Obligatieorder").Exist Then
    	CurrentData=Browser("cbn Browser").Page("cbn Page").WebElement("Obligatieorder_Fundname").GetROProperty("innertext")
        FundDetails=split(CurrentData,"   ")
        ActualFundName = FundDetails(1)
        CurrentISIN=Browser("cbn Browser").Page("cbn Page").WebElement("ISIN Code").GetROProperty("outertext")
        ISINDetails=Split(CurrentISIN,":")
        ActualISINCode=Trim(ISINDetails(1))
        If Data("FundName")=ActualFundName And Data("ISINCode")=ActualISINCode Then
			Call FNC_captureScreenShotComponent(true,"The Fund Code and ISIN Code should be displayed successfully" , "ActualFundName : " & ActualFundName & "ActualISINCode :" & ActualISINCode)        	
        Else
            Call FNC_captureScreenShotComponent(false,"The Fund Code and ISIN Code should be displayed successfully" , "ActualFundName : " & ActualFundName & "ActualISINCode :" & ActualISINCode)
        End If		
	End If
End Function

'Function to validate Fields in obligatieorder 
 Function FNC_obligatieorder_ValidateFields()
    Dim obj,ActualErrDescription,errActual
	Wait 1
    Browser("cbn Browser").Page("cbn Page").Link("obligatieorder").Click
    Wait 0,500
    If Data("fundscodeZoeken")<>"" Then
    	Browser("cbn Browser").Page("cbn Page").Image("Obligatieorder_FundCodeZoeken").Click
    	Wait 0,500
    End If
    If Data("Obligatie_emissionYear")<>"" Then
    	Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_emissionYear").Set Data("Obligatie_emissionYear")
    End If
    If Data("Obligatie_perInt")<>"" Then
    	Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_percentageInt").Set Data("Obligatie_perInt")
    End If
    If Data("Obligatie_perFra")<>"" Then
    	Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_percentageFraction").Set Data("Obligatie_perFra")
    	Browser("cbn Browser").Page("cbn Page").Image("Obligatieorder_zoek").Click
    End If
    If Data("Obligatie_FundCode")<>"" Then
    	Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_FundCode").Set Data("Obligatie_FundCode")
    	Browser("cbn Browser").Page("cbn Page").Image("Obligatieorder_FundCodeZoeken").Click
    	Wait 0,500		
		If Browser("cbn Browser").Page("cbn Page").Image("Error Message").Exist Then
			errActual = Browser("cbn Browser").Page("cbn Page").Image("Error Message").GetROProperty("alt")			
			If Trim(UCase(errActual)) = Trim(UCase(Data("ErrorMessageCode"))) Then
				Reporter.ReportEvent micPass,"Error Validation ", errActual & " has occured which is as expected"				
			Else
				Reporter.ReportEvent micFail,"Error Validation",errActual & " has occured which is not as expected"				
			End If
		End If
    	Exit Function
    End If
    If Data("FundName")<>"" Then
    	Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_FundName").Set Data("FundName")
        Browser("cbn Browser").Page("cbn Page").Image("Obligatieorder_zoek").Click
        Set obj = Browser("cbn Browser").Page("cbn Page").WebTable("selectieresultaat")
		Call FNC_WebTable_Event(obj,1,"Naam",Data("FundName"),"Link",1,"","")
		Browser("cbn Browser").Page("cbn Page").WebRadioGroup("KoopVerkoop").Select Data("KoopVerkoop")
		Browser("cbn Browser").Page("cbn Page").WebEdit("AantalAandelen").Set Data("Stuks")
		Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_limitRateInt").Set Data("limitRate")
		Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_limitRateFraction").Set Data("limitDecimals")
		If Data("Looptijd")<>""Then
			Select Case Data("Looptijd")
				Case "DG"
				    Browser("cbn Browser").Page("cbn Page").WebRadioGroup("Obligatieorder_looptijd").Select Data("Looptijd")
			End Select
		End If
		Browser("cbn Browser").Page("cbn Page").Image("Ok & Naar Verzenden").Click
		Wait 0,500		
		If Browser("cbn Browser").Page("cbn Page").Image("Error Message").Exist Then
			errActual = Browser("cbn Browser").Page("cbn Page").Image("Error Message").GetROProperty("alt")			
			If Trim(UCase(errActual)) = Trim(UCase(Data("ErrorMessageCode"))) Then
				Call FNC_captureScreenShotComponent(true,"Error Validation",errActual & " has occured which is as expected")
				Reporter.ReportEvent micPass,"Error Validation",errActual & " has occured which is as expected"				
			Else
				Call FNC_captureScreenShotComponent(false,"Error Validation",errActual & " has occured which is not as expected")
				Reporter.ReportEvent micFail,"Error Validation",errActual & " has occured which is not as expected"				
			End If
		End If
		If Data("IgnoreWarning")<>"" Then
			Browser("cbn Browser").Page("cbn Page").Image("Negeer Waarschuwingen").Click
		End If
		Exit Function
    End If    
    Select Case Data("NavigateTo")
		Case "Ok & Naar Verzenden"
			Browser("cbn Browser").Page("cbn Page").Image("Ok & Naar Verzenden").Click
	End Select	
    Wait 0,500   
    ActualErrDescription=FNC_Trimmer(Browser("cbn Browser").GetDialogText)
	If Trim(UCase(ActualErrDescription)) = Trim(UCase(Data("PoPUpErr")))Then
		Reporter.ReportEvent micPass,"Error Validation", " Error Message :" & ActualErrDescription
		Call FNC_captureScreenShotComponent(true,"Error Validation", " Error Message :" & ActualErrDescription)
	   	Browser("cbn Browser").HandleDialog micOK   	  
	Else
	   	Reporter.ReportEvent micPass,"Error Validation", " Error Message : " & ActualErrDescription
		Call FNC_captureScreenShotComponent(false, "Error Validation", " Error Message : " & ActualErrDescription)		
	End If   	  
 End Function

'Function to delete the orders from status order
Function FNC_DeleteFromStatusOrder()
Dim rowValues,columnNames,objClass,objCol
Browser("cbn Browser").Page("cbn Page").Link("status orders").Click
If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Status orders").Exist  Then
	Set obj = Browser("cbn Browser").Page("cbn Page").WebTable("" & Trim(Data("TableName")) & "")
	rowValues = Data("TableColumnValues")
	columnNames = Data("TableColumnNames")
	If FNC_WebTable_Event(obj,1,columnNames,rowValues,"Image","9","","") <> "" Then
	 	Call FNC_Verify_PopUpWarning_invest()
	 	Browser("cbn Browser").Page("cbn Page").Link("Takenlijst").Click
	 	Browser("cbn Browser").Page("cbn Page").WebElement("Takenlijst").WaitProperty "visible",True,10000
	 	If Browser("cbn Browser").Page("cbn Page").Link("Takenlijst").Exist Then
			Call FNC_captureScreenShotComponent(true,"The order should be displayed in sign in basket","the order is displayed in sign in basket")
			Reporter.ReportEvent micPass ,"The order should be displayed in sign in basket ", "the order is displayed in sign in basket "			
		End If
	Else	
		Call FNC_captureScreenShotComponent(false,"The order should be displayed in sign in basket","the order is not displayed in sign in basket") 
		Reporter.ReportEvent micFail ,"The order should be displayed in sign in basket ", "The order is not displayed in sign in basket "		
	End If	
End If
End Function

'Function to Validate the PopUp Window fro Investment Module
Function FNC_Verify_PopUpWarning_invest()
   Dim ActualErrDescription
   Wait 0,500	
	If Data("PoPUpErr1") <> "" Then
		popuperror = Data("PoPUpErr") & Data("PoPUpErr1")
	Else
		popuperror = Data("PoPUpErr")
	End If   
   ActualErrDescription=FNC_Trimmer(Browser("cbn Browser").GetDialogText)
   If Trim(UCase(ActualErrDescription)) = Trim(UCase(FNC_Trimmer(popuperror)))Then
		Call FNC_captureScreenShotComponent(true,"Pop error should be present","Pop error is present")  
		Call FNC_captureScreenShotComponent(true,Trim(popuperror),ActualErrDescription) 
		Browser("cbn Browser").HandleDialog micOK   
		Call FNC_captureScreenShotComponent(true,"Pop error should be present","Pop error is present")  		
   Else
		Call FNC_captureScreenShotComponent(false,"Pop error should be present","Pop error is not present")  
   	    Call FNC_captureScreenShotComponent(false,Trim(popuperror),ActualErrDescription)   	  
   End If
End Function

'Function to validate PopUp message while placing Aandelenorder
Function FNC_AandelenOrder_PopUpMessage()
	Dim obj,AmountLimit,arrAmountLimit,arrLimit,limitRate,limitDecimals
	Wait 2
	Browser("cbn Browser").Page("cbn Page").Link("Aandelenorder").Click
	If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Aandelenorder").Exist Then
		If Data("FundName") <> "" Then
			Browser("cbn Browser").Page("cbn Page").WebEdit("Fund Name").Set Data("FundName")
		ElseIf Data("ISINCode") <> "" and Data("FundName") = "" Then
			Browser("cbn Browser").Page("cbn Page").WebEdit("ISIN Code").Set Data("ISINCode")		
		End If
		If InStr(1, UCase(Trim(Browser("cbn Browser").Page("cbn Page").WebList("Land").GetROProperty("default value"))),UCase(Trim(Data("Land")))) = 0 Then
			Browser("cbn Browser").Page("cbn Page").WebList("Land").Select Data("Land")
		End If
		Browser("cbn Browser").Page("cbn Page").Image("zoek").Click
		wait 2
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Aandelenorder").Exist Then
		If Browser("cbn Browser").Page("cbn Page").WebTable("selectieresultaat").Exist(2) Then
			Set obj = Browser("cbn Browser").Page("cbn Page").WebTable("selectieresultaat")
		    Call FNC_WebTable_Event(obj,1,"naam",Data("FundName"),"Link",1,"","")
			wait 1		
		Else
		Call FNC_captureScreenShotComponent(false,"selectieresultaat  should be displayed","Failed to display selectieresultaat  ==> check test data")
			Exit Function
		End If		
		If Browser("cbn Browser").Page("cbn Page").WebElement("Aandeelorder").Exist Then
			If Data("KoopVerkoop") <> "" Then
				Browser("cbn Browser").Page("cbn Page").WebRadioGroup("KoopVerkoop").Select Data("KoopVerkoop")
			End If
			If Data("Stuks") <> "" Then
				Browser("cbn Browser").Page("cbn Page").WebEdit("AantalAandelen").Set Data("Stuks")
			End If
			If  Data("bestens") <> "" Then
				Browser("cbn Browser").Page("cbn Page").WebRadioGroup("indicationLimit").Select Data("bestens")
			End If
			If Data("limitRate") <> "" Then
				Browser("cbn Browser").Page("cbn Page").WebEdit("limitRate").Set Data("limitRate")
			End If
			If Data("limitDecimals") <> "" Then
				Browser("cbn Browser").Page("cbn Page").WebEdit("limitDecimals").Set Data("limitDecimals")
			End If
			
			If Data("Looptijd") <> "" Then
				Browser("cbn Browser").Page("cbn Page").WebRadioGroup("looptijd").Select Data("Looptijd")
				If  Data("periodDay") <> "" Then
					Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_periodDay").Set Data("periodDay")
					Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_periodMonth").Set Data("periodMonth")
					Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_periodYear").Set Data("periodYear")
				End If
				wait 1
			End If
		End If
	End If
             
	'further nagivation based on the test data provided
	Select Case Data("NavigateTo")
		Case "Ok & Naar Verzenden"
			Browser("cbn Browser").Page("cbn Page").Image("Ok & Naar Verzenden").Click
			wait 0,500
			If Window("Mozilla Firefox").Dialog("Authentication Required").Exist Then
		       	While Window("Mozilla Firefox").Dialog("Authentication Required").Exist	       		
				  	Dialog("Authentication Required").Page("Authentication Required").WebEdit("UserName").Set Trim(Environment("ClassicIB_UserName"))
					Dialog("Authentication Required").Page("Authentication Required").WebEdit("Password").SetSecure Trim(Environment("ClassicIB_Password"))
					Dialog("Authentication Required").Page("Authentication Required").WebButton("OK").Click
		       	Wend
	        End If 
		   	If Browser("cbn Browser").Page("cbn Page").WebElement("Takenlijst").Exist Then
		   		Call FNC_captureScreenShotComponent(false,"The " & Data("FundName") & " Order should be placed successfully", "The User is not able to placed the " & Data("FundName") & " order successfully")
				Exit Function
			Else
				Call FNC_captureScreenShotComponent(true,"The " & Data("FundName") & " Order should be placed successfully", "The User is able to placed the " & Data("FundName") & " order successfully")								
			End If		
	End Select
End Function

'Function to validate Error message while placing Aandelenorder
Function FNC_AandelenOrder_ErrorMessage()
	Dim obj,AmountLimit,arrAmountLimit,arrLimit,limitRate,limitDecimals
	Wait 2
	Browser("cbn Browser").Page("cbn Page").Link("Aandelenorder").Click
	If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Aandelenorder").Exist Then
		If Data("FundName") <> "" Then
			Browser("cbn Browser").Page("cbn Page").WebEdit("Fund Name").Set Data("FundName")
		ElseIf Data("ISINCode") <> "" and Data("FundName") = "" Then
			Browser("cbn Browser").Page("cbn Page").WebEdit("ISIN Code").Set Data("ISINCode")		
		End If
		If InStr(1, UCase(Trim(Browser("cbn Browser").Page("cbn Page").WebList("Land").GetROProperty("default value"))),UCase(Trim(Data("Land")))) = 0 Then
			Browser("cbn Browser").Page("cbn Page").WebList("Land").Select Data("Land")
		End If
		Browser("cbn Browser").Page("cbn Page").Image("zoek").Click
		wait 2
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Aandelenorder").Exist Then
		If Browser("cbn Browser").Page("cbn Page").WebTable("selectieresultaat").Exist(2) Then
			Set obj = Browser("cbn Browser").Page("cbn Page").WebTable("selectieresultaat")
		    Call FNC_WebTable_Event(obj,1,"naam",Data("FundName"),"Link",1,"","")
			Call FNC_captureScreenShotComponent(true,"selectieresultaat  should be displayed","Displayed selectieresultaat ")   
			wait 1		
		Else
			Call FNC_captureScreenShotComponent(false,"selectieresultaat  should be displayed","Failed to display selectieresultaat ")   
			Exit Function
		End If		
		If Browser("cbn Browser").Page("cbn Page").WebElement("Aandeelorder").Exist Then
			If Data("KoopVerkoop") <> "" Then
				Browser("cbn Browser").Page("cbn Page").WebRadioGroup("KoopVerkoop").Select Data("KoopVerkoop")
			End If
			If Data("Stuks") <> "" Then
				Browser("cbn Browser").Page("cbn Page").WebEdit("AantalAandelen").Set Data("Stuks")
			End If
			If  Data("bestens") <> "" Then
				Browser("cbn Browser").Page("cbn Page").WebRadioGroup("indicationLimit").Select Data("bestens")
			End If
			If Data("limitRate") <> "" Then
				Browser("cbn Browser").Page("cbn Page").WebEdit("limitRate").Set Data("limitRate")
			End If
			If Data("limitDecimals") <> "" Then
				Browser("cbn Browser").Page("cbn Page").WebEdit("limitDecimals").Set Data("limitDecimals")
			End If
			If Data("Looptijd") <> "" Then
				Browser("cbn Browser").Page("cbn Page").WebRadioGroup("looptijd").Select Data("Looptijd")
				If  Data("periodDay") <> "" Then
					Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_periodDay").Set Data("periodDay")
					Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_periodMonth").Set Data("periodMonth")
					Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_periodYear").Set Data("periodYear")
				End If
				wait 1
			End If
		End If
	End If
             
	'further nagivation based on the test data provided
	Select Case Data("NavigateTo")
		Case "Ok & Naar Verzenden"
			Browser("cbn Browser").Page("cbn Page").Image("Ok & Naar Verzenden").Click
			wait 2
			If Window("Mozilla Firefox").Dialog("Authentication Required").Exist Then
		       	While Window("Mozilla Firefox").Dialog("Authentication Required").Exist	       		
				  	Dialog("Authentication Required").Page("Authentication Required").WebEdit("UserName").Set Trim(Environment("ClassicIB_UserName"))
					Dialog("Authentication Required").Page("Authentication Required").WebEdit("Password").SetSecure Trim(Environment("ClassicIB_Password"))
					Dialog("Authentication Required").Page("Authentication Required").WebButton("OK").Click
		       	Wend
	        End If 
		   	If Browser("cbn Browser").Page("cbn Page").Image("Error Message").Exist Then
				Call FNC_captureScreenShotComponent(true,"The " & Data("FundName") & " Order should be placed successfully", "The User is able to placed the " & Data("FundName") & " order successfully")				
			Else
				Call FNC_captureScreenShotComponent(false,"The " & Data("FundName") & " Order should be placed successfully", "The User is not able to placed the " & Data("FundName") & " order successfully")
				Exit Function
			End If
		Case "Negeer Waarschuwingen"
			Browser("cbn Browser").Page("cbn Page").Image("Ok & Naar Verzenden").Click
			wait 1
			Browser("cbn Browser").Page("cbn Page").Image("Negeer Waarschuwingen").WaitProperty "visible", True, 150000
			Browser("cbn Browser").Page("cbn Page").Image("Negeer Waarschuwingen").Click
			wait 5
			If Window("Mozilla Firefox").Dialog("Authentication Required").Exist Then
		       	While Window("Mozilla Firefox").Dialog("Authentication Required").Exist	       		
				  	Dialog("Authentication Required").Page("Authentication Required").WebEdit("UserName").Set Trim(Environment("ClassicIB_UserName"))
					Dialog("Authentication Required").Page("Authentication Required").WebEdit("Password").SetSecure Trim(Environment("ClassicIB_Password"))
					Dialog("Authentication Required").Page("Authentication Required").WebButton("OK").Click
		       	Wend
	        End If 						    
			If Browser("cbn Browser").Page("cbn Page").WebElement("Takenlijst").Exist Then
				Call FNC_captureScreenShotComponent(true,"The " & Data("FundName") & " Order should be placed successfully", "The User is able to placed the " & Data("FundName") & " order successfully" )				
			Else
				Call FNC_captureScreenShotComponent(false,"The " & Data("FundName") & " Order should be placed successfully", "The User is NOT able to placed the " & Data("FundName") & " order successfully" )					
			End If
	End Select
End Function

'Function to validate the error message
Function FNC_ValidateErrorMessage()
	Dim errActual,errDescription
	If Browser("cbn Browser").Page("cbn Page").Image("Error Message").Exist Then
		errActual = Browser("cbn Browser").Page("cbn Page").Image("Error Message").GetROProperty("alt")
		If Trim(UCase(errActual)) = Trim(UCase(Data("ErrorMessageCode"))) Then
		     Call FNC_captureScreenShotComponent(true,"Error code should be verified","Error code is verified")
		     Reporter.ReportEvent micPass,"Error Validation",errActual & " has occured which is as expected"
			 Call FNC_captureScreenShotComponent(true,Trim(UCase(Data("ErrorMessageCode"))), errActual) 
		Else
			Call FNC_captureScreenShotComponent(false,"Error code should be verified","Error code is not verified")
			Reporter.ReportEvent micFail,"Error Validation",errActual & " has occured which is not as expected"
			Call FNC_captureScreenShotComponent(false, Trim(UCase(Data("ErrorMessageCode"))), errActual) 
		End If
	End If	
End Function

'Function to negative flow in Optiesbinnenland
Function FNC_Optiesbinnenland_ValidateFields()
Dim obj,AmountLimit,arrAmountLimit,arrLimit,limitRate,limitDecimals,val_LatenOrderboek, val_Slotkoers
	If Data("ClickOnTFrom") = "statusOrders" Then
		Browser("cbn Browser").Page("cbn Page").Link("opties binnenland").Click
		If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Opties binnenland").Exist Then
			If UCase(Trim(Data("Optieklasse"))) <> "" Then
				If InStr(1, UCase(Trim(Browser("cbn Browser").Page("cbn Page").WebList("Opties_optieklasse").GetROProperty("default value"))),UCase(Trim(Data("Optieklasse")))) = 0 Then
					Browser("cbn Browser").Page("cbn Page").WebList("Opties_optieklasse").Select Data("Optieklasse")						
				End If
				If Data("CallPut") <> "" Then
					Browser("cbn Browser").Page("cbn Page").WebRadioGroup("Opties_CallPut").Select Data("CallPut")
				End If
				If Data("Expiratiedatum") <> "" Then
					If InStr(1, UCase(Trim(Browser("cbn Browser").Page("cbn Page").WebList("Opties_expiratiedatum").GetROProperty("default value"))),UCase(Trim(Data("Expiratiedatum")))) = 0 Then
						Browser("cbn Browser").Page("cbn Page").WebList("Opties_expiratiedatum").Select Data("Expiratiedatum")
					End If
				End If
				If Data("minPrice") <> "" Then
					Browser("cbn Browser").Page("cbn Page").WebEdit("Opties_minPrice").Set Data("minPrice")
				End If
				If Data("minPriceDec") <> "" Then
					Browser("cbn Browser").Page("cbn Page").WebEdit("Opties_minPriceDec").Set Data("minPriceDec")
				End If
				If Data("maxPrice") <> "" Then
					Browser("cbn Browser").Page("cbn Page").WebEdit("Opties_maxPrice").Set Data("maxPrice")
				End If
				If Data("maxPriceDec") <> "" Then
					Browser("cbn Browser").Page("cbn Page").WebEdit("Opties_maxPriceDec").Set Data("maxPriceDec")
				End If
				wait 1,500
				Browser("cbn Browser").Page("cbn Page").Image("zoek").Click
				wait 1,500
				Set obj = Browser("cbn Browser").Page("cbn Page").WebTable("Opties_selectieresultaat")
				Call FNC_WebTable_Event(obj,2,"naam",Data("FundName"),"Link",1,"","")	
			End If
		End If	
	End If	
			
			If Data("OpenClose")<> "" Then
			     Browser("cbn Browser").Page("cbn Page").WebRadioGroup("Opties_openclose").Select Data("OpenClose")	
			End If
			If Data("KoopVerkoop") <> "" Then
				 Browser("cbn Browser").Page("cbn Page").WebRadioGroup("Opties_koopverkoop").Select Data("KoopVerkoop")
			End If					
			If Data("Stuks") <> "" Then
				Browser("cbn Browser").Page("cbn Page").WebEdit("Opties_AantalContracten").Set Data("Stuks")
			End If
			If Data("limitRate") <> "" Then
				Browser("cbn Browser").Page("cbn Page").WebEdit("limitRate").Set Trim(Data("limitRate"))
				Browser("cbn Browser").Page("cbn Page").WebEdit("Opties_limitRateDecimals").Set Trim(Data("limitDecimals"))
			Else
				val_LatenOrderboek = Browser("cbn Browser").Page("cbn Page").WebTable("actuele gegevens").GetCellData(4,2)
				val_Slotkoers = Browser("cbn Browser").Page("cbn Page").WebTable("actuele gegevens").GetCellData(2,2)
				If val_LatenOrderboek <> "-" Then
					AmountLimit = val_LatenOrderboek
				ElseIf val_Slotkoers <> "-" Then
					AmountLimit = val_Slotkoers
				End If
				arrAmountLimit = Split(AmountLimit)
				arrLimit = Split(arrAmountLimit(0),",")
				limitRate = arrLimit(0)
				limitDecimals = arrLimit(1)
				Browser("cbn Browser").Page("cbn Page").WebEdit("limitRate").Set limitRate
				Browser("cbn Browser").Page("cbn Page").WebEdit("Opties_limitRateDecimals").Set limitDecimals
			End If
			If Data("Looptijd")<> "" Then
				If Data("Looptijd") = "DAY_ORDER" Then
					Browser("cbn Browser").Page("cbn Page").WebRadioGroup("Opties_looptijd").Select Data("Looptijd")
				Else 
					Browser("cbn Browser").Page("cbn Page").WebRadioGroup("Opties_looptijd").Select Data("Looptijd")
					arrDaydoorlopend = Split(Data("doorlopend"),"-")	
					periodDay = arrDaydoorlopend(0)
					periodMonth	= arrDaydoorlopend(1)
					periodYear =  arrDaydoorlopend(2)			
					Browser("cbn Browser").Page("cbn Page").WebEdit("periodDay").Set periodDay
					Browser("cbn Browser").Page("cbn Page").WebEdit("periodMonth").Set periodMonth
					Browser("cbn Browser").Page("cbn Page").WebEdit("periodYear").Set periodYear
				End If
			End If			
			'further nagivation based on the test data provided
			Select Case LCase(Data("NavigateTo"))
				Case "ok & naar verzenden"
					Browser("cbn Browser").Page("cbn Page").Image("Ok & Naar Verzenden").Click
					wait 1
					If Dialog("Windows Security").Exist Then
				    	While Dialog("Windows Security").Exist
					    	Dialog("Windows Security").WinEdit("UserName").Set Environment("ClassicIB_UserName")
							Dialog("Windows Security").WinEdit("Password").SetSecure Environment("ClassicIB_Password")
							Dialog("Windows Security").WinButton("OK").Click
							wait 2
				       	Wend
					End If
					If Window("Google Chrome").InsightObject("InsightObject").Exist Then
			  		    Set objShell = CreateObject("WScript.Shell")
					    While Window("Google Chrome").InsightObject("InsightObject").Exist		        
						   objShell.SendKeys "etaccess"
						   objShell.SendKeys "{TAB}"
						   objShell.SendKeys "access4u"
						   objShell.SendKeys "{TAB}"
						   objShell.SendKeys "{ENTER}"			   
					    Wend
					    Set objShell = Nothing
				     End If
				     If Window("Mozilla Firefox").Dialog("Authentication Required").Exist Then
				       	While Window("Mozilla Firefox").Dialog("Authentication Required").Exist	       		
						  	Dialog("Authentication Required").Page("Authentication Required").WebEdit("UserName").Set Trim(Environment("ClassicIB_UserName"))
							Dialog("Authentication Required").Page("Authentication Required").WebEdit("Password").SetSecure Trim(Environment("ClassicIB_Password"))
							Dialog("Authentication Required").Page("Authentication Required").WebButton("OK").Click
				       	Wend
			         End If 
				    If Browser("cbn Browser").Page("cbn Page").WebElement("Takenlijst").Exist Then
						Reporter.ReportEvent micPass , "Order should be placed successfully","The User is able to placed the " & Data("FundName") & " order successfully"				    	
				    Else
				    	Reporter.ReportEvent micFail , "Order should be placed successfully", "The User is NOT able to placed the " & Data("FundName") & " order successfully"				    	
				    End If			   	
				Case "negeer waarschuwingen"
					Browser("cbn Browser").Page("cbn Page").Image("Ok & Naar Verzenden").Click
					wait 1
					Browser("cbn Browser").Page("cbn Page").Image("Negeer Waarschuwingen").WaitProperty "visible", True, 150000
					Browser("cbn Browser").Page("cbn Page").Image("Negeer Waarschuwingen").Click
					wait 2
					If Dialog("Windows Security").Exist Then
				    	While Dialog("Windows Security").Exist
					    	Dialog("Windows Security").WinEdit("UserName").Set Environment("ClassicIB_UserName")
							Dialog("Windows Security").WinEdit("Password").SetSecure Environment("ClassicIB_Password")
							Dialog("Windows Security").WinButton("OK").Click
							wait 2
				       	Wend
				    End If
				    If Window("Google Chrome").InsightObject("InsightObject").Exist Then
			  		    Set objShell = CreateObject("WScript.Shell")
					    While Window("Google Chrome").InsightObject("InsightObject").Exist		        
						   objShell.SendKeys "etaccess"
						   objShell.SendKeys "{TAB}"
						   objShell.SendKeys "access4u"
						   objShell.SendKeys "{TAB}"
						   objShell.SendKeys "{ENTER}"			   
					    Wend
					    Set objShell = Nothing
				     End If
					If Window("Mozilla Firefox").Dialog("Authentication Required").Exist Then
				       	While Window("Mozilla Firefox").Dialog("Authentication Required").Exist	       		
						  	Dialog("Authentication Required").Page("Authentication Required").WebEdit("UserName").Set Trim(Environment("ClassicIB_UserName"))
							Dialog("Authentication Required").Page("Authentication Required").WebEdit("Password").SetSecure Trim(Environment("ClassicIB_Password"))
							Dialog("Authentication Required").Page("Authentication Required").WebButton("OK").Click
				       	Wend
			        End If				     
					If Browser("cbn Browser").Page("cbn Page").WebElement("Takenlijst").Exist Then
						Reporter.ReportEvent micPass ,"The " & Data("FundName") & " Order should be placed successfully", "The User is able to placed the " & Data("FundName") & " order successfully"						
					Else
						Reporter.ReportEvent micPass ,"The " & Data("FundName") & " Order should be placed successfully", "The User is NOT able to placed the " & Data("FundName") & " order successfully"						
					End If
			End Select
			wait 2		
End Function

'Function to place a stock order for opties buitenland
Function FNC_optiesbuitenland_PlaceAnOrder()
Dim obj,AmountLimit,arrAmountLimit,arrLimit,limitRate,limitDecimals,val_LatenOrderboek, val_Slotkoers
Browser("cbn Browser").Page("cbn Page").Link("opties buitenland").Click
If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Opties buitenland").Exist Then
	If Data("CallPut") <> "" Then
		Browser("cbn Browser").Page("cbn Page").WebRadioGroup("Opties_CallPut").Select Data("CallPut")
	End If
	If Data("fundLongName") <> "" Then
		Browser("cbn Browser").Page("cbn Page").WebEdit("fundLongName").Set Data("fundLongName")
	End If
	Browser("cbn Browser").Page("cbn Page").Image("OptiesBuitenland_zoek").Click
	If Data("Optieklasse") <> "" Then
		Browser("cbn Browser").Page("cbn Page").WebList("Opties_optieklasse").Select Data("Optieklasse")
	End If
	If Data("CallPut") <> "" Then
		Browser("cbn Browser").Page("cbn Page").WebRadioGroup("Opties_CallPut").Select Data("CallPut")
	End If	
	Browser("cbn Browser").Page("cbn Page").Image("OptiesBuitenland_downzoek").Click
	Set obj = Browser("cbn Browser").Page("cbn Page").WebTable("Opties_selectieresultaat")
	Call FNC_WebTable_Event(obj,2,"naam",Data("FundName"),"Link",1,"","")	
	Browser("cbn Browser").Page("cbn Page").WebRadioGroup("Opties_openclose").Select Data("OpenClose")
	Browser("cbn Browser").Page("cbn Page").WebRadioGroup("Opties_koopverkoop").Select Data("KoopVerkoop")
	Browser("cbn Browser").Page("cbn Page").WebEdit("Opties_AantalContracten").Set Data("Stuks")
	val_LatenOrderboek = Browser("cbn Browser").Page("cbn Page").WebTable("actuele gegevens").GetCellData(4,2)
	val_Slotkoers = Browser("cbn Browser").Page("cbn Page").WebTable("actuele gegevens").GetCellData(2,2)
	If val_Slotkoers <> "-" Then
		AmountLimit = val_Slotkoers
	ElseIf val_LatenOrderboek <> "-" Then
		AmountLimit = val_LatenOrderboek
	End If
	arrAmountLimit = Split(AmountLimit)
	arrLimit = Split(arrAmountLimit(0),",")
	limitRate = arrLimit(0)
	limitDecimals = arrLimit(1)
	If Data("limitRate")<>"" Then
		Browser("cbn Browser").Page("cbn Page").WebEdit("limitRate").Set Data("limitRate")
	Else
		Browser("cbn Browser").Page("cbn Page").WebEdit("limitRate").Set limitRate
	End If
	If Data("limitDecimals")<>"" Then
		Browser("cbn Browser").Page("cbn Page").WebEdit("Opties_limitRateDecimals").Set Data("limitDecimals")
	Else
		Browser("cbn Browser").Page("cbn Page").WebEdit("Opties_limitRateDecimals").Set limitDecimals
	End If	
	Browser("cbn Browser").Page("cbn Page").WebRadioGroup("Opties_looptijd").Select Data("Looptijd")
	ActualValue=Browser("cbn Browser").Page("cbn Page").WebEdit("Opties_limitRateDecimals").GetROProperty("value")
 	MaxLengh=Browser("cbn Browser").Page("cbn Page").WebEdit("Opties_limitRateDecimals").GetROProperty("max length")
    strStep_Desc="Limit Decimal field Validation"
    	If MaxLengh=2 Then
       		Call FNC_captureScreenShotComponent(true,"Limit Decimal field Should accept only 2 digits","Limit Decimal field is accepting only 2 digits")
       		Reporter.ReportEvent micPass ,"Limit Decimal field Should accept only 2 digits", limitDecimals & "==>" & ActualValue			
        Else
        	Call FNC_captureScreenShotComponent(false,"Limit Decimal field Should accept only 2 digits","Limit Decimal field is accepting more than 2 digits")
			Reporter.ReportEvent micFail ,"Limit Decimal field Should accept only 2 digits", limitDecimals & "==>" & ActualValue
        End If 
	Select Case Data("NavigateTo")
		Case "Ok & Naar Verzenden"
		 	Browser("cbn Browser").Page("cbn Page").Image("Ok & Naar Verzenden").Click
		Case "Negeer Waarschuwingen"
			Browser("cbn Browser").Page("cbn Page").Image("Ok & Naar Verzenden").Click
			wait 1
			Browser("cbn Browser").Page("cbn Page").Image("Negeer Waarschuwingen").WaitProperty "visible", True, 150000
			Browser("cbn Browser").Page("cbn Page").Image("Negeer Waarschuwingen").Click
			wait 1		
	End Select
	Browser("cbn Browser").Page("cbn Page").WebElement("Takenlijst").WaitProperty "visible",True,10000
	If Browser("cbn Browser").Page("cbn Page").WebElement("Takenlijst").Exist Then
		Call FNC_captureScreenShotComponent(true,"Order should be placed successfully", "The User is able to place the order successfully")
		Reporter.ReportEvent micPass ,"The " & Data("FundName") & " Order should be placed successfully", "The User is able to placed the " & Data("FundName") & " order successfully"		
	Else
		Call FNC_captureScreenShotComponent(false,"Order should be placed successfully", "The User is not able to place the order successfully")
		Reporter.ReportEvent micFail ,"The " & Data("FundName") & " Order should be placed successfully ", "The User is not able to placed the " & Data("FundName") & " order successfully"		
	End If
End If
End Function

'Function to validate Fields in Resultaten
Function FNC_Resultaten_ValidateFields()
    Dim Actcurrentyear,Expecteryear
	Browser("cbn Browser").Page("cbn Page").Link("resultaat").Click
	If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Resultaten").Exist Then
	   Select Case Data("ResultChoice")
	   	 Case "Current Year"
           Actcurrentyear=Cint(Right(Browser("cbn Browser").Page("cbn Page").WebElement("Resultaatoverzicht Year").GetROProperty("innertext"),4))
           Expecteryear=Cint(Right(Date,4))
	       If Trim(Actcurrentyear)=Trim(expecteryear) Then
	       	 Reporter.ReportEvent micPass , "Resultaten Year Should display current year" , "Actcurrentyear :" & Actcurrentyear	& " Expecteryear : " & 	Expecteryear	 
	       Else
	       	 Reporter.ReportEvent micFail , "Resultaten Year Should display current year" , "Actcurrentyear :" & Actcurrentyear	& " Expecteryear : " & 	Expecteryear
	         Exit Function
	       End If
         Case "Historical Cost"
           Browser("cbn Browser").Page("cbn Page").WebRadioGroup("ResultChoice").Select "historical cost"
           Browser("cbn Browser").Page("cbn Page").Image("verversen").Click
           If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Resultaten").Exist Then
           	  Reporter.ReportEvent micPass , "Historical Cost Radio button should work as expect." , "Historical Cost Radio button is working as expexted"
			  Call FNC_captureScreenShotComponent(true,"Historical Cost Radio button should work as expect.", "Historical Cost Radio button is working as expexted")			  
           Else
			  Call FNC_captureScreenShotComponent(false, "Historical Cost Radio button should work as expect." , "Historical Cost Radio button is not working as expexted")				  
		  End If
	   End Select	   
	End If
End Function

'Function to Navigate To Portfolio
Function FNC_NavigateToportfolio()
	Browser("cbn Browser").Page("cbn Page").Link("portefeuille").Click
	Call FNC_ValidateColumnsOnMouseover()
End Function

'function to validate the column mouse over title
Function FNC_ValidateColumnsOnMouseover()
   Dim arrColNames,ColNames
   
   If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Portefeuille").Exist Then
   		Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Portefeuille").highlight
   		Set Obj=Browser("cbn Browser").Page("cbn Page").WebElement("WebTable_Portefeuille")
   ElseIf Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Resultaten").Exist Then
   		Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Resultaten").highlight
   		Set Obj=Browser("cbn Browser").Page("cbn Page").WebElement("WebTable")
   End If
   
   Obj.Mouseover
   MouseOverData=Obj.GetROProperty("outertext")    
   ColNames = Data("TableColumnNames")
   arrColNames = Split(ColNames, ";")
   DataMatch = False
	For iCol = 0 To UBound(arrColNames)
		If InStr(1,MouseOverData,arrColNames(iCol),1) > 0 Then			
			DataMatch = True
		Else
			DataMatch = False
			Exit For
		End If
	Next
	strStep_Desc="Verify Columns on Mouseover message"
	If DataMatch = True Then
		Call FNC_captureScreenShotComponent(true,"Columns should present on Mouseover message","Columns are present on Mouseover message")
		Reporter.ReportEvent micPass ,"Columns should present on Mouseover message" , ColNames & "==> are present"
	Else
		Call FNC_captureScreenShotComponent(false,"Columns should present on Mouseover message","Columns are not present on Mouseover message")			
		Reporter.ReportEvent micFail ,"Columns should present on Mouseover message" , ColNames & "==> are NOT present"
	End If 
End Function

' Function to select the stock order
Function FNC_StockOrder_ValidateFields()
		Dim Selectieresultaat,InstrumentMet
		wait 1        
        LinkToClick=Data("FundType")
		If Data("FundType") <>"" Then
			Browser("cbn Browser").Page("cbn Page").Link(""&LinkToClick&"").Click
		End If
		ElementToDisplay = Data("ElementName")
		If Browser("cbn Browser").Page("cbn Page").WebElement(""&ElementToDisplay&"").Exist Then
			If Data("FundName") <> "" Then
			    Select Case LinkToClick
			    	Case "aandelenorder"
			    	    Browser("cbn Browser").Page("cbn Page").WebEdit("Fund Name").Set Data("FundName")			    
	                	Browser("cbn Browser").Page("cbn Page").Image("zoek").Click
	                Case "Obligatieorder"
			    	    Browser("cbn Browser").Page("cbn Page").WebEdit("Obligatieorder_FundName").Set Data("FundName")
			    		Browser("cbn Browser").Page("cbn Page").Image("Obligatieorder_zoek").Click
			    End Select					
			Else				
			End If
		   Call FNC_captureScreenShotComponent(true,"Product should be displayed","The User is able to see the Product")		   
		Else 
			Call FNC_captureScreenShotComponent(false,"Product should be displayed","The User is not able to see the Product")			
		End if
		
		If Data("ISINCode") <> "" Then
			Set Selectieresultaat = Browser("cbn Browser").Page("cbn Page").WebTable("selectieresultaat")
			If Data("FundType")= "aandelenorder" Then
				Call FNC_WebTable_Event(Selectieresultaat,1,"naam",Data("FundName"),"Image",5,"","")
			Else 
				Call FNC_WebTable_Event(Selectieresultaat,1,"naam",Data("FundName"),"Image",6,"","")
			End If
			wait 1
			rowValues = Data("TableColumnValues")
			columnNames = Data("TableColumnNames")
			objClass = Data("TableObjectName")
			objCol = Data("TableObjectColumn")
			strStep_Desc = "Stock Order Validation"		
			Select Case LinkToClick
			    	Case "aandelenorder"
			    	    Set InstrumentMet = Browser("cbn Browser").Page("cbn Page").WebTable("Instrument met_Aandeelorder")
			    	    If FNC_WebTable_Event(InstrumentMet,1,columnNames,rowValues,objClass,objCol,"","") > 1 Then
							Call FNC_captureScreenShotComponent(true,"The placed order should be displayed successfully","The placed order is displayed in row")							
						Else					
							Call FNC_captureScreenShotComponent(false,"The placed order should be displayed successfully","The placed order is not displayed in row")							
						End If
			    		Call FNC_WebTable_Event(InstrumentMet,1,"naam",Data("FundName"),"Link",1,"","")
			    	Case "Obligatieorder"
			    	    Set InstrumentMet = Browser("cbn Browser").Page("cbn Page").WebTable("Instrument met_Obligatieorder")
			    	    If FNC_WebTable_Event(InstrumentMet,1,columnNames,rowValues,objClass,objCol,"","") > 1 Then
							Call FNC_captureScreenShotComponent(true,"The placed order should be displayed successfully","The placed order is displayed in row")							
						Else	
							Call FNC_captureScreenShotComponent(false,"The placed order should be displayed successfully","The placed order is not displayed in row")
						End If
							Call FNC_WebTable_Event(InstrumentMet,1,"naam",Data("FundName"),"Link",1,"","")
			    End Select			
			wait 1
			Element=Data("Element")
			If Browser("cbn Browser").Page("cbn Page").WebElement(""&Element&"").Exist Then
				Browser("cbn Browser").Page("cbn Page").Link("ISIN Hyperlink").Click
				Call FNC_captureScreenShotComponent(true,"The ISIN Hyperlink should be displayed successfully","The ISIN Hyperlink is displayed successfully")				
			Else 
				Call FNC_captureScreenShotComponent(false,"The ISIN Hyperlink should be displayed successfully","The ISIN Hyperlink is not displayed successfully") 				
			End If
			Element_Keuze=Data("Element_Keuze")
			If Browser("cbn Browser").Page("cbn Page").WebElement(""&Element_Keuze&"").Exist Then
				Call FNC_captureScreenShotComponent(true,"The Element Page should be displayed successfully","The Element Page is displayed successfully") 				
			Else 
				Call FNC_captureScreenShotComponent(false,"The Element Page should be displayed successfully","The Element Page is not displayed successfully")				
			End If				
		End If
End Function

Function FNC_Click_ISIN ()
	Set obj = Browser("cbn Browser").Page("cbn Page").WebTable("selectieresultaat")
	Call FNC_WebTable_Event(obj,1,"naam",Data("FundName"),"Link",3,"","")
	Element_Keuze=Data("Element_Keuze")
	If Browser("cbn Browser").Page("cbn Page").WebElement(""&Element_Keuze&"").Exist Then
		Call FNC_captureScreenShotComponent(true,"Element Page should be displayed","Element Page is displaed")
	Else 
		Call FNC_captureScreenShotComponent(false,"Element Page should be displayed","Element Page is not displaed")
	End If
End Function

Function FNC_Verify_BNB()
	rowValues = Data("TableColumnValues")
	columnNames = Data("TableColumnNames")
	objClass = Data("TableObjectName")
	objCol = Data("TableObjectColumn")
	strStep_Desc = "B/NB validation"
	Set obj = Browser("cbn Browser").Page("cbn Page").WebTable("Instrument met_Aandeelorder")
	If FNC_WebTable_Event(obj,1,"B/NB",Data("BNB"),"","","","") <> "" Then
		Call FNC_captureScreenShotComponent(true,"B/NB field should be displaed","The User is able to see the B/NB field")		
	Else
		Call FNC_captureScreenShotComponent(false,"B/NB field should be displaed","The User is not able to see the B/NB field")		
	End If	
End Function

'Function to place a order for Periodiek Beleggen
Function FNC_PeriodiekBeleggen_PlaceAnOrder()
	Dim obj
	Browser("cbn Browser").Page("cbn Page").Link("periodiek beleggen").Click
	If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Periodieke").Exist Then
	   If Data("FundName")<>"" Then
	   	  Browser("cbn Browser").Page("cbn Page").WebEdit("Fund Name").Set Data("FundName")
	      Browser("cbn Browser").Page("cbn Page").Image("zoek").Click
	   End If
	   Set obj = Browser("cbn Browser").Page("cbn Page").WebTable("Uw keuze")
	   Call FNC_WebTable_Event(obj,1,"Naam",Data("FundName"),"Link",1,"","")
	   If Browser("cbn Browser").Page("cbn Page").WebElement("Periodiek beleggen").Exist Then
	      If Data("BedragAmount")<>"" Then
	      	Browser("cbn Browser").Page("cbn Page").WebEdit("Periodiek_amount").Set Data("BedragAmount")
	      End If
	      If Data("Looptijd")<>""Then
			Select Case Data("Looptijd")
				Case"doorlopend"
				    Browser("cbn Browser").Page("cbn Page").WebRadioGroup("Periodiek_looptijd").Select Data("Looptijd")
			End Select
		  End If
		  Select Case Data("NavigateTo")
		  	Case "Ok & Naar Verzenden"
		  	  Browser("cbn Browser").Page("cbn Page").Image("Ok & Naar Verzenden").Click
		  	  If Window("Mozilla Firefox").Dialog("Authentication Required").Exist Then
		       	While Window("Mozilla Firefox").Dialog("Authentication Required").Exist	       		
				  	Dialog("Authentication Required").Page("Authentication Required").WebEdit("UserName").Set Trim(Environment("ClassicIB_UserName"))
					Dialog("Authentication Required").Page("Authentication Required").WebEdit("Password").SetSecure Trim(Environment("ClassicIB_Password"))
					Dialog("Authentication Required").Page("Authentication Required").WebButton("OK").Click
		       	Wend
		       End If
			   If Dialog("Windows Security").Exist Then
			       While Dialog("Windows Security").Exist
			       	Dialog("Windows Security").WinEdit("UserName").Set Environment("ClassicIB_UserName")
					Dialog("Windows Security").WinEdit("Password").SetSecure Environment("ClassicIB_Password")
					Dialog("Windows Security").WinButton("OK").Click
					wait 0,500
		       Wend
             End If
		  End Select
		   Browser("cbn Browser").Page("cbn Page").WebElement("Takenlijst").WaitProperty "visible",True,15000								    
			If Browser("cbn Browser").Page("cbn Page").WebElement("Takenlijst").Exist Then	
				Call FNC_captureScreenShotComponent(true,"Place Order" , " Order Placed Succesfully.")				
			Else
				Call FNC_captureScreenShotComponent(false,"Place Order" , " Order is NOT Placed Succesfully.")			   
			End If
			Wait 1
	   End If
	End If
End Function

'Function to validate status of periodieke beleggingen order
Function FNC_Validate_PeriodiekeBeleggenOrder()
	Browser("cbn Browser").Page("cbn Page").Link("overzichten_periodiek beleggen").Click
    Name=Data("TableName")
    Set obj = Browser("cbn Browser").Page("cbn Page").WebTable("overzicht periodieke belegging")	
	rowValues = Data("TableColumnValues")
	columnNames = Data("TableColumnNames")
	objClass = Data("TableObjectName")
	objCol = Data("TableObjectColumn")
	strStep_Desc = "Periodieke Beleggingen Order Validation"
	If FNC_WebTable_Event(obj,1,columnNames,rowValues,objClass,objCol,"","") <> "" Then
		Reporter.ReportEvent micPass , strStep_Desc & " The placed order should be displayed successfully", "The placed order is displayed in row : " & FNC_WebTable_Event(obj,1,columnNames,rowValues,objClass,objCol,"","") &" and "& " row values are: " & rowValues		
	Else
		Reporter.ReportEvent micFail ,"The placed order should be displayed successfully",  "The placed order is not displayed in the Oder Status screen"		
	End If
End Function 

'Function to Edit PeriodiekBeleggen Order
Function FNC_Edit_PeriodiekBeleggenOrder()
	Dim obj
	Browser("cbn Browser").Page("cbn Page").Link("overzichten_periodiek beleggen").Click
	Wait 0,500
	If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Overzicht periodiek").Exist Then
		Set obj = Browser("cbn Browser").Page("cbn Page").WebTable("overzicht periodieke belegging")
		rowValues = Data("TableColumnValues")
		columnNames = Data("TableColumnNames")
		Call FNC_WebTable_Event (obj,1,columnNames,rowValues,"Image","6","","")
		Wait 0,500
		If Browser("cbn Browser").Page("cbn Page").WebElement("Periodiek beleggen").Exist Then
		  If Data("BedragAmount")<>"" Then
	      	Browser("cbn Browser").Page("cbn Page").WebEdit("Periodiek_amount").Set Data("BedragAmount")
	      End If
	      If Data("Looptijd")<>""Then
			Select Case Data("Looptijd")
				Case"doorlopend"
				    Browser("cbn Browser").Page("cbn Page").WebRadioGroup("Periodiek_looptijd").Select Data("Looptijd")
			End Select
		  End If
		  Select Case Data("NavigateTo")
		  	Case "Ok & Naar Verzenden"
		  	  Browser("cbn Browser").Page("cbn Page").Image("Ok & Naar Verzenden").Click
		  End Select
		End If
        Browser("cbn Browser").Page("cbn Page").WebElement("Takenlijst").WaitProperty "visible",True,15000								    
		If Browser("cbn Browser").Page("cbn Page").WebElement("Takenlijst").Exist Then
			Call FNC_captureScreenShotComponent(true,"Edit Order", " Order Edited Succesfully.")					
		Else
		    Call FNC_captureScreenShotComponent(false,"Edit Order", " Order is NOT Edited Succesfully.")
		End If
		Wait 0,500
	End If
End Function

'Function To delete PeriodicBelegan Order
Function FNC_Delete_PeriodoekBeleggenOrder()
	Dim obj,DeleteWarning
	Browser("cbn Browser").Page("cbn Page").Link("overzichten_periodiek beleggen").Click
	Wait 0,500
	If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Overzicht periodiek").Exist Then
		Set obj = Browser("cbn Browser").Page("cbn Page").WebTable("overzicht periodieke belegging")
		rowValues = Data("TableColumnValues")
		columnNames = Data("TableColumnNames")
		Call FNC_WebTable_Event (obj,1,columnNames,rowValues,"Image","5","","")
		Wait 0,500
		DeleteWarning=FNC_Trimmer(Browser("cbn Browser").GetDialogText)
		If DeleteWarning <>"" Then
			Reporter.ReportEvent micPass ,"Delete Order PoPUp", " Delete Order PoPUp verified Succesfully."
		    Browser("cbn Browser").HandleDialog micOK 
			Wait 0,500
			Call FNC_captureScreenShotComponent(true,"Delete Order PoPUp", " Delete Order successfully")
		Else
		   Reporter.ReportEvent micFail ,"Delete Order PoPUp", " Delete Order PoPUp Window not appeared."
		   Call FNC_captureScreenShotComponent(false,"Delete Order PoPUp", " Delete Order PoPUp Window not appeared.")
		   Exit Function
		End If
	End If	
	Browser("cbn Browser").Page("cbn Page").Link("Takenlijst").Click	
	wait 1	
End Function

'2.Function name:AccessContract_Login
'Description=login for accesscontract application
'owner:Sugat Ambapkar
Function FNC_AccessContract_Login()
 	SystemUtil.Run "iexplore.exe","https://mseca-et.nl.eu.abnamro.com/MVU_AC/MSec_AC/welkom"
 	
	If Dialog("Windows Security").Exist Then
        Dialog("Windows Security").WinEdit("UserName").Set Data("AccountNumber")
		Dialog("Windows Security").WinEdit("Password").Set Data("CardNumber")
		Dialog("Windows Security").WinButton("OK").Click
		wait 0,500
    End If
	if Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").WebElement("overeenkomst toegang").Exist then
	  Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")	 
	Else	  
      Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")		 
	End if
End Function

Function FNC_MsecLogingForwijzigen()
	If Browser("Accesscontract").Page("overeenkomst toegang").Link("overeenkomst toegang").Exist Then
	   Browser("Accesscontract").Page("overeenkomst toegang").Link("overeenkomst toegang").Click
	Else 
	    Reporter.ReportEvent micFail, "overeenkomst toegang link should be dispalyed successfully ", "overeenkomst toegang link is not dispalyed Successfully "		
	End If
	If Browser("Accesscontract").Page("overeenkomst toegang").Link("wijzigen").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").Link("wijzigen").Click
    Else 
	    Reporter.ReportEvent micFail,"wijzigen link should be dispalyed successfully ", "wijzigen link is not dispalyed Successfully "		
	End If
	If Browser("Accesscontract").Page("overeenkomst toegang").WebEdit("requiredcontractnumber").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").WebEdit("requiredcontractnumber").Set Trim(Data("AccountNumber"))
	Else 
	    Reporter.ReportEvent micFail, "requiredcontractnumber edit button should be dispalyed successfully ", "requiredcontractnumber edit button is not dispalyed Successfully "		
	End If
	If Browser("Accesscontract").Page("overeenkomst toegang").Link("zoeken").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").Link("zoeken").Click
    Else 
	    Reporter.ReportEvent micFail, "zoeken link should be dispalyed successfully ", "zoeken link is not dispalyed Successfully "		
	End If
	If Browser("Accesscontract").Page("overeenkomst toegang").Link("akkoord").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").Link("akkoord").Click
		wait 1
		Call FNC_captureScreenShotComponent(true,"akkoord link should be dispalyed successfully ", "akkoord link is dispalyed Successfully ")
	Else 
	    Reporter.ReportEvent micFail, "akkoord link should be dispalyed successfully ", "akkoord link is not dispalyed Successfully "		
	    Call FNC_captureScreenShotComponent(false,"akkoord link should be dispalyed successfully ", "akkoord link is not dispalyed Successfully ")
	End If
	If Browser("Accesscontract").Page("overeenkomst toegang").Link("acctlink").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").Link("acctlink").Click
	Else
	    Reporter.ReportEvent micFail, "acctlink link should be dispalyed successfully ", "acctlink link is not dispalyed Successfully "		
	End If
	If Browser("Accesscontract").Dialog("Message from webpage").WinButton("OK").Exist Then
		Browser("Accesscontract").Dialog("Message from webpage").WinButton("OK").Click
	Else 
	    Reporter.ReportEvent micFail, "ok button should be dispalyed successfully ", "ok button is not dispalyed Successfully "		
	End If
	
	If Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").WebElement("L.P.T. Ntwohcih").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").WebElement("L.P.T. Ntwohcih").Click
	Else 
	    Reporter.ReportEvent micFail, "L.P.T. Ntwohcih link should be dispalyed successfully ", "L.P.T. Ntwohcih link is not dispalyed Successfully "		
	End If
	If Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").WebList("selectUserGroup").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").WebList("selectUserGroup").Select Trim(Data("ISINCode"))
	Else
	    Reporter.ReportEvent micFail, "selectUserGroup dropdown should be dispalyed successfully ", "selectUserGroup dropdown is not dispalyed Successfully "		
	End If
	
	If Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").Image("vastleggen_disk").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").Image("vastleggen_disk").Click
	End If	
	
	If Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").Image("U gaat de bevoegdheden").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").Image("U gaat de bevoegdheden").Click
    Else
	    Reporter.ReportEvent micFail, "edit button should be dispalyed successfully ", "edit button is not dispalyed Successfully "		
	End If
	
	If Browser("Accesscontract").Page("overeenkomst toegang").Image("opvoeren contract").Exist Then
	Browser("Accesscontract").Page("overeenkomst toegang").Image("opvoeren contract").Click
	Call FNC_captureScreenShotComponent(true,"opvoeren contract Image should be dispalyed successfully ", "opvoeren contract Image is dispalyed Successfully ")
	Else
	    Reporter.ReportEvent micFail, "opvoeren contract Image should be dispalyed successfully ", "opvoeren contract Image is not dispalyed Successfully "	
		Call FNC_captureScreenShotComponent(false,"opvoeren contract Image should be dispalyed successfully ", "opvoeren contract Image is dispalyed Successfully ")	    
	End If
	
	If Browser("Accesscontract").Page("overeenkomst toegang").WebCheckBox("ZelfBeleggen_CheckBox").GetROProperty("checked")= 0 Then
		Browser("Accesscontract").Page("overeenkomst toegang").WebCheckBox("ZelfBeleggen_CheckBox").Set "on"
	Else
	    Reporter.ReportEvent micFail, "Zelf Beleggen Checkbox should be dispalyed successfully ", "Zelf Beleggen Checkbox is not dispalyed Successfully "		
	End If
	
	If Browser("Accesscontract").Page("overeenkomst toegang").Image("ok").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").Image("ok").Click
	Else
	    Reporter.ReportEvent micFail, "OK button should be dispalyed successfully ", "OK button is not dispalyed Successfully "		
	End If
	
	If Browser("Accesscontract").Page("overeenkomst toegang").WebRadioGroup("radPrintOptions").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").WebRadioGroup("radPrintOptions").Select "standard"
	Else
		Reporter.ReportEvent micFail, "Standard Radio button should be dispalyed successfully ", "Standard Radio button is not dispalyed/Selected Successfully "		
	End If
	
	If Browser("Accesscontract").Page("overeenkomst toegang").Image("ok").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").Image("ok").Click
		Call FNC_captureScreenShotComponent(true,"OK button should be dispalyed successfully ", "OK button is dispalyed Successfully ")
	Else
	    Reporter.ReportEvent micFail, "OK button should be dispalyed successfully ", "OK button is not dispalyed Successfully "		
	    Call FNC_captureScreenShotComponent(false,"OK button should be dispalyed successfully ", "OK button is NOT dispalyed Successfully ")
	End If
	
	If Browser("Accesscontract").Page("overeenkomst toegang").Link("acctlink").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").Link("acctlink").Click
	End If

	If Trim(Data("disableflag")) = "Y" Then
			If Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").WebCheckBox("webcheckbox311").GetROProperty("checked")= 0 Then
				Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").WebCheckBox("webcheckbox311").Set "on"
			End If
			If Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").WebCheckBox("webcheckbox312").GetROProperty("checked")= 1 Then
				Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").WebCheckBox("webcheckbox312").Set "off"
			End If
			If Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").WebCheckBox("webcheckbox80000").GetROProperty("checked")= 0 Then
				Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").WebCheckBox("webcheckbox80000").Set "on"
			End If
	else
			If Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").WebCheckBox("webcheckbox312").GetROProperty("checked")= 0 Then
				Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").WebCheckBox("webcheckbox312").Set "on"
			End If
			If Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").WebCheckBox("webcheckbox311").GetROProperty("checked")= 1 Then
				Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").WebCheckBox("webcheckbox311").Set "off"
			End If
			If Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").WebCheckBox("webcheckbox80000").GetROProperty("checked")= 0 Then
				Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").WebCheckBox("webcheckbox80000").Set "on"
			End If	
	End If
	
	If Browser("Accesscontract").Page("overeenkomst toegang").Image("ok").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").Image("ok").Click
	else
		Reporter.ReportEvent micFail, "Ok button should be dispalyed successfully ", "Ok button is not dispalyed Successfully "		
	End If
	
	If Browser("Accesscontract").Dialog("Message from webpage").WinButton("OK").Exist Then
		Browser("Accesscontract").Dialog("Message from webpage").WinButton("OK").Click
	End If

	If Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").Image("terug").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").Image("terug").Click
	Else 
	    Reporter.ReportEvent micFail, "terug button should be dispalyed successfully ", "terug button is not dispalyed Successfully "		
	End If
	If Browser("Accesscontract").Page("overeenkomst toegang").Image("ok").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").Image("ok").Click
	else
		Reporter.ReportEvent micFail, "Ok button should be dispalyed successfully ", "Ok button is not dispalyed Successfully "		
	End If
	If Browser("Accesscontract").Page("overeenkomst toegang").Image("overzicht_bevoegden").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").Image("overzicht_bevoegden").Click
	else
		Reporter.ReportEvent micFail, "overzicht_bevoegden link should be dispalyed successfully ", "overzicht_bevoegden link is not dispalyed Successfully "		
	End If

	If Browser("Accesscontract").Page("overeenkomst toegang").Image("ok").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").Image("ok").Click
	else
		Reporter.ReportEvent micFail, "ok button should be dispalyed successfully ", "ok button is not dispalyed Successfully "		
	End If
	If Browser("Accesscontract").Page("overeenkomst toegang").Image("ok").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").Image("ok").Click
	else
		Reporter.ReportEvent micFail, "ok button should be dispalyed successfully ", "ok button is not dispalyed Successfully "		
	End If
	If Browser("Accesscontract").Page("overeenkomst toegang").WebRadioGroup("radPrintOptions").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").WebRadioGroup("radPrintOptions").Select Trim(Data("radiooptions"))
	else
		Reporter.ReportEvent micFail, "radio button should be dispalyed successfully ", "radio button is not dispalyed Successfully "		
	End If
	If Browser("Accesscontract").Page("overeenkomst toegang").Image("ok").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").Image("ok").Click
	else
		Reporter.ReportEvent micFail, "ok button should be dispalyed successfully ", "ok button is not dispalyed Successfully "		
	End If
	activationCode=Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").WebElement("activatiecode").GetROProperty ("innertext")
	put_Actcode=trim(split(activationCode,":")(1))
	Environment("put_Actcode")=put_Actcode
    If Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").WebElement("activatiecode").Exist Then
      Reporter.ReportEvent micPass, "verify user is on required page", "user is on required page"
      Call FNC_captureScreenShotComponent(true,"verify user is on required page", "user is on required page")
	Else 
	  Reporter.ReportEvent micFail, "verify user is on required page", "user is not on required page"
	  Call FNC_captureScreenShotComponent(false,"verify user is on required page", "user is not on required page")
    End If
    wait 1
    Browser("Accesscontract").Close
End Function

Function FNC_MsecLoginForactiveren()
	If Browser("Accesscontract").Page("overeenkomst toegang").Link("overeenkomst toegang").Exist Then
	   Browser("Accesscontract").Page("overeenkomst toegang").Link("overeenkomst toegang").Click
	Else 
	    Reporter.ReportEvent micFail, "overeenkomst toegang link should be dispalyed successfully ", "overeenkomst toegang link is not dispalyed Successfully "
	End If
	
	If Browser("Accesscontract").Page("overeenkomst toegang").Link("activeren").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").Link("activeren").Click
	Else
		Reporter.ReportEvent micFail, "activeren  link should be dispalyed successfully ", "activeren link is not dispalyed Successfully "
	End If
	If Browser("Accesscontract").Page("overeenkomst toegang").WebEdit("requiredcontractnumber").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").WebEdit("requiredcontractnumber").Set Trim(Data("AccountNumber"))
	Else 
	    Reporter.ReportEvent micFail, "requiredcontractnumber edit button should be dispalyed successfully ", "requiredcontractnumber edit button is not dispalyed Successfully "
	End If
	If Browser("Accesscontract").Page("overeenkomst toegang").Link("zoeken").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").Link("zoeken").Click
		Call FNC_captureScreenShotComponent(true,"zoeken link should be dispalyed successfully ", "zoeken link is dispalyed Successfully ")
    Else 
	    Reporter.ReportEvent micFail, "zoeken link should be dispalyed successfully ", "zoeken link is not dispalyed Successfully "
	    Call FNC_captureScreenShotComponent(false,"zoeken link should be dispalyed successfully ", "zoeken link is not dispalyed Successfully ")
	End If
	If Browser("Accesscontract").Page("overeenkomst toegang").Link("akkoord").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").Link("akkoord").Click
	Else 
	    Reporter.ReportEvent micFail, "akkoord link should be dispalyed successfully ", "akkoord link is not dispalyed Successfully "
	End If
	
	If Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").WebEdit("txtActivationCode").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").WebEdit("txtActivationCode").Set Environment("put_Actcode")
	Else 
	    Reporter.ReportEvent micFail, "txtActivationCode webedit should be dispalyed successfully ", "txtActivationCode webedit is not dispalyed Successfully "
	End If
	
	If Browser("Accesscontract").Page("overeenkomst toegang").Image("ok").Exist Then
		Browser("Accesscontract").Page("overeenkomst toegang").Image("ok").Click
		Call FNC_captureScreenShotComponent(true,"Ok button  should be dispalyed successfully ", "Ok button  is dispalyed Successfully ")
	Else 
	    Reporter.ReportEvent micFail, "Ok button  should be dispalyed successfully ", "Ok button  is not dispalyed Successfully "
	    Call FNC_captureScreenShotComponent(false,"Ok button  should be dispalyed successfully ", "Ok button  is not dispalyed Successfully ")
	End If
	If Browser("Accesscontract").Page("overeenkomst toegang").WebEdit("requiredcontractnumber").Exist Then
		Reporter.ReportEvent micPass, "Msec Login For activeren page should be dispalyed successfully ", "Msec Login For activeren page is dispalyed Successfully "
		Call FNC_captureScreenShotComponent(true,"Msec Login For activeren page should be dispalyed successfully ", "Msec Login For activeren page is dispalyed Successfully ")
	Else 
	    Reporter.ReportEvent micFail, "Msec Login For activeren page should be dispalyed successfully ", "Msec Login For activeren page is not dispalyed Successfully "
	    Call FNC_captureScreenShotComponent(false,"Msec Login For activeren page should be dispalyed successfully ", "Msec Login For activeren page is not dispalyed Successfully ")
	End If
	Browser("Accesscontract").Close
End Function

Function FNC_ValidatingTButtonInAandelen()
		Dim Obj
		If Browser("cbn Browser").Page("cbn Page").WebTable("aandelen").Exist Then
		startingcount=Trim(Data("startcountaandelen"))
		columncount=Trim(Data("columncountaandelen"))
		name=Trim(Data("nameaandelen"))
		set Obj=Browser("cbn Browser").Page("cbn Page").WebTable("aandelen")
		Obj.highlight
		Call FNC_validationOfTbuttonInwebtable(Obj,startingcount,columncount,name)
		else
		Reporter.ReportEvent micFail, "aandelen web should be dispalyed successfully ", "aandelen web is not dispalyed Successfully "
		End If
		If Browser("cbn Browser").Page("cbn Page").WebTable("beleggingsfondsensecond").Exist Then
		startingcount=Trim(Data("startcountbeleggings"))
		columncount=Trim(Data("columncountbeleggings"))
		name=Trim(Data("namebeleggings"))
		set Obj=Browser("cbn Browser").Page("cbn Page").WebTable("beleggingsfondsensecond")
		Obj.highlight
		Call FNC_validationOfTbuttonInwebtable(Obj,startingcount,columncount,name)
		else
		Reporter.ReportEvent micFail, "beleggingsfondsensecond web should be dispalyed successfully ", "beleggingsfondsensecond web is not dispalyed Successfully "
		End If
		If Browser("cbn Browser").Page("cbn Page").WebTable("obligaties").Exist Then
		startingcount=Trim(Data("startcountobligaties"))
		columncount=Trim(Data("columncountobligaties"))
		name=Trim(Data("nameobligaties"))
		set Obj=Browser("cbn Browser").Page("cbn Page").WebTable("obligaties")
		Obj.highlight
		Call FNC_validationOfTbuttonInwebtable(Obj,startingcount,columncount,name)
		else
		Reporter.ReportEvent micFail, "obligaties web should be dispalyed successfully ", "obligaties web is not dispalyed Successfully "
		End If
		Set Obj = Nothing 
End Function

Function FNC_validationOfTbuttonInwebtable(Obj,rc,cc,tablename)
		totalrowcount=Obj.RowCount
	     For j = rc To totalrowcount Step 1
	 		Set demoObj = Obj.ChildItem(j,cc,"Image",0)
			If demoObj.exist Then
				Reporter.ReportEvent micPass, "T Button should be dispalyed successfully ", "T Button  is dispalyed Successfully "
			else
				Reporter.ReportEvent micFail, "T Button  should be dispalyed successfully ", "T Button  is not dispalyed Successfully "
			End If	
		Next
End Function

'Function to validate fields in SwitchOrder
Function FNC_SwitchOrder_ValidateFields()   
	Dim obj,errActual,errDescription,ActualErrDescription
	If Data("ClickOnTFrom") = "statusOrders" Then
		Browser("cbn Browser").Page("cbn Page").Link("switchorder").Click
		If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Switchorder").Exist Then
			If Trim(Data("NextButton_1")) <> "" Then
				Browser("cbn Browser").Page("cbn Page").Image("toon alle beleggingsfondsenFrom").Click
			End If
			If Data("SwitchenVanFonds") <>"" Then
				Browser("cbn Browser").Page("cbn Page").WebEdit("SearchFundNameFrom").Set Data("SwitchenVanFonds")		
			End If	
			Browser("cbn Browser").Page("cbn Page").Image("ZoekFrom").Click
			Set obj = Browser("cbn Browser").Page("cbn Page").WebTable("selectieresultaat 'switchen")
			Call FNC_WebTable_Event(obj,1,"naam",Data("SwitchenVanFonds1"),"Link",1,"","")	  
			If Trim(Data("NextButton_1")) <> "" Then
				Browser("cbn Browser").Page("cbn Page").Image("toon alle beleggingsfondsenTo").Click
			End If
		End If	
	Else	
		If Browser("cbn Browser").Page("cbn Page").Image("Switch").Exist then
			Browser("cbn Browser").Page("cbn Page").Image("Switch").Click
		End If
	End If
	
		Browser("cbn Browser").Page("cbn Page").WebEdit("SearchFundNameTo").Set Data("SwitchenNaarFonds")
			If Data("SwitchenNaarFonds") <> "" Then
				   Browser("cbn Browser").Page("cbn Page").Image("ZoekTo").Click
				   Set obj = Browser("cbn Browser").Page("cbn Page").WebTable("selectieresultaat 'switchen")
				   Call FNC_WebTable_Event(obj,1,"naam",Data("SwitchenNaarFonds"),"Link",1,"","")
				   Browser("cbn Browser").Page("cbn Page").Image("OK").Click
			Else  
				   Browser("cbn Browser").Page("cbn Page").Image("OK").Click		   
				   Wait 2
				   ActualErrDescription=Trimmer(Browser("cbn Browser").GetDialogText)
				   If Trim(UCase(ActualErrDescription)) = Trim(UCase(Trimmer(Data("PoPUpErr"))))Then
					  Call FNC_captureScreenShotComponent(true, Trim(Data("PoPUpErr")), ActualErrDescription)
					  Browser("cbn Browser").HandleDialog micOK   	  
				   Else
					  Call FNC_captureScreenShotComponent(false, Trim(Data("PoPUpErr")), ActualErrDescription)
				   End If		   
				   Exit function 
			End If	
				
	If Browser("cbn Browser").Page("cbn Page").WebElement("Switchorder").Exist Then
		   AmountLimit = Data("Antalval")
		   arrAmountLimit = Split(AmountLimit)
		   arrLimit = Split(arrAmountLimit(0),",")
		   limitRate = arrLimit(0)
		   limitDecimals = arrLimit(1)
		   Browser("cbn Browser").Page("cbn Page").WebEdit("QuantityInt").Set limitRate
		   Browser("cbn Browser").Page("cbn Page").WebEdit("QuantityFraction").Set limitDecimals
		   Browser("cbn Browser").Page("cbn Page").Image("Ok & Naar Verzenden").Click
		   Wait 1		   
			If Browser("cbn Browser").Page("cbn Page").Image("Error Message").Exist Then
				errActual = Browser("cbn Browser").Page("cbn Page").Image("Error Message").GetROProperty("alt")				
				If Trim(UCase(errActual)) = Trim(UCase(Data("ErrorMessageCode"))) Then
					Reporter.ReportEvent micPass,"Error Validation",errActual & " has occured which is as expected"					
				Else
					Reporter.ReportEvent micFail,"Error Validation",errActual & " has occured which is not as expected"					
				End If
			End If
	End If
	
End Function

Function FNC_AssetVerificationInPortfolioAnalysis_Invest()

	If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Portefeuille").Exist Then
	 	Browser("cbn Browser").Page("cbn Page").Link("portefeuilleanalyse").Click	 	
	 	
		 	If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Portefeuille-analys").Exist Then
				If Data("ClickOnTFrom") = "WebTable" Then
					Browser("cbn Browser").Page("cbn Page").WebTable("Exposurewaarde opties").Highlight
					wait 2
					Call FNC_captureScreenShotComponent(True,"Exposurewaarde opties Table should be Displayed","Exposurewaarde opties Table is NOT Displayed") 		
				Else
					Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Portefeuille-analys").Highlight
					wait 2
					Call FNC_captureScreenShotComponent(True,"Beleggen - Portefeuille-analys Page should be Displayed","Beleggen - Portefeuille-analys Page is NOT Displayed") 		
				End If
			Else
				Call FNC_captureScreenShotComponent(True,"Beleggen - Portefeuille-analys should be Displayed","Beleggen - Portefeuille-analys Page is NOT Displayed") 		
			End If		
 	Else	
	 		Call FNC_captureScreenShotComponent(True,"Beleggen - Portefeuille should be Displayed","Beleggen - Portefeuille is NOT Displayed") 		
 	End If
 
	
End Function

'--------------------------------- till here Investment Finished -------------------------------------
''''''''''''''''''''''''''''' Ideal Currence ''''''''''''''''''''''''''''
'Function to login in to iDEAL Test Tool aaplication

Function FNC_iDEALTestTool_Login()
 wait 2
 SystemUtil.Run "firefox.exe",Environment("iDEAL_URL"),"","","3"
    strStep_Desc = "iDEALTestTool login"   
    If Browser("iTT - central deployment").Page("iTT - central deployment").Link("Start using iTT").Exist Then
    	Browser("iTT - central deployment").Page("iTT - central deployment").Link("Start using iTT").Click
    	Call FNC_captureScreenShotComponent(True,"Start using iTT link Is present","Start using iTT link Is present") 
       Reporter.ReportEvent micPass, "Start using iTT link Is present" , "Start using iTT link Is present"
   Else	
    	Call FNC_captureScreenShotComponent(False,"Start using iTT link Is NOT present","Start using iTT link Is NOT present") 
       Reporter.ReportEvent micFail, "Start using iTT link Is NOT present" , "Start using iTT link Is NOT present"
    End If
    
 If Browser("SignIn").Page("SignIn").WebEdit("UserName").Exist Then
 	Browser("SignIn").Page("SignIn").WebEdit("UserName").Set Environment("iDEAL_UserName")
 	 Browser("SignIn").Page("SignIn").WebEdit("Password").SetSecure Environment("iDEAL_Password")
 	Call FNC_captureScreenShotComponent(True,"UserName and Password done","UserName and Password done") 
 	Reporter.ReportEvent micPass, "UserName and Password done","UserName and Password done"	
 Else	
	Call FNC_captureScreenShotComponent(True,"UserName and Password not found","UserName and Password not found") 
 	Reporter.ReportEvent micFail, "UserName and Password not found","UserName and Password not found"
		Exit Function
 End If

Browser("SignIn").Page("SignIn").WebButton("Login").Click
  Wait 0,500
	If Browser("iTT").Page("iTT").WebElement("iDeal Regression").Exist Then
		Call FNC_captureScreenShotComponent(True,"iDEAL Test Tool login should be done successfully","login has done successfully for IDEAL Test Tool")	   
		Reporter.ReportEvent micPass, "iDEAL Test Tool login successfully","iDEAL Test Tool login successfully"
	Else
		Call FNC_captureScreenShotComponent(False,"iDEAL Test Tool login should be done successfully","login has not  done successfully for IDEAL Test Tool") 	   
		Reporter.ReportEvent micFail, "iDEAL Test Tool login Failed","iDEAL Test Tool login Failed"
	End If    
End Function

Function FNC_SelectiDEALCurrenceTestCase()   
    Browser("iTT").Page("iTT").WebElement("Currnce test set").Click
    Browser("iTT").Page("iTT").Link("Stop Run All").Click    
    Wait 0,250
    iDealTestcaseName = Trim(Data("TEST_SCENARIO_NAME"))
    strStep_Desc = "SelectiDEALTestCase ==>" & iDealTestcaseName
    If Browser("iTT").Page("iTT").WebElement(""&iDealTestcaseName&"").Exist Then
       Browser("iTT").Page("iTT").WebElement(""&iDealTestcaseName&"").click
    Else
       Call FNC_captureScreenShotComponent(False,iDealTestcaseName & "test case should present",iDealTestcaseName & "test case is not present")
       Exit Function
    End If   
    Browser("iTT").Page("iTT").Link("Run").Click
    Wait 0,250
    If Data("ValidateResult")="Y" Then
    	If Browser("iTT").Page("iTT").WebElement("This run will be logged").Exist Then
			Call FNC_captureScreenShotComponent(True,iDealTestcaseName & "==>should select successfully ", iDealTestcaseName & "==> selected successfully ")
    		Reporter.ReportEvent micPass, iDealTestcaseName & "==>should select successfully ", iDealTestcaseName & "==> selected successfully "
    		TestRunIdMsg=Browser("iTT").Page("iTT").WebElement("This run will be logged").GetROProperty("innertext")
	        Browser("iTT").Page("iTT").WebButton("OK").Click
	        Set myRegExp = New RegExp
			myRegExp.Global = True
			myRegExp.Pattern = "[^\d]"
			Environment("TransactionNumber") = myRegExp.Replace(TestRunIdMsg,"")
    		Exit Function
    	Else
    	   Call FNC_captureScreenShotComponent(False,iDealTestcaseName & "==>should select successfully ", iDealTestcaseName & "==> is notselected successfully ")
           Exit Function
    	End If
    End If
    If Browser("IssuersList").Page("IssuersList").Exist Then
		Call FNC_captureScreenShotComponent(True,iDealTestcaseName & "==>should select successfully ", iDealTestcaseName & "==> selected successfully ")
		Exit function
    Else
		Call FNC_captureScreenShotComponent(False,iDealTestcaseName & "==>should select successfully ", iDealTestcaseName & "==> is not selected successfully ")
		Exit function
    End If
End Function

''Function to select iDEAL Regression testcase
Function FNC_SelectiDEALTestCase()   
    Browser("iTT").Page("iTT").WebElement("iDeal Regression").Click
    Browser("iTT").Page("iTT").Link("Stop Run All").Click    
    Wait 0,250
    iDealTestcaseName = Trim(Data("TestcaseName"))
    strStep_Desc = "SelectiDEALTestCase ==>" & iDealTestcaseName
    If Browser("iTT").Page("iTT").WebElement(""&iDealTestcaseName&"").Exist Then
       Browser("iTT").Page("iTT").WebElement(""&iDealTestcaseName&"").click
       Call FNC_captureScreenShotComponent(True,iDealTestcaseName & "test case is present",iDealTestcaseName & "test case is present") 
       Reporter.ReportEvent micPass, iDealTestcaseName & "test case is present",iDealTestcaseName & "test case is present"
    Else
       Call captureScreenShotComponent(False,iDealTestcaseName & "test case should present",iDealTestcaseName & "test case is not present") 
        Reporter.ReportEvent micFail, iDealTestcaseName & "test case is NOT present",iDealTestcaseName & "test case is NOT present"
       Exit Function
    End If   
    Browser("iTT").Page("iTT").Link("Run").Click
    
    Wait 1	
	Browser("IssuersList").Page("IssuersList").Highlight   
   wait 1
    If Browser("IssuersList").Page("IssuersList").Exist Then
       Call FNC_captureScreenShotComponent(True,iDealTestcaseName & "==>should select successfully ",iDealTestcaseName & "==> selected successfully ") 
    Else
       Call FNC_captureScreenShotComponent(False,iDealTestcaseName & "==>should select successfully ",iDealTestcaseName & "==> is not selected successfully ") 
    End If
End Function


Function FNC_ValidatingStatusReportsInCurrence()
	Dim irowcount,i,sTransactionID,sTestCaseName,sTestRunID
	Browser("iTT").Page("iTT").Image("Reports").WaitProperty "visible",True,25000
	If Browser("iTT").Page("iTT").Image("Reports").Exist Then
		Browser("iTT").Page("iTT").Image("Reports").Click
	Else
	    Call FNC_captureScreenShotComponent(False,"Reports Page should be displayed  ", "Reports Page is not displayed ")	    
	End If
	
	If Data("ValidateResult") = "Y" Then
		If Browser("Reports").Page("Reports").WebButton("Show Results").Exist Then
			Browser("Reports").Page("Reports").WebButton("Show Results").Click
			If Browser("Reports").Page("Reports").WebTable("TestRunstatus").Exist Then
				irowcount = Trim(Browser("Reports").Page("Reports").WebTable("TestRunstatus").RowCount)
				For i = 1 To irowcount Step 1
					sTransactionID = Trim(Browser("Reports").Page("Reports").WebTable("TestRunstatus").GetCellData(i,5))
					sTestCaseName = Trim(Browser("Reports").Page("Reports").WebTable("TestRunstatus").GetCellData(i,2))
					If StrComp(Trim(Environment("TransactionNumber")),sTransactionID) = 0 and StrComp(Data("TEST_SCENARIO_NAME"), sTestCaseName) = 0 Then
						sTestRunID = Trim(Browser("Reports").Page("Reports").WebTable("TestRunstatus").GetCellData(i,1))
						Environment("TransactionNumber") = sTestRunID
						Exit For
					End If
				Next
			Else
				Call FNC_captureScreenShotComponent(False,"Test run details should be displayed ", "Test run details is not displayed ")			    				    
			End If
		Else
			Call FNC_captureScreenShotComponent(False,"Show Results should be displayed ", "Show Results  is not displayed ")		    
		End If
	End If

	If Browser("Reports").Page("Reports").WebCheckBox("TestRunIDCheckBox").Exist(10) and Browser("Reports").Page("Reports").WebEdit("TestRunId").Exist Then
		Browser("Reports").Page("Reports").WebCheckBox("TestRunIDCheckBox").Set "ON"
		Browser("Reports").Page("Reports").WebEdit("TestRunId").Set Environment("TransactionNumber")
	Else
	    Call FNC_captureScreenShotComponent(False,"TestRunID should be displayed ", "TestRunID  is not displayed ")	    
	End If
	If Browser("Reports").Page("Reports").WebButton("Show Results").Exist Then
		Browser("Reports").Page("Reports").WebButton("Show Results").Click
	Else
	    Call FNC_captureScreenShotComponent(False,"Show Results should be displayed ", "Show Results  is not displayed ")	    
	End If
	Browser("Reports").Page("Reports").WebElement("TestRunstatus").highlight
	status = Browser("Reports").Page("Reports").WebElement("TestRunstatus").GetROProperty("innertext")
	
	If strcomp(Data("TransactionType"),Trim(status))=0 Then
		Call FNC_captureScreenShotComponent(True,Data("TransactionType"), status)	   
	Else
		Call FNC_captureScreenShotComponent(False,Data("TransactionType"), status)
	End If
	
End Function

Function FNC_SelectPaymentBank()
    Call FNC_logtimeDetails()
    Browser("IssuersList").Page("IssuersList").WebList("PaymentBank").Select Data("PaymentBank")
    wait 1
	Set WshShell = CreateObject("WScript.Shell")
    'Alt Space X - shortcut to maximize ie browser.
    WshShell.SendKeys "% X"
	wait 1
	
    Browser("IssuersList").Page("IssuersList").WebButton("Continue").Click
    Call FNC_captureScreenShotComponent(True,"PaymentBank List and Continue button clicked successfully","PaymentBank List and Continue button clicked successfully")
    Reporter.ReportEvent micPass, "PaymentBank List and Continue button clicked successfully","PaymentBank List and Continue button clicked successfully"
    wait 1 

If Dialog("Authentication Required").Exist Then
               While Dialog("Authentication Required").Exist     
              If Dialog("Authentication Required").Exist Then
						Set WshShell = CreateObject("WScript.Shell") 
						WshShell.SendKeys Environment("ClassicIB_UserName")
						WshShell.SendKeys "{TAB}"
						WshShell.SendKeys Environment("ClassicIB_Password")
						WshShell.SendKeys "{TAB}"
						WshShell.SendKeys "{ENTER}"
					End If
               Wend
           End If
           wait 2
    If Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").Exist Then
       Call FNC_captureScreenShotComponent(True,"Payment Bank selected successfully","Payment Bank selected successfully") 
       Reporter.ReportEvent micPass,"Payment Bank selected successfully","Payment Bank selected successfully"
    ElseIf Browser("Failure").Page("Failure").Exist Then
    	 Call FNC_captureScreenShotComponent(True,"Payment Bank selected successfully","Payment Bank selected successfully")
       Reporter.ReportEvent micPass,"Payment Bank selected successfully","Payment Bank selected successfully"
    ElseIf Browser("iDEAL - Pay your order").Page("iDEAL - Pay your order").Exist Then
    	Call FNC_captureScreenShotComponent(True,"Payment Bank selected successfully","Payment Bank selected successfully") 
       Reporter.ReportEvent micPass,"Payment Bank selected successfully","Payment Bank selected successfully"
    Else
       Call FNC_captureScreenShotComponent(False,"Payment Bank is not selected successfully","Payment Bank is not selected successfully")
       Reporter.ReportEvent micFail, "Payment Bank is not selected successfully","Payment Bank is not selected successfully"
   End If
End Function


'''Function to iDEAL Sign in
Function FNC_iDEALSignIn()
    Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").RefreshObject
    PurchaseIdBeforeSign = Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebTable("leverancier").GetCellData(2,2)
    If Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebRadioGroup("edentifierType").Exist Then
       Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebRadioGroup("edentifierType").Select Data("edentifierType")
        Call FNC_captureScreenShotComponent(True,"edentifierType should available","edentifierType is present")
       Reporter.ReportEvent micPass, "edentifierType should available", "edentifierType is present"
    Else
       Call FNC_captureScreenShotComponent(False,"edentifierType should available","edentifierType is not present")
       Exit Function
    End If
    Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebEdit("accountNumber").Set Data("AccountNumber")
    Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebEdit("cardNumber").Set Data("CardNumber")
    Call FNC_captureScreenShotComponent(True,"AccountNumber and CardNumber should be entered","AccountNumber and CardNumber entered successfully")
    Reporter.ReportEvent micPass, "AccountNumber and CardNumber entered successfully", "AccountNumber and CardNumber entered successfully"	
    Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").Image("Ok & Verder").Click
  
  If Data("ValidateError")="Y" Then
        ErrorMessage = Browser("cbn iDEAL - foutpagina").Page("cbn iDEAL - foutpagina").WebElement("iDEALlogoSmall").GetROProperty("innertext")
        If Ucase(Trim(ErrorMessage)) = Ucase(Trim(Data("ErrorDetail"))) then
           If Browser("cbn iDEAL - foutpagina").Page("cbn iDEAL - foutpagina").Image("naar_webwinkel").Exist Then
           		Call FNC_captureScreenShotComponent(True,Data("ErrorDetail") &"ErrorMessage should be displayed",ErrorMessage&"ErrorMessage is  displayed")
                Call FNC_captureScreenShotComponent(True,"Naar_webwinkel button should be present","Naar_webwinkel button is present")
                Exit Function
           Else
				Call FNC_captureScreenShotComponent(False,"Naar_webwinkel button should be present","Naar_webwinkel button is not  present")
				Exit Function
           End If
        Else
			Call FNC_captureScreenShotComponent(False,"Error message should be displayed"&Data("ErrorDetail"),"Error message is displayed"&ErrorMessage)
			Exit Function
        End If
    End If
    ED1challenge = Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebElement("challenge").GetROProperty("innertext")
    SystemUtil.Run "iexplore.exe",Environment("ED1_URL"),"","","3"
    Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").Sync
    Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("AccountNumber").Set Data("AccountNumber")
    Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("SequenceNumber").Set Data("CardNumber")
    Call FNC_captureScreenShotComponent(True,"AccountNumber and CardNumber should be entered for SignIn","AccountNumber and CardNumber entered successfully for SignIn")
    Reporter.ReportEvent micPass, "AccountNumber and CardNumber should be entered for SignIn", "AccountNumber and CardNumber entered successfully for SignIn"
    Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("Challenge").Set ED1challenge
    Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebButton("GenerateResponse").Click
    ED1_Response = Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebElement("ED1_Response").GetROProperty("innertext")
    ED1_Response = Mid(ED1_Response,4,6)
    Call FNC_captureScreenShotComponent(True,"Response Is generated","Response Is generated")
    Reporter.ReportEvent micPass, "Response generated==>"&ED1_Response, "Response generated==>"&ED1_Response
    wait 1
    Browser("E.dentifier-1 simulator").Close
    Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebEdit("response").WaitProperty "visible", True, 15000
     Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebEdit("response").Set ED1_Response
    Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").Image("verzenden").Click
    If Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebElement("iDEAL - Rekening selecteren").Exist Then
       AvailableDebitAccounts=Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebList("selectedDebitAccount").GetROProperty("items count")
       debitAccount = Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebList("selectedDebitAccount").GetItem(AvailableDebitAccounts)
       Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebList("selectedDebitAccount").Select debitAccount
       Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").Image("verzenden_Pay").Click
       If Browser("iDEAL - Bevestiging").Page("iDEAL - Bevestiging").Image("bestelling_afronden").Exist Then
          Environment("TransactionNumber") = Browser("iDEAL - Bevestiging").Page("iDEAL - Bevestiging").WebTable("leverancier").GetCellData(6,2)
          Environment("IBAN") = Browser("iDEAL - Bevestiging").Page("iDEAL - Bevestiging").WebTable("leverancier").GetCellData(2,2)
          Environment("Date") = Browser("iDEAL - Bevestiging").Page("iDEAL - Bevestiging").WebTable("leverancier").GetCellData(4,2)
          Environment("Currency") = Browser("iDEAL - Bevestiging").Page("iDEAL - Bevestiging").WebElement("amount").GetROProperty("innertext")
          Environment("PurchaseIdAfterSign") = Browser("iDEAL - Bevestiging").Page("iDEAL - Bevestiging").WebTable("leverancier").GetCellData(3,2)
          If Data("DateFormat")="Y" Then
              Set regEx = New RegExp 
              regEx.Pattern = "(0[1-9]|[12][0-9]|3[01])[-]0[1-9]|1[012][-](19|20)[0-9][0-9]"
              regEx.IgnoreCase = True 
              regEx.Global = True  
              Matches = regEx.Test(Environment("Date"))
              If Matches = "True" Then
               Call FNC_captureScreenShotComponent(True,"ValidateDateformat should be displayed","ValidateDateformat is  displayed"&Environment("Date"))              
              Else
				Call FNC_captureScreenShotComponent(False,"ValidateDateformat should be displayed","ValidateDateformat is not  displayed"&Environment("Date"))
              End If
          End If
          If Environment("PurchaseIdAfterSign")<>"" Then
             If PurchaseIdBeforeSign = Environment("PurchaseIdAfterSign") Then
             	 Call FNC_captureScreenShotComponent(True,"PurchaseIdBeforeSign should be displayed"&PurchaseIdBeforeSign,"PurchaseIdBeforeSign is displayed"&Environment("PurchaseIdAfterSign"))                 
             Else
                Call FNC_captureScreenShotComponent(False,"PurchaseIdBeforeSign should be displayed"&PurchaseIdBeforeSign,"PurchaseIdBeforeSign is not displayed"&Environment("PurchaseIdAfterSign"))
                Exit Function
             End If
          Else
          	Call FNC_captureScreenShotComponent(False,"PurchaseId should be not null","PurchaseIdBeforeSign is not displayed"&Environment("PurchaseIdAfterSign"))
            Exit Function
          End If
          If Environment("TransactionNumber") <>"" Then
          	 Call FNC_captureScreenShotComponent(True,"Transaction Number should be not null","Transaction Number is  displayed"&Environment("TransactionNumber"))              
          Else
          	Call FNC_captureScreenShotComponent(False,"Transaction Number should be not null","Transaction Number is  displayed"&Environment("TransactionNumber"))
            Exit Function
          End If
          If Environment("IBAN") <>"" Then
          	 Call FNC_captureScreenShotComponent(True,"iDEAL - Bevestiging page should be available","IBAN ==>"&Environment("IBAN"))
          End If
          If Environment("Currency") <>"" Then
          	Call FNC_captureScreenShotComponent(True,"iDEAL - Bevestiging page should be available","Currency ==>"&Environment("Currency"))
          End If
          Call FNC_captureScreenShotComponent(True,"iDEAL - Bevestiging page should be available","iDEALSignIn has done succesfully")                    
       Else
       	 Call FNC_captureScreenShotComponent(False,"iDEAL - Bevestiging page should be available","iDEALSignIn has failed.")
       End If
    Else
    	Call FNC_captureScreenShotComponent(False,"iDEAL - Rekening selecteren page should be available","iDEAL - Rekening selecteren page is not available")
    End If    
End Function

Function FNC_SelectPaymentBankForInvalidCurrenceScenarios()
    Browser("IssuersList").Page("IssuersList").WebList("PaymentBank").Select Trim(Data("PaymentBank"))
    Browser("IssuersList").Page("IssuersList").WebButton("Continue").Click
    If Browser("Failure").Page("Failure").WebElement("TransactionFailed").Exist Then
      ActErrorCode = Browser("Failure").Page("Failure").WebElement("ErrorCode").GetROProperty("innertext")
      ErrorDetail = Browser("Failure").Page("Failure").WebElement("ValueToolongError").GetROProperty("innertext")
      If ActErrorCode = Data("ErrorCode") or ErrorDetail = Data("ErrorDetail") Then
			Call FNC_captureScreenShotComponent(True, Data("ErrorCode"), ActErrorCode & " " & "==>" & " " & ErrorDetail)
      Else
        Call FNC_captureScreenShotComponent(False, Data("ErrorCode"), ActErrorCode & " " & "==>" & " " & ErrorDetail)       
      End If
    Else
      Call FNC_captureScreenShotComponent(False, "Error should be displayed ","Error  is not displayed")      
    End If   
End Function

'--------------------------- HACRP Cases --------------------------------------------------

Function FNC_AssetCategoryVerificationInresultoverview()
	 If trim(Data("EngFlag"))="Y" Then
			If Browser("cbn Browser").Page("cbn Page").Link("results").Exist Then
					Browser("cbn Browser").Page("cbn Page").Link("results").Click
			Else
					Call FNC_FNC_captureScreenShotComponent(False,"results link should be Displayed","results link is not Displayed") 
			 End If	
			 Set oWsh=CreateObject("WScript.Shell")
			If Browser("cbn Browser").Page("cbn Page").WebEdit("accountNumberselect").Exist Then
				Browser("cbn Browser").Page("cbn Page").WebEdit("accountNumberselect").Click
				oWsh.sendkeys trim(Data("securityaccount"))
				wait 1
				oWsh.sendkeys "{TAB}"
			Else
				Call FNC_captureScreenShotComponent(False,"accountNumber webedit should be Displayed","accountNumber webedit is  Displayed") 
			End If
			If Browser("cbn Browser").Page("cbn Page").WebTable("Alternatives").Exist Then
				Call FNC_captureScreenShotComponent(True,"Alternatives webtable should be Displayed","Alternatives webtable is  Displayed")
			Else
				Call FNC_captureScreenShotComponent(False,"Alternatives webtable should be Displayed","Alternatives webtable is  not Displayed")
			End If 
		Else
			If Browser("cbn Browser").Page("cbn Page").Link("resultaat").Exist Then
					Browser("cbn Browser").Page("cbn Page").Link("resultaat").Click
				Else
					Call FNC_captureScreenShotComponent(False,"resultaat link should be Displayed","resultaat link is not Displayed") 
			 End If	
			 Set oWsh=CreateObject("WScript.Shell")
			If Browser("cbn Browser").Page("cbn Page").WebEdit("accountNumberselect").Exist Then
				Browser("cbn Browser").Page("cbn Page").WebEdit("accountNumberselect").Click
				oWsh.sendkeys Data("securityaccount")
				wait 1
				oWsh.sendkeys "{TAB}"
			Else
			Call FNC_captureScreenShotComponent(False,"accountNumber webedit should be Displayed","accountNumber webedit is  Displayed") 
			End If
			If Browser("cbn Browser").Page("cbn Page").WebTable("Alternatieve beleggingen").Exist Then
				Browser("cbn Browser").Page("cbn Page").WebTable("Alternatieve beleggingen").highlight
				Call FNC_captureScreenShotComponent(True,"Alternatieve beleggingen webtable should be Displayed","Alternatieve beleggingen webtable is  Displayed")
			Else
				Call FNC_captureScreenShotComponent(False,"Alternatieve beleggingen webtable should be Displayed","Alternatieve beleggingen webtable is  not Displayed")
			End If
	
		End If
End Function

Function FNC_SeachAccount_ENG()
	Dim BasePage, objAcct, AccountList, AcctIdx, AcctTitle, AcctText
	If Browser("cbn Browser").Page("cbn Page").Link("EN").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("EN").Click
	Else
		Call FNC_captureScreenShotComponent(False,"EN Link should be displayed successfully","EN Link is not displayed successfully") 
	End If
	
	If Browser("cbn Browser").Page("cbn Page").Link("EngLink").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("EngLink").Click
	Else
		Call FNC_captureScreenShotComponent(False,"EngLink  should be displayed successfully","EngLink is not displayed successfully") 
	End If
	Set BasePage = Browser("Accounts Overview").Page("Accounts Overview")
	Set objAcct = Description.Create() 
	objAcct("micClass").Value = "WebElement"
	objAcct("class").Value = "mcf-subcontent mcf-account mcf-tl mcf-apub" 
	objAcct("html tag").Value = "LI"
	Wait 2,500
	AccountList = BasePage.ChildObjects(objAcct).Count
	For AcctIdx = 0 To AccountList-1
		AcctTitle = BasePage.ChildObjects(objAcct)(AcctIdx).GetROProperty("title")
		AcctText = BasePage.ChildObjects(objAcct)(AcctIdx).GetROProperty("innertext")
		If AcctTitle = Data("OverviewType") and Instr(1, AcctText,Data("SearchAccountNumber"), vbTextCompare) > 0 Then
			objAcct("innertext").Value = AcctText
            Wait 2,500
			BasePage.WebElement(objAcct).Click
			Wait 5
			Exit For
		End If
	Next
	If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Portefeuille").Exist Then
		Call FNC_captureScreenShotComponent(true,"The Beleggen - Portefeuille  Page should be displaed", "The User is able to see the Beleggen - Portefeuille page successfully")		
	ElseIf Browser("Bij en Afschrijvingen").Page("Bij en Afschrijvingen").WebElement("Overzicht van uw rekening").Exist Then
		Call FNC_captureScreenShotComponent(true,"Bij en Afschrijvinge  Page should be displaed", "The User is able to see  Bij en Afschrijvinge page successfully")		
	ElseIf Browser("cbn Browser").Page("cbn Page").WebElement("Investments - Portfolio").Exist Then
		Call FNC_captureScreenShotComponent(True,"Investments - Portfolio  Page should be displaed","The User is able to see  Investments - Portfolio page successfully") 
	Else
		Call FNC_captureScreenShotComponent(False,"The Beleggen - Portefeuille  Page should be displaed", "The User is not able to see the Beleggen - Portefeuille page successfully")
 	End If	
End Function	

Function FNC_AssetVerificationInPortfolioAnalysis()	
		If trim(Data("EngFlag"))="Y" Then
		If Browser("cbn Browser").Page("cbn Page").Link("portfolio analysis").Exist Then
				Browser("cbn Browser").Page("cbn Page").Link("portfolio analysis").Click
			Else
				Call FNC_captureScreenShotComponent(False,"Investments - Portfolio  Page should be displaed","The User is able to see  Investments - Portfolio page successfully") 
		 End If	
		 Set oWsh=CreateObject("WScript.Shell")
			If Browser("cbn Browser").Page("cbn Page").WebEdit("accountNumberselect").Exist Then
				Browser("cbn Browser").Page("cbn Page").WebEdit("accountNumberselect").Click
				oWsh.sendkeys Data("securityaccount")
				wait 1
				oWsh.sendkeys "{TAB}"
			Else
				Call FNC_captureScreenShotComponent(False,"accountNumber webedit should be Displayed","accountNumber webedit is  Displayed") 
			End If
			If Browser("cbn Browser").Page("cbn Page").WebElement("Portfolio distribution").Exist Then
					Browser("cbn Browser").Page("cbn Page").WebElement("Portfolio distribution").highlight
					Call FNC_captureScreenShotComponent(True,"Portfolio distribution Details should be Displayed","Portfolio distribution Details are displayed") 
			Else
					Call FNC_captureScreenShotComponent(False,"Portfolio distribution Details should be Displayed","Portfolio distribution Details are not displayed") 
			End If	
		 Else
				If  Browser("cbn Browser").Page("cbn Page").Link("portefeuilleanalyse").Exist Then
					 Browser("cbn Browser").Page("cbn Page").Link("portefeuilleanalyse").Click
				Else
					Call FNC_captureScreenShotComponent(False,"portefeuille-analyse Link should be Displayed", "portefeuille-analyse Link is not displayed")
				End If	
				Set oWsh=CreateObject("WScript.Shell")
				If Browser("cbn Browser").Page("cbn Page").WebEdit("accountNumberselect").Exist Then
					Browser("cbn Browser").Page("cbn Page").WebEdit("accountNumberselect").Click
					oWsh.sendkeys Data("securityaccount")
					wait 1
					oWsh.sendkeys "{TAB}"
			 	End If
			 	If Browser("cbn Browser").Page("cbn Page").WebElement("Verdeling portefeuille").Exist Then
					Browser("cbn Browser").Page("cbn Page").WebElement("Verdeling portefeuille").highlight
					Call FNC_captureScreenShotComponent(True,"Verdeling portefeuille Details should be Displayed","Verdeling portefeuille Details are displayed") 
				Else
					Call FNC_captureScreenShotComponent(False,"Verdeling portefeuille Details should be Displayed","Verdeling portefeuille Details are not displayed") 
				End If	
		 	End If
End Function

Function FNC_VerifyingassetclassificationInInvestments()
	If trim(Data("EngFlag"))="Y" Then
	If Browser("cbn Browser").Page("cbn Page").Link("EN").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("EN").Click	
	Else
		Call FNC_captureScreenShotComponent(False,"EN link should be Displayed","EN link  is not Displayed") 
	End If
	If Browser("cbn Browser").Page("cbn Page").Link("EngLink").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("EngLink").Click
	Else
		Call FNC_captureScreenShotComponent(False,"EngLink link should be Displayed","EngLink link  is not Displayed") 
	End If
	If Browser("Tools").Page("Banking - cbn").Link("Manage").Exist Then
		Browser("Tools").Page("Banking - cbn").Link("Manage").Click
	Else
		Call FNC_captureScreenShotComponent(False,"Manage link should be Displayed","Manage link  is not Displayed") 
	End If
	

	If Browser("Tools").Page("Manage").WebElement("View all your products").Exist Then
		Browser("Tools").Page("Manage").WebElement("View all your products").Click
	Else
		Call FNC_captureScreenShotComponent(False,"View all your products link should be Displayed","View all your products link  is not Displayed") 
	End If
	If Browser("cbn Browser").Page("cbn Page").WebTable("invsetmenttable_eng").Exist Then
			Set objname=Browser("cbn Browser").Page("cbn Page").WebTable("invsetmenttable_eng")
		    acctext=Data("securityaccount")
		    imageclickflag = "0"
		    Rc = objname.RowCount
			    For i = 1 To Rc Step 1
				    If imageclickflag = "0" Then
				   		Cc = objname.ColumnCount(i)
				        For j = 1 To Cc Step 1
				            cellval=objname.GetCellData(i,j)
				            If strcomp(acctext,cellval) = 0 Then
				                objname.ChildItem(i,j+5,"Image",0).click
				                wait 2
				                imageclickflag = 1
				                Exit for
				            End If
				        Next 
					Else
						Exit for
					End If	
			 	Next 	
		Else
			Call FNC_captureScreenShotComponent(False,"investmenttable should be Displayed","investmenttable  is not Displayed") 
		End If
		If Browser("cbn Browser").Page("cbn Page").WebElement("Productdetails_eng").Exist Then
			Call FNC_captureScreenShotComponent(True,"Productdetails should be Displayed","Productdetails  are  Displayed") 
			Exit function
		Else
			Call FNC_captureScreenShotComponent(False,"Productdetails should be Displayed","Productdetails  are not Displayed") 
			Exit function
		End If
	Else
		If Browser("cbn Browser").Page("cbn Page").Link("Beheer").Exist Then
			Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
		Else
			Call FNC_captureScreenShotComponent(False,"Beheer link should be Displayed","Beheer link  is not Displayed") 
		End If
		If Browser("Beheer").Page("Beheer").Link("Al uw producten op een").Exist Then
			Browser("Beheer").Page("Beheer").Link("Al uw producten op een").Click
		Else
			Call FNC_captureScreenShotComponent(False,"Al uw producten op een link should be Displayed","Al uw producten op een link  is not Displayed") 
		End If
		If Browser("cbn Browser").Page("cbn Page").WebTable("investmenttable").Exist Then
			Set objname=Browser("cbn Browser").Page("cbn Page").WebTable("investmenttable")
		    acctext=Data("securityaccount")
		     imageclickflag = "0"
		    Rc = objname.RowCount
			    For i = 1 To Rc Step 1
			    	If imageclickflag = "0" Then
				    	Cc = objname.ColumnCount(i)
				        For j = 1 To Cc Step 1
				            cellval=objname.GetCellData(i,j)
				            If strcomp(acctext,cellval) = 0 Then
				                objname.ChildItem(i,j+5,"Image",0).click
				                wait 2
				                imageclickflag = "1"
				                Exit for
				            End If
				        Next
					End If 
			 	Next 	
		Else
			Call FNC_captureScreenShotComponent(False,"investmenttable should be Displayed","investmenttable  is not Displayed") 
		End If		
		If Browser("cbn Browser").Page("cbn Page").WebElement("Productdetails").Exist Then
			Call FNC_captureScreenShotComponent(True,"Productdetails should be Displayed","Productdetails  are  Displayed") 
			Exit function
		Else
			Call FNC_captureScreenShotComponent(False,"Productdetails should be Displayed","Productdetails  are not Displayed") 
			Exit function
		End If
	End If
End Function


'Function to logout from Classic IB application
Function FNC_ClassicIB_LogOut()
	If Browser("cbn Browser").Page("cbn Page").Link("Logout").Exist(2) then
	   Browser("cbn Browser").Page("cbn Page").Link("Logout").Click
	ElseIf Browser("Bankmail").Page("Bankmail").Link("Log uit").Exist(2) then
		Browser("Bankmail").Page("Bankmail").Link("Log uit").Click
	ElseIf Browser("Actielijst").Page("Actielijst").Link("Log uit").Exist(2) Then
	    Browser("Actielijst").Page("Actielijst").Link("Log uit").click   
	ElseIf Browser("Beheer").Page("Beheer").Link("Log uit").Exist(2) Then
	    Browser("Beheer").Page("Beheer").Link("Log uit").Click
	ElseIf Browser("Overboeken").Page("Overboeken").Link("Log uit").Exist(2) Then
		Browser("Overboeken").Page("Overboeken").Link("Log uit").Click
	ElseIf Browser("cbn Browser").Page("cbn Page").Link("Log off").Exist(2) Then
		Browser("cbn Browser").Page("cbn Page").Link("Log off").Click	
    End if  
	wait 2
	Browser("cbn Browser").Page("cbn Page").Sync
	If Browser("cbn Browser").Page("cbn Page").Link("Logout").Exist Then
		Call FNC_captureScreenShotComponent(false,"The User should logout successfully","The User is not loged out successfully") 
	Else
		Call FNC_captureScreenShotComponent(true,"The User should logout successfully","The User is loged out successfully") 
	End If
	If Browser("cbn Browser").Page("cbn Page").Link("Log in").Exist Then
		SystemUtil.CloseProcessByName("FIREFOX.EXE")
		SystemUtil.CloseProcessByName("CHROME.EXE")
	End If 
End Function

Function FNC_IB_Login()	

Select Case App_BROWSER
	Case "IE" 
		SystemUtil.Run "iexplore.exe",Environment("DEMO_APP_URL"),"","","3"
	Case "FF" 
		SystemUtil.Run "firefox.exe",Environment("DEMO_APP_URL"),"","","3"
	Case "GC" 
		SystemUtil.Run "C:\Program Files\Google\Chrome\Application\chrome.exe",Environment("DEMO_APP_URL"),"","","3"
	Case Else	
End Select	

While Browser("Prive - cbn - de").Dialog("Windows Security").Exist
	Browser("Prive - cbn - de").Dialog("Windows Security").WinEdit("UserName").Set Environment("DEMO_SEQ_USER")
  Browser("Prive - cbn - de").Dialog("Windows Security").WinEdit("Password").Set Environment("DEMO_SEQ_PASSWORD")
  wait 1
  Browser("Prive - cbn - de").Dialog("Windows Security").WinButton("OK").Click
  wait 1
Wend

If Browser("Prive - cbn - de").Page("Prive - cbn_2").Link("ja, accepteer cookies").Exist(5) Then
	Browser("Prive - cbn - de").Page("Prive - cbn_2").Link("ja, accepteer cookies").Click
End If

If Browser("Prive - cbn - de").Page("Prive - cbn_4").WebElement("log in").Exist(5) Then
	Browser("Prive - cbn - de").Page("Prive - cbn_4").WebElement("log in").Click
End If

If  Browser("Prive - cbn - de").Page("Prive - cbn").Link("Naar inloggen met code").Exist(5) Then
	Browser("Prive - cbn - de").Page("Prive - cbn").Link("Naar inloggen met code").Click
End If

Browser("Prive - cbn - de").Page("Prive - cbn").WebEdit("accountnumberInput").Set Data("Account_Number")
Browser("Prive - cbn - de").Page("Prive - cbn").WebEdit("cardnumberInput").Set Data("Card_No")
call GEN_CreateScreenShot (micDone, "login page")
Setting.WebPackage("ReplayType") = 2

Browser("Prive - cbn - de").Page("Prive - cbn_2").WebEdit("login-pincode-0").Set Data("PIN_01")
wait 1
Browser("Prive - cbn - de").Page("Prive - cbn_2").WebEdit("login-pincode-1").Set Data("PIN_02")
Browser("Prive - cbn - de").Page("Prive - cbn_2").WebEdit("login-pincode-2").Set Data("PIN_03")
Browser("Prive - cbn - de").Page("Prive - cbn_2").WebEdit("login-pincode-3").Click
wait 1
Set objKey = CreateObject("WScript.Shell")
objKey.SendKeys Data("PIN_04")
wait 1
objKey.SendKeys Data("PIN_05")
wait 1
Browser("Prive - cbn - de").Page("Prive - cbn").WebButton("log in").Click
wait 5
Browser("Prive - cbn - de").Page("Prive - cbn_3").Sync
HomepageCheck = Browser("Prive - cbn - de").Page("Prive - cbn_3").WebElement("nieuwe overboeking").CheckProperty ("innerhtml", "nieuwe overboeking")

If Browser("Prive - cbn - de").Page("Prive - cbn_2").Link("ja, accepteer cookies").Exist(5) Then
	Browser("Prive - cbn - de").Page("Prive - cbn_2").Link("ja, accepteer cookies").Click
End If

If HomepageCheck = "True" Then
	call GEN_CreateScreenShot (micPass, "login is successful")	
Else 
  call GEN_CreateScreenShot (micFail, "login is successful")
  ExitTest  
End If

End Function

Function FNC_captureScreenShotComponent(stepstatus,stepname,stepdetails)
	TEST_SCENARIO_NAME = Data("TEST_SCENARIO_NAME")
	screename=TEST_SCENARIO_NAME&"_"&Right("0" & Day(Date), 2) &"_"& Right("0" & Month(Date), 2) & "_" & Right(Year(Date), 2) &"_"&Right("0" & hour(time), 2) & "_" & Right("0" & minute(time), 2) & "_" & Right(second(time), 2)
	Desktop.CaptureBitmap "X:\ATAF\Channels_Services\Result\"&screename&".png",True
	If stepstatus =TRUE Then
	Reporter.ReportEvent micPass,stepname,stepdetails,"X:\ATAF\Channels_Services\Result\"&screename&".png"	
	elseif stepstatus=FALSE then
	Reporter.ReportEvent micFail,stepname,stepdetails,"X:\ATAF\Channels_Services\Result\"&screename&".png"	
	else
	Reporter.ReportEvent micFail,"Invalidstatus","please enter correct status","X:\ATAF\Channels_Services\Result\"&screename&".png"	
	End If	
End Function

Function FNC_Sign_Payment()
	
Setting.WebPackage("ReplayType") = 2
Browser("Prive - cbn - de").Page("Overboeken").WebEdit("identificatiecode-0").Set Data("PIN_01")
Browser("Prive - cbn - de").Page("Overboeken").WebEdit("identificatiecode-1").Set Data("PIN_02")
Browser("Prive - cbn - de").Page("Overboeken").WebEdit("identificatiecode-2").Set Data("PIN_03")
Browser("Prive - cbn - de").Page("Overboeken").WebEdit("identificatiecode-3").Set Data("PIN_04")
Browser("Prive - cbn - de").Page("Overboeken").WebEdit("identificatiecode-4").Set Data("PIN_05")
Browser("Prive - cbn - de").Page("Overboeken").Link("Verzenden").Click
wait 1
call GEN_CreateScreenShot (micDone, "Payment Sign")

End Function

'Function to trim zero in the string passed
Function FNC_ZeroTrimmer(str)
   Dim ch, pos, pt, strValue
	For ch = 1 to Len(str)
		If Not(RegExpTest(0, Mid(str,ch,1))) and IsNumeric(Mid(str,ch,1)) or Mid(str,ch,1) = "."  Then
			pos = ch
			Exit For
		Else
			pos = 0
		End If
	Next
	If pos > 0 Then
		For pt = pos to Len(str)
			strValue = strValue & Mid(str, pt,1)
		Next
	Else
		strValue = ""
	End If
	ZeroTrimmer = strValue
End Function

Function FNC_CaptureDateTimeforFIRE()

 Dim SigninDate,SigninTime,TestCase_ID 
	 SigninDate = Date
	 SigninTime = Time
 Set myxl = createobject("excel.application")
 myxl.Workbooks.Open "Y:\DAT Framework\Fire Data.xls"
 myxl.Application.Visible = true
 set mysheet = myxl.ActiveWorkbook.Worksheets("Sheet1")
 iRows = mysheet.UsedRange.Rows.Count
 For i = 1 To iRows
    TestCase_ID = mysheet.cells(i,1).value
 	If TestCase_ID = Data("TestCase_ID",TestSheetName) Then
 		mysheet.cells(i,2).value = SigninDate
 		mysheet.cells(i,3).value = SigninTime
 	End If
 Next
 myxl.ActiveWorkbook.Save
 myxl.ActiveWorkbook.Close

 End Function
 
 ''Function to find log time details
'Owner :Anji

Function FNC_logtimeDetails()
    Dim logDate,logStarttime,logEndtime
    logDate = Year(Now) & "-" & Right("0" & Month(Now),2)  & "-" & Right("0" & Day(Now),2)
    logStarttime = Right("0" & Hour(Now),2) & ":" & Right("0" & Minute(Now),2)
	Endmin = Right(logStarttime,2) + 5
	HourTime = Left (logStarttime,2)
	If Endmin > 60 Then
		HourTime = left(logStarttime,2) + 1
		Endmin = Endmin - 60
	End If
	If Endmin = 60 Then
		HourTime = HourTime + 1
		Endmin = 0
	End If
	logEndtime = HourTime & ":" & Endmin
	Environment("LogDate") = logDate
	Environment("LogStarttime") = logStarttime
	Environment("LogEndTime") = logEndtime	
End Function


Function FNC_Capture_transaction_ID_Status_cancellation_SO(API_Response, beneficiaryName)

	''Search for the beneficiary name position
	positionofScheduledPaymentbeneficiary = (InStr(API_Response,beneficiaryName))
	'' search for the sourceID position related to this transaction

	Positionoftypeofpayment = (InStr(positionofScheduledPaymentbeneficiary,API_Response,"sourceId"))

	'' search for the start of ID position related to this transaction and set the start position to capture ID
	PositionofpaymentID = (InStr(Positionoftypeofpayment,API_Response,"id1"))
	searchPosinitionofIDend = PositionofpaymentID+10
	PosinitionofIDstart = PositionofpaymentID+6

	'' search for the end of ID position related to this transaction
	PosinitionofIDend = (InStr(searchPosinitionofIDend,API_Response,""""))
	IDPositions = PosinitionofIDend - PosinitionofIDstart

	'' Capture the transaction ID
	TransactionIDforcancellation = (Mid(API_Response,PosinitionofIDstart,IDPositions))
	 Environment("TransactionID_SingleSepa") = TransactionIDforcancellation
	 Environment("getSepaPaymentInstructionV2_id1") = TransactionIDforcancellation
	'msgbox TransactionIDforcancellation

	'' search for the start of status position related to this transaction and set the start position to capture ID
	PositionofStatus = (InStr(Positionoftypeofpayment,API_Response,"status"))
	searchPosinitionofStatusend = PositionofStatus+15
	PosinitionofStatusstart = PositionofStatus+9

	'' search for the end of Status position related to this transaction
	PosinitionofStatusend = (InStr(searchPosinitionofStatusend,API_Response,""""))
	StatusPositions = PosinitionofStatusend - PosinitionofStatusstart

	'' Capture the transaction Status
	Statusforcancellation = (Mid(API_Response,PosinitionofStatusstart,StatusPositions))
	 Environment("PaymentStatus") = Statusforcancellation
	 'MsgBox  Environment("PaymentStatus")
	 
	 '' search for the start of sourceId related to this transaction and set the start position to capture sourceId
	PositionofsourceId = (InStr(Positionoftypeofpayment,API_Response,"sourceId"))
	searchPosinitionofsourceIdend = PositionofsourceId+14
	PosinitionofsourceIdstart = PositionofsourceId+11

	'' search for the end of sourceId position related to this transaction
	PosinitionofsourceIdend = (InStr(searchPosinitionofsourceIdend,API_Response,""""))
	sourceIdPositions = PosinitionofsourceIdend - PosinitionofsourceIdstart

	'' Capture the transaction sourceId
	sourceId = (Mid(API_Response,PosinitionofsourceIdstart,sourceIdPositions))
	Environment("SourceId") = sourceId
	Environment("getSepaPaymentInstructionV2_sourceId") = sourceId
	'msgbox Environment("getSepaPaymentInstructionV2_sourceId")

	'' search for the start of ID2 position related to this transaction and set the start position to capture ID
	PositionofpaymentID2 = (InStr(Positionoftypeofpayment,API_Response,"id2"))
	searchPosinitionofID2end = PositionofpaymentID2+6
	PosinitionofID2start = PositionofpaymentID2+6

	'' search for the end of ID2 position related to this transaction
	PosinitionofID2end = (InStr(searchPosinitionofID2end,API_Response,""""))
	ID2Positions = PosinitionofID2end - PosinitionofID2start

	'' Capture the transaction ID2
	TransactionID2 = (Mid(API_Response,PosinitionofID2start,ID2Positions))
	Environment("TransactionID_2") = TransactionID2

	'' search for the start of ID3 position related to this transaction and set the start position to capture ID
	PositionofpaymentID3 = (InStr(Positionoftypeofpayment,API_Response,"id3"))
	searchPosinitionofID3end = PositionofpaymentID3+6
	PosinitionofID3start = PositionofpaymentID3+6

	'' search for the end of ID3 position related to this transaction
	PosinitionofID3end = (InStr(searchPosinitionofID3end,API_Response,""""))
	ID3Positions = PosinitionofID3end - PosinitionofID3start

	'' Capture the transaction ID3
	TransactionID3 = (Mid(API_Response,PosinitionofID3start,ID3Positions))
	Environment("TransactionID_3") = TransactionID3
End Function

Function FNC_Capture_MutationDetails(API_Response, MutationCode)

''Search for the MutationCode position
positionofMutationCode = (InStr(API_Response,MutationCode))
'' search for the name position related to this transaction
'msgbox positionofMutationCode
PositionofActionName = (InStr(positionofMutationCode-50,API_Response,"name"))

searchPosinitionofActionNameend = PositionofActionName+10
PositionofActionNamestart = PositionofActionName+7

PosinitionofActionNameend = (InStr(searchPosinitionofActionNameend,API_Response,""""))
StatusPositions = PosinitionofActionNameend - PositionofActionNamestart

'' Capture the ActionName
ActionNameValue = (Mid(API_Response,PositionofActionNamestart,StatusPositions))
 Environment("ActionNameValue") = ActionNameValue
 
'msgbox ActionNameValue

End Function

Function FNC_Capture_GetContractsV2Details(API_Response, ProductGroups)

	''Search for the ProductGroups position
	positionofProductGroups = (InStr(API_Response,ProductGroups))
	'' search for the name position related to this transaction
	'msgbox positionofProductGroups
	PositionofIbanNumber = (InStr(positionofProductGroups-80,API_Response,"accountNumber"))

	searchPositionofIbanNumberend = PositionofIbanNumber+33
	PositionofIbanNumberstart = PositionofIbanNumber+16

	PosinitionofIbanNumberend = (InStr(searchPositionofIbanNumberend,API_Response,""""))
	StatusPositions = PosinitionofIbanNumberend - PositionofIbanNumberstart

	'' Capture the Iban account number
	IbanNumber = (Mid(API_Response,PositionofIbanNumberstart,StatusPositions))
	 Environment("IbanNumber") = IbanNumber
	 
	'msgbox IbanNumber

End Function

Function FNC_ValidateIban (accountnumber)
	If len(accountnumber) =  18 Then
		If Isnumeric(Left(accountnumber,2)) = false Then
			validateIban=true
		Else
			 validateIban= false		
		End If
	Else
			ValidateIban = false	
	End If
End Function


Function FNC_Capture_transaction_ID_Status_cancellation_Finbox(API_Response, amount)

	''Search for the beneficiary name position
	positionofScheduledPaymentbeneficiary = (InStr(API_Response,amount))
	'' search for the sourceID position related to this transaction
	
	Positionoftypeofpayment = (InStr(positionofScheduledPaymentbeneficiary,API_Response,"sourceId"))
	
	'' search for the start of ID position related to this transaction and set the start position to capture ID
	PositionofpaymentID = (InStr(Positionoftypeofpayment,API_Response,"id1"))
	searchPosinitionofIDend = PositionofpaymentID+10
	PosinitionofIDstart = PositionofpaymentID+6
	
	'' search for the end of ID position related to this transaction
	PosinitionofIDend = (InStr(searchPosinitionofIDend,API_Response,""""))
	IDPositions = PosinitionofIDend - PosinitionofIDstart
	
	'' Capture the transaction ID
	TransactionIDforcancellation = (Mid(API_Response,PosinitionofIDstart,IDPositions))
	 Environment("TransactionID_SingleSepa") = TransactionIDforcancellation
	 Environment("getSepaPaymentInstructionV2_id1") = TransactionIDforcancellation
	'msgbox TransactionIDforcancellation
	
	'' search for the start of status position related to this transaction and set the start position to capture ID
	PositionofStatus = (InStr(Positionoftypeofpayment,API_Response,"status"))
	searchPosinitionofStatusend = PositionofStatus+15
	PosinitionofStatusstart = PositionofStatus+9
	
	'' search for the end of Status position related to this transaction
	PosinitionofStatusend = (InStr(searchPosinitionofStatusend,API_Response,""""))
	StatusPositions = PosinitionofStatusend - PosinitionofStatusstart
	
	'' Capture the transaction Status
	Statusforcancellation = (Mid(API_Response,PosinitionofStatusstart,StatusPositions))
	 Environment("PaymentStatus") = Statusforcancellation
	 'MsgBox  Environment("PaymentStatus")
	
	 PositionofsourceId = (InStr(Positionoftypeofpayment,API_Response,"sourceId"))
	searchPosinitionofsourceIdend = PositionofsourceId+14
	PosinitionofsourceIdstart = PositionofsourceId+11
	
	'' search for the end of sourceId position related to this transaction
	PosinitionofsourceIdend = (InStr(searchPosinitionofsourceIdend,API_Response,""""))
	sourceIdPositions = PosinitionofsourceIdend - PosinitionofsourceIdstart
	
	'' Capture the transaction sourceId
	sourceId = (Mid(API_Response,PosinitionofsourceIdstart,sourceIdPositions))
	Environment("SourceId") = sourceId
	Environment("getSepaPaymentInstructionV2_sourceId") = sourceId

End Function


Function FNC_Capture_transaction_ID_Status_cancellation(API_Response, beneficiaryName)

	''Search for the beneficiary name position
	positionofScheduledPaymentbeneficiary = (InStr(API_Response,beneficiaryName))
	'' search for the sourceID position related to this transaction
	
	Positionoftypeofpayment = (InStr(positionofScheduledPaymentbeneficiary,API_Response,"sourceId"))
	
	'' search for the start of ID position related to this transaction and set the start position to capture ID
	PositionofpaymentID = (InStr(Positionoftypeofpayment,API_Response,"id1"))
	searchPosinitionofIDend = PositionofpaymentID+10
	PosinitionofIDstart = PositionofpaymentID+6
	
	'' search for the end of ID position related to this transaction
	PosinitionofIDend = (InStr(searchPosinitionofIDend,API_Response,""""))
	IDPositions = PosinitionofIDend - PosinitionofIDstart
	
	'' Capture the transaction ID
	TransactionIDforcancellation = (Mid(API_Response,PosinitionofIDstart,IDPositions))
	 Environment("TransactionID_SingleSepa") = TransactionIDforcancellation
	 Environment("getSepaPaymentInstructionV2_id1") = TransactionIDforcancellation
	'msgbox TransactionIDforcancellation
	
	'' search for the start of status position related to this transaction and set the start position to capture ID
	PositionofStatus = (InStr(Positionoftypeofpayment,API_Response,"status"))
	searchPosinitionofStatusend = PositionofStatus+15
	PosinitionofStatusstart = PositionofStatus+9
	
	'' search for the end of Status position related to this transaction
	PosinitionofStatusend = (InStr(searchPosinitionofStatusend,API_Response,""""))
	StatusPositions = PosinitionofStatusend - PosinitionofStatusstart
	
	'' Capture the transaction Status
	Statusforcancellation = (Mid(API_Response,PosinitionofStatusstart,StatusPositions))
	 Environment("PaymentStatus") = Statusforcancellation
	 'MsgBox  Environment("PaymentStatus")
	
	 '' search for the start of sourceId related to this transaction and set the start position to capture sourceId
	PositionofsourceId = (InStr(Positionoftypeofpayment,API_Response,"sourceId"))
	searchPosinitionofsourceIdend = PositionofsourceId+14
	PosinitionofsourceIdstart = PositionofsourceId+11
	
	'' search for the end of sourceId position related to this transaction
	PosinitionofsourceIdend = (InStr(searchPosinitionofsourceIdend,API_Response,""""))
	sourceIdPositions = PosinitionofsourceIdend - PosinitionofsourceIdstart
	
	'' Capture the transaction sourceId
	sourceId = (Mid(API_Response,PosinitionofsourceIdstart,sourceIdPositions))
	Environment("SourceId") = sourceId
	Environment("getSepaPaymentInstructionV2_sourceId") = sourceId
	'msgbox Environment("getSepaPaymentInstructionV2_sourceId")
	
	'' search for the start of ID2 position related to this transaction and set the start position to capture ID
	PositionofpaymentID2 = (InStr(Positionoftypeofpayment,API_Response,"id2"))
	searchPosinitionofID2end = PositionofpaymentID2+6
	PosinitionofID2start = PositionofpaymentID2+6
	
	'' search for the end of ID2 position related to this transaction
	PosinitionofID2end = (InStr(searchPosinitionofID2end,API_Response,""""))
	ID2Positions = PosinitionofID2end - PosinitionofID2start
	
	'' Capture the transaction ID2
	TransactionID2 = (Mid(API_Response,PosinitionofID2start,ID2Positions))
	'Environment("TransactionID_2") = TransactionID2
	
	'' search for the start of ID3 position related to this transaction and set the start position to capture ID
	PositionofpaymentID3 = (InStr(Positionoftypeofpayment,API_Response,"id3"))
	searchPosinitionofID3end = PositionofpaymentID3+6
	PosinitionofID3start = PositionofpaymentID3+6
	
	'' search for the end of ID3 position related to this transaction
	PosinitionofID3end = (InStr(searchPosinitionofID3end,API_Response,""""))
	ID3Positions = PosinitionofID3end - PosinitionofID3start
	
	'' Capture the transaction ID3
	TransactionID3 = (Mid(API_Response,PosinitionofID3start,ID3Positions))
	'Environment("TransactionID_3") = TransactionID3
End Function


Function FNC_GetIdforSEPAGOV (API_Response)
	PositionofId = (InStr(1,API_response,"NLGOV"))
	PositionofIdStart = PositionofId+270
	SearchEndofId = PositionofId+300
	'' search for the end of End date  position 
	PositionofEndId = (InStr(SearchEndofId,API_response,""""))
	IdPositions = PositionofEndId - PositionofIdStart
	'' Capture the End date
	Id = Mid(API_response,PositionofIdStart,IdPositions)
	Environment("Id") = Id
End Function

Function FNC_Capture_GetPaymentModels(API_Response,Searchitem)
	If Data("alias") = "" Then
		positionofFirstPaymentModelID= (InStr(API_Response,"id"))
		positionofFirstPaymentModelIDstart = positionofFirstPaymentModelID+4
		positionofFirstPaymentModelIDend = (Instr(positionofFirstPaymentModelIDstart,API_Response,","))
		StatusPositions = positionofFirstPaymentModelIDend - positionofFirstPaymentModelIDstart
		PaymentModelId = (Mid(API_Response,positionofFirstPaymentModelIDstart,StatusPositions))
		Environment("FirstPaymentModelId") = PaymentModelId
		
	Else 
		Searchitem = Data("alias")
		PositionOfAlias = (InStr(API_Response,Searchitem))
		PositionOfAliasEnd = PositionOfAlias + 11
		PositionOfAliasStart = PositionOfAlias -2
		PositionOfAliasEndActual = (InStr(PositionOfAliasEnd,API_Response,""""))
		AliasPositions = PositionOfAliasEndActual - PositionOfAliasStart
		Aliasname = (Mid(API_Response,PositionOfAliasStart,AliasPositions))
		If Left(Aliasname,1) <> "" and right(Aliasname,1) <> "" Then
			Reporter.ReportEvent micPass,"No spaces should be present","No spaces are present in Alias name"				    
		Else
			Reporter.ReportEvent micFail, "No spaces should be present","spaces are present in Alias name"			
		End If

	End If
End Function

Function FNC_getTimeInMillisec_StartDate()
	Dte = DateAdd("d",1,Now())
	milliSecs_st = DateDiff("s", "01/01/1970 00:00:00", Dte) * 1000 + Timer * 1000 mod 1000	
	FNC_getTimeInMillisec_StartDate = milliSecs_st	
End Function

Function FNC_getTimeInMillisec_EndDate()
	Dte = DateAdd("yyyy",2,Now())
	milliSecs_ed = DateDiff("s", "01/01/1970 00:00:00", Dte) * 1000 + Timer * 1000 mod 1000	 
	FNC_getTimeInMillisec_EndDate = milliSecs_ed
End Function

Function FNC_Capture_SignItemDetails(API_Response, beneficiaryName)

''Search for the beneficiary name position
positionofSignItemPaymentbeneficiary = (InStr(API_Response,beneficiaryName))

If positionofSignItemPaymentbeneficiary > 2500 Then
	Stat = positionofSignItemPaymentbeneficiary - 2700
Else 
	Stat = 1
End If
'' search for the sourceID position related to this transaction

PositionofSourceID = (InStr(Stat,API_Response,"sourceId"))
PositionofstartSourceID = PositionofSourceID+11
SearchEndofSourceID = PositionofSourceID+12
'' search for the end of SourceID  position related to this transaction
PositionofEndSourceID = (InStr(SearchEndofSourceID,API_Response,""""))
SourceIDPositions = PositionofEndSourceID - PositionofstartSourceID
'' Capture the SourceID
SignItemSourceID = (Mid(API_Response,PositionofstartSourceID,SourceIDPositions))
Environment("signItem_sourceId") = SignItemSourceID

''Capture Item ID
PositionofItemID = (InStr(Stat,API_Response,"itemId"))
PositionofstartItemID = PositionofItemID+9
SearchEndofItemID = PositionofItemID+15
'' search for the end of ItemID  position related to this transaction
PositionofEndItemID = (InStr(SearchEndofItemID,API_Response,""""))
ItemIDPositions = PositionofEndItemID - PositionofstartItemID
'' Capture the ItemID
SignItemItemID = (Mid(API_Response,PositionofstartItemID,ItemIDPositions))
Environment("SignItemItemID") = SignItemItemID

''Capture indicationUserHasSigned value
PositionofindicationUserHasSignedID = (InStr(positionofSignItemPaymentbeneficiary,API_Response,"indicationUserHasSigned"))
PositionofstartindicationUserHasSignedID = PositionofindicationUserHasSignedID + 25
SearchEndofindicationUserHasSignedID = PositionofindicationUserHasSignedID + 29
'' search for the end of ItemID  position related to this transaction
PositionofEndIindicationUserHasSignedID = (InStr(SearchEndofindicationUserHasSignedID,API_Response,""""))

''PositionofEndIindicationUserHasSignedID = (InStr(SearchEndofindicationUserHasSignedID,API_Response,""""))
indicationUserHasSignedIDPositions = PositionofEndIindicationUserHasSignedID - (PositionofstartindicationUserHasSignedID+1)
'' Capture the indicationUserHasSigned
SignItemindicationUserHasSigned = (Mid(API_Response,PositionofstartindicationUserHasSignedID,indicationUserHasSignedIDPositions))

Environment("SignItemindicationUserHasSigned") = SignItemindicationUserHasSigned

''Capture deviceType value
PositionofdeviceTypeID = (InStr(Stat,API_Response,"deviceType"))
PositionofstartdeviceTypeID = PositionofdeviceTypeID + 13
SearchEndofdeviceTypeID = PositionofdeviceTypeID + 17
'' search for the end of ItemID  position related to this transaction
PositionofEndIdeviceTypeID = (InStr(SearchEndofdeviceTypeID,API_Response,""""))

''PositionofEndIdeviceTypeID = (InStr(SearchEndofdeviceTypeID,API_Response,""""))
deviceTypeIDPositions = PositionofEndIdeviceTypeID - (PositionofstartdeviceTypeID)
'' Capture the deviceType
SignItemdeviceType = (Mid(API_Response,PositionofstartdeviceTypeID,deviceTypeIDPositions))

Environment("SignItemdeviceType") = SignItemdeviceType
''Capture connectionType value
PositionofconnectionTypeID = (InStr(Stat,API_Response,"connectionType"))
PositionofstartconnectionTypeID = PositionofconnectionTypeID + 17
SearchEndofconnectionTypeID = PositionofconnectionTypeID + 20
'' search for the end of ItemID  position related to this transaction
PositionofEndIconnectionTypeID = (InStr(SearchEndofconnectionTypeID,API_Response,""""))

''PositionofEndIconnectionTypeID = (InStr(SearchEndofconnectionTypeID,API_Response,""""))
connectionTypeIDPositions = PositionofEndIconnectionTypeID - (PositionofstartconnectionTypeID)
'' Capture the connectionType
SignItemconnectionType = (Mid(API_Response,PositionofstartconnectionTypeID,connectionTypeIDPositions))
Environment("SignItemconnectionType") = SignItemconnectionType

''Capture possibleCosigners value
PositionofpossibleCosignersID = (InStr(Stat,API_Response,"possibleCosigners"))
PositionofstartpossibleCosignersID = PositionofpossibleCosignersID + 19
SearchEndofpossibleCosignersID = PositionofpossibleCosignersID + 23
'' search for the end of ItemID  position related to this transaction
PositionofEndIpossibleCosignersID = (InStr(SearchEndofpossibleCosignersID,API_Response,""""))

''PositionofEndIpossibleCosignersID = (InStr(SearchEndofpossibleCosignersID,API_Response,""""))
possibleCosignersIDPositions = PositionofEndIpossibleCosignersID - (PositionofstartpossibleCosignersID+1)
'' Capture the possibleCosigners
SignItempossibleCosigners = (Mid(API_Response,PositionofstartpossibleCosignersID,possibleCosignersIDPositions))
Environment("SignItempossibleCosigners") = SignItempossibleCosigners

End Function


Function FNC_getLimit_Status(API_response,statusCode)

If Data("Status")= "EXPIRED" Then
	PositionofCardStatus = (InStr(1,API_response,"EXPIRED"))
	'' Capture the CardStatus 
	Environment("CardStatus") = (Mid(API_response,PositionofCardStatus,7))
	
End If

If Data("Status")= "ACTIVE" Then
	PositionofCardStatus = (InStr(1,API_response,"ACTIVE"))
	'' Capture the CardStatus 
	Environment("CardStatus") = (Mid(API_response,PositionofCardStatus,6))
	
	End If

'' Capture the iBAN number

PositionofStartiBANNumber = (InStr(1,API_response,"ibanNumber"))
PositionofEndiBANNumber = PositionofStartiBANNumber+13
Environment("iBANNumber") = (Mid(API_response,PositionofEndiBANNumber,18))
	

	
	PositionofstartATMIndicator = (InStr(PositionofCardStatus,API_response,"isATMLimitChangeAllowed"))
	PositionofendATMIndicator = PositionofstartATMIndicator+25

'' Capture the ATM indicator

Environment("indicatorATMLimit") = (Mid(API_response,PositionofendATMIndicator,5))

PositionofstartPOSIndicator = (InStr(PositionofstartATMIndicator,API_response,"isPOSLimitChangeAllowed"))
PositionofendPOSIndicator = PositionofstartPOSIndicator+25

''' Capture the POS indicator

Environment("indicatorPOSLimit") = (Mid(API_response,PositionofendPOSIndicator,5))

PositionofstartGeoIndicator = (InStr(PositionofstartPOSIndicator,API_response,"isGeoProfileChangeAllowed"))
PositionofendGeoIndicator = PositionofstartGeoIndicator+27

''' Capture the GEO indicator

Environment("indicatorGeoLimit") = (Mid(API_response,PositionofendGeoIndicator,5))

''' Capture the isManageGeoProfileAuthorised

Environment("isManageGeoProfileAuthorised") =trim(split(split(split(API_response,"isManageGeoProfileAuthorised")(1),":")(1),",")(0))

''' Capture the isManageLimitAuthorised
Environment("isManageLimitAuthorised") =trim(split(split(split(API_response,"isManageLimitAuthorised")(1),":")(1),",")(0))

''' Capture the isATMLimitUpdateInProgress
Environment("isATMLimitUpdateInProgress") =trim(split(split(split(API_response,"isATMLimitUpdateInProgress")(1),":")(1),",")(0))

''' Capture the isPOSLimitUpdateInProgress
Environment("isPOSLimitUpdateInProgress") =trim(split(split(split(API_response,"isPOSLimitUpdateInProgress")(1),":")(1),",")(0))


'' Capture the isGeoProfileUpdateInProgress
isGeoProfileUpdateInProgressstart=Instr(1,API_response,"isGeoProfileUpdateInProgress")
isGeoProfileUpdateInProgressvalue=Instr(isGeoProfileUpdateInProgressstart,API_response,":")
isGeoProfileUpdateInProgressvalueStart=isGeoProfileUpdateInProgressvalue+1
isGeoProfileUpdateInProgressvalueEnd=Instr(isGeoProfileUpdateInProgressvalueStart,API_response,"}")
isGeoProfileUpdateInProgressvalueMain=isGeoProfileUpdateInProgressvalueEnd-isGeoProfileUpdateInProgressvalueStart
isGeoProfileUpdateInProgressvalueFinal=Mid(API_response,isGeoProfileUpdateInProgressvalueStart,isGeoProfileUpdateInProgressvalueMain)
Environment("isGeoProfileUpdateInProgress")=isGeoProfileUpdateInProgressvalueFinal

'''' Capture the GeoProfile
'
If Data("duration_type") <> "" Then
	If  Data("validGeoProfileTypes_1") = "EUROPE" Then
		PositionofStartGeoProfileTypes= (InStr(1,API_response,"type"))	
		PositionofEndGeoProfileTypes= PositionofStartGeoProfileTypes+7
		Environment("GeoProfileTypes") = (Mid(API_response,PositionofEndGeoProfileTypes,len(Data("duration_type"))))
	End If
Else
	Reporter.ReportEvent micFail,"Check for duration_type input in test data"
End If

If Data("duration_type") <> "" Then
	If Data("validGeoProfileTypes_2") = "WORLD" Then
         If Data("duration_type") = "PERMANENT" Then
     	    PositionofStartGeoProfileTypes= (InStr(1,API_response,"type"))	
	        PositionofEndGeoProfileTypes= PositionofStartGeoProfileTypes+7
	        Environment("GeoProfileTypes") = (Mid(API_response,PositionofEndGeoProfileTypes,len(Data("duration_type"))))
         ElseIf Data("duration_type") = "TEMPORARY" Then
         	PositionofStartOfstartDate= (InStr(1,API_response,"startDate"))	
         	PositionofENDOfstartDate= PositionofStartOfstartDate+11
	        Environment("StartDate") = (Mid(API_response,PositionofENDOfstartDate,13))
			         	
         	PositionofStartOfendDate= (InStr(1,API_response,"endDate"))	
         	PositionofENDOfendDate= PositionofStartOfendDate+9
	        Environment("EndDate") = (Mid(API_response,PositionofENDOfendDate,13))
	        
			PositionofEndGeoProfileTypes= PositionofStartOfendDate+31
	        Environment("GeoProfileTypes") = (Mid(API_response,PositionofEndGeoProfileTypes,len(Data("duration_type"))))
	End If
End If        
Else 
	Reporter.ReportEvent micFail,"Check for duration_type input in test data"
End If

If CInt(statusCode) = CInt(Data("StatusCode")) Then
Reporter.ReportEvent micPass,"getCardDetails ", " API Service Status : " & Data("StatusCode")
	Reporter.ReportEvent micPass,"getCardDetails ", " AccountNumber : " & Data("AccountNumber")
	Reporter.ReportEvent micPass,"getCardDetails ", " CardNumber : " & Data("CardNumber")
	Reporter.ReportEvent micPass,"getCardDetails ", " iBAN Number : " & Environment("iBANNumber")
	Reporter.ReportEvent micPass,"getCardDetails ", " indicator ATM limit: " & Environment("indicatorATMLimit")
	Reporter.ReportEvent micPass,"getCardDetails ", " indicator POS limit: " & Environment("indicatorPOSLimit")
	Reporter.ReportEvent micPass,"getCardDetails ", " IndicatorGEOLimit  : " & Environment("indicatorGeoLimit")
	Reporter.ReportEvent micPass,"getCardDetails ", " isManageGeoProfileAuthorised : " & Environment("isManageGeoProfileAuthorised")
	Reporter.ReportEvent micPass,"getCardDetails ", " isManageLimitAuthorised : " & Environment("isManageLimitAuthorised")
	Reporter.ReportEvent micPass,"getCardDetails ", " isATMLimitUpdateInProgress : " & Environment("isATMLimitUpdateInProgress")
	Reporter.ReportEvent micPass,"getCardDetails ", " isPOSLimitUpdateInProgress : " & Environment("isPOSLimitUpdateInProgress")
	Reporter.ReportEvent micPass,"getCardDetails ", " isGeoProfileUpdateInProgress : " & Environment("isGeoProfileUpdateInProgress")
	Reporter.ReportEvent micPass,"getCardDetails ", " GeoProfile Type is : " & Environment("GeoProfileTypes")
	Reporter.ReportEvent micPass,"getCardDetails ", " Card Status should not be null and " & "The Card status is: " & Environment("CardStatus")
	If Data("duration_type") = "TEMPORARY" Then
		Reporter.ReportEvent micPass,"getCardDetails ", " Start Date : " & Environment("StartDate")
	Reporter.ReportEvent micPass,"getCardDetails ", "  End Date : " & Environment("EndDate")
	End If	
Else
	Reporter.ReportEvent micFail,"API Service Status",CInt(Data("StatusCode"))
	Reporter.ReportEvent micFail,"Check for duration_type input in test data"
End If
End Function


Function FNC_getLimit_StatusBlocked(API_response,statusCode)

If Data("Status")= "ACTIVE" Then
	PositionofCardStatus = (InStr(1,API_response,"ACTIVE"))
	'' Capture the CardStatus 
	Environment("CardStatus") = (Mid(API_response,PositionofCardStatus,6))
Else 
	PositionofCardStatus = (InStr(1,API_response,"BLOCKED"))
	'' Capture the CardStatus 
	Environment("CardStatus") = (Mid(API_response,PositionofCardStatus,7))
End If

PositionofstartATMIndicator = (InStr(PositionofCardStatus,API_response,"isATMLimitChangeAllowed"))
PositionofendATMIndicator = PositionofstartATMIndicator+25

'' Capture the ATM indicator

Environment("indicatorATMLimit") = (Mid(API_response,PositionofendATMIndicator,5))

PositionofstartPOSIndicator = (InStr(PositionofstartATMIndicator,API_response,"isPOSLimitChangeAllowed"))
PositionofendPOSIndicator = PositionofstartPOSIndicator+25

''' Capture the POS indicator

Environment("indicatorPOSLimit") = (Mid(API_response,PositionofendPOSIndicator,5))

PositionofstartGeoIndicator = (InStr(PositionofstartPOSIndicator,API_response,"isGeoProfileChangeAllowed"))
PositionofendGeoIndicator = PositionofstartGeoIndicator+27

''' Capture the GEO indicator

Environment("indicatorGeoLimit") = (Mid(API_response,PositionofendGeoIndicator,5))

Environment("isManageGeoProfileAuthorised") =trim(split(split(split(API_response,"isManageGeoProfileAuthorised")(1),":")(1),",")(0))

''' Capture the isManageLimitAuthorised
Environment("isManageLimitAuthorised") =trim(split(split(split(API_response,"isManageLimitAuthorised")(1),":")(1),",")(0))

''' Capture the isATMLimitUpdateInProgress
Environment("isATMLimitUpdateInProgress") =trim(split(split(split(API_response,"isATMLimitUpdateInProgress")(1),":")(1),",")(0))

''' Capture the isPOSLimitUpdateInProgress
Environment("isPOSLimitUpdateInProgress") =trim(split(split(split(API_response,"isPOSLimitUpdateInProgress")(1),":")(1),",")(0))

'' Capture the isGeoProfileUpdateInProgress
isGeoProfileUpdateInProgressstart=Instr(1,API_response,"isGeoProfileUpdateInProgress")
isGeoProfileUpdateInProgressvalue=Instr(isGeoProfileUpdateInProgressstart,API_response,":")
isGeoProfileUpdateInProgressvalueStart=isGeoProfileUpdateInProgressvalue+1
isGeoProfileUpdateInProgressvalueEnd=Instr(isGeoProfileUpdateInProgressvalueStart,API_response,"}")
isGeoProfileUpdateInProgressvalueMain=isGeoProfileUpdateInProgressvalueEnd-isGeoProfileUpdateInProgressvalueStart
isGeoProfileUpdateInProgressvalueFinal=Mid(API_response,isGeoProfileUpdateInProgressvalueStart,isGeoProfileUpdateInProgressvalueMain)
Environment("isGeoProfileUpdateInProgress")=isGeoProfileUpdateInProgressvalueFinal

If Data("duration_type") = "PERMANENT" Then
	PositionofStartGeoProfileTypes= (InStr(1,API_response,"type"))	
	PositionofEndGeoProfileTypes= PositionofStartGeoProfileTypes+7
	Environment("GeoProfileTypes") = (Mid(API_response,PositionofEndGeoProfileTypes,len(Data("duration_type"))))
Else
Reporter.ReportEvent micFail,"Check for duration_type input in test data"
End If


If CInt(statusCode) = CInt(Data("StatusCode")) Then
	Reporter.ReportEvent micPass,"getCardDetails ", " API Service Status : " & Data("StatusCode")
	Reporter.ReportEvent micPass,"getCardDetails ", " AccountNumber : " & Data("AccountNumber")
	Reporter.ReportEvent micPass,"getCardDetails ", " CardNumber : " & Data("CardNumber")
	Reporter.ReportEvent micPass,"getCardDetails ", " iBAN Number : " & Environment("iBANNumber")
	Reporter.ReportEvent micPass,"getCardDetails ", " indicator ATM limit: " & Environment("indicatorATMLimit")
	Reporter.ReportEvent micPass,"getCardDetails ", " indicator POS limit: " & Environment("indicatorPOSLimit")
	Reporter.ReportEvent micPass,"getCardDetails ", " IndicatorGEOLimit  : " & Environment("indicatorGeoLimit")
	Reporter.ReportEvent micPass,"getCardDetails ", " isManageGeoProfileAuthorised : " & Environment("isManageGeoProfileAuthorised")
	Reporter.ReportEvent micPass,"getCardDetails ", " isManageLimitAuthorised : " & Environment("isManageLimitAuthorised")
	Reporter.ReportEvent micPass,"getCardDetails ", " isATMLimitUpdateInProgress : " & Environment("isATMLimitUpdateInProgress")
	Reporter.ReportEvent micPass,"getCardDetails ", " isPOSLimitUpdateInProgress : " & Environment("isPOSLimitUpdateInProgress")
	Reporter.ReportEvent micPass,"getCardDetails ", " isGeoProfileUpdateInProgress : " & Environment("isGeoProfileUpdateInProgress")
	Reporter.ReportEvent micPass,"getCardDetails ", " GeoProfile Type is : " & Environment("GeoProfileTypes")
	Reporter.ReportEvent micPass,"getCardDetails ", " Card Status should not be null and " & "The Card status is: " & Environment("CardStatus")
Else
	Reporter.ReportEvent micFail,"API Service Status",CInt(Data("StatusCode"))
	Reporter.ReportEvent micFail,"Check for duration_type input in test data"
End If

End Function



Function FNC_Capture_StatisticsDetails(API_Response)
Dim context,channel,waitingTimeLongestWaitingCustomer,numberCustomersWaiting,averageWaitingTime
Stat = 1

PositionofSourceID = (InStr(Stat,API_Response,"context"))
PositionofstartSourceID = PositionofSourceID+10
SearchEndofSourceID = PositionofSourceID+11
PositionofEndSourceID = (InStr(SearchEndofSourceID,API_Response,""""))
SourceIDPositions = PositionofEndSourceID - PositionofstartSourceID
'' Capture the context
context = (Mid(API_Response,PositionofstartSourceID,SourceIDPositions))
Environment("context") = context

'' search for the channel position related to this transaction
PositionofSourceID = (InStr(Stat,API_Response,"channel"))
PositionofstartSourceID = PositionofSourceID+10
SearchEndofSourceID = PositionofSourceID+11
'' search for the end of channel position related to this transaction
PositionofEndSourceID = (InStr(SearchEndofSourceID,API_Response,""""))
SourceIDPositions = PositionofEndSourceID - PositionofstartSourceID
'' Capture the channel
channel = (Mid(API_Response,PositionofstartSourceID,SourceIDPositions))
Environment("channel") = channel

' search for the waitingTimeLongestWaitingCustomer position related to this transaction
PositionofSourceID = (InStr(Stat,API_Response,"waitingTimeLongestWaitingCustomer"))
PositionofstartSourceID = PositionofSourceID+35
SearchEndofSourceID = PositionofSourceID+34
'' search for the end of waitingTimeLongestWaitingCustomer position related to this transaction
PositionofEndSourceID = (InStr(SearchEndofSourceID,API_Response,""""))
SourceIDPositions = PositionofEndSourceID - PositionofstartSourceID
'' Capture the waitingTimeLongestWaitingCustomer
waitingTimeLongestWaitingCustomer = (Mid(API_Response,PositionofstartSourceID,SourceIDPositions))
Environment("waitingTimeLongestWaitingCustomer") = waitingTimeLongestWaitingCustomer

' search for the numberCustomersWaiting position related to this transaction
PositionofSourceID = (InStr(Stat,API_Response,"numberCustomersWaiting"))
PositionofstartSourceID = PositionofSourceID+24
SearchEndofSourceID = PositionofSourceID+23
'' search for the end of numberCustomersWaiting position related to this transaction
PositionofEndSourceID = (InStr(SearchEndofSourceID,API_Response,""""))
SourceIDPositions = PositionofEndSourceID - PositionofstartSourceID
'' Capture the numberCustomersWaiting
numberCustomersWaiting = (Mid(API_Response,PositionofstartSourceID,SourceIDPositions))
Environment("numberCustomersWaiting") = numberCustomersWaiting

'' search for the averageWaitingTime position related to this transaction
PositionofSourceID = (InStr(Stat,API_Response,"averageWaitingTime"))
PositionofstartSourceID = PositionofSourceID+20
SearchEndofSourceID = PositionofSourceID+19
'' search for the end of averageWaitingTime position related to this transaction
PositionofEndSourceID = (InStr(SearchEndofSourceID,API_Response,"}"))
SourceIDPositions = PositionofEndSourceID - PositionofstartSourceID
'' Capture the averageWaitingTime
averageWaitingTime = (Mid(API_Response,PositionofstartSourceID,SourceIDPositions))
Environment("averageWaitingTime") = averageWaitingTime

End Function

Function FNC_searchItemId(itemId,API_Response)
	If inStr(1,API_Response,itemId)<>"" Then
		itemIdStart=inStr(1,API_Response,itemId)
		itemIdEnd=inStr(itemIdStart,API_Response,",")
		itemIdChar=itemIdEnd-itemIdStart-1
		itemIdMain=Mid (API_Response,itemIdStart,itemIdChar)
		Environment("sepaPaymentInstruction_id")=itemIdMain
	End if
End Function 

Function FNC_searchOrderNumber(API_Response,fundCode)
If inStr(1,API_Response,fundCode)<>"" Then
	funcodestart=inStr(1,API_Response,fundCode)
	ordernumberStart=funcodestart-32
	ordernumberEnd=inStr(ordernumberStart,API_Response,",")
	orderNumberMain=ordernumberEnd-ordernumberStart-1
	orderNumber=Mid (API_Response,ordernumberStart,orderNumberMain)
	Environment("OrderNumber")=orderNumber
	End if
End Function

Function FNC_booleanvalues(API_Response)
'-----------fund type-------
    FundStart=instr(1,API_Response,"fundType")
	FundEnd=instr(FundStart,API_Response,":")+2
	FundsvalueEnd=instr(FundEnd,API_Response,",")-1
	fundmain=FundsvalueEnd-FundEnd
	fundType=Mid(API_Response,FundEnd,fundmain)
	Environment("fundType")=fundType
	'-------------statusPartialOrder----
	StatusStart=instr(1,API_Response,"statusPartialOrder")
	StatusEnd=instr(StatusStart,API_Response,":")+2
	statusvalueEnd=instr(StatusEnd,API_Response,",")-1
	ordermain=statusvalueEnd-StatusEnd
	statusPartialOrder=Mid(API_Response,StatusEnd,ordermain)
	Environment("statusPartialOrder")=statusPartialOrder
	'-----indcationMarketable-----
	MarketableStart=instr(1,API_Response,"indicationTradeable")
	MarketableEnd=instr(MarketableStart,API_Response,":")+1
	booleanvalueEnd=instr(MarketableEnd,API_Response,",")
	marketablemain=booleanvalueEnd-MarketableEnd
	indicationTradeable=Mid(API_Response,MarketableEnd,marketablemain)
	Environment("indicationTradeable")=indicationTradeable
	'-----indcationCanBeAnnuled-----
	AnnuledStart=instr(1,API_Response,"indicationCanBeAnnuled")
	AnnuledEnd=instr(AnnuledStart,API_Response,":")+1
	booleanvalueEnd=instr(AnnuledEnd,API_Response,",")
	Annuledmain=booleanvalueEnd-AnnuledEnd
	indicationCanBeAnnuled=Mid(API_Response,AnnuledEnd,Annuledmain)
	Environment("indicationCanBeAnnuled")=indicationCanBeAnnuled
	'------conditionType-------
	If fundType<>"FUND" Then
	conditionStart=instr(1,API_Response,"conditionType")
	conditionEnd=instr(conditionStart,API_Response,":")+2
	valueEnd=instr(conditionEnd,API_Response,"}")-1
	conditionTypemain=valueEnd-conditionEnd
	conditionType=Mid(API_Response,conditionEnd,conditionTypemain)
	Environment("conditionType")=conditionType
	End If
End Function

''''Function to Login in to Putty
'Created : 10 th March 2015
'Owner :  Anji

Function FNC_PuttyLogin()
	SystemUtil.Run "Y:\putty_cmd\PUTTY.EXE"
	Wait 3
	Window("PuTTY Configuration").Activate
    Window("PuTTY Configuration").WinEdit("Host Name").Set Trim(Data("Hostname"))
    Window("PuTTY Configuration").WinButton("Open").Click
    Wait 0,500
    Window("PuTTY").Activate
    Window("PuTTY").Type Trim(Data("PuttyUsername"))
    Wait 0,500
    Window("PuTTY").Type micReturn
    Wait 3
    Window("PuTTY").Type Trim(Data("Puttypassword"))
    Wait 3
    Window("PuTTY").Type micReturn
    Wait 10
  	Window("PuTTY").Type command
	 Wait 3
	 Window("PuTTY").Type micReturn
	 Wait 5
	 Set clip = CreateObject("Mercury.Clipboard" )
	    clip.Clear
	 Window("PuTTY").Activate micRightBtn
	 Wait 0,500
	 Set copy = CreateObject ("Wscript.shell")
	     copy.SendKeys "o"
	 Wait 0,500 
	 logdata = clip.GetText  

	 If Instr(1,logdata,"Access denied") Then
        Reporter.ReportEvent micFail,"Putty Login","Not able to login with "& Trim(Data("PuttyUsername"))
     Else 
	    Reporter.ReportEvent micPass,"Putty Login"," able to login with "& Trim(Data("PuttyUsername"))
	 End If
 
End Function 


Function FNC_CapturePuttyLogs()
	  Dim command,Logspath
	 Accountno = Trim(Data("AccountNumber"))
	 Servicesession = Trim(Data("Servicesession"))
	 HttpMethod = Trim(Data("HttpMethod"))
	 TestcaseId = Trim(Data("LogId"))
	 method = Trim(Data("method"))
	 Sessionidflag=Trim(Data("Sessionidflag"))	 
	 BankIdFlag=Trim(Data("BankIdFlag"))
	 idealflag=Trim(Data("idealflag"))
	 idealmobileflag=Trim(Data("idealmobileflag"))
	 CreateInternationalflag=Trim(Data("CreateInternationalflag"))
	 Puttyflag=Trim(Data("Puttyflag"))
	 CURL=Trim(Data("CURL"))
	 
	 Select Case Data("PuttyLog")
	 	Case "idealmobileflag"
	 		TransactionId=Environment("NewTopazTransId")
		 	command = "grep "&TransactionId&" /was??log/a0*n?/et??k??/access/access.log | grep "&Servicesession& "| grep "& HttpMethod& "| grep -E '"&Left(Environment("LogStarttime"),2)&":|"&Right(Environment("LogStarttime"),2)&"':"
		Case "idealflag"
			transactionnumber=Trim(Environment("TransactionNumber"))
	    	command="grep "&transactionnumber&" /was??log/a0*n?/et??k??/access/access.log | grep -E '"&Left(Environment("LogStarttime"),2)&":|"&Right(Environment("LogStarttime"),2)&"':"
	 	Case "Sessionidflag"
	 		Session_Id=Environment("session_id")
	  		command = "grep "&Session_Id&" /was??log/a0*n?/et??k??/access/access.log | grep "&Servicesession&" | grep -E '"&Left(Environment("LogStarttime"),2)&":|"&Right(Environment("LogStarttime"),2)&"':"
	  	Case "CURL"
	  		command = "grep "&Accountno&" /was??log/a0*n?/et??k??/access/access.log | grep "&Servicesession&" | grep -E '"&Left(Environment("LogStarttime"),2)&":|"&Right(Environment("LogStarttime"),2)&"':| grep "&CURL  	
	  	Case "Puttyflag"
	  		command = "grep "&Accountno&" /was??log/a0*n?/et??k??/access/access.log | grep "&Servicesession&" | grep -E '"&Left(Environment("LogStarttime"),2)&":|"&Right(Environment("LogStarttime"),2)&"':| grep aa15db6d-f2b4-4c1f-a3c7-943d10a0d25b"   
		Case "CreateInternationalflag"
        	command = "grep "&Accountno&" /was??log/a0*n?/et??k??/access/access.log | grep "&Servicesession&" | grep -E '"&Left(Environment("LogStarttime"),2)&":|"&Right(Environment("LogStarttime"),2)&"':| grep INTERNATIONAL"   
        Case "VBL_Flag"
  			command = "grep "&Accountno&" /was85log/a0*n?/et??k??/access/access.log | grep "&Servicesession&  "| grep "& HttpMethod& "| grep -E '"&Left(Environment("LogStarttime"),2)&":|"&Right(Environment("LogStarttime"),2)&"':"
  		Case "BankIdFlag"
  			command = "grep -h "&Environment("transactionID")&" /was85log/a0?n?/etc?k??/access/access.log | grep "& HttpMethod& " | grep "&method& " | grep -E '"&Left(Environment("LogStarttime"),2)&":|"&Right(Environment("LogStarttime"),2)&"':"
  		Case Else
  			command = "grep "&Accountno&" /was??log/a0*n?/et??k??/access/access.log | grep "&Servicesession&" | grep -E '"&Left(Environment("LogStarttime"),2)&":|"&Right(Environment("LogStarttime"),2)&"':"  		
  	End Select	 
	 Wait 1
	 Window("PuTTY").Type command
	 Wait 3
	 Window("PuTTY").Type micReturn
	 Wait 18
	 Set clip = CreateObject("Mercury.Clipboard" )
	    clip.Clear
	 Window("PuTTY").Activate micRightBtn
	 Wait 0,500
	 Set copy = CreateObject ("Wscript.shell")
	     copy.SendKeys "o"
	 Wait 0,500 
	 logdata = clip.GetText
	 TEST_SCENARIO_NAME = Trim(Data("LogId"))
	 Logspath = "X:\ATAF\Channels_Services\Result\"&TEST_SCENARIO_NAME&".txt" 
	 Environment("logfile") = Logspath
	 Window("PuTTY").Close
	 If Dialog("PuTTY Exit Confirmation").Exist Then
	 	Dialog("PuTTY Exit Confirmation").WinButton("OK").Click
	 End If
	 Set fso=createobject("Scripting.FileSystemObject")
	 If fso.FileExists(Logspath) Then
	 	fso.DeleteFile(Logspath)
	 	Set f = fso.CreateTextFile(Logspath)
	    f.Write logdata
	    f.Close
	 Else
	    Set f = fso.CreateTextFile(Logspath)
	    f.Write logdata
	    f.Close
	 End If 
    Set objFile = fso.OpenTextFile(Logspath, 1)	
	Do Until objFile.AtEndOfStream
	   ReDim Preserve arrFileLines(i)
	   arrFileLines(i) = objFile.ReadLine
	    i = i + 1
    Loop 
	k = UBound(arrFileLines)
	For j = 0 To UBound(arrFileLines)
	  'Search particular line and
		StrSearch = arrFileLines(k)
		
		If idealmobileflag="Y" Then
		    StrtoSearch1=TransactionId
		ElseIf idealflag=True Then
			StrtoSearch1=transactionnumber
		ElseIf Sessionidflag="Y" Then
			StrtoSearch1=Session_Id 
		Else
			StrtoSearch1=Accountno
		End If		
		StrtoSearch2 = HttpMethod
		StrtoSearch3 = Servicesession	
		StrtoSearch4 = Environment("LogStarttime")
		tMine = (Minute(StrtoSearch4))
		thor = (Hour(StrtoSearch4))
		thor1 = thor
		thor2 = thor
		tMine1 = tMine+1
		tMine2 = tMine+2
		If len(thor) = 1 Then
			thor = "0" & thor
		End If
		If tMine1 > 59 Then
			tMine1 =  tMine1 - 60
		    thor1 = thor+1
		End If
		
		If tMine2 > 59 Then
			tMine2 =  tMine2 - 60
		    thor2 = thor+1
		End If
		
		If len(tMine) = 1 Then
			tMine = "0" & tMine
		End If
		If len(tMine1) = 1 Then
			tMine1 = "0" & tMine1
		End If
		If len(tMine2) = 1 Then
			tMine2 = "0" & tMine2
		End If	
		time1 = thor & ":" & tMine
		time2 = thor1 & ":" & tMine1
		time3 = thor2 & ":" & tMine2
		Search = InStr(StrSearch, StrtoSearch1)
		Search1 = InStr(StrSearch, StrtoSearch2)
		Search2 = InStr(StrSearch, StrtoSearch3)	
		If (Search <> 0) And (Search1 <> 0) And  (Search2  <> 0) Then
			Search3 = InStr(StrSearch, time1)
			Search4 = InStr(StrSearch, time2)
			Search5 = InStr(StrSearch, time3)		
			
			If (Search3 <>0) OR (Search4 <>0) OR (Search5 <>0) then
				PutString =  arrFileLines(k)
				GS = k-1
				GetString =  arrFileLines(GS) 
				PS = GS-1
				POSTString =  arrFileLines(PS)
				If fso.FileExists(Logspath) Then
				 
				 	Set Flog = fso.CreateTextFile(Logspath)
				 	Flog.Write PutString				    
				    Flog.Close
				 Else
				    Set Flog = fso.CreateTextFile(Logspath)
				 	Flog.Write PutString				    
				    Flog.Close
				 End If				
				Exit For
			End if
		End if
		k = k-1
	Next	
	If PutString <>"" Then
		Reporter.ReportEvent micPass,"\Capture Putty Logs","Capture putty logs successful"	
	Else	    
	    Reporter.ReportEvent micFail, "Capture Putty Logs", "Capture putty logs unsuccessful" 
	End If
	
	Set Flog = Nothing
	Set objFile = Nothing
	Set f = Nothing
	Set fso = Nothing
	Set clip = Nothing
End Function

''''Function to Login in to Putty
'Created : 10 th March 2015
'Owner :  Anji


Function FNC_ValidatePuttyLogs()
    Dim LogFields,LogFieldNames,LogFieldValues    
  	Set objFSO = CreateObject("Scripting.FileSystemObject")  
	Set objFile = objFSO.OpenTextFile(Environment("logfile"), 1)
	BankIdFlag=Trim(Data("BankIdFlag"))
	idealflag=Trim(Data("idealflag"))
	idealmobileflag=Trim(Data("idealmobileflag"))
	NullFieldNames=Trim(Data("NullFieldNames"))
    NullFieldName=Split(NullFieldNames,";")
    Select Case Data("PuttyLog")
	 	Case "idealmobileflag"
	 		LogFields = "version number;date;time;JSESSIONID;Ipaddress;HTTP Method;URL;ClassName;referrerURL;Bcnumber;userAgent;accountNumber;cardNumber;Segment;toolType;connectionMode;Driver version;Becon version;Device version;merchantLegalName;merchantTradeName;merchantSubId;merchantAccountNumber;purchaseId;date;amount;transactionId;description;transactionStatus;currency;expirationTimeStamp;merchantReturnURL;entranceCode;bicMerchant;remittanceInfo;transactionCreateTimestamp;CSD Cookie;Selected from account;randomisedString"
		Case "idealflag"
			LogFields="version number;date;time;JSESSIONID;Ipaddress;HTTP Method;URL;Method;referrerURL;Bcnumber;userAgent;accountNumber;cardNumber;Segment;toolType;connectionMode;Driver version;Becon version;Device version;merchantLegalName;merchantTradeName;merchantSubId;merchantAccountNumber;purchaseId;date;amount;transactionId;description;transactionStatus;currency;expirationTimeStamp;merchantReturnURL;entranceCode;bicMerchant;remittanceInfo;transactionCreateTimestamp;CSD Cookie;Selected from account;randomisedString;createDateTimestamp;acquirerID;issuerID;merchantID;subID;legalName;tradeName;merchantIBAN;merchantBIC;MerchantReturnURL;transactionID;transactionCreateDateTimestamp;purchaseID;amount;currency;expirationPeriod;language;description;entranceCode;RmtInf;issuerAuthenticationUR" 	
		Case "CnMBFlag"
			LogFields="Version number;Date;Time;Session id;IP;HTTP Method;URL;Method;Referrer;Business contact number;User agent;Account number;Card number;Segment;Edentifier type;Connection mode;Driver version;Becon version;Device version;Tool type;Tool usage;Authentication level;Client side detection cookie;Transaction ids;Balance;Product type;Signing Method;Account number signing;Card number signing;From account;Beneficiary account;IBAN part 1;IBAN part 2;IBAN part 3;IBAN part 4;IBAN part 5;IBAN part 6;IBAN part 7;Bank Code;Branch Code;Account Number BCAN;Amount;Decimal amount;Decimal amount SEPA;Currency;Description Line 1;Description Line 2;Description Line 3;Description Line 4;Remittance Info 1;Remittance Info 2;Remittance Info 3;Remittance Info 4;Beneficiary name;Execution date;Alias;Application id.;BIC;Beneficiary address;Beneficiary postcode and city;Bank name;Bank address;Bank postcode and city;Payments Profile Update request;Payments Profile Update result;Internal reference id;Contact Id;Contact owner;Contact country code;Payment model id;Country code bank beneficiary;Local instrument;Urgent payment indication;Errorcode;FileId;BatchId;Unique app id;Is device jailbroken/rooted;Bound status of device;Registartion  indicator;VBL indicator;Old day limit;New Day limit;GA cookie; GA User name;Log file origin"
  		Case "BankIdFlag_AuthFlag"
  			LogFields="version;log_date;log_time;session_id;ip;http_method;url;method;referrer;bcn;user_agent;cust_account;card_number;segment;tool_type;connection_mode;ed_driver_version;ed_becon_version;ed_device_version;merchant_id;merchant_sub_id;merchant_legal_id;merchant_legal_name;merchant_trade_name;merchant_account_number;purchase_id;date;amount;transaction_id;description;transaction_status;currency;expiration_timestamp;merchant_return_url;entrance_code;merchant_bic;remittance_info;trx_create_timestamp;csd_cookie;selected_from_account;randomized_string;requestedidentificationtype;isaddressrequested;isnamerequested;is18orolderrequested;isbirthdaterequested;isgenderrequested;isbsnrequested;responseintendedaction"
  		Case "BankIdFlag"
  			LogFields="version;log_date;log_time;session_id;ip;http_method;url;method;referrer;bcn;user_agent;cust_account;card_number;segment;tool_type;connection_mode;ed_driver_version;ed_becon_version;ed_device_version;xml;isaddressrequested;isnamerequested;is18orolderrequested;isbirthdaterequested;isgenderrequested;isbsnrequested"
  		Case Else
			LogFields="Version number;Date;Time;Session id;IP;HTTP Method;URL;Method;Referrer;Business contact number;User agent;Account number;Card number;Segment;Edentifier type;Connection mode;Driver version;Becon version;Device version;Tool type;Tool usage;Authentication level;Client side detection cookie;Transaction ids;Balance;Product type;Signing Method;Account number signing;Card number signing;From account;Beneficiary account;IBAN part 1;IBAN part 2;IBAN part 3;IBAN part 4;IBAN part 5;IBAN part 6;IBAN part 7;Bank Code;Branch Code;Account Number BCAN;Amount;Decimal amount;Decimal amount SEPA;Currency;Description Line 1;Description Line 2;Description Line 3;Description Line 4;Remittance Info 1;Remittance Info 2;Remittance Info 3;Remittance Info 4;Beneficiary name;Execution date;Alias;Application id.;BIC;Beneficiary address;Beneficiary postcode and city;Bank name;Bank address;Bank postcode and city;Payments Profile Update request;Payments Profile Update request;Internal reference id;Contact Id;Contact owner;Contact country code;Payment model id;Country code bank beneficiary;Local instrument;Urgent payment indication;Errorcode;file_id;batch_id;unique_app_id;jailbroot;bound;contents of GA Cookie;username of AOL user;registration_ind;vbl_change_ind;day_limit_old;day_limit_new;Log file origin"
	 End Select	
	
	LogField = Split(LogFields,";")
	LogFieldNames = Trim(Data("LogFieldNames"))
	LogFieldName = Split(LogFieldNames,";")
	LogFieldValues = Trim(Data("LogFieldValues"))	
	LogFieldValue = Split(LogFieldValues,";")
	Notnullfields = Trim(Data("Notnullfields"))
	Notnullfield = Split(Notnullfields,";")
	 Do Until objFile.AtEndOfStream
	    strNextLine = objFile.Readline        
	    arrData = Split(strNextLine, " ") 
	 Loop
	  If Trim(Data("VerifyNotnullFields")) = "Y" Then
	  	 For L = lbound(Notnullfield) To UBound(Notnullfield)	  	 	
	  	 	For M = Lbound(LogField) To ubound(LogField) Step 1
	  	 		If Notnullfield(L)=LogField(M) Then
	  	 			If LogField(M)="Session id" Then
				       Environment("session_id")=arrData(M)
				     End If
	  	 			For N = Lbound(arrData) To Ubound(arrData) Step 1
	  	 				If arrData(M)<>"" Then
	  	 					ComponentStatus = True
	  	 					Reporter.ReportEvent micPass,"Not NullField Validation ",Notnullfield(L) &" should not be NULL and actual value is = "&arrData(M)
	  	 					Else
	  	 					Reporter.ReportEvent micFail,"Not NullField Validation ",Notnullfield(L) &" should not be NULL and actual value is = "&arrData(M)
	  	 				    Exit For
	  	 				End If
	  	 				If ComponentStatus = True Then
	  	 					Exit For
	  	 				End If
	  	 			Next
	  	 		End If
	  	 		If ComponentStatus = True Then
	  	 			Exit For
	  	 		End If
	  	 	Next
	  	 Next
	  End If
      Wait 0,500	  
	  For I = lbound(LogFieldName) To UBound(LogFieldName)
	     For J = Lbound(LogField) To ubound(LogField)
	     	If LogFieldName(I)=LogField(j) Then
	     		For K = Lbound(arrData) To Ubound(arrData)
		        	   If Trim(arrData(J)) = Trim(LogFieldValue(I)) Then
		        	       ComponentStatus = True
		        	       Reporter.ReportEvent micPass,"NotNullField Validation of " &LogFieldName(I),LogFieldName(I) &" should be equal to " &LogFieldValue(I) & " Actual Value is = " &arrData(J)
						   Exit For
		        	    Else
		        	    	Reporter.ReportEvent micFail,"NotNullField Validation of " &LogFieldName(I),LogFieldName(I) &" should be equal to " &LogFieldValue(I) & " But actual Value is = " &arrData(J) 	        	        
		        	    	Exit For      		   
		      	        End If
		      	        If ComponentStatus = True Then
	  	 					Exit For
	  	 				End If
		      	  Next
	     	End If
			If ComponentStatus = True Then
				Exit For
			End If     	
	     Next  	
	  Next
	  Wait 0,500	  
	  For R = lbound(NullFieldName) To UBound(NullFieldName)
	  	 
	     For S = Lbound(LogField) To ubound(LogField)
	     	If NullFieldName(R)=LogField(S) Then
	     		For T = Lbound(arrData) To Ubound(arrData)
		        	   If arrData(S)="-"  Then
	        	            ComponentStatus = True
	        	            Reporter.ReportEvent micPass,"Null Field Validation",NullFieldName(R) &"should be Null "
		     	            Exit For
		        	    Else
		        	    	Reporter.ReportEvent micFail,"Null Field Validation",NullFieldName(R) &"is not Null "
	        	            
							'Exit Function
							Exit For     		   
		      	        End If
		      	        If ComponentStatus = True Then
	  	 					Exit For
	  	 				End If
		      	  Next
	     	End If
			If ComponentStatus = True Then
				Exit For
			End If     	
	     Next  	
	  Next
	  ComponentStatus = True
End Function

'''Function to validate logs in IFDS
'Created :12th March 2015 
'Owner :Bharat Gurnani

Function FNC_Verify_IFDSlogs() 	
	Accountno = Trim(Data("AccountNumber"))  
    httpmethod=Trim(Data("HttpMethod")) 	
	LogFieldNames = Trim(Data("LogFieldNames"))
	LogFieldValues = Trim(Data("LogFieldValues"))
	Notnullfields = Trim(Data("Notnullfields"))	
	Notnullfield = Split(Notnullfields,";")
	LogFieldName=Split(LogFieldNames,";")	
	LogFieldValue=Split(LogFieldValues,";")	
	Sessionidflag=Trim(Data("Sessionidflag"))
	BBFlag=Trim(Data("BBFlag"))
	Sepaflag=Trim(Data("Sepaflag"))
	SepaInstrnV2flag=Trim(Data("SepaInstrnV2flag"))
	BankIdFlag=Trim(Data("BankIdFlag"))
	Challengeflag=Trim(Data("Challengeflag"))
	CreateInternationalflag=Trim(Data("CreateInternationalflag"))
	Cancelinternationalflag=Trim(Data("Cancelinternationalflag"))
    CnMBFlag=Trim(Data("CnMBFlag"))
	Servicesession=Trim(Data("Servicesession"))
    NullFieldNames=Trim(Data("NullFieldNames"))
    NullFieldName=Split(NullFieldNames,";")
    AllfieldNames=Trim(Data("AllfieldNames"))
    AllfieldName=Split(AllfieldNames,";")
	
	Select Case Data("IFDSLog")
	 	Case "BankIdFlag","BankIdFlag_AuthFlag"
	 		Set objconn=CreateObject("ADODB.connection")
			objconn.Open "Driver={PostgreSQL Unicode};Server=nlliprdcn00102.nl.eu.abnamro.com;Port=5435;Database=iso;uid=c26311;pwd=Change_it!"		
  		Case Else
			Set objconn=CreateObject("ADODB.connection")
			objconn.Open "Driver={PostgreSQL Unicode};Server=10.21.207.11;Port=5435;Database=iso;uid=dh0198;pwd=s9a3xvb"
	 End Select	
	Set rs =CreateObject("Adodb.Recordset")
	Allfieldtempvalue=""
	TEST_SCENARIO_NAME = Trim(Data("LogId"))
	Logspath = "X:\ATAF\Channels_Services\Result\"&TEST_SCENARIO_NAME&".txt"    
    CnMB_Userid=Trim(Data("CnMB_Userid"))
    UserId=Trim(Data("UserId"))
	
	Select Case Data("IFDSquery")
	 	Case "BBFlag"
	 		query = "select * from testcases.ib_access_log where session_id in (select session_id from testcases.ib_access_log where account_number='" & Accountno &"' and logdate ='" & Environment("LogDate") & "'and logtime between'" & Environment("LogStarttime") & "' and '" & Environment("LogEndTime") &"'and session_id IS NOT NULL)"
		Case "Sessionidflag"
			query = "select * from testcases.ib_access_log where url like '" & Trim(Data("urlText")) & "' and logdate ='" & Environment("LogDate") & "' and logtime between '" & Environment("LogStarttime") & "' and '" & Environment("LogEndTime") & "' and http_method= '" & httpmethod & "' and session_id IS NOT NULL"
  		Case "Sepaflag"
  			query = "select * from testcases.ib_access_log where url like '" & Trim(Data("urlText")) & "' and logdate ='" & Environment("LogDate") & "' and logtime between '" & Environment("LogStarttime") & "' and '" & Environment("LogEndTime") & "' and http_method= '" & httpmethod & "' and account_number='" & Accountno & "'and beneficiary_name='"& Environment("createSepaPaymentInstruction_CPName") & "'"
  		Case "SepaInstrnV2flag"
  			query = "select * from testcases.ib_access_log where url like '" & Trim(Data("urlText")) & Right(Environment("getSepaPaymentInstructionV2_sourceId"),3) & "%"& "' and logdate ='" & Environment("LogDate") & "' and logtime between '" & Environment("LogStarttime") & "' and '" & Environment("LogEndTime") & "' and http_method= '" & httpmethod & "' and account_number='" & Accountno & "'"
		Case "Challengeflag"
			query = "select * from testcases.ib_access_log where url like '" & Trim(Data("urlText")) & "' and logdate ='" & Environment("LogDate") & "' and logtime between '" & Environment("LogStarttime") & "' and '" & Environment("LogEndTime") & "' and http_method= '" & httpmethod & "' and account_number='" & Accountno & "'and old_session_id IS NOT NULL"
		Case "CreateInternationalflag"
			query = "select * from testcases.ib_access_log where url like '" & Trim(Data("urlText")) & "' and logdate ='" & Environment("LogDate") & "' and logtime between '" & Environment("LogStarttime") & "' and '" & Environment("LogEndTime") & "' and http_method= '" & httpmethod & "' and account_number='" & Accountno & "'and product_type IS NOT NULL"		
		Case "Cancelinternationalflag"
			query = "select * from testcases.ib_access_log where url like '" & Trim(Data("urlText")) & "' and logdate ='" & Environment("LogDate") & "' and logtime between '" & Environment("LogStarttime") & "' and '" & Environment("LogEndTime") & "' and http_method= '" & httpmethod & "' and account_number='" & Accountno & "'and product_type IS NULL"   	
  		Case "CnMBFlag"
  			query = "select * from testcases.ib_access_log where url like '" & Trim(Data("urlText")) & "' and logdate ='" & Environment("LogDate") & "' and logtime between '" & Environment("LogStarttime") & "' and '" & Environment("LogEndTime") & "' and http_method= '" & httpmethod & "' and account_number='" & Accountno & "'and method like'" &Trim(Data("Servicesession")) & "'"
  		Case "CnMB_Userid"
  			query = "select * from testcases.ib_access_log where url like '" & Trim(Data("urlText")) & "' and logdate ='" & Environment("LogDate") & "' and logtime between '" & Environment("LogStarttime") & "' and '" & Environment("LogEndTime") & "' and http_method= '" & httpmethod & "' and username='" & UserId & "'"
  		Case "BankIdFlag"
  			query = "select * from testcases.idin_xml_log where log_date ='" & Environment("LogDate") & "' and log_time between '" & Environment("LogStarttime") & "' and '" & Environment("LogEndTime") & "' and http_method= '" & httpmethod & "' and transaction_id='"&Environment("transactionID")& "' and method = '"& Trim(Data("method")) &"'"	
  		Case "BankIdFlag_AuthFlag"
  			query = "select * from testcases.idin_auth_log where log_date ='" & Environment("LogDate") & "' and log_time between '" & Environment("LogStarttime") & "' and '" & Environment("LogEndTime") & "' and http_method= '" & httpmethod & "' and transaction_id='"&Environment("transactionID")& "' and method = '"& Trim(Data("method")) &"'"	
  		Case Else
  			
			query = "select * from testcases.ib_access_log where url like '" & Trim(Data("urlText")) & "' and logdate ='" & Environment("LogDate") & "' and logtime between '" & Environment("LogStarttime") & "' and '" & Environment("LogEndTime") & "' and http_method= '" & httpmethod & "' and account_number='" & Accountno & "'"
	 End Select
	Reporter.ReportEvent micDone,"IFDS - Database Query","IFDS Query is - "& query
	
	rs.Open query,objconn
	Wait 0,900	
	If rs.Eof=True Then
	    
	    Reporter.ReportEvent micFail,"Verify IFDS Logs","No Logs present"
	    Exit Function
	Else
		rs.MoveFirst
		While rs.EOF<>True
			If Trim(Data("VerifyNotnullFields")) = "Y" Then
				For L = LBound(Notnullfield) To UBound(Notnullfield) Step 1
					
					For M = 0 To rs.Fields.Count-1
						If Notnullfield(L)=rs.fields(M).Name Then
							For N = 0 To rs.Fields.Count-1
								If rs.Fields(M).Value <> "" Then
									ComponentStatus = True
									Reporter.ReportEvent micPass,"IFDS Log Validation for not null Field",  "FieldName " & " ===> " & Notnullfield(L) & " Not Null" & rs.Fields(M).Value
								Else
									Reporter.ReportEvent micFail,"IFDS Log Validation for not null Field",  "FieldName " & " ===> " & Notnullfield(L) & " Not Null" & rs.Fields(M).Value

								    Exit For
								End If
								If ComponentStatus = True Then
									Exit For
								End If
							Next
						End If
						If ComponentStatus = True Then
							Exit For
						End If
					Next
				Next
			End If
			Wait 0,500			
			For I = Lbound(LogFieldName) To UBound(LogFieldName)
				
				For J = 0 To rs.Fields.Count-1
					If LogFieldName(I)=rs.fields(j).Name Then
						For K = 0 To rs.Fields.Count-1
							If Trim(rs.Fields(j).Value) = Trim(LogFieldValue(I)) Then
								ComponentStatus = True
								Reporter.ReportEvent micPass,"NotNullField Validation of " &LogFieldName(I),LogFieldName(I) &" should be equal to " &LogFieldValue(I) & " Actual Value is = " &rs.Fields(j).Value
								Exit For
							Else
							Reporter.ReportEvent micFail,"NotNullField Validation of " &LogFieldName(I),LogFieldName(I) &" should be equal to " &LogFieldValue(I) & " But actual Value is = " &rs.Fields(j).Value
								Exit For
							End If
							If ComponentStatus = True Then
								Exit For
							End If
						Next
					End If
					If ComponentStatus = True Then
						Exit For
					End If
				Next
			Next	
            Wait 0,500	
            For R = Lbound(NullFieldName) To UBound(NullFieldName)
				
				For S = 0 To rs.Fields.Count-1
					If NullFieldName(R)=rs.fields(S).Name Then
						For T = 0 To rs.Fields.Count-1
							If IsNull(rs.Fields(S).Value) Then
								ComponentStatus = True
								Reporter.ReportEvent micPass,"Null Field Validation",NullFieldName(R) &" should be Null "
								Exit For
							Else	
								Reporter.ReportEvent micFail,"Null Field Validation",NullFieldName(R) &" is not Null "
								
								Exit For
							End If
							If ComponentStatus = True Then
								Exit For
							End If
						Next
					End If
					If ComponentStatus = True Then
						Exit For
					End If
				Next
			Next 
            Wait 0,500
            For U = LBound(AllfieldName) To UBound(AllfieldName) Step 1
				
				For V = 0 To rs.Fields.Count-1
					If AllfieldName(U)=rs.fields(V).Name Then
						For W = 0 To rs.Fields.Count-1
							If (IsNull(rs.Fields(V).Value) or rs.Fields(V).Value <> "") Then
								ComponentStatus = True
								Allfieldtempvalue=Allfieldtempvalue & rs.Fields(V).Value & " "
								Exit For
							Else
							   
							    Exit For
							End If
							If ComponentStatus = True Then
								Exit For
							End If
						Next
					End If
					If ComponentStatus = True Then
						Exit For
					End If
				Next
			Next			
			rs.MoveNext
		Wend
		logdata=Allfieldtempvalue
		Set fso=createobject("Scripting.FileSystemObject")
		If fso.FileExists(Logspath) Then
			fso.DeleteFile(Logspath)
			Set f=fso.CreateTextFile(Logspath)
			f.Write (logdata)
			f.Close
		Else
			Set f=fso.CreateTextFile(Logspath)
			f.Write logdata
			f.Close
		End If		
	End If	
	Set rs=nothing
	ComponentStatus = True
End Function


Function FNC_IssuerTransaction_idealmerchant()
	SetCurrentRowForComponent TestCase_ID, arrTestData_Reference(1)
	SystemUtil.CloseProcessByName("firefox.exe")
	Environment("idealmerchantbankid_URL")=Data("URL")
    SystemUtil.Run "firefox.exe",Environment("idealmerchantbankid_URL"),"","","3"
    wait 3
    Environment("NewTopazURL") = Browser("Test merchant").Page("Test merchant").WebElement("NewTopaz_URL").GetROProperty("innertext")
    Environment("transactionID")=Split(Split(Environment("NewTopazURL"),"=")(2),"&")(0)
	Environment("randomizedStr")=Split(Split(Environment("NewTopazURL"),"=")(1),"&")(0)
		If Browser("Restore Session").exist Then
			Browser("Restore Session").Close	
		End If

		If Browser("Test merchant").Page("Test merchant").WebElement("NewTopaz_URL").GetROProperty("innertext") <> "" Then
			Call FNC_captureScreenShotComponent(True,"ideal Merchant","ideal Merchant hit sucessfully")
	      SystemUtil.CloseProcessByName("firefox.exe")
	    Else
	    	Call FNC_captureScreenShotComponent(False,"idealMobileTopaz","idealMobileTopaz  not hit sucessfully")
	      SystemUtil.CloseProcessByName("firefox.exe")
		End if
		If Data("waitflag")="Y" Then
			wait 420
		End If
End Function

Function FNC_StatusEnquiry_idealmerchant()
		SetCurrentRowForComponent TestCase_ID, arrTestData_Reference(1)
		oldTOPAZPAYMENT_URL=Data("URL")
		Environment("newTOPAZPAYMENT_URL")=oldTOPAZPAYMENT_URL&""&Environment("transactionID")
		SystemUtil.CloseProcessByName("firefox.exe")
		wait(3)
		SystemUtil.Run "firefox.exe",Environment("newTOPAZPAYMENT_URL"),"","","3"
		wait 0,500
		msg=Browser("Test merchant").Page("Test merchant").WebElement("Success").GetROProperty("innertext")
		Environment("paymentstatus")=msg
			If Environment("paymentstatus") <>""  Then
				If Browser("Restore Session").exist Then
					Browser("Restore Session").Close	
				End If
				Call FNC_captureScreenShotComponent(True,"PAYMENT STATUS should be available","PAYMENT STATUS ==>"& Environment("paymentstatus"))
				SystemUtil.CloseProcessByName("firefox.exe")
			Else
				Call FNC_captureScreenShotComponent(False,"PAYMENT STATUS should be available","PAYMENT STATUS verification failed")
				 SystemUtil.CloseProcessByName("firefox.exe")
			End If
End Function

Function FNC_UserFunction_Status(API_Response)
	''Search for the finbox position
	positionofFinbox = (InStr(API_Response,"finbox"))
	positionofstepupend = (InStr(positionofFinbox+24,API_Response,"}"))
	positionofstepstart = (InStr(positionofFinbox+24,API_Response,":"))
	actualpos = positionofstepupend - (positionofstepstart+1)
	finboxvalue = Mid (API_Response,(positionofstepstart+1),actualpos)
	Environment("finboxvalue") = finboxvalue
	
End Function

Function FNC_Capture_Userfunction(API_Response)

	''Search for the finbox position
	positionofFinbox = (InStr(API_Response,"finbox"))
	If Data("finbox") <> "" Then
		positionofstepupend = (InStr(positionofFinbox+24,API_Response,"}"))
		positionofstepstart = (InStr(positionofFinbox+24,API_Response,":"))
		actualpos = positionofstepupend - (positionofstepstart+1)
		finboxvalue = Mid (API_Response,(positionofstepstart+1),actualpos)
		Environment("finboxvalue") = finboxvalue
	End If
	
	positionofmijn_dealingroom = (InStr(API_Response,"mijn_dealingroom"))
	If Data("mijn_dealingroom") <> "" Then
		positionofstepupend = (InStr(positionofmijn_dealingroom+20,API_Response,"}"))
		positionofstepstart = (InStr(positionofmijn_dealingroom+20,API_Response,":"))
		actualpos = positionofstepupend - (positionofstepstart+1)
		mijn_dealingroomvalue = Mid (API_Response,(positionofstepstart+1),actualpos)
		Environment("mijn_dealingroomvalue") = mijn_dealingroomvalue
	End If
	
End Function

Function FNC_GetPaymentDetails(API_Response)
	
PositionofSourceID = (InStr(1,API_Response,"sourceId"))
PositionofstartSourceID = PositionofSourceID+11
SearchEndofSourceID = PositionofSourceID+12
'' search for the end of SourceID  position related to this transaction
PositionofEndSourceID = (InStr(SearchEndofSourceID,API_Response,""""))
SourceIDPositions = PositionofEndSourceID - PositionofstartSourceID
'' Capture the SourceID
SignItemSourceID = (Mid(API_Response,PositionofstartSourceID,SourceIDPositions))
Environment("createSepaPaymentInstruction_sourceId") = SignItemSourceID

''Capture Item ID
PositionofItemID = (InStr(1,API_Response,"id1"))
PositionofstartItemID = PositionofItemID+6
SearchEndofItemID = PositionofItemID+15
'' search for the end of ItemID  position related to this transaction
PositionofEndItemID = (InStr(SearchEndofItemID,API_Response,""""))
ItemIDPositions = PositionofEndItemID - PositionofstartItemID
'' Capture the ItemID
SignItemItemID = (Mid(API_Response,PositionofstartItemID,ItemIDPositions))
Environment("sepaPaymentInstruction_id") = SignItemItemID

End Function

Function FNC_Capture_Status_getDirectDebitExecutionRule(API_Response, creditorId)

''Search for the beneficiary name position
positionofScheduledPaymentbeneficiary = (InStr(API_Response,creditorId))
'' search for the sourceID position related to this transaction

PositionoftypeofStatus = (InStr(positionofScheduledPaymentbeneficiary,API_Response,"status"))
searchPosinitionofIDend = PositionoftypeofStatus+15
PosinitionofIDstart = PositionoftypeofStatus+11

'' search for the end of Status position related to this transaction
PosinitionofIDend = (InStr(searchPosinitionofIDend,API_Response,""""))
IDPositions = PosinitionofIDend - PosinitionofIDstart
'' Capture the Status
StatusofSDD = (Mid(API_Response,PosinitionofIDstart,IDPositions))
 Environment("Status_SDD") = StatusofSDD
 
StartofresourcetypeID = positionofScheduledPaymentbeneficiary-250
 PositionoftypeofResourceType = (InStr(StartofresourcetypeID,API_Response,"id"))
 searchPosinitionofIDendID = PositionoftypeofResourceType+20
PosinitionofIDstartID = PositionoftypeofResourceType+15
'' search for the end of ID position related to this transaction
searchPosinitionofIDendID = (InStr(searchPosinitionofIDendID,API_Response,""""))
IDPositionsID = searchPosinitionofIDendID - PosinitionofIDstartID
'' Capture the Status
IDofSDD = (Mid(API_Response,PosinitionofIDstartID,IDPositionsID))
 Environment("ID_SDD") = IDofSDD
 
End function

Function FNC_getRuleIds(API_Response, resourceType)

ResourceType = trim(resourceType)

If resourceType = "DirectDebitExecutionDenyRule" Then

	startPositionResouceType_01 = instr(1,API_Response,resourceType)
	''searchPosinitionofIDendID_01 = PositionoftypeofResourceType_01+20
	PosinitionofIDstartID_01 = startPositionResouceType_01+42
	'' search for the end of ID position related to this transaction
searchPosinitionofIDendID_01 = (InStr(PosinitionofIDstartID_01,API_Response,""""))
IDPositionsID = searchPosinitionofIDendID_01 - PosinitionofIDstartID_01
	'RuleId_01
	Environment("RuleId_01") = (Mid(API_Response,PosinitionofIDstartID_01,IDPositionsID))
	
	startPositionResouceType_02 = instr(searchPosinitionofIDendID_01,API_Response,resourceType)
	''searchPosinitionofIDendID_02 = PositionoftypeofResourceType_02+20
	PosinitionofIDstartID_02 = startPositionResouceType_02+42
	'' search for the end of ID position related to this transaction
	searchPosinitionofIDendID_02 = (InStr(PosinitionofIDstartID_02,API_Response,""""))
	IDPositionsID = searchPosinitionofIDendID_02 - PosinitionofIDstartID_02
	'RuleId_02
	Environment("RuleId_02") = (Mid(API_Response,PosinitionofIDstartID_02,IDPositionsID))
	
	Else
	
	startPositionResouceType_01 = instr(1,API_Response,resourceType)
	''searchPosinitionofIDendID_01 = PositionoftypeofResourceType_01+20
	PosinitionofIDstartID_01 = startPositionResouceType_01+43
	'' search for the end of ID position related to this transaction
searchPosinitionofIDendID_01 = (InStr(PosinitionofIDstartID_01,API_Response,""""))
IDPositionsID = searchPosinitionofIDendID_01 - PosinitionofIDstartID_01
	'RuleId_01
	Environment("RuleId_01") = (Mid(API_Response,PosinitionofIDstartID_01,IDPositionsID))
	
	startPositionResouceType_02 = instr(searchPosinitionofIDendID_01,API_Response,resourceType)
	''searchPosinitionofIDendID_02 = PositionoftypeofResourceType_02+20
	PosinitionofIDstartID_02 = startPositionResouceType_02+43
	'' search for the end of ID position related to this transaction
	searchPosinitionofIDendID_02 = (InStr(PosinitionofIDstartID_02,API_Response,""""))
	IDPositionsID = searchPosinitionofIDendID_02 - PosinitionofIDstartID_02
	'RuleId_02
	Environment("RuleId_02") = (Mid(API_Response,PosinitionofIDstartID_02,IDPositionsID))
	End If
	
End Function

Function FNC_GHIALogin()    
    KBM_User_flag=Data("KBM_User_flag")
     Select Case UCase(Environment("browserType"))
    Case "IE"
	SystemUtil.CloseProcessByName("IEXPLORE.EXE")
	SystemUtil.Run "iEXPLORE.EXE", Environment("ABN_IB_GHIALogin_URL"),"","","3"
	wait 2
	
	Browser("MSec Test Application").WebElement("log on Intranet").Click
	
	If Dialog("Windows Security").Exist Then
		While Dialog("Windows Security").Exist
	    	Dialog("Windows Security").WinEdit("UserName").Set Environment("ABN_IB_GHIALogin_UserName")
			Dialog("Windows Security").WinEdit("Password").Set Environment("ABN_IB_GHIALogin_Password")
			Dialog("Windows Security").WinButton("OK").Click
			wait 2
	   	Wend
	End If	
	If Browser("MSec Test Application").Page("MSec Test Application").Exist(10) Then
		strCookie = Browser("MSec Test Application").Page("MSec Test Application").Object.cookie
		Get_GHIALogin_Seesion = Split(strCookie,";")(5)
		PositionofCookie = instr(1,strCookie,"SMSESSION")
		Positionoffirst = instr(PositionofCookie+1,strCookie,"=")
		positionofend = instr(Positionoffirst+1,strCookie,"=")
		actual = positionofend - PositionofCookie + 1
		sessionvalue = Mid(strCookie,PositionofCookie,actual)
		Environment("SessionCookie") = Trim(sessionvalue)
		Browser("MSec Test Application").Close		
	End If
	 Case "FIREFOX"
	 
	  SystemUtil.Run "firefox.exe", Environment("ABN_IB_GHIALogin_URL"),"","","3"
	  wait 2
						If Window("Mozilla Firefox").Dialog("Authentication Required").Exist Then
						while Window("Mozilla Firefox").Dialog("Authentication Required").Exist 
						Window("Mozilla Firefox").Dialog("Authentication Required").Activate
						Set WshShell = CreateObject("WScript.Shell")  
						WshShell.SendKeys Environment("ABN_IB_GHIALogin_UserName")
						WshShell.SendKeys "{TAB}"
						WshShell.SendKeys Environment("ABN_IB_GHIALogin_Password")
						WshShell.SendKeys "{TAB}"
						WshShell.SendKeys "{ENTER}"
						wait 1
						Wend
					End If
 End Select
	
End Function

Function FNC_GHIALogin_contracts()   
    KBM_User_flag = Data("KBM_User_flag")
     browserType = Environment("browserType")
     EdentifierType = LoginType
     Select Case UCase(browserType)
      Case "IE"
       exeBrowser = "iexplore.exe"
      Case "FIREFOX"
       exeBrowser = "firefox.exe"
      Case "CHROME"
       exeBrowser = "chrome.exe"
     End Select  
     
    Call FNC_clearBrowserCacheAndCookies()  
	wait 2	 
	WebUtil.DeleteCookies()
	wait 2
     SystemUtil.Run exeBrowser,Environment("ABN_IB_GHIALogin_URL"),"","","3"
     wait 2,500
     Browser("MSec Test Application").WebElement("log on Intranet").Click

     If KBM_User_flag="" Then
     
     Select Case UCase(browserType)
      Case "IE"
           If Dialog("Windows Security").Exist Then
            While Dialog("Windows Security").Exist
                Dialog("Windows Security").WinEdit("UserName").Set Environment("ABN_IB_GHIALogin_UserName")
                Dialog("Windows Security").WinEdit("Password").Set Environment("ABN_IB_GHIALogin_Password")
                Dialog("Windows Security").WinButton("OK").Click
                 wait 2
            Wend
           End If
           
      Case "FIREFOX"

               wait 1,500
               If Window("Mozilla Firefox").Dialog("Authentication Required").Exist Then
						while Window("Mozilla Firefox").Dialog("Authentication Required").Exist 
						Window("Mozilla Firefox").Dialog("Authentication Required").Activate
						Set WshShell = CreateObject("WScript.Shell")  
						WshShell.SendKeys Environment("ABN_IB_GHIALogin_UserName")
						WshShell.SendKeys "{TAB}"
						WshShell.SendKeys Environment("ABN_IB_GHIALogin_Password")
						WshShell.SendKeys "{TAB}"
						WshShell.SendKeys "{ENTER}"
						wait 1
						Wend
					End If
               
          Case "CHROME"
               If Window("Google Chrome").InsightObject("InsightObject").Exist Then
                    Set objShell = CreateObject("WScript.Shell")
                    While Window("Google Chrome").InsightObject("InsightObject").Exist                
                       objShell.SendKeys Environment("ABN_IB_ClassicIB_FAT_UserID")
                       objShell.SendKeys "{TAB}"
                       objShell.SendKeys Environment("ABN_IB_ClassicIB_FAT_Password")
                       objShell.SendKeys "{TAB}"
                       objShell.SendKeys "{ENTER}"               
                    Wend
                    Set objShell = Nothing
               End If         
         End Select
     
     Else         
         
         Select Case UCase(browserType)
          Case "IE"
               If Dialog("Windows Security").Exist Then
                While Dialog("Windows Security").Exist
                    Dialog("Windows Security").WinEdit("UserName").Set Data("KBMLogin_username")
                    Dialog("Windows Security").WinEdit("Password").SetSecure Data("KBMLogin_password")
                    Dialog("Windows Security").WinButton("OK").Click
                     wait 2
                Wend
               End If
               
          Case "FIREFOX"
          
          wait 1,500
               If Window("Mozilla Firefox").Dialog("Authentication Required").Exist Then
						while Window("Mozilla Firefox").Dialog("Authentication Required").Exist 
						Window("Mozilla Firefox").Dialog("Authentication Required").Activate
						Set WshShell = CreateObject("WScript.Shell")  
						WshShell.SendKeys Environment("ABN_IB_GHIALogin_UserName")
						WshShell.SendKeys "{TAB}"
						WshShell.SendKeys Environment("ABN_IB_GHIALogin_Password")
						WshShell.SendKeys "{TAB}"
						WshShell.SendKeys "{ENTER}"
						wait 1
						Wend
					End If
               
          Case "CHROME"
               If Window("Google Chrome").InsightObject("InsightObject").Exist Then
                    Set objShell = CreateObject("WScript.Shell")
                    While Window("Google Chrome").InsightObject("InsightObject").Exist                
                       objShell.SendKeys Environment("ABN_IB_GHIALogin_UserName")
                       objShell.SendKeys "{TAB}"
                       objShell.SendKeys Environment("ABN_IB_GHIALogin_Password")
                       objShell.SendKeys "{TAB}"
                       objShell.SendKeys "{ENTER}"               
                    Wend
                    Set objShell = Nothing
               End If         
       End Select      
         
     End If
                  
    If Browser("MSec Test Application").Link("Secondary User services").Exist Then 
       Browser("MSec Test Application").Link("Secondary User services").Click
    Else
       Call FNC_captureScreenShotComponent(false,"Secondary User services link should be clicked successfully","Secondary User services link click failed") 
    End If


    If Browser("Browser").Page("MSec Test Application").Link("LogOnWho").Exist Then 
       Browser("Browser").Page("MSec Test Application").Link("LogOnWho").Click
    Else
   	 	Call FNC_captureScreenShotComponent(false,"LogOnWho link should be clicked successfully","LogOnWho link click failed") 
    End If 
    
    BC_number = "BC" & Data("BC_number")
    If Browser("Browser").Page("MSec Test Application").WebElement("InputBC_number").Exist Then 
		If Browser("Browser").Page("MSec Test Application").WebEdit("BC_number").Exist Then 
	       Browser("Browser").Page("MSec Test Application").WebEdit("BC_number").Set BC_number
     	Else
			Call FNC_captureScreenShotComponent(false,"BC_number link should be clicked successfully","BC_number link click failed") 
    	End If  
    
    	If Browser("Browser").Page("MSec Test Application").Image("MsecOK").Exist Then 
       		Browser("Browser").Page("MSec Test Application").Image("MsecOK").Click
        Else
       		Call FNC_captureScreenShotComponent(false,"MsecOK link should be clicked successfully","MsecOK link click failed") 
    	End If  
		    strCookie = Browser("MSec Test Application").Page("MSec Test Application").Object.cookie
		    PositionofCookie = instr(1,strCookie,"SMSESSION")
		    Positionoffirst = instr(PositionofCookie+1,strCookie,"=")
		    positionofend = instr(Positionoffirst+1,strCookie,"=")
		    actual = positionofend - PositionofCookie + 1
		    sessionvalue = Mid(strCookie,PositionofCookie,actual)
		    Environment("SessionCookie") = Trim(sessionvalue)
		    Environment("SessionCookieGHIA") = Mid(Environment("SessionCookie"),11)
		   Environment("IsGHIALogin") = "Yes"
		    Browser("MSec Test Application").Close     
	 Else
		   Call FNC_captureScreenShotComponent(false,"InputBC_number link should be clicked successfully","InputBC_number link click failed")     
    End If
    
End Function 

Function FNC_KeyAddition ( key)
Keyvalue = right(key,4)
newval = Keyvalue + 1
If len(newval) = 1 Then
	final = "000" & newval
else
	final = "00" & newval
End If
 
 KeyAddition = left(key,len(key)-4) & final
 Environment("Key") = KeyAddition
End Function

Function FNC_searchingtransactionidInresponse(filepathname,searchstring,stringlength)
 	set fsoobj = createobject("Scripting.FileSystemObject")
 	set mytxt = fsoobj.OpenTextFile(filepathname,1)
			Do until mytxt.AtEndOfStream
			str1 = mytxt.ReadLine
			strpos=instr(str1,searchstring)
			mainstringlen=len(str1)
			substrlen=len(searchstring)
			strtpos=strpos+substrlen+1
			if  strpos>0 then
			mystr=mid(str1,strtpos,stringlength)
			Environment("TransactionId")=mystr
			Exit do
			Else
			Environment("TransactionId")=""
			Exit do
			End if 
			Loop
 End Function
 
 Function FNC_GHIALogin_emandatewishes()  
	SystemUtil.CloseProcessByName("FIREFOX.EXE")
	SystemUtil.Run "FIREFOX.EXE", Environment("ABN_IB_GHIALogin_URL"),"","","3"	
	wait 2
               Browser("MSec Test Application").WebElement("log on Intranet").Click
               Wait 0,500
 		  	If Dialog("Authentication Required").Exist Then
 		  		Set objShell = CreateObject("WScript.Shell")
				While Dialog("Authentication Required").Exist
					   objShell.SendKeys Data("Ghia_UserName")
                       objShell.SendKeys "{TAB}"
                       objShell.SendKeys Data("Ghia_Password")
                       objShell.SendKeys "{TAB}"
                       objShell.SendKeys "{ENTER}"
                    Wend
                    Set objShell = Nothing
               End If     
		strCookie = Browser("MSec Test Application").Page("MSec Test Application").Object.cookie
	PositionofCookie = instr(1,strCookie,"SMSESSION")	
	Positionoffirst = instr(PositionofCookie+1,strCookie,"=")
	positionofend = instr(Positionoffirst+1,strCookie,"=")
	actual = positionofend - PositionofCookie + 1
	sessionvalue = Mid(strCookie,PositionofCookie,actual)
	Environment("SessionCookie") = Trim(sessionvalue)
	Browser("MSec Test Application").WebElement("log off Intranet").Click
	wait 0,500
	Browser("MSec Test Application").DeleteCookies
	wait 0,500
	
	Browser("MSec Test Application").Close
	If Environment("SessionCookie") <> "" Then
		Reporter.ReportEvent micPass, "The User should be able to capture the session cookie successfully","The session cookie is captured successfully"
	Else
		Reporter.ReportEvent micFail, "The User should be able to capture the session cookie successfully","The session cookie is not captured successfully"
	End If
End Function 

Function FNC_DeleteCache() 
Dim root 
Set root = CreateObject("FPC.Root") 
Dim server 
Dim cacheDrives 
Dim cacheDrive 
Dim fso 
Set server = root.GetContainingServer() 
server.StopFirewallService() 
Set cacheDrives = server.CacheDrives 
Set fso = CreateObject("Scripting.FileSystemObject") 
For Each cacheDrive In cacheDrives 
    cacheFilePath = CacheDrive.Name & "\urlcache\Dir1.cdat" 
    fso.DeleteFile cacheFilePath 
Next 
server.StartFirewallService() 
End function 

Function FNC_DeleteFirefoxCache()
	
	Dim FSO

Set FSO = CreateObject("Scripting.FileSystemObject")

Dim oShell
Set oShell = CreateObject("WScript.Shell")

Dim sUserProf
sUserProf="C:\Users\AG0313\AppData\Roaming\Mozilla\Firefox\Profiles"

If FSO.FolderExists(sUserProf) Then
Set oFolder = FSO.GetFolder(sUserProf)
If oFolder.SubFolders.Count> 0 Then

For each oFolder in oFolder.SubFolders
Exit For
Next

Dim sPath
sPath = oFolder.Path
For each afile in FSO.GetFolder(sPath).Files
extension= fso.GetExtensionName(afile)

On Error Resume Next
If Instr(extension,"sqlite")>0 and Instr(afile.name,"cookies")>0 Then
FSO.DeleteFile(afile)
End If
On Error Goto 0

Next

End If
End If

End Function

Function FNC_DeleteFFCookies()
    Dim FSO, cookiePath
    Set FSO = CreateObject("Scripting.FileSystemObject")

    cookiePath = GetFFCookiesPath()

    If FSO.FileExists(cookiePath) Then FSO.DeleteFile cookiePath

End Function 

Function FNC_findContractDetails(API_Response)
	idStart=instr(1,API_Response,"id")
	'Start position of ID
	startId=idStart+5
	endId=instr(startId,API_Response,",")
	'End position of ID
	actualLength=endId-startId-1
	idValue=Mid(API_Response,startId,actualLength)
	'Capture ID
	Environment("idvalue")=idValue
	
	chidStart=instr(endId,API_Response,"chid")
	'Start position of chid
	startPositionChid=chidStart+7
	endChid=instr(startPositionChid,API_Response,",")
	'End position of chid
	chidLength=endChid-startPositionChid-1
	chidValue=Mid(API_Response,startPositionChid,chidLength)
	'Capture chid
	Environment("ChidValue")=chidValue
	
	blockStart=instr(endId,API_Response,"isBlocked")
	'Start position of isBlock indicator
	startBlock=blockStart+11
	endBlock=instr(startBlock,API_Response,",")
	'End position of isBlock indicator
	BlockLength=endBlock-startBlock
	blockFlag=Mid(API_Response,startBlock,BlockLength)
	'Capture isBlock indicator
	Environment("blockFlagIndicator")=blockFlag
	
	statusStart=instr(endId,API_Response,"status")
	'Start Position of status
	StartStatusPosition=statusStart+9
	endStatus=instr(StartStatusPosition,API_Response,",")
	'End position of status
	StatusLength=endStatus-StartStatusPosition-1
	Status=Mid(API_Response,StartStatusPosition,StatusLength)
	'Capture status
	Environment("contractStatus")=Status
	
	resourceTypeStart=instr(endStatus,API_Response,"resourceType")
	'Start position of resource type
	startPositionResourceType=resourceTypeStart+15
	endResourceType=instr(startPositionResourceType,API_Response,",")
	'End position of resource type
	ResourceTypeLength=endResourceType-startPositionResourceType-1
	ResourceType=Mid(API_Response,startPositionResourceType,ResourceTypeLength)
	'Capture resource type
	Environment("ContractResourceType")=ResourceType
	
	contractNameStart=instr(endResourceType,API_Response,"name")
	'Start position of contract name
	startPositionContractName=contractNameStart+7
	endPositionContractName=instr(startPositionContractName,API_Response,",")
	'End position of contract name
	ContractNameLength=endPositionContractName-startPositionContractName-1
	contractName=Mid(API_Response,startPositionContractName,ContractNameLength)
	'Capture contract name
	Environment("ContractName")=contractName
	
	productGroupStart=instr(endPositionContractName,API_Response,"productGroup")
	'Start position of productGroup
	startPositionproductGroup=productGroupStart+15
	endPositionproductGroup=instr(startPositionproductGroup,API_Response,",")
	'End position of productGroup
	productGroupLength=endPositionproductGroup-startPositionproductGroup-1
	productGroup=Mid(API_Response,startPositionproductGroup,productGroupLength)
	'Capture productGroup
	Environment("contractProductGroup")=productGroup
	
End Function

Function FNC_findActionNames(API_Response)
	idstart=instr(1,API_Response,"8_")
	actionstart=instr(idstart,API_Response,"actions")
	actionend=instr(actionstart,API_Response,"[")
	outputend=instr(actionend,API_Response,"]")+1
	actionlength=outputend-actionend
	actionmain=Mid(API_Response,actionend,actionlength)
	Environment("action")=actionmain
End Function

Function FNC_findIncludeActionNames(API_Response)
	idStart=instr(1,API_Response,"id")
	'Start position of ID
	startId=idStart+5
	endId=instr(startId,API_Response,",")
	'End position of ID
	actualLength=endId-startId-1
	idValue=Mid(API_Response,startId,actualLength)
	'Capture ID
	Environment("idvalue")=idValue
	
	blockStart=instr(endId,API_Response,"isBlocked")
	'Start position of isBlock indicator
	startBlock=blockStart+11
	endBlock=instr(startBlock,API_Response,",")
	'End position of isBlock indicator
	BlockLength=endBlock-startBlock
	blockFlag=Mid(API_Response,startBlock,BlockLength)
	'Capture isBlock indicator
	Environment("blockFlagIndicator")=blockFlag
	
End Function

'-------------------------------------------------- BA097 ---------------------------------------------------------------------
Function FNC_DocSummaryscreen()
	Dim sbcnummer,sstartdate,sstartdatesplit,sstartday,sstartmonth,sstartyear
	Dim senddate,senddatesplit,sendday,sendmonth,sendyear
	
	If Data("BCNumber") <> "" Then
		sbcnummer = Data("BCNumber")
	End If
	
	If Data("StartDate") <> "" Then
		sstartdate = Data("StartDate")
		'Splitting start date in terms on day,month & year
		sstartdatesplit = Split(sstartdate, "-")
		sstartday = sstartdatesplit(0)
		sstartmonth = sstartdatesplit(1)
		sstartyear = sstartdatesplit(2)
	End If
	
	If Data("EndDate") <> "" Then
		senddate = Data("EndDate")
		'Splitting end date in terms on day,month & year
		senddatesplit = Split(senddate, "-")
		sendday = senddatesplit(0)
		sendmonth = senddatesplit(1)
		sendyear = senddatesplit(2)
	End If	
	
	If Browser("Doc summary").Page("Doc summary").WebElement("Content").Exist(10) Then
		If Browser("Doc summary").Page("Doc summary").WebElement("Content").WebElement("DinoSearchRegistration").Exist(10) Then
			Call FNC_captureScreenShotComponent(TRUE,"Login into GHIA environement","User is able to login successfully")
			If Browser("Doc summary").Page("Doc summary").WebElement("Content").WebElement("DinoSearchRegistration").Exist(10) Then		
				If Browser("Doc summary").Page("Doc summary").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("BCnummer").Exist(10) and Browser("Doc summary").Page("Doc summary").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("startDay").Exist(10) and Browser("Doc summary").Page("Doc summary").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("startMonth").Exist(10) and Browser("Doc summary").Page("Doc summary").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("startYear").Exist(10) and Browser("Doc summary").Page("Doc summary").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("endDay").Exist(10) and Browser("Doc summary").Page("Doc summary").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("endMonth").Exist(10) and Browser("Doc summary").Page("Doc summary").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("endYear").Exist(10) and Browser("Doc summary").Page("Doc summary").WebElement("Content").WebElement("DinoSearchRegistration").Link("Zoek op BC nummer").Exist(10) Then
					Call FNC_captureScreenShotComponent(TRUE,"Click on Doc summary tab","User is able to see field lables: Zoek Doc summary,BC nummer,Startdatum,Einddatum,Zoek op BC nummer button correctly")
					Browser("Doc summary").Page("Doc summary").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("BCnummer").Set sbcnummer
					Browser("Doc summary").Page("Doc summary").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("startDay").Set sstartday
					Browser("Doc summary").Page("Doc summary").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("startMonth").Set sstartmonth
					Browser("Doc summary").Page("Doc summary").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("startYear").Set sstartyear
					Browser("Doc summary").Page("Doc summary").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("endDay").Set sendday
					Browser("Doc summary").Page("Doc summary").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("endMonth").Set sendmonth
					Browser("Doc summary").Page("Doc summary").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("endYear").Set sendyear
					Browser("Doc summary").Page("Doc summary").WebElement("Content").WebElement("DinoSearchRegistration").Link("Zoek op BC nummer").Click					
				Else
					
					Call FNC_captureScreenShotComponent(FALSE,"Click on Doc summary tab","User is not able to see field lables: Zoek Doc summary,BC nummer,Startdatum,Einddatum,Zoek op BC nummer button correctly")
				End If
			Else
				
				Call FNC_captureScreenShotComponent(FALSE,"Click on Doc summary tab","User is not able to see field lables: Zoek Doc summary,BC nummer,Startdatum,Einddatum,Zoek op BC nummer button correctly")
			End If
		Else
	
			Call FNC_captureScreenShotComponent(FALSE,"Login into GHIA environement","User is not able to login successfully")
			Reporter.ReportEvent micFail, "User is not able to login successfully"
		End If
	Else

		Call FNC_captureScreenShotComponent(FALSE,"Login into GHIA environement","User is not able to login successfully")
		Reporter.ReportEvent micFail, "User is not able to login successfully"
	End If

End Function



Function FNC_VerifyDocSummary_ZoekResultaat()

	Dim irowcount,i
	Dim sStreamID,sProcessStatus,sReasonCode
	
	If Browser("Doc summary").Page("Doc summary").WebElement("Content").WebElement("Zoek resultaat").Exist(10) and Browser("Doc summary").Page("Doc summary").WebElement("Content").WebElement("Zoek resultaat header").Exist(10) Then
		Call FNC_captureScreenShotComponent(TRUE,"Enter valid BC number and enter/select start date, end date and click on Zoek op BC nummer","User is able to see the stream details displayed under Zoek resultaat")
		If Browser("Doc summary").Page("Doc summary").WebElement("Content").WebTable("Zoek resultaat data").Exist(10) Then
			irowcount = Trim(Browser("Doc summary").Page("Doc summary").WebElement("Content").WebTable("Zoek resultaat data").RowCount)
			For i = 1 To irowcount Step 2				
				sStreamID = Trim(Browser("Doc summary").Page("Doc summary").WebElement("Content").WebTable("Zoek resultaat data").GetCellData(i,1))
				If i=1  Then
					Environment("StreamID") = sStreamID
				End If				
				sProcessStatus = Trim(Browser("Doc summary").Page("Doc summary").WebElement("Content").WebTable("Zoek resultaat data").GetCellData(i,2))
				sReasonCode = Trim(Browser("Doc summary").Page("Doc summary").WebElement("Content").WebTable("Zoek resultaat data").GetCellData(i,3))							
				If sStreamID <> "" and sProcessStatus <> "" and sReasonCode <> "" Then
					Call FNC_captureScreenShotComponent(TRUE,"Verify the Stream details:Stream ID,Process status and Reasoncode should be displayed correctly under Zoek resultaat","Stream details: Stream ID- "& sStreamID &",Process status- "& sProcessStatus &",Reasoncode- "& sReasonCode &" is displayed correctly under Zoek resultaat section")
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify the Stream details:Stream ID,Process status and Reasoncode should be displayed correctly under Zoek resultaat","Stream details: Stream ID- "& sStreamID &",Process status- "& sProcessStatus &",Reasoncode- "& sReasonCode &" is not displayed correctly under Zoek resultaat section")
				End If				
			Next		
		Else
			
			Call FNC_captureScreenShotComponent(FALSE,"Verify the Stream details:Stream ID,Process status and Reasoncode should be displayed correctly under Zoek resultaat","Stream details: Stream ID- "& sStreamID &",Process status- "& sProcessStatus &",Reasoncode- "& sReasonCode &" is not displayed correctly under Zoek resultaat section")
		End If				
	Else

		Call captureScreenShotComponent(FALSE,"Enter valid BC number and enter/select start date, end date and click on Zoek op BC nummer","User is not able to see the stream details displayed under Zoek resultaat")
	End If
	
End Function

Function FNC_VerifyDocSummary_DocSummaryInformatie()

	Dim obj_DomObjects,int_Length
	Dim sStreamID,sProperty,sPropertyVal
	
	sStreamID = Environment("StreamID")
	If Browser("Doc summary").Page("Doc summary").WebElement("Content").WebTable("Zoek resultaat data").WebElement("TRdata").Exist(10) Then
		Browser("Doc summary").Page("Doc summary").WebElement("Content").WebTable("Zoek resultaat data").WebElement("TRdata").FireEvent("onmouseover")
		Browser("Doc summary").Page("Doc summary").WebElement("Content").WebTable("Zoek resultaat data").WebElement("TRdata").WebElement("openDetails").Click
		If Browser("Doc summary").Page("Doc summary").WebElement("DocSummary informatie").Exist(10) Then
			Call FNC_captureScreenShotComponent(TRUE,"Click on Open link present on right side of search row","User is redirected to the Doc summary informatie screen displaying overview of the selected stream")
			
			'Doc Summary key
			Set obj_DomObjects = Browser("Doc summary").Page("Doc summary").WebElement("DocSummary informatie").WebElement("Doc summary key").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Doc summary").Page("Doc summary").WebElement("DocSummary informatie").WebElement("Doc summary key").GetROProperty("innertext")
				If sProperty <> ""	Then			
					Call FNC_captureScreenShotComponent(TRUE,"Verify Doc summary key on Doc summary informatie screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify Doc summary key on Doc summary informatie screen","Doc summary key "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				End If	
	            Set obj_DomObjects = Nothing
			End If	
			
			'User ID
			Set obj_DomObjects = Browser("Doc summary").Page("Doc summary").WebElement("DocSummary informatie").WebElement("User ID").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Doc summary").Page("Doc summary").WebElement("DocSummary informatie").WebElement("User ID").GetROProperty("innertext")
				If sProperty <> "" Then
					Call FNC_captureScreenShotComponent(TRUE,"Verify User ID on Doc summary informatie screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")				
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify User ID on Doc summary informatie screen","User ID "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				 End If	
	            Set obj_DomObjects = Nothing
			End If	
			
			'BCN subscriber
			Set obj_DomObjects = Browser("Doc summary").Page("Doc summary").WebElement("DocSummary informatie").WebElement("BCN subscriber").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Doc summary").Page("Doc summary").WebElement("DocSummary informatie").WebElement("BCN subscriber").GetROProperty("innertext")  
				If sProperty <> "" Then
					Call FNC_captureScreenShotComponent(TRUE,"Verify BCN subscriber on Doc summary informatie screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")								
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify BCN subscriber on Doc summary informatie screen","BCN subscriber "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				End If	
	            Set obj_DomObjects = Nothing
			End If	
			
			'BCN receiver
			Set obj_DomObjects = Browser("Doc summary").Page("Doc summary").WebElement("DocSummary informatie").WebElement("BCN receiver").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Doc summary").Page("Doc summary").WebElement("DocSummary informatie").WebElement("BCN receiver").GetROProperty("innertext")  
				
				If sProperty <> "" Then
					Call FNC_captureScreenShotComponent(TRUE,"Verify BCN receiver on Doc summary informatie screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")												
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify BCN receiver on Doc summary informatie screen","BCN receiver "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				End If	
	            Set obj_DomObjects = Nothing
			End If	
			
			'Document ID
			Set obj_DomObjects = Browser("Doc summary").Page("Doc summary").WebElement("DocSummary informatie").WebElement("Document ID").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Doc summary").Page("Doc summary").WebElement("DocSummary informatie").WebElement("Document ID").GetROProperty("innertext")
				If sProperty <> "" Then						
					Call FNC_captureScreenShotComponent(TRUE,"Verify Document ID on Doc summary informatie screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")												
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify Document ID on Doc summary informatie screen","Document ID "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				End If	
	            Set obj_DomObjects = Nothing
			End If	
			
			'Document type
			Set obj_DomObjects = Browser("Doc summary").Page("Doc summary").WebElement("DocSummary informatie").WebElement("Document type").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Doc summary").Page("Doc summary").WebElement("DocSummary informatie").WebElement("Document type").GetROProperty("innertext")
				If sProperty <> "" Then	
					Call FNC_captureScreenShotComponent(TRUE,"Verify Document type on Doc summary informatie screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")																
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify Document type on Doc summary informatie screen","Document type "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				End If	
	            Set obj_DomObjects = Nothing
			End If
			
			'Subject
			Set obj_DomObjects = Browser("Doc summary").Page("Doc summary").WebElement("DocSummary informatie").WebElement("Subject").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Doc summary").Page("Doc summary").WebElement("DocSummary informatie").WebElement("Subject").GetROProperty("innertext")
				If sProperty <> "" Then
					Call FNC_captureScreenShotComponent(TRUE,"Verify Subject on Doc summary informatie screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")																				
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify Subject on Doc summary informatie screen","Subject "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				End If	
	            Set obj_DomObjects = Nothing
			End If
			
			'Stream ID			
			Set obj_DomObjects = Browser("Doc summary").Page("Doc summary").WebElement("DocSummary informatie").WebElement("Stream ID").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Doc summary").Page("Doc summary").WebElement("DocSummary informatie").WebElement("Stream ID").GetROProperty("innertext")
				If sProperty <> "" Then						
					Call FNC_captureScreenShotComponent(TRUE,"Verify Stream ID on Doc summary informatie screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify Stream ID on Doc summary informatie screen","Stream ID "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				End If	
	            Set obj_DomObjects = Nothing
			End If	
			
			'Clicking on Terug naar overzicht link
			If Browser("Doc summary").Page("Doc summary").Link("Terug naar overzicht").Exist(10) Then
			    Browser("Doc summary").Page("Doc summary").Link("Terug naar overzicht").Click
			    If Browser("Doc summary").Page("Doc summary").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("BCnummer").Exist(10) Then
			    	Call FNC_captureScreenShotComponent(TRUE,"Click on Terug naar overzicht link","User is navigated back to the Doc summary screen")																				
				Else
			    	Call FNC_captureScreenShotComponent(FALSE,"Click on Terug naar overzicht link","User is not navigated back to the Doc summary screen")																				
				End If
		     Else
		     	
		     	Call FNC_captureScreenShotComponent(FALSE,"Click on Terug naar overzicht link","User is not navigated back to the Doc summary screen")																				
			 End If
	    Else
	    	
	    	Call FNC_captureScreenShotComponent(FALSE,"Click on Open link present on right side of search row","User is not redirected to the Doc summary informatie screen displaying overview of the selected stream")
		 End If
    Else
    
		Call FNC_captureScreenShotComponent(FALSE,"Click on Open link present on right side of search row","Open link is not present on right side of search row")    
	End If
	
	
End Function 


Function FNC_Registratiestatusscreen()
	Dim sbcnummer,sstartdate,sstartdatesplit,sstartday,sstartmonth,sstartyear
	Dim senddate,senddatesplit,sendday,sendmonth,sendyear
	If Data("BCNumber") <> "" Then
		sbcnummer = Data("BCNumber")
	End If
	
	If Data("StartDate") <> "" Then
		sstartdate = Data("StartDate")
		'Splitting start date in terms on day,month & year
		sstartdatesplit = Split(sstartdate, "-")
		sstartday = sstartdatesplit(0)
		sstartmonth = sstartdatesplit(1)
		sstartyear = sstartdatesplit(2)
	End If
	
	If Data("EndDate") <> "" Then
		senddate = Data("EndDate")
		'Splitting end date in terms on day,month & year
		senddatesplit = Split(senddate, "-")
		sendday = senddatesplit(0)
		sendmonth = senddatesplit(1)
		sendyear = senddatesplit(2)
	End If	
	
	If Browser("DinoBatchV‪iewer").Page("DinoBatchViewer").WebElement("Content").Exist(10) Then
		If Browser("DinoBatchV‪iewer").Page("DinoBatchViewer").WebElement("Content").WebElement("Registratiestatus").Exist(10) Then
			Call FNC_captureScreenShotComponent(TRUE,"Login into GHIA environement","User is able to login successfully")
			Browser("DinoBatchV‪iewer").Page("DinoBatchViewer").WebElement("Content").WebElement("Registratiestatus").Click
			If Browser("Registratiestatus").Page("Registratiestatus").WebElement("Content").WebElement("DinoSearchRegistration").Exist(10) Then		
				If Browser("Registratiestatus").Page("Registratiestatus").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("BCnummer").Exist(10) and Browser("Registratiestatus").Page("Registratiestatus").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("startDay").Exist(10) and Browser("Registratiestatus").Page("Registratiestatus").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("startMonth").Exist(10) and Browser("Registratiestatus").Page("Registratiestatus").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("startYear").Exist(10) and Browser("Registratiestatus").Page("Registratiestatus").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("endDay").Exist(10) and Browser("Registratiestatus").Page("Registratiestatus").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("endMonth").Exist(10) and Browser("Registratiestatus").Page("Registratiestatus").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("endYear").Exist(10) and Browser("Registratiestatus").Page("Registratiestatus").WebElement("Content").WebElement("DinoSearchRegistration").Link("Zoek op BC nummer").Exist(10) Then
					Call FNC_captureScreenShotComponent(TRUE,"Click on Registratiestatus tab","User is able to see field lables: Zoek client,BC nummer,Startdatum <optioneel>,Einddatum <optioneel>,Zoek op BC nummer button correctly")
					Browser("Registratiestatus").Page("Registratiestatus").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("BCnummer").Set sbcnummer
					Browser("Registratiestatus").Page("Registratiestatus").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("startDay").Set sstartday
					Browser("Registratiestatus").Page("Registratiestatus").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("startMonth").Set sstartmonth
					Browser("Registratiestatus").Page("Registratiestatus").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("startYear").Set sstartyear
					Browser("Registratiestatus").Page("Registratiestatus").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("endDay").Set sendday
					Browser("Registratiestatus").Page("Registratiestatus").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("endMonth").Set sendmonth
					Browser("Registratiestatus").Page("Registratiestatus").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("endYear").Set sendyear
					Browser("Registratiestatus").Page("Registratiestatus").WebElement("Content").WebElement("DinoSearchRegistration").Link("Zoek op BC nummer").Click					
				Else
					
					Call FNC_captureScreenShotComponent(FALSE,"Click on Registratiestatus tab","User is not able to see field lables: Zoek client,BC nummer,Startdatum <optioneel>,Einddatum <optioneel>,Zoek op BC nummer button correctly")
				End If
			Else
			
				Call FNC_captureScreenShotComponent(FALSE,"Click on Registratiestatus tab","User is not able to see field lables: Zoek client,BC nummer,Startdatum <optioneel>,Einddatum <optioneel>,Zoek op BC nummer button correctly")
			End If
		Else
		
			Call FNC_captureScreenShotComponent(FALSE,"Login into GHIA environement","User is not able to login successfully")
		End If
	Else
		
		Call FNC_captureScreenShotComponent(FALSE,"Login into GHIA environement","User is not able to login successfully")
	End If

End Function


Function FNC_VerifyRegistratiestatus_ZoekResultaat()
	Dim obj_DomObjects,int_Length
	Dim sExpBCnumber,sProperty,sPropertyVal
	sExpBCnumber = Data("BCNumber")
	If Browser("Registratiestatus").Page("Registratiestatus").WebElement("Content").WebElement("Zoek resultaat header").Exist(10) and Browser("Registratiestatus").Page("Registratiestatus").WebElement("User identification").Exist(10) and Browser("Registratiestatus").Page("Registratiestatus").WebElement("Zoek resultaat section").Exist(10) Then
		Call FNC_captureScreenShotComponent(TRUE,"Enter valid BC number and enter/select start date, end date (which is optional) and click on Zoek op BC nummer","User is able to see the registration details displayed for each stream id under Zoek resultaat")
		
		'User Identification 			
		Set obj_DomObjects = Browser("Registratiestatus").Page("Registratiestatus").WebElement("User identification").Object.GetElementsByTagName("th")    
		If obj_DomObjects Is Nothing Then
		Else	
			int_Length = obj_DomObjects.Length 
			sProperty = Browser("Registratiestatus").Page("Registratiestatus").WebElement("User identification").GetROProperty("innertext")
			If sProperty <> "" Then						
				Call FNC_captureScreenShotComponent(TRUE,"Verify User Identification  under Zoek resultaat section",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")
			Else
				Call FNC_captureScreenShotComponent(FALSE,"Verify User Identification  under Zoek resultaat section","User Identification "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
			End If	
	       		Set obj_DomObjects = Nothing			
		End If
		
		'BCN subscriber 			
		Set obj_DomObjects = Browser("Registratiestatus").Page("Registratiestatus").WebElement("Zoek resultaat section").WebElement("BCN subscriber").Object.GetElementsByTagName("td")    
		If obj_DomObjects Is Nothing Then
		Else	
			int_Length = obj_DomObjects.Length 
			sProperty = Browser("Registratiestatus").Page("Registratiestatus").WebElement("Zoek resultaat section").WebElement("BCN subscriber").GetROProperty("innertext")
			If sProperty <> "" Then						
				Call FNC_captureScreenShotComponent(TRUE,"Verify BCN subscriber under Zoek resultaat section",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")
			Else
				Call FNC_captureScreenShotComponent(FALSE,"Verify BCN subscriber under Zoek resultaat section","BCN subscriber "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
			End If	
	       		Set obj_DomObjects = Nothing			
		End If
		
		'BCN receiver 			
		Set obj_DomObjects = Browser("Registratiestatus").Page("Registratiestatus").WebElement("Zoek resultaat section").WebElement("BCN receiver").Object.GetElementsByTagName("td")    
		If obj_DomObjects Is Nothing Then
		Else	
			int_Length = obj_DomObjects.Length 
			sProperty = Browser("Registratiestatus").Page("Registratiestatus").WebElement("Zoek resultaat section").WebElement("BCN receiver").GetROProperty("innertext")
			If sProperty <> "" Then
				Call FNC_captureScreenShotComponent(TRUE,"Verify BCN receiver under Zoek resultaat section",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")
			Else
				Call FNC_captureScreenShotComponent(FALSE,"Verify BCN receiver under Zoek resultaat section","BCN receiver "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
			End If	
	        Set obj_DomObjects = Nothing			
		End If
		
		'Stream ID			
		Set obj_DomObjects = Browser("Registratiestatus").Page("Registratiestatus").WebElement("Zoek resultaat section").WebElement("Stream ID").Object.GetElementsByTagName("td")    
		If obj_DomObjects Is Nothing Then
		Else	
			int_Length = obj_DomObjects.Length 
			sProperty = Browser("Registratiestatus").Page("Registratiestatus").WebElement("Zoek resultaat section").WebElement("Stream ID").GetROProperty("innertext")
			If sProperty <> "" Then	
				Call FNC_captureScreenShotComponent(TRUE,"Verify Stream ID under Zoek resultaat section",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")			
			Else
				Call FNC_captureScreenShotComponent(FALSE,"Verify Stream ID under Zoek resultaat section","Stream ID "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")	
			End If	
	        Set obj_DomObjects = Nothing			
		End If
		
		'SSCC		
		Set obj_DomObjects = Browser("Registratiestatus").Page("Registratiestatus").WebElement("Zoek resultaat section").WebElement("SSCC").Object.GetElementsByTagName("td")    
		If obj_DomObjects Is Nothing Then
		Else	
			int_Length = obj_DomObjects.Length 
			sProperty = Browser("Registratiestatus").Page("Registratiestatus").WebElement("Zoek resultaat section").WebElement("SSCC").GetROProperty("innertext")
			If sProperty <> "" Then	
				Call FNC_captureScreenShotComponent(TRUE,"Verify SSCC under Zoek resultaat section",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")						
			Else
				Call FNC_captureScreenShotComponent(FALSE,"Verify SSCC under Zoek resultaat section","SSCC "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")						
			End If	
	        Set obj_DomObjects = Nothing			
		End If
		
		'Process status	
		Set obj_DomObjects = Browser("Registratiestatus").Page("Registratiestatus").WebElement("Zoek resultaat section").WebElement("Process status").Object.GetElementsByTagName("td")    
		If obj_DomObjects Is Nothing Then
		Else	
			int_Length = obj_DomObjects.Length 
			sProperty = Browser("Registratiestatus").Page("Registratiestatus").WebElement("Zoek resultaat section").WebElement("Process status").GetROProperty("innertext")
			If sProperty <> "" Then	
				Call FNC_captureScreenShotComponent(TRUE,"Verify Process status under Zoek resultaat section",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")									
			Else
				Call FNC_captureScreenShotComponent(FALSE,"Verify Process status under Zoek resultaat section","Process status "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")									
			End If	
	        Set obj_DomObjects = Nothing			
		End If
		
		'Reason code	
		Set obj_DomObjects = Browser("Registratiestatus").Page("Registratiestatus").WebElement("Zoek resultaat section").WebElement("Reason code").Object.GetElementsByTagName("td")    
		If obj_DomObjects Is Nothing Then
		Else	
			int_Length = obj_DomObjects.Length 
			sProperty = Browser("Registratiestatus").Page("Registratiestatus").WebElement("Zoek resultaat section").WebElement("Reason code").GetROProperty("innertext")
			If sProperty <> "" Then	
				Call FNC_captureScreenShotComponent(TRUE,"Verify Reason code under Zoek resultaat section",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")												
			Else
				Call FNC_captureScreenShotComponent(FALSE,"Verify Reason code under Zoek resultaat section","Reason code "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")											
			End If	
	        Set obj_DomObjects = Nothing			
		End If
		
		'Client name	
		Set obj_DomObjects = Browser("Registratiestatus").Page("Registratiestatus").WebElement("Zoek resultaat section").WebElement("Client name").Object.GetElementsByTagName("td")    
		If obj_DomObjects Is Nothing Then
		Else	
			int_Length = obj_DomObjects.Length 
			sProperty = Browser("Registratiestatus").Page("Registratiestatus").WebElement("Zoek resultaat section").WebElement("Client name").GetROProperty("innertext")
			If sProperty <> "" Then	
				Call FNC_captureScreenShotComponent(TRUE,"Verify Client name under Zoek resultaat section",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")															
			Else
				Call FNC_captureScreenShotComponent(FALSE,"Verify Client name under Zoek resultaat section","Client name "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")															
				End If	
	        Set obj_DomObjects = Nothing			
		End If
	Else
		
		Call FNC_captureScreenShotComponent(FALSE,"Enter valid BC number and enter/select start date, end date (which is optional) and click on Zoek op BC nummer","User is not able to see the registration details displayed for each stream id under Zoek resultaat")
	End If
	
	
End Function

Function FNC_Exceptionsscreen()
	Dim sZoek,sZoekValue,sstartdate,sstartdatesplit,sstartday,sstartmonth,sstartyear
	Dim senddate,senddatesplit,sendday,sendmonth,sendyear

	If Data("Zoek") <> "" Then
		sZoek = Data("Zoek")
	End If
	
	If Data("ZoekValue") <> "" Then
		sZoekValue = Data("ZoekValue")
	End If
	
	If Data("StartDate") <> "" Then
		sstartdate = Data("StartDate")
		'Splitting start date in terms on day,month & year
		sstartdatesplit = Split(sstartdate, "-")
		sstartday = sstartdatesplit(0)
		sstartmonth = sstartdatesplit(1)
		sstartyear = sstartdatesplit(2)
	End If
	
	If Data("EndDate") <> "" Then
		senddate = Data("EndDate")
		'Splitting end date in terms on day,month & year
		senddatesplit = Split(senddate, "-")
		sendday = senddatesplit(0)
		sendmonth = senddatesplit(1)
		sendyear = senddatesplit(2)
	End If	
	

	Browser("Foutmelding").Page("Exceptions").WebElement("Doc summary").Click
	If Browser("Doc summary").Page("Doc summary").WebElement("Content").Exist(10) OR Browser("DinoBatchV‪iewer").Page("DinoBatchViewer").WebElement("Content").Exist(10) Then
		If Browser("Doc summary").Page("Doc summary").WebElement("Content").WebElement("DinoSearchRegistration").Exist(10) Then
			Call FNC_captureScreenShotComponent(TRUE,"Login into GHIA environement","User is able to login successfully")
			Browser("Foutmelding").Page("Doc summary").WebElement("Exceptions").Click
			If Browser("Exceptions").Page("Exceptions").WebElement("Content").WebElement("DinoSearchRegistration").Exist(10) Then		
				If Browser("Exceptions").Page("Exceptions").WebElement("Content").WebElement("DinoSearchRegistration").WebList("Zoek").Exist(10) and Browser("Exceptions").Page("Exceptions").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("startDay").Exist(10) and Browser("Exceptions").Page("Exceptions").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("startMonth").Exist(10) and Browser("Exceptions").Page("Exceptions").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("startYear").Exist(10) and Browser("Exceptions").Page("Exceptions").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("endDay").Exist(10) and Browser("Exceptions").Page("Exceptions").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("endMonth").Exist(10) and Browser("Exceptions").Page("Exceptions").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("endYear").Exist(10) and Browser("Exceptions").Page("Exceptions").WebElement("Content").WebElement("DinoSearchRegistration").Link("Zoek exception").Exist(10) Then
					Call FNC_captureScreenShotComponent(TRUE,"Click on Exceptions tab","User is able to see below fields: Zoek dropdown with default value as <start-en Eind datum> - other values are Stream ID,Reason code,SSCC, Startdatum <optioneel>, Einddatum <optioneel>, Zoek Exception button correctly")
					Browser("Exceptions").Page("Exceptions").WebElement("Content").WebElement("DinoSearchRegistration").WebList("Zoek").Select sZoek
					Browser("Exceptions").Page("Exceptions").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("Zoek Value").Set sZoekValue
					Browser("Exceptions").Page("Exceptions").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("startDay").Set sstartday
					Browser("Exceptions").Page("Exceptions").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("startMonth").Set sstartmonth
					Browser("Exceptions").Page("Exceptions").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("startYear").Set sstartyear
					Browser("Exceptions").Page("Exceptions").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("endDay").Set sendday
					Browser("Exceptions").Page("Exceptions").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("endMonth").Set sendmonth
					Browser("Exceptions").Page("Exceptions").WebElement("Content").WebElement("DinoSearchRegistration").WebEdit("endYear").Set sendyear
					Browser("Exceptions").Page("Exceptions").WebElement("Content").WebElement("DinoSearchRegistration").Link("Zoek exception").Click					
				Else
					
					Call FNC_captureScreenShotComponent(FALSE,"Click on Exceptions tab","User is not able to see below fields: Zoek dropdown with default value as <start-en Eind datum> - other values are Stream ID,Reason code,SSCC, Startdatum <optioneel>, Einddatum <optioneel>, Zoek Exception button correctly")
				End If
			Else
			
				Call FNC_captureScreenShotComponent(FALSE,"Click on Exceptions tab","User is not able to see below fields: Zoek dropdown with default value as <start-en Eind datum> - other values are Stream ID,Reason code,SSCC, Startdatum <optioneel>, Einddatum <optioneel>, Zoek Exception button correctly")
			End If
		Else
			
			Call FNC_captureScreenShotComponent(FALSE,"Login into GHIA environement","User is not able to login successfully")
		End If
	Else
		
		Call FNC_captureScreenShotComponent(FALSE,"Login into GHIA environement","User is not able to login successfully")
	End If

End Function

Function FNC_VerifyExceptions_ZoekResultaten()

	Dim irowcount,i
	Dim sCreationDate,sSSCC,sReasonCode

	If Browser("Exceptions").Page("Exceptions").WebElement("Content").WebElement("Zoekresultaten").Exist(10) and Browser("Exceptions").Page("Exceptions").WebElement("Content").WebElement("Zoekresultaten header").Exist(10) Then
		Call FNC_captureScreenShotComponent(TRUE,"From Zoek drop down, select Stream ID/Reason code/SSCC enter valid value and Enter/select start date, end date (which is optional) and click on Zoek Exception","User is able to see the stream details displayed under Zoekresultaten")
		If Browser("Exceptions").Page("Exceptions").WebElement("Content").WebTable("Zoekresultaten data").Exist(10) Then
			irowcount = Trim(Browser("Exceptions").Page("Exceptions").WebElement("Content").WebTable("Zoekresultaten data").RowCount)
			For i = 1 To irowcount Step 2				
				sCreationDate = Trim(Browser("Exceptions").Page("Exceptions").WebElement("Content").WebTable("Zoekresultaten data").GetCellData(i,1))
				sSSCC = Trim(Browser("Exceptions").Page("Exceptions").WebElement("Content").WebTable("Zoekresultaten data").GetCellData(i,2))
				If i=1  Then
					Environment("CreationDate") = sCreationDate
					Environment("SSCC") = sSSCC
				End If
				sReasonCode = Trim(Browser("Exceptions").Page("Exceptions").WebElement("Content").WebTable("Zoekresultaten data").GetCellData(i,3))							
				If sCreationDate <> "" and sSSCC <> "" and sReasonCode <> "" Then
					Call FNC_captureScreenShotComponent(TRUE,"Verify the details under Zoekresultaten","Stream details: Creation Date- "& sCreationDate &",StreamID/SSCC- "& sSSCC &",Reasoncode- "& sReasonCode &" is displayed correctly under Zoekresultaten section")
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify the details under Zoekresultaten","Stream details: Creation Date- "& sCreationDate &",StreamID/SSCC- "& sSSCC &",Reasoncode- "& sReasonCode &" is not displayed correctly under Zoekresultaten section")
				End If				
			Next		
		Else
			
			Call FNC_captureScreenShotComponent(FALSE,"Verify the details under Zoekresultaten","Stream details: Creation Date- "& sCreationDate &",StreamID/SSCC- "& sSSCC &",Reasoncode- "& sReasonCode &" is not displayed correctly under Zoekresultaten section")
		End If				
	Else
		
		Call FNC_captureScreenShotComponent(FALSE,"From Zoek drop down, select Stream ID/Reason code/SSCC enter valid value and Enter/select start date, end date (which is optional) and click on Zoek Exception","User is not able to see the stream details displayed under Zoekresultaten")
	End If
	
End Function

Function FNC_VerifyExceptions_ExceptionDetailInformation()

	Dim obj_DomObjects,int_Length
	Dim sStreamID,sProperty,sPropertyVal

	sCreationDate = Environment("CreationDate") 
	sSSCC = Environment("SSCC")
	
	If Browser("Exceptions").Page("Exceptions").WebElement("Content").WebTable("Zoekresultaten data").WebElement("TRdata").Exist(10) Then
		Browser("Exceptions").Page("Exceptions").WebElement("Content").WebTable("Zoekresultaten data").WebElement("TRdata").FireEvent("onmouseover")
		Browser("Exceptions").Page("Exceptions").WebElement("Content").WebTable("Zoekresultaten data").WebElement("TRdata").WebElement("open").Click
		If Browser("Exceptions").Page("Exceptions").WebElement("Exception detail information").Exist(10) Then
			Call FNC_captureScreenShotComponent(TRUE,"Click on Open link present on the right of the search row displayed","User is redirected to the Exception detail information screen displaying exception details of the selected stream")
			Set obj_DomObjects = Browser("Exceptions").Page("Exceptions").WebElement("Exception detail information").WebElement("Document").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Exceptions").Page("Exceptions").WebElement("Exception detail information").WebElement("Document").GetROProperty("innertext")
				If sProperty <> "" Then						
					Call FNC_captureScreenShotComponent(TRUE,"Verify Document on Exception detail information screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify Document on Exception detail information screen","Document "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				End If	
	            Set obj_DomObjects = Nothing
			End If	
			
			'Stream ID
			Set obj_DomObjects = Browser("Exceptions").Page("Exceptions").WebElement("Exception detail information").WebElement("Stream ID").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Exceptions").Page("Exceptions").WebElement("Exception detail information").WebElement("Stream ID").GetROProperty("innertext")
				If sProperty <> "" Then						
					Call FNC_captureScreenShotComponent(TRUE,"Verify Stream ID on Exception detail information screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify Stream ID on Exception detail information screen","Stream ID "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				End If	
	            Set obj_DomObjects = Nothing
			End If	
			
			'User ID
			Set obj_DomObjects = Browser("Exceptions").Page("Exceptions").WebElement("Exception detail information").WebElement("User ID").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Exceptions").Page("Exceptions").WebElement("Exception detail information").WebElement("User ID").GetROProperty("innertext")
				If sProperty <> "" Then
					Call FNC_captureScreenShotComponent(TRUE,"Verify User ID on Exception detail information screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")				
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify User ID on Exception detail information screen","User ID "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				End If	
	            Set obj_DomObjects = Nothing
			End If	
			
			'Sender ID
			Set obj_DomObjects = Browser("Exceptions").Page("Exceptions").WebElement("Exception detail information").WebElement("Sender ID").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Exceptions").Page("Exceptions").WebElement("Exception detail information").WebElement("Sender ID").GetROProperty("innertext")
				If sProperty <> "" Then
					Call FNC_captureScreenShotComponent(TRUE,"Verify Sender ID on Exception detail information screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")								
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify Sender ID on Exception detail information screen","Sender ID "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				End If	
	            Set obj_DomObjects = Nothing
			End If	
			'SSCC
			Set obj_DomObjects = Browser("Exceptions").Page("Exceptions").WebElement("Exception detail information").WebElement("SSCC").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Exceptions").Page("Exceptions").WebElement("Exception detail information").WebElement("SSCC").GetROProperty("innertext")
				If sProperty <> "" Then
					Call FNC_captureScreenShotComponent(TRUE,"Verify SSCC on Exception detail information screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")												
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify SSCC on Exception detail information screen","SSCC "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				End If	
	            Set obj_DomObjects = Nothing
			End If	
			
			'Process status
			Set obj_DomObjects = Browser("Exceptions").Page("Exceptions").WebElement("Exception detail information").WebElement("Process status").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Exceptions").Page("Exceptions").WebElement("Exception detail information").WebElement("Process status").GetROProperty("innertext")
				If sProperty <> "" Then						
					Call FNC_captureScreenShotComponent(TRUE,"Verify Process status on Exception detail information screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")												
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify Process status on Exception detail information screen","Process status "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				End If	
	            Set obj_DomObjects = Nothing
			End If	
			
			'Reason code
			Set obj_DomObjects = Browser("Exceptions").Page("Exceptions").WebElement("Exception detail information").WebElement("Reason code").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Exceptions").Page("Exceptions").WebElement("Exception detail information").WebElement("Reason code").GetROProperty("innertext")
				If sProperty <> "" Then	
					Call FNC_captureScreenShotComponent(TRUE,"Verify Reason code on Exception detail information screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")																
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify Reason code on Exception detail information screen","Reason code "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				End If	
	            Set obj_DomObjects = Nothing
			End If	
			
			'Proccess status
			Set obj_DomObjects = Browser("Exceptions").Page("Exceptions").WebElement("Exception detail information").WebElement("Proccess status").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Exceptions").Page("Exceptions").WebElement("Exception detail information").WebElement("Proccess status").GetROProperty("innertext")
				If sProperty <> "" Then
					Call FNC_captureScreenShotComponent(TRUE,"Verify Proccess status on Exception detail information screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")																				
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify Proccess status on Exception detail information screen","Proccess status "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				End If	
	            Set obj_DomObjects = Nothing
			End If	
			
			'Creation date
			Set obj_DomObjects = Browser("Exceptions").Page("Exceptions").WebElement("Exception detail information").WebElement("Creation date").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Exceptions").Page("Exceptions").WebElement("Exception detail information").WebElement("Creation date").GetROProperty("innertext")
				If sProperty <> "" Then
					Call FNC_captureScreenShotComponent(TRUE,"Verify Creation date on Exception detail information screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")												
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify Creation date on Exception detail information screen","Creation date "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				End If	
	            Set obj_DomObjects = Nothing
			End If	
			

			'Clicking on Terug naar overzicht link
		    If Browser("Foutmelding").Page("Exceptions").Link("btBackTo").Exist(10) Then
			   Browser("Foutmelding").Page("Exceptions").Link("btBackTo").Click
			  	If Browser("Exceptions").Page("Exceptions").WebElement("Content").WebElement("DinoSearchRegistration").WebList("Zoek").Exist(10) Then
			    	Call FNC_captureScreenShotComponent(TRUE,"Click on Terug naar overzicht link","User is navigated back to the Zoek exception screen")																				
				 Else
			    	Call FNC_captureScreenShotComponent(FALSE,"Click on Terug naar overzicht link","User is not navigated back to the Zoek exception screen")																				
				End If
		     Else
		     	
		     	Call FNC_captureScreenShotComponent(FALSE,"Click on Terug naar overzicht link","Terug naar overzicht link is not displayed on Exception detail information screen")																				
			 End If
	    Else
	    
	    	Call FNC_captureScreenShotComponent(FALSE,"Click on Open link present on the right of the search row displayed","User is not redirected to the Exception detail information screen displaying exception details of the selected stream")
		End If
    Else
    
		Call FNC_captureScreenShotComponent(FALSE,"Click on Open link present on right side of search row","Open link is not present on right side of search row")    
	End If
	
	
End Function 


Function FNC_Batchviewerscreen()
	Dim sBatchID,sBSPID,sstartdate,sstartdatesplit,sstartday,sstartmonth,sstartyear
	Dim senddate,senddatesplit,sendday,sendmonth,sendyear
	If Data("BatchID") <> "" Then
		sBatchID = Data("BatchID")
	End If
	
	If Data("BSPID") <> "" Then
		sBSPID = Data("BSPID")
	End If
	
	If Data("StartDate") <> "" Then
		sstartdate = Data("StartDate")
		'Splitting start date in terms on day,month & year
		sstartdatesplit = Split(sstartdate, "-")
		sstartday = sstartdatesplit(0)
		sstartmonth = sstartdatesplit(1)
		sstartyear = sstartdatesplit(2)
	End If
	
	If Data("EndDate") <> "" Then
		senddate = Data("EndDate")
		'Splitting end date in terms on day,month & year
		senddatesplit = Split(senddate, "-")
		sendday = senddatesplit(0)
		sendmonth = senddatesplit(1)
		sendyear = senddatesplit(2)
	
End If	

	Browser("Foutmelding").Page("Batchviewer").WebElement("Doc Summary").Click
	If Browser("Doc summary").Page("Doc summary").WebElement("Content").Exist(10) Then
		If Browser("Doc summary").Page("Doc summary").WebElement("Content").WebElement("DinoSearchRegistration").Exist(10) Then
			Call FNC_captureScreenShotComponent(TRUE,"Login into GHIA environement","User is able to login successfully")
			Browser("Foutmelding").Page("Doc summary").WebElement("Batchviewer").Click
			If Browser("Batchviewer").Page("Batchviewer").WebElement("Zoek Batch ID").Exist(10) and Browser("Batchviewer").Page("Batchviewer").WebElement("Zoek BSP ID").Exist(10) Then	
				If Browser("Batchviewer").Page("Batchviewer").WebElement("Zoek Batch ID").WebElement("Zoek batch ID").Exist(10) and Browser("Batchviewer").Page("Batchviewer").WebElement("Zoek Batch ID").WebEdit("Batch ID").Exist(10) and Browser("Batchviewer").Page("Batchviewer").WebElement("Zoek Batch ID").Link("Zoek op Batch ID").Exist(10) and Browser("Batchviewer").Page("Batchviewer").WebElement("Zoek BSP ID").WebElement("Zoek BSP ID").Exist(10) and Browser("Batchviewer").Page("Batchviewer").WebElement("Zoek BSP ID").WebEdit("BSP ID").Exist(10) and Browser("Batchviewer").Page("Batchviewer").WebElement("Zoek BSP ID").Link("Zoek op BSP ID").Exist(10) Then
					Call FNC_captureScreenShotComponent(TRUE,"Click on Batchviewer tab","User is able to see below fields: Zoek batch ID header, Batch ID, Zoek op Batch ID button, Zoek BSP ID header, BSP ID, Start datum, Eind datum, Zoek op BSP ID button")
					Browser("Batchviewer").Page("Batchviewer").WebElement("Zoek Batch ID").WebEdit("Batch ID").Set sBatchID
					Browser("Batchviewer").Page("Batchviewer").WebElement("Zoek BSP ID").WebEdit("BSP ID").Set sBSPID
					Browser("Batchviewer").Page("Batchviewer").WebElement("Zoek BSP ID").WebEdit("startDay").Set sstartday
					Browser("Batchviewer").Page("Batchviewer").WebElement("Zoek BSP ID").WebEdit("startMonth").Set sstartmonth
					Browser("Batchviewer").Page("Batchviewer").WebElement("Zoek BSP ID").WebEdit("startYear").Set sstartyear
					Browser("Batchviewer").Page("Batchviewer").WebElement("Zoek BSP ID").WebEdit("endDay").Set sendday
					Browser("Batchviewer").Page("Batchviewer").WebElement("Zoek BSP ID").WebEdit("endMonth").Set sendmonth
					Browser("Batchviewer").Page("Batchviewer").WebElement("Zoek BSP ID").WebEdit("endYear").Set sendyear
					If sBatchID <> "" Then
						Browser("Batchviewer").Page("Batchviewer").WebElement("Zoek Batch ID").Link("Zoek op Batch ID").Click					
					ElseIf sBSPID <> "" Then
						Browser("Batchviewer").Page("Batchviewer").WebElement("Zoek BSP ID").Link("Zoek op BSP ID").Click
					End If					
				Else
					
					Call FNC_captureScreenShotComponent(FALSE,"Click on Batchviewer tab","User is not able to see below fields: Zoek batch ID header, Batch ID, Zoek op Batch ID button, Zoek BSP ID header, BSP ID, Start datum, Eind datum, Zoek op BSP ID button")
				End If
			Else
				
				Call FNC_captureScreenShotComponent(FALSE,"Click on Batchviewer tab","User is not able to see below fields: Zoek batch ID header, Batch ID, Zoek op Batch ID button, Zoek BSP ID header, BSP ID, Start datum, Eind datum, Zoek op BSP ID button")
			End If
		Else
			
			Call FNC_captureScreenShotComponent(FALSE,"Login into GHIA environement","User is not able to login successfully")
		End If
	Else
		
		Call FNC_captureScreenShotComponent(FALSE,"Login into GHIA environement","User is not able to login successfully")
	End If

End Function

Function FNC_VerifyBatchviewer_Zoekresultaten()

	Dim irowcount,i
	Dim sFileName,sFileID,sFileType
	
	
	If Browser("Batchviewer").Page("Batchviewer").WebElement("Zoekresultaten").Exist(10) and Browser("Batchviewer").Page("Batchviewer").WebElement("Zoekresultaten header").Exist(10) Then
		Call FNC_captureScreenShotComponent(TRUE,"Enter valid BSP ID/Batch ID, Enter/select start date, end date and click on Zoek op BSP ID / Zoek op Batch ID","User is able to see the stream details displayed under Zoekresultaten")
		If Browser("Batchviewer").Page("Batchviewer").WebTable("Zoekresultaten data").Exist(10) Then
			irowcount = Trim(Browser("Batchviewer").Page("Batchviewer").WebTable("Zoekresultaten data").RowCount)
			'Hard coding to 10 as there are more than 40 search results
			For i = 1 To 10 Step 2				
				sFileName = Trim(Browser("Batchviewer").Page("Batchviewer").WebTable("Zoekresultaten data").GetCellData(i,1))
				sFileID = Trim(Browser("Batchviewer").Page("Batchviewer").WebTable("Zoekresultaten data").GetCellData(i,2))
				If i=1  Then
					Environment("FileName") = sFileName
					Environment("FileID") = sFileID
				End If				
				
				sFileType = Trim(Browser("Batchviewer").Page("Batchviewer").WebTable("Zoekresultaten data").GetCellData(i,3))							
				If sFileName <> "" and sFileID <> "" and sFileType <> "" Then
					Call FNC_captureScreenShotComponent(TRUE,"Verify the Stream details:File Name,File ID and File Type should be displayed correctly under Zoek resultaat","Stream details: File Name- "& sFileName &",File ID- "& sFileID &",File Type- "& sFileType &" is displayed correctly under Zoekresultaten section")
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify the Stream details:File Name,File ID and File Type should be displayed correctly under Zoek resultaat","Stream details: File Name- "& sFileName &",File ID- "& sFileID &",File Type- "& sFileType &" is not displayed correctly under Zoekresultaten section")
				End If				
			Next		
		Else
			
			Call FNC_captureScreenShotComponent(FALSE,"Verify the Stream details:File Name,File ID and File Type should be displayed correctly under Zoek resultaat","Stream details: File Name- "& sFileName &",File ID- "& sFileID &",File Type- "& sFileType &" is not displayed correctly under Zoekresultaten section")
		End If				
	Else
		
		Call FNC_captureScreenShotComponent(FALSE,"Enter valid BSP ID/Batch ID, Enter/select start date, end date and click on Zoek op BSP ID / Zoek op Batch ID","User is not able to see the stream details displayed under Zoekresultaten")
	End If
	
End Function


Function FNC_VerifyBatchviewer_BatchdetailInformatie()

	Dim obj_DomObjects,int_Length
	Dim sFileName,sFileID,sProperty,sPropertyVal
	
	
	sFileName = Environment("FileName")
	sFileID = Environment("FileID")
	
	If Browser("Batchviewer").Page("Batchviewer").WebTable("Zoekresultaten data").WebElement("TRdata").Exist(10) Then
		Browser("Batchviewer").Page("Batchviewer").WebTable("Zoekresultaten data").WebElement("TRdata").FireEvent("onmouseover")
		Browser("Batchviewer").Page("Batchviewer").WebTable("Zoekresultaten data").WebElement("TRdata").WebElement("openDetails").Click
		
		If Browser("Batchviewer").Page("Batchviewer").WebTable("Batch detail  informatie").Exist(10) Then
			
			'File ID		
			Set obj_DomObjects = Browser("Batchviewer").Page("Batchviewer").WebTable("Batch detail  informatie").WebElement("File ID").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Batchviewer").Page("Batchviewer").WebTable("Batch detail  informatie").WebElement("File ID").GetROProperty("innertext")
				If sProperty <> "" Then						
					Call FNC_captureScreenShotComponent(TRUE,"Verify File ID on Batch detail informatie screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify File ID on Batch detail informatie screen","File ID "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				End If	
	            Set obj_DomObjects = Nothing
			End If	
			
			'File Name
			Set obj_DomObjects = Browser("Batchviewer").Page("Batchviewer").WebTable("Batch detail  informatie").WebElement("FileName").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Batchviewer").Page("Batchviewer").WebTable("Batch detail  informatie").WebElement("FileName").GetROProperty("innertext")
				If sProperty <> "" Then						
					Call FNC_captureScreenShotComponent(TRUE,"Verify File Name on Batch detail informatie screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify File Name on Batch detail informatie screen","File Name "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				End If	
	            Set obj_DomObjects = Nothing
			End If	
			
			'Batch ID
			Set obj_DomObjects = Browser("Batchviewer").Page("Batchviewer").WebTable("Batch detail  informatie").WebElement("Batch ID").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Batchviewer").Page("Batchviewer").WebTable("Batch detail  informatie").WebElement("Batch ID").GetROProperty("innertext")
				If sProperty <> "" Then
					Call FNC_captureScreenShotComponent(TRUE,"Verify Batch ID on Batch detail informatie screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")				
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify Batch ID on Batch detail informatie screen","User ID "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				End If	
	            Set obj_DomObjects = Nothing
			End If	
			
			'BSP
			Set obj_DomObjects = Browser("Batchviewer").Page("Batchviewer").WebTable("Batch detail  informatie").WebElement("BSP").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Batchviewer").Page("Batchviewer").WebTable("Batch detail  informatie").WebElement("BSP").GetROProperty("innertext")
				If sProperty <> "" Then
					Call FNC_captureScreenShotComponent(TRUE,"Verify BSP on Batch detail informatie screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")								
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify BSP on Batch detail informatie screen","BCN subscriber "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				End If	
	            Set obj_DomObjects = Nothing
			End If	
			
			'Date and Time
			Set obj_DomObjects = Browser("Batchviewer").Page("Batchviewer").WebTable("Batch detail  informatie").WebElement("Date and Time").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Batchviewer").Page("Batchviewer").WebTable("Batch detail  informatie").WebElement("Date and Time").GetROProperty("innertext")
				If sProperty <> "" Then
					Call FNC_captureScreenShotComponent(TRUE,"Verify Date and Time on Batch detail informatie screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")												
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify Date and Time on Batch detail informatie screen","BCN receiver "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				End If	
	            Set obj_DomObjects = Nothing
			End If	
			
			'File type | Direction
			Set obj_DomObjects = Browser("Batchviewer").Page("Batchviewer").WebTable("Batch detail  informatie").WebElement("File type").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Batchviewer").Page("Batchviewer").WebTable("Batch detail  informatie").WebElement("File type").GetROProperty("innertext")
				If sProperty <> "" Then						
					Call FNC_captureScreenShotComponent(TRUE,"Verify File type | Direction on Batch detail informatie screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")												
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify File type | Direction on Batch detail informatie screen","Document ID "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				 End If	
	            Set obj_DomObjects = Nothing
			End If	
			
			'Number of Messages
			Set obj_DomObjects = Browser("Batchviewer").Page("Batchviewer").WebTable("Batch detail  informatie").WebElement("Number of Messages").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Batchviewer").Page("Batchviewer").WebTable("Batch detail  informatie").WebElement("Number of Messages").GetROProperty("innertext")
				If sProperty <> "" Then	
					Call FNC_captureScreenShotComponent(TRUE,"Verify Number of Messages on Batch detail informatie screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")																
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify Number of Messages on Batch detail informatie screen","Document type "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				End If	
	            Set obj_DomObjects = Nothing
			End If	
			
			'Status batch
			Set obj_DomObjects = Browser("Batchviewer").Page("Batchviewer").WebTable("Batch detail  informatie").WebElement("Status batch").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Batchviewer").Page("Batchviewer").WebTable("Batch detail  informatie").WebElement("Status batch").GetROProperty("innertext")
				If sProperty <> "" Then
					Call FNC_captureScreenShotComponent(TRUE,"Verify Status batch on Batch detail informatie screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")																				
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify Status batch on Batch detail informatie screen","Subject "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				End If	
	            Set obj_DomObjects = Nothing
			End If	
			
			'Timestamp last mutation
			Set obj_DomObjects = Browser("Batchviewer").Page("Batchviewer").WebTable("Batch detail  informatie").WebElement("Timestamp last mutation").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Batchviewer").Page("Batchviewer").WebTable("Batch detail  informatie").WebElement("Timestamp last mutation").GetROProperty("innertext")
				If sProperty <> "" Then
					Call FNC_captureScreenShotComponent(TRUE,"Verify Timestamp last mutation on Batch detail informatie screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")																				
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify Timestamp last mutation on Batch detail informatie screen","Subject "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				End If	
	            Set obj_DomObjects = Nothing
			End If	
			
			'Content van de batch
			Set obj_DomObjects = Browser("Batchviewer").Page("Batchviewer").WebTable("Batch detail  informatie").WebElement("Content van de batch").Object.GetElementsByTagName("td")    
			If obj_DomObjects Is Nothing Then
			Else	
				int_Length = obj_DomObjects.Length 
				sProperty = Browser("Batchviewer").Page("Batchviewer").WebTable("Batch detail  informatie").WebElement("Content van de batch").GetROProperty("innertext")
				If sProperty <> "" Then
					Call FNC_captureScreenShotComponent(TRUE,"Verify Content van de batch on Batch detail informatie screen",""& sProperty &" with value "& sPropertyVal &" is displayed correctly")																				
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify Content van de batch on Batch detail informatie screen","Subject "& sProperty &" with value "& sPropertyVal &" is not displayed correctly")
				End If	
	            Set obj_DomObjects = Nothing
			End If	
			
			'Clicking on Terug naar overzicht link
		    If  Browser("Foutmelding").Page("Batchviewer").WebElement("Terug naar overzicht").Exist(10) Then
			    Browser("Foutmelding").Page("Batchviewer").WebElement("Terug naar overzicht").Click

			    If Browser("Batchviewer").Page("Batchviewer").WebElement("Zoek Batch ID").WebEdit("Batch ID").Exist(10) Then
			    	Call FNC_captureScreenShotComponent(TRUE,"Click on Terug naar overzicht link","User is navigated back to the Batch viewer screen")																				
				Else
			    	Call FNC_captureScreenShotComponent(FALSE,"Click on Terug naar overzicht link","User is not navigated back to the Batch viewer screen")																				
				End If
		     Else
		     	
		     	Call FNC_captureScreenShotComponent(FALSE,"Click on Terug naar overzicht link","User is not navigated back to the Batch viewer screen")																				
			End If
	    Else
	    
	    	Call FNC_captureScreenShotComponent(FALSE,"Click on Open link present on right side of search row","User is not redirected to the Batch detail informatie screen displaying overview of the selected stream")
		End If
    Else
    
		Call FNC_captureScreenShotComponent(FALSE,"Click on Open link present on right side of search row","Open details link is not present on right side of search row")    
	End If
	
	
End Function 

'Function to Validate the PopUp Window.
Function FNC_Verify_PopUpWarning()
   Dim ActualErrDescription
   
	Wait 0,500	 

	If Browser("cbn Browser").Exist(10) Then
		ActualErrDescription=Browser("cbn Browser").GetDialogText
		If ActualErrDescription = Data("PoPUpErr")Then
			Call FNC_captureScreenShotComponent(true,Data("PoPUpErr"),ActualErrDescription)
			Browser("cbn Browser").HandleDialog micOK   	  
   		Else
   	  	
   	  		Call FNC_captureScreenShotComponent(false,Data("PoPUpErr"),ActualErrDescription)
   	  	End If
 
	ElseIf Browser("Doc summary").Exist(10) Then
		ActualErrDescription = Browser("Doc summary").GetDialogText
		If ActualErrDescription = Data("PoPUpErr")Then
			Call FNC_captureScreenShotComponent(true,"Enter valid BC number and enter/select start date, end date such that the date range is more than 18 months","User is able to see pop up with error message - " & ActualErrDescription)
   	  		Browser("Doc summary").HandleDialog micOK 
		Else
   	  		
   	  		Call FNC_captureScreenShotComponent(false,"Enter valid BC number and enter/select start date, end date such that the date range is more than 18 months","User is not able to see pop up with error message - " &ActualErrDescription)
   	  	End If
   	  	
   	ElseIf Browser("Registratiestatus").Exist(10) Then
		ActualErrDescription=Browser("Registratiestatus").GetDialogText
		If ActualErrDescription = Data("PoPUpErr")Then
			Call FNC_captureScreenShotComponent(true,"Keep the BC nummer field blank and click on Zoek op BC nummer","User is able to see pop up with message - " &ActualErrDescription)
   	  		Browser("Registratiestatus").HandleDialog micOK   	  
   		Else
   	  		
   	  		Call FNC_captureScreenShotComponent(false,"Keep the BC nummer field blank and click on Zoek op BC nummer","User is not able to see pop up with message - " &ActualErrDescription)
   	  	End If	
   	  	
   	ElseIf Browser("Exceptions").Exist(10) Then
   		If Browser("Exceptions").Page("Exceptions").WebElement("Exception detail information").WebElement("Error Message").Exist(10) Then
   			ActualErrDescription=Browser("Exceptions").Page("Exceptions").WebElement("Exception detail information").WebElement("Error Message").GetROProperty("innertext")
   			If ActualErrDescription = Data("PoPUpErr")Then
				Call FNC_captureScreenShotComponent(true,Data("PoPUpErr"),ActualErrDescription)  
   	  		Else
   	  			
   	  			Call FNC_captureScreenShotComponent(false,Data("PoPUpErr"),ActualErrDescription)
   	  		End If
		Else
			ActualErrDescription=Browser("Exceptions").GetDialogText
			If ActualErrDescription = Data("PoPUpErr")Then
				Call FNC_captureScreenShotComponent(true,Data("PoPUpErr"),ActualErrDescription)  
   	  			Browser("Exceptions").HandleDialog micOK
   			Else
   	  			
   	  			Call FNC_captureScreenShotComponent(false,Data("PoPUpErr"),ActualErrDescription)
   	  		End If
   		End If
   		
	ElseIf Browser("Batchviewer").Exist(10) Then
   		ActualErrDescription=Browser("Batchviewer").Page("Batchviewer").WebTable("Batch detail  informatie").WebElement("Error Message").GetROProperty("innertext")	   		
		If ActualErrDescription = Data("PoPUpErr")Then
			Call FNC_captureScreenShotComponent(true,Data("PoPUpErr"),ActualErrDescription)  
   	  	Else
   	  		
   	  		Call FNC_captureScreenShotComponent(falseData("PoPUpErr"),ActualErrDescription)
   	  	End If
	End If

End Function

'----------------------------------------------------------- End of BA097 ----------------------------------------------------------

Function FNC_StandardZoekscreen()	

	If Browser("iDealReporting").Page("iDealReporting").WebElement("iDeal transactie zoek tool").Exist(10) and Browser("iDealReporting").Page("iDealReporting").WebElement("Standaard zoek").Exist(10) Then
		Call FNC_captureScreenShotComponent(TRUE,"Login into GHIA environement","User is able to login successfully")
    If Browser("iDealReporting").Page("iDealReporting").WebElement("StandardZoeksection").Exist(10) Then		
			If Browser("iDealReporting").Page("iDealReporting").WebElement("StandardZoeksection").WebElement("Standard Zoek header").Exist(10) and Browser("iDealReporting").Page("iDealReporting").WebElement("StandardZoeksection").WebElement("Standard Zoek Content").Exist(10) and Browser("iDealReporting").Page("iDealReporting").WebElement("StandardZoeksection").WebEdit("TransactionID").Exist(10) and Browser("iDealReporting").Page("iDealReporting").WebElement("StandardZoeksection").Link("Zoek").Exist(10) Then
				Call FNC_captureScreenShotComponent(TRUE,"Click on Standard Zoek tab","User is able to see below fields: Standard zoek header,Text is displayed - 'Vul het 16-cijferige iDeal transactienummer (beginnend met 0020, 0030, 0050, 0090, 0170, 1120 of 1150) in en klik op de Zoek - knop.' and Zoek link correctly")
				Browser("iDealReporting").Page("iDealReporting").WebElement("StandardZoeksection").WebEdit("TransactionID").Set Data("TransactionID")				
				Browser("iDealReporting").Page("iDealReporting").WebElement("StandardZoeksection").Link("Zoek").Click
			Else
				
				Call FNC_captureScreenShotComponent(FALSE,"Click on Standard Zoek tab","User is not able to see below fields: Standard zoek header,Text is not displayed - 'Vul het 16-cijferige iDeal transactienummer (beginnend met 0020, 0030, 0050, 0090, 0170, 1120 of 1150) in en klik op de Zoek - knop.' and Zoek link correctly")
			    Reporter.ReportEvent micFail,"User should be able to see below fields: Standard zoek header,Text should be displayed - 'Vul het 16-cijferige iDeal transactienummer (beginnend met 0020, 0030, 0050, 0090, 0170, 1120 of 1150) in en klik op de Zoek - knop.' and Zoek link correctly", "User is not able to see below fields: Standard zoek header,Text is not displayed - 'Vul het 16-cijferige iDeal transactienummer (beginnend met 0020, 0030, 0050, 0090, 0170, 1120 of 1150) in en klik op de Zoek - knop.' and Zoek link correctly"
			End If
		Else
			
			Call FNC_captureScreenShotComponent(FALSE,"Click on Standard Zoek tab","User is not able to see below fields: Standard zoek header,Text is not displayed - 'Vul het 16-cijferige iDeal transactienummer (beginnend met 0020, 0030, 0050, 0090, 0170, 1120 of 1150) in en klik op de Zoek - knop.' and Zoek link correctly")
			   Reporter.ReportEvent micFail,"User should be able to see below fields: Standard zoek header,Text should be displayed - 'Vul het 16-cijferige iDeal transactienummer (beginnend met 0020, 0030, 0050, 0090, 0170, 1120 of 1150) in en klik op de Zoek - knop.' and Zoek link correctly", "User is not able to see below fields: Standard zoek header,Text is not displayed - 'Vul het 16-cijferige iDeal transactienummer (beginnend met 0020, 0030, 0050, 0090, 0170, 1120 of 1150) in en klik op de Zoek - knop.' and Zoek link correctly"
		End If
	Else
		
		Call FNC_captureScreenShotComponent(FALSE,"Login into GHIA environment","User is not able to login successfully")
		Reporter.ReportEvent micFail,"User is not able to login successfully"
    
    End If
End Function

Function FNC_BTLT91_fileupload_latest()
	If Browser("cbn Browser").Page("cbn Page").WebElement("meer opdrachten").Exist Then
		Browser("cbn Browser").Page("cbn Page").WebElement("meer opdrachten").Click
		Call FNC_captureScreenShotComponent(True,"User Clicked on meer opdrachten","User Clicked on meer opdrachten")
		Reporter.ReportEvent micPass, "User Clicked on meer opdrachten","User Clicked on meer opdrachten"
	Else
		Call FNC_captureScreenShotComponent(False,"User failed to Click on meer opdrachten","User failed to Click on meer opdrachten")
		Reporter.ReportEvent micFail, "User failed to Click on meer opdrachten","User failed to Click on meer opdrachten"
	End If	
	
	wait 3	
	 If Browser("Tools").Page("Rekeningen Overzicht").WebElement("bestand importeren BTL91").Exist Then
	 	Browser("Tools").Page("Rekeningen Overzicht").WebElement("bestand importeren BTL91").Click
	    Call FNC_captureScreenShotComponent(True,"User Clicked on bestand importeren BTL91","User Clicked on bestand importeren BTL91")
	    Reporter.ReportEvent micPass, "User Clicked on bestand importeren BTL91","User Clicked on bestand importeren BTL91"
	Else
	    Call FNC_captureScreenShotComponent(False,"User failed to Click on bestand importeren BTL91","User failed to Click on bestand importeren BTL91")
	    Reporter.ReportEvent micFail, "User failed to Click on bestand importeren BTL91","User failed to Click on bestand importeren BTL91"
	End If	
	
	wait 3
	Browser("cbn Browser").Page("cbn Page").WebFile("BTL91").highlight
	wait 3
	Browser("cbn Browser").Page("cbn Page").WebFile("BTL91").Click
	wait 3
    If Dialog("File Upload").WinEdit("File name").Exist Then
    	Dialog("File Upload").WinEdit("File name").Set Data("Filename")
    	Dialog("File Upload").WinButton("Open").Click
	Else
		Browser("cbn Browser").Page("cbn Page").WebFile("BTL91").Set Data("Filename")	
    End If
    Wait 3
    Browser("cbn Browser").Page("cbn Page").WebElement("OK en verder").Click
    wait 3  
	If Data("ValidateError")= "Y" Then
	If Browser("cbn Browser").Page("cbn Page").WebElement("Op deze rekening staan").Exist Then
		Call FNC_captureScreenShotComponent(True,"User shud not upload BTLT91_file ","User is not able  upload BTLT91_file")
		Reporter.ReportEvent micPass, "User shud not upload BTLT91_file","User shud not upload BTLT91_file"
	Else
	Call FNC_captureScreenShotComponent(False,"User is  able  upload BTLT91_file","User is  able  upload BTLT91_file")
	Reporter.ReportEvent micFail, "User is  able  upload BTLT91_file","User is  able  upload BTLT91_file"
	End If
	Else
	If Browser("cbn Browser").Page("cbn Page").WebElement("Naar verzenden").Exist Then
    	Browser("cbn Browser").Page("cbn Page").WebElement("Naar verzenden").Click    	
    	Call FNC_captureScreenShotComponent(True,"BTLT91_file should be loaded","BTLT91_file uploaded successfully")
    	Reporter.ReportEvent micPass, "BTLT91_file should be loaded","BTLT91_file should be loaded"
    Else  
		Call FNC_captureScreenShotComponent(False,"Failed to load BTLT91_file","Failed to load BTLT91_file")     
    	Reporter.ReportEvent micFail, "Failed to load BTLT91_file","Failed to load BTLT91_file"
    	End If 
	End If        
End Function

Function FNC_MakePayment_latest()

MP_Currency = Data("Currency")
MP_Country = Data("Country")
MP_SearchAccountNumber = Data("SearchAccountNumber")
MP_Beneficiary = Data("Beneficiary")

If Browser("cbn Browser").Page("cbn Page").Link("Rekeningen").Exist Then
	Browser("cbn Browser").Page("cbn Page").Link("Rekeningen").Click
ElseIf Browser("Beheer").Page("Beheer").Link("Rekeningen").Exist Then
	Browser("Beheer").Page("Beheer").Link("Rekeningen").Click
End If
wait 1

If Data("ValidateError") = "Y" Then
		If Browser("cbn Browser").Page("cbn Page").WebElement("nieuwe overboeking").Exist Then
			Browser("cbn Browser").Page("cbn Page").WebElement("nieuwe overboeking").Click
		ElseIf Browser("Rekeningen Overzicht").Page("Rekeningen Overzicht").WebElement("nieuwe overboeking").Exist Then
		Browser("Rekeningen Overzicht").Page("Rekeningen Overzicht").WebElement("nieuwe overboeking").Click
		End If
		wait 2
		If Browser("Overboeken").Page("Overboeken").WebElement("innertext:="&MP_SearchAccountNumber,"index:=0").Exist then 
			wait 2
			Browser("Overboeken").Page("Overboeken").WebElement("innertext:="&MP_SearchAccountNumber,"index:=0").fireevent("onclick")
		End If
		
		If Browser("Overboeken").Page("Overboeken").WebEdit("amount-amountTotal_edit").Exist Then
			Browser("Overboeken").Page("Overboeken").WebEdit("amount-amountTotal_edit").click
		End If
		wait 1
		Set objKey = CreateObject("WScript.Shell")
		objKey.SendKeys Data("amount")
		objKey.SendKeys "{TAB}"
		wait 2,500
		If Browser("Overboeken").Page("Overboeken").WebEdit("decimals-amountTotal").Exist Then
			Browser("Overboeken").Page("Overboeken").WebEdit("decimals-amountTotal").Click 
		End If
		objKey.SendKeys Data("limiet")
		wait 1,500
		objKey.SendKeys "{TAB}"
		wait 1,500
		objKey.SendKeys "{TAB}"
		wait 1,500
		objKey.SendKeys "{TAB}"
		wait 2,500
		If Browser("Overboeken").Page("Overboeken").WebEdit("nameBeneficiary").Exist Then
			Browser("Overboeken").Page("Overboeken").WebEdit("nameBeneficiary").Click
		End If
		wait 1,500
		objKey.SendKeys Data("name")
		wait 1,500
		objKey.SendKeys "{TAB}"
		wait 2,500
		If Browser("Overboeken").Page("Overboeken").WebEdit("accountNumberBeneficiary").Exist Then
            Browser("Overboeken").Page("Overboeken").WebEdit("accountNumberBeneficiary").Click
            wait 1,500
		objKey.SendKeys Data("Beneficiary")
		wait 1,500
		objKey.SendKeys "{TAB}"
		wait 1,500
		End If
		If Browser("Overboeken").Page("Overboeken").WebElement("geblockingerr").Exist Then
			Browser("Overboeken").Page("Overboeken").WebElement("geblockingerr").highlight
			Call FNC_captureScreenShotComponent(True,"Error message should be Displayed","Error message is Displayed")
			Reporter.ReportEvent micPass, "Error message should be Displayed","Error message should be Displayed"
		Else
			Call FNC_captureScreenShotComponent(False,"Error message is not Displayed","Error message is not Displayed")
			Reporter.ReportEvent micFail, "Error message is not Displayed","Error message is not Displayed"
		End If
	Else
		If Browser("Rekeningen Overzicht").Page("Rekeningen Overzicht").WebElement("nieuwe overboeking").Exist Then
			Browser("Rekeningen Overzicht").Page("Rekeningen Overzicht").WebElement("nieuwe overboeking").Click
			Call FNC_captureScreenShotComponent(True,"User clicked on nieuwe overboeking","User clicked on nieuwe overboeking")
			Reporter.ReportEvent micPass, "User clicked on nieuwe overboeking","User clicked on nieuwe overboeking"
		Else
			Call FNC_captureScreenShotComponent(False,"nieuwe overboeking not found","nieuwe overboeking not found")
			Reporter.ReportEvent micFail, "nieuwe overboeking not found","nieuwe overboeking not found"
	End If
	wait 2
	If Browser("Overboeken").Page("Overboeken").WebElement("innertext:="&MP_SearchAccountNumber,"index:=0").Exist then 
			wait 2
			Browser("Overboeken").Page("Overboeken").WebElement("innertext:="&MP_SearchAccountNumber,"index:=0").fireevent("onclick")
			Browser("Overboeken").Page("Overboeken").WebElement("innertext:="&MP_SearchAccountNumber,"index:=0").click
	End If
	wait 3
	If Browser("Overboeken").Page("Overboeken").WebEdit("amount-amountTotal_edit").Exist Then
		Browser("Overboeken").Page("Overboeken").WebEdit("amount-amountTotal_edit").click
	End If
	wait 2
	Set objKey = CreateObject("WScript.Shell")
	objKey.SendKeys Data("amount")
	objKey.SendKeys "{TAB}"
	wait 2,500
	If Browser("Overboeken").Page("Overboeken").WebEdit("decimals-amountTotal").Exist Then
		Browser("Overboeken").Page("Overboeken").WebEdit("decimals-amountTotal").Click 
	End If
	objKey.SendKeys Data("limiet")
	wait 1,500
	If Browser("Overboeken").Page("Overboeken").WebEdit("nameBeneficiary").Exist Then
	Browser("Overboeken").Page("Overboeken").WebEdit("nameBeneficiary").Click
	End If
	wait 3,500
	objKey.SendKeys Data("name")
	wait 2,500
	objKey.SendKeys "{TAB}"
	If Browser("Overboeken").Page("Overboeken").WebEdit("accountNumberBeneficiary").Exist Then
		Browser("Overboeken").Page("Overboeken").WebEdit("accountNumberBeneficiary").Click
	wait 1,500	
	objKey.SendKeys Data("Beneficiary")
	wait 1,500
	Browser("Overboeken").Page("Overboeken").WebEdit("accountNumberBeneficiary").FireEvent("onclick")
	objKey.SendKeys "{TAB}"
	wait 3,500
	End If
	If Browser("Overboeken").Page("Overboeken").WebEdit("infoResidence").Exist Then
	Browser("Overboeken").Page("Overboeken").WebEdit("infoResidence").Set("ABC")
	End If
	
	If Browser("Overboeken").Page("Overboeken").WebEdit("infoBicCode").Exist Then
	Browser("Overboeken").Page("Overboeken").WebEdit("infoBicCode").Set Data("BIC")
	End If
	wait 3,500	
	If Browser("Overboeken").Page("Overboeken").WebButton("verder").Exist Then
	   Browser("Overboeken").Page("Overboeken").WebButton("verder").Click
	   Call FNC_captureScreenShotComponent(True,"Payment details should be filled in sixth in one screen ","Payment details is filled in sixth in one screen")
	   Reporter.ReportEvent micPass, "Payment details should be filled in sixth in one screen ","Payment details should be filled in sixth in one screen "
	Else
		Call FNC_captureScreenShotComponent(False,"Payment details was not filled in sixth in one screen","Payment details was not filled in sixth in one screen")
	   Reporter.ReportEvent micPass, "Payment details was not filled in sixth in one screen","Payment details was not filled in sixth in one screen"
	
	End If

	wait 2,500
	If Browser("Overboeken").Page("Overboeken").WebButton("direct verzenden").Exist Then
		Browser("Overboeken").Page("Overboeken").WebButton("direct verzenden").Click
	End If
	wait 3,500
	ED1SignOnCode = Browser("Overboeken").Page("Overboeken").WebElement("SignOn_Code").GetROProperty("innertext")
	wait 3,500
		SystemUtil.Run "chrome.exe",Environment("ED1_URL"),"","","3"
		Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").Sync
		wait 3,500
				Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("AccountNumber").Set Data("AccountNumber")
				Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("SequenceNumber").Set Data("CardNumber")
				Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("Challenge").Set ED1SignOnCode
				Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebButton("GenerateResponse").Click
				wait 4,500
				ED1_Response = Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebElement("ED1_Response").GetROProperty("innertext")
				wait 2,500
				ED1_SignONResponse = Mid(ED1_Response,4,6)
				wait 3,500
				Browser("E.dentifier-1 simulator").Close
				wait 1,500
				Browser("Overboeken").Page("Overboeken").WebEdit("firstResponse").Set ED1_SignONResponse
				Browser("Overboeken").Page("Overboeken").WebElement("Verzenden").Click
				wait 3
		If Browser("Overboeken").Page("Overboeken").WebElement("Overzicht van uw rekening").Exist Then
			Browser("Overboeken").Page("Overboeken").WebElement("Overzicht van uw rekening").highlight
			Call FNC_captureScreenShotComponent(True,"Payment should be visible in basket ","Payment is visible in basket")
			Reporter.ReportEvent micPass, "Payment is visible in basket" , "Payment is visible in basket"
		Else
			Call FNC_captureScreenShotComponent(False,"Payment is not visible in basket","Payment is not visible in basket")
			Reporter.ReportEvent micFail, "Payment is not visible in basket" , "Payment is not visible in basket"
		End If
	End If
End Function

' ------------------------------------------------ PCNL ------------------------------------------

Function FNC_ValidaingWealthOverview()
    Browser("cbn Browser").Page("cbn Page").Link("vermogensrapportage").WaitProperty "visible",True,20000
	If Browser("cbn Browser").Page("cbn Page").Link("vermogensrapportage").Exist Then
	   Browser("cbn Browser").Page("cbn Page").Link("vermogensrapportage").Click
	   wait 25
	 Else
	   
	   Reporter.ReportEvent micFail, "vermogensrapportage Link is not displayed successfully" , "vermogensrapportage Link should be displayed successfully"
	   Exit Function
	End If
	Browser("cbn Browser").Page("cbn Page").WebElement("Verm.verdeling").WaitProperty "Visible",True,20000
	If Browser("cbn Browser").Page("cbn Page").WebElement("Verm.verdeling").Exist Then
	   Browser("cbn Browser").Page("cbn Page").WebElement("Verm.verdeling").Click
	   If Browser("cbn Browser").Page("cbn Page").WebTable("VermverdelingTable").Exist Then
	   	  Browser("cbn Browser").Page("cbn Page").WebTable("VermverdelingTable").highlight
	   	  Call FNC_captureScreenShotComponent(true,"Vermogensverdeling Details should be displayed successfully","Vermogensverdeling Details are displayed successfully")
		End If
	 Else
	    
	    Reporter.ReportEvent micFail, "Verm.verdeling Link is not displayed successfully" , "Verm.verdeling Link should be displayed successfully"
	    Exit Function
	End If
	Browser("cbn Browser").Page("cbn Page").WebElement("bekijk details").WaitProperty "Visible",True,20000
	If Browser("cbn Browser").Page("cbn Page").WebElement("bekijk details").Exist Then
	   Browser("cbn Browser").Page("cbn Page").WebElement("bekijk details").Click
	   Browser("cbn Browser").Page("cbn Page").WebTable("bekijkdetailstable").WaitProperty "Visible",True,20000
		If Browser("cbn Browser").Page("cbn Page").Image("icon_itext_close").Exist Then
		   Browser("cbn Browser").Page("cbn Page").Image("icon_itext_close").highlight
		   Browser("cbn Browser").Page("cbn Page").Image("icon_itext_close").Click
		   Call FNC_captureScreenShotComponent(true,"bekijk Details should be displayed successfully","bekijk Details are displayed successfully")
	    Else
		Call FNC_captureScreenShotComponent(False,"bekijk Details should be displayed successfully","bekijk Details are not displayed successfully")
		  
		   Exit Function
		End If
	Else
		Call FNC_captureScreenShotComponent(False,"bekijk Link should be displayed successfully","bekijk Link is not displayed successfully")
	   
	    Exit Function
	End If
    Wait 2
	Call FNC_ValidatingDownloadingOfDocuments()
	
End Function

Function FNC_VerifyingBeleggingsResultaat()
	If Browser("cbn Browser").Page("cbn Page").Link("vermogensrapportage").Exist Then
	   Browser("cbn Browser").Page("cbn Page").Link("vermogensrapportage").Click
	   wait 25
	Else
		Call FNC_captureScreenShotComponent(False,"vermogensrapportage Link should be displayed successfully","vermogensrapportage Link is not displayed successfully") 
	  
	End If
	
	If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggingsres.").Exist Then
		Browser("cbn Browser").Page("cbn Page").WebElement("Beleggingsres.").Click
		wait 25
		If Browser("cbn Browser").Page("cbn Page").Link("Vermogenscategorie").Exist and Browser("cbn Browser").Page("cbn Page").WebElement("Jaar").Exist Then 
			Call FNC_captureScreenShotComponent(True,"Vermogenscategorie,maand,kwartaal,Jaar should be displayed successfully","Vermogenscategorie,maand,kwartaal,Jaar are  displayed successfully") 
		Else
		Call FNC_captureScreenShotComponent(False,"Vermogenscategorie,maand,kwartaal,Jaar should be displayed successfully","Vermogenscategorie,maand,kwartaal,Jaar are not displayed successfully") 
		  
		End If
	Else
		Call FNC_captureScreenShotComponent(False,"Beleggingsres Link should be displayed successfully","Beleggingsres Link is not displayed successfully") 
	
	End If
	
	If Browser("cbn Browser").Page("cbn Page").WebEdit("startYear").Exist and Browser("cbn Browser").Page("cbn Page").WebEdit("endYear").exist Then
		Call FNC_captureScreenShotComponent(True,"FromYear and ToYearSelect DropDown should be displayed successfully","FromYear and ToYearSelect DropDown are displayed successfully") 
		Browser("cbn Browser").Page("cbn Page").WebEdit("startDay").Set Data("StartDay")
		Browser("cbn Browser").Page("cbn Page").WebEdit("startMonth").Set Data("StartMonth")
		Browser("cbn Browser").Page("cbn Page").WebEdit("startYear").Set Data("FromYear")
		Browser("cbn Browser").Page("cbn Page").WebEdit("endDay").Set Data("EndDay")
		Browser("cbn Browser").Page("cbn Page").WebEdit("endMonth").Set Data("EndMonth")
		Browser("cbn Browser").Page("cbn Page").WebEdit("endYear").Set Data("ToYear")
		Browser("cbn Browser").Page("cbn Page").WebElement("OK").Click
		If Browser("cbn Browser").Page("cbn Page").Link("Vermogenscategorie").Exist and Browser("cbn Browser").Page("cbn Page").Link("Maand").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Maand").highlight
		Call FNC_captureScreenShotComponent(true,"Vermogenscategorie,maand,kwartaal,Jaar should be displayed successfully","Vermogenscategorie,maand,kwartaal,Jaar are  displayed successfully") 
	Else
		  Call FNC_captureScreenShotComponent(False,"Vermogenscategorie,maand,kwartaal,Jaar should be displayed successfully","Vermogenscategorie,maand,kwartaal,Jaar are not displayed successfully") 
		 
	End If
Else
		Call FNC_captureScreenShotComponent(False,"FromYear and ToYearSelect DropDown should be displayed successfully","FromYear and ToYearSelect DropDown are not displayed successfully") 
	
	End If
	wait 25
	If Browser("cbn Browser").Page("cbn Page").WebElement("transaction").GetROProperty("innertext") <> "" Then
		Call FNC_captureScreenShotComponent(true,"Asset categories should be  expanded by default","Asset categories are  expanded by default") 
	else
		Call FNC_captureScreenShotComponent(False,"Asset categories should be  expanded by default","Asset categories are  expanded by default")
		
	End If
	Call FNC_ValidatingDownloadingOfDocuments()
End Function


Function FNC_ValidatingAssetsInPortefeuille()
	If Browser("cbn Browser").Page("cbn Page").Link("vermogensrapportage").Exist Then
	   Browser("cbn Browser").Page("cbn Page").Link("vermogensrapportage").Click
	   wait 25
	Else
	 Call FNC_captureScreenShotComponent(False,"vermogensrapportage Link should be displayed successfully","vermogensrapportage Link is not displayed successfully") 
	 
	 Exit Function
	End If	
	Browser("cbn Browser").Page("cbn Page").WebElement("Portefeuille").WaitProperty "visible",True,20000
	If Browser("cbn Browser").Page("cbn Page").WebElement("Portefeuille").Exist Then
		wait 3
		Browser("cbn Browser").Page("cbn Page").WebElement("Portefeuille").Click
		wait 25
	Else
		Call FNC_captureScreenShotComponent(False,"Portefeuille WebElement should be displayed successfully","Portefeuille WebElement is not displayed successfully") 
	
		Exit Function
	End If
	If Browser("cbn Browser").Page("cbn Page").WebEdit("startYear").Exist Then
		Browser("cbn Browser").Page("cbn Page").WebEdit("startDay").Set Data("StartDay")
		Browser("cbn Browser").Page("cbn Page").WebEdit("startMonth").Set Data("StartMonth")
		Browser("cbn Browser").Page("cbn Page").WebEdit("startYear").Set Data("FromYear")
		wait 2
		Browser("cbn Browser").Page("cbn Page").WebElement("OK").Click
		wait 10
	Else
	Call FNC_captureScreenShotComponent(False,"start year webedit should be displayed successfully","start year is not displayed successfully") 
	
	End If
	Browser("cbn Browser").Page("cbn Page").WebElement("ProductName").WaitProperty "visible",True,15000
	If Browser("cbn Browser").Page("cbn Page").WebElement("ProductName").Exist Then
		Browser("cbn Browser").Page("cbn Page").WebElement("ProductName").Click
		wait 10
	Else
		Call FNC_captureScreenShotComponent(False,"ProductName should be displayed successfully","ProductName is not displayed successfully") 
	
		Exit Function
	End If
	
	If Browser("cbn Browser").Page("cbn Page").WebElement("Positiedetails").Exist Then
		Browser("cbn Browser").Page("cbn Page").WebElement("Positiedetails").Click
		wait 10
		If Browser("cbn Browser").Page("cbn Page").WebElement("Positiedetails").Exist Then
			Call FNC_captureScreenShotComponent(True,"Producttable should be displayed successfully","Producttable is  displayed successfully")
		Else
			Call FNC_captureScreenShotComponent(False,"Producttable should be displayed successfully","Producttable is  displayed successfully")
		
			Exit Function
		End If
	Else
		Call FNC_captureScreenShotComponent(False,"Positiedetails should be displayed successfully","Positiedetails is not displayed successfully")
		
		Exit Function
	End If	
	If Browser("cbn Browser").Page("cbn Page").WebElement("Opinie").Exist Then
		Browser("cbn Browser").Page("cbn Page").WebElement("Opinie").Click
		wait 10
		Browser("cbn Browser").Page("cbn Page").Link("Download volledige factsheet").WaitProperty "Visible",True,20000		
		If Browser("cbn Browser").Page("cbn Page").Link("Download volledige factsheet").Exist Then
			Call FNC_captureScreenShotComponent(True,"Download volledige factsheet table should be displayed successfully","Download volledige factsheet table is  displayed successfully")
		Else
			Call FNC_captureScreenShotComponent(False,"Download volledige factsheet table should be displayed successfully","Download volledige factsheet table is  not displayed successfully")
			
			Exit Function
		End If
	Else
		Call FNC_captureScreenShotComponent(False,"Opinie should be displayed successfully","Opinie is not displayed successfully")
	
		Exit Function
	End If
End Function

Function FNC_ValidatingIncomeInInkomsten()
	If Browser("cbn Browser").Page("cbn Page").Link("vermogensrapportage").Exist Then
	   Browser("cbn Browser").Page("cbn Page").Link("vermogensrapportage").Click
	   wait 25
	Else
	   Call FNC_captureScreenShotComponent(False,"vermogensrapportage Link should be displayed successfully","vermogensrapportage Link is not displayed successfully")
	  Exit Function
	End If
	
	If Browser("cbn Browser").Page("cbn Page").WebElement("Inkomsten").Exist Then
		Browser("cbn Browser").Page("cbn Page").WebElement("Inkomsten").Click
		wait 25
		If Browser("cbn Browser").Page("cbn Page").Exist Then
			Call FNC_captureScreenShotComponent(True,"Income should be shown for the various instruments","Income is shown for the various instruments")
		Else
			Call FNC_captureScreenShotComponent(False,"Income should be shown for the various instruments","Income is not shown for the various instruments")
		End If
	Else
		Call FNC_captureScreenShotComponent(False,"Inkomsten should be displayed successfully","Inkomsten is not displayed successfully")
	End If
End Function

'*** Validating Cash Flow***
Function FNC_ValidatingCashFlow()
	If Browser("cbn Browser").Page("cbn Page").Link("vermogensrapportage").Exist Then
	   Browser("cbn Browser").Page("cbn Page").Link("vermogensrapportage").Click
	   wait 25
	Else
	 Call FNC_captureScreenShotComponent(False,"vermogensrapportage Link should be displayed successfully","vermogensrapportage Link is not displayed successfully")
	 Exit Function
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Cashflow").Exist Then
		Browser("cbn Browser").Page("cbn Page").WebElement("Cashflow").Click
		wait 25
		If Browser("cbn Browser").Page("cbn Page").Exist Then
			Call FNC_captureScreenShotComponent(True,"Stacked Bar Chart should be displayed successfully","Stacked Bar Chart is displayed successfully")
		Else
			Call FNC_captureScreenShotComponent(False,"Stacked Bar Chart should be displayed successfully","Stacked Bar Chart is not displayed successfully")
			
			Exit Function
		End If		
	Else
		Call FNC_captureScreenShotComponent(False,"Verwachte dividenden should be displayed successfully","Verwachte dividenden is not displayed successfully")
		
		Exit Function
	End If
	
	Call FNC_ValidatingDownloadingOfDocuments()	
End Function

Function FNC_VerifyingSortingInTransactionColumns()
	If Browser("cbn Browser").Page("cbn Page").Link("vermogensrapportage").Exist Then
	   Browser("cbn Browser").Page("cbn Page").Link("vermogensrapportage").Click
	   wait 25
	Else
		Call FNC_captureScreenShotComponent(False,"vermogensrapportage Link should be displayed successfully","vermogensrapportage Link is not displayed successfully")
	 	
	 	Exit Function
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Effectentrans.").Exist Then
		Browser("cbn Browser").Page("cbn Page").WebElement("Effectentrans.").Click
		wait 25
	Else
		Call FNC_captureScreenShotComponent(False,"Effectentrans should be displayed successfully","Effectentrans is not displayed successfully")
	
		Exit Function
	End If	
	If Browser("cbn Browser").Page("cbn Page").WebEdit("startDay").Exist Then
		Browser("cbn Browser").Page("cbn Page").WebEdit("startDay").Set Data("StartDay")	
		Browser("cbn Browser").Page("cbn Page").WebEdit("startMonth").Set Data("StartMonth")		
		Browser("cbn Browser").Page("cbn Page").WebEdit("startYear").Set Data("FromYear")
		Browser("cbn Browser").Page("cbn Page").WebEdit("endDay").Set Data("EndDay")		
		Browser("cbn Browser").Page("cbn Page").WebEdit("endMonth").Set Data("EndMonth")	
		Browser("cbn Browser").Page("cbn Page").WebEdit("endYear").Set Data("ToYear")	
		Browser("cbn Browser").Page("cbn Page").WebElement("OK").Click
		wait 25
	Else
	   Call FNC_captureScreenShotComponent(False,"startDay should be displayed successfully","startDay is not displayed successfully")
	   
	   Exit Function
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("ico_arrow_thin").Exist Then
		Browser("cbn Browser").Page("cbn Page").WebElement("ico_arrow_thin").Click	
		wait 25
	Else
		Call FNC_captureScreenShotComponent(False,"ico_arrow_thin should be displayed successfully","ico_arrow_thin is not displayed successfully")
		
		Exit Function
	End If
	Wait 2
	Set Text = Browser("cbn Browser").Page("cbn Page").WebTable("aantalNaam")
	RC=Text.RowCount	
	For i = 2 To RC-1 Step 1
		celldata = Browser("cbn Browser").Page("cbn Page").WebTable("aantalNaam").GetCellData(i,3)
		celldata = Replace(celldata,",","")
		If Isnumeric(celldata) Then
			Values = Values & celldata &","
		End If
	Next
	Values = split(Values,",")  
End Function

Function FNC_ValidatingDownloadingOfDocuments()
	If Browser("cbn Browser").Page("cbn Page").WebElement("in PDF").Exist Then
		   Browser("cbn Browser").Page("cbn Page").WebElement("in PDF").Click
		   Select Case UCase(browserType)
		   	 Case"IE"
		   		If Browser("cbn Browser").Dialog("File Download").Exist Then
		   		   Call FNC_captureScreenShotComponent(True,"User should be able to download Pdf document","Pdf document downloaded succesfully")
				   Browser("cbn Browser").Dialog("File Download").WinButton("Cancel").Click
				   Wait 0,500
				Else
				   Call FNC_captureScreenShotComponent(False,"User should be able to download Pdf document","Pdf document not downloaded succesfully")
				   
				   Exit Function
				End If
			  Case "CHROME"
			     If Window("Google Chrome").Dialog("Save As").Exist Then
			       Call FNC_captureScreenShotComponent(True,"User should be able to download Pdf document","Pdf document downloaded succesfully")
				   Window("Google Chrome").Dialog("Save As").WinButton("Cancel").Click
				   Wait 0,500
				Else
				   Call FNC_captureScreenShotComponent(false,"User should be able to download Pdf document","Pdf document not downloaded succesfully")
				   
				   Exit Function
				End If
			Case "FIREFOX"
			Dialog("Opening File").Page("Opening File").WaitProperty "Visible",True,75000
			If Dialog("Opening File").Page("Opening File").Exist Then
				Wait 1,500
				Call FNC_captureScreenShotComponent(True,"User should be able to download Pdf document","Pdf document downloaded succesfully")
				Dialog("Opening File").Page("Opening File").WebElement("SaveFile").Click
				Wait 1,500
				Set objShell = CreateObject("WScript.Shell")		   
				   objShell.SendKeys "{ENTER}"
				Wait 0,500
			End If
		   End Select
    Else
    	Call FNC_captureScreenShotComponent(false,"User should be able to download Pdf document","Pdf document not downloaded succesfully")
		
	    Exit Function
	End If			
	If Browser("cbn Browser").Page("cbn Page").WebElement("in XLS").Exist Then
	   Browser("cbn Browser").Page("cbn Page").WebElement("in XLS").Click
	   Select Case UCase(browserType)
	   	   Case "IE"
	   	     If Browser("cbn Browser").Dialog("File Download").Exist Then
	   	     	Call FNC_captureScreenShotComponent(true,"User should be able to download Excel document","Excel document downloaded succesfully")
			    Browser("cbn Browser").Dialog("File Download").WinButton("Cancel").Click
			    Wait 0,500
			 Else
			   Call FNC_captureScreenShotComponent(false,"User should be able to download Excel document","Excel document downloaded succesfully")
			  
			   Exit Function
			 End If
		  Case "CHROME"
		      If Window("Google Chrome").Dialog("Save As").Exist Then
		      	Call FNC_captureScreenShotComponent(true,"User should be able to download Excel document","Excel document downloaded succesfully")
			    Window("Google Chrome").Dialog("Save As").WinButton("Cancel").Click
			    Wait 0,500
			 Else
			   Call FNC_captureScreenShotComponent(false,"User should be able to download Excel document","Excel document downloaded succesfully")
			 
			   Exit Function
			 End If
			 Case "FIREFOX"
			Dialog("Opening File").Page("Opening File").WaitProperty "Visible",True,75000
			If Dialog("Opening File").Page("Opening File").Exist Then
				Wait 1,500
				Call FNC_captureScreenShotComponent(true,"User should be able to download Excel document","Excel document downloaded succesfully")
			 	Dialog("Opening File").Page("Opening File").WebElement("SaveFile").Click
				Wait 1,500
				Set objShell = CreateObject("WScript.Shell")		   
				   objShell.SendKeys "{ENTER}"
				Wait 0,500
			End If
	   End Select		
	Else
		Call FNC_captureScreenShotComponent(false,"User should be able to download Excel document","Excel document downloaded succesfully")
	
	End If
	
End Function


Function FNC_GetArraySortOrder(Values)
    Dim bAsc, bDesc

    bAsc = True
    bDesc = True 
    For i = LBound(Values) to UBound(Values) - 1
        'Check if the order is still ascending        
        If bAsc And (Values(i) < Values(i+1)) Then
        	GetArraySortOrder = "ascending"
        	Exit For
        End If 
        'Check if the order is still descending         
         If bDesc And (Values(i) > Values(i+1)) Then
         	GetArraySortOrder = "descending"
         	Exit For
         End If
         'If it is neither ascending nor descending we can exist
         If Not (bDesc or bAsc) Then
         	GetArraySortOrder = "No sorting order"
         	Exit For
         End If        
    Next    
    If Data("SortingOrder") <>"" Then    	
    	If GetArraySortOrder=Data("SortingOrder") Then
    		Call FNC_captureScreenShotComponent(True,"SortingOrder should be  Ascending","SortingOrder is Ascending")
    		Exit Function
    	Else
    	Call FNC_captureScreenShotComponent(False,"SortingOrder should be  Ascending","SortingOrder is not Ascending")
    	
    	Exit Function
    	End If
    End If    
End Function

'------------------------------------------------ End of PCNL ----------------------------------------

'*****************************************Start of Beleggen2.0***************************************

Function FNC_updatedPFSettings(API_Response)
	
If (Data("riskProfile_flag")<>"" AND Data("buyAmount_flag")="" AND Data("sellAmount_flag")="") Then
		
	riskProfileFromStart=instr(1,API_Response,"profileNameFrom")
	riskProfileFromValueStart=riskProfileFromStart+20
	riskProfileFromValueEnd=instr(riskProfileFromValueStart,API_Response,",")-2
	riskProfileFromValueLen=riskProfileFromValueEnd-riskProfileFromValueStart
	riskProfileFromValue=Mid(API_Response,riskProfileFromValueStart,riskProfileFromValueLen)
	
	riskProfileToStart=instr(1,API_Response,"profileNameTo")
	riskProfileToValueStart=riskProfileToStart+18
	riskProfileToValueEnd=instr(riskProfileToValueStart,API_Response,",")-2
	riskProfileToValueLen=riskProfileToValueEnd-riskProfileToValueStart
	riskProfileToValue=Mid(API_Response,riskProfileToValueStart,riskProfileToValueLen)
	
	fundCodeFromStart=instr(1,API_Response,"fundCodeFrom")
	fundCodeFromValueStart=fundCodeFromStart+17
	fundCodeFromValueEnd=instr(fundCodeFromStart,API_Response,",")-2
	fundCodeFromValueLen=fundCodeFromValueEnd-fundCodeFromValueStart
	fundCodeFromValue=Mid(API_Response,fundCodeFromValueStart,fundCodeFromValueLen)
	
	fundCodeToStart=instr(1,API_Response,"fundCodeTo")
	fundCodeToValueStart=fundCodeToStart+15
	fundCodeToValueEnd=instr(fundCodeToStart,API_Response,",")-2
	fundCodeToValueLen=fundCodeToValueEnd-fundCodeToValueStart
	fundCodeToValue=Mid(API_Response,fundCodeToValueStart,fundCodeToValueLen)

	    If riskProfileFromValue=Data("riskProfileFrom_Req") AND riskProfileToValue=Data("riskProfileTo_Req") AND fundCodeFromValue=Data("fundCodeFrom_Req") AND fundCodeToValue=Data("fundCodeTo_Req") Then
		
		reporter.ReportEvent micPass, "Profile From", riskProfileFromValue
		reporter.ReportEvent micPass, "Profile To", riskProfileToValue
		reporter.ReportEvent micPass, "Fund Code From", fundCodeFromValue
		reporter.ReportEvent micPass, "Fund Code To", fundCodeToValue
		Else
		reporter.ReportEvent micFail, "Profile From", riskProfileFromValue
		reporter.ReportEvent micFail, "Profile To", riskProfileToValue
		reporter.ReportEvent micFail, "Fund Code From", fundCodeFromValue
		reporter.ReportEvent micFail, "Fund Code To", fundCodeToValue
		End If
		
		
ElseIf (Data("riskProfile_flag")<>"" AND Data("buyAmount_flag")<>"" AND Data("sellAmount_flag")="") Then
		
	riskProfileFromStart=instr(1,API_Response,"profileNameFrom")
	riskProfileFromValueStart=riskProfileFromStart+20
	riskProfileFromValueEnd=instr(riskProfileFromValueStart,API_Response,",")-2
	riskProfileFromValueLen=riskProfileFromValueEnd-riskProfileFromValueStart
	riskProfileFromValue=Mid(API_Response,riskProfileFromValueStart,riskProfileFromValueLen)
	
	riskProfileToStart=instr(1,API_Response,"profileNameTo")
	riskProfileToValueStart=riskProfileToStart+18
	riskProfileToValueEnd=instr(riskProfileToValueStart,API_Response,",")-2
	riskProfileToValueLen=riskProfileToValueEnd-riskProfileToValueStart
	riskProfileToValue=Mid(API_Response,riskProfileToValueStart,riskProfileToValueLen)
	
	fundCodeFromStart=instr(1,API_Response,"fundCodeFrom")
	fundCodeFromValueStart=fundCodeFromStart+17
	fundCodeFromValueEnd=instr(fundCodeFromStart,API_Response,",")-2
	fundCodeFromValueLen=fundCodeFromValueEnd-fundCodeFromValueStart
	fundCodeFromValue=Mid(API_Response,fundCodeFromValueStart,fundCodeFromValueLen)
	
	fundCodeToStart=instr(1,API_Response,"fundCodeTo")
	fundCodeToValueStart=fundCodeToStart+15
	fundCodeToValueEnd=instr(fundCodeToStart,API_Response,",")-2
	fundCodeToValueLen=fundCodeToValueEnd-fundCodeToValueStart
	fundCodeToValue=Mid(API_Response,fundCodeToValueStart,fundCodeToValueLen)
	
	buyAmountStart=instr(1,API_Response,"amount")
	buyAmountValueStart=buyAmountStart+11
	buyAmountValueEnd=instr(buyAmountStart,API_Response,",")-2
	buyAmountValueLen=buyAmountValueEnd-buyAmountValueStart
	buyAmountValue=Mid(API_Response,buyAmountValueStart,buyAmountValueLen)
	
	indicationBuySellStart=instr(1,API_Response,"indicationBuySell")
	indicationBuySellValueStart=indicationBuySellStart+22
	indicationBuySellValueEnd=instr(indicationBuySellStart,API_Response,",")-2
	indicationBuySellValueLen=indicationBuySellValueEnd-indicationBuySellValueStart
	indicationBuySellValue=Mid(API_Response,indicationBuySellValueStart,indicationBuySellValueLen)

	    If riskProfileFromValue=Data("riskProfileFrom_Req") AND riskProfileToValue=Data("riskProfileTo_Req") AND fundCodeFromValue=Data("fundCodeFrom_Req") AND fundCodeToValue=Data("fundCodeTo_Req") AND buyAmountValue=Data("buyAmount_Req") AND indicationBuySellValue=Data("indicationBuySell") Then
		
		reporter.ReportEvent micPass, "Profile From", riskProfileFromValue
		reporter.ReportEvent micPass, "Profile To", riskProfileToValue
		reporter.ReportEvent micPass, "Fund Code From", fundCodeFromValue
		reporter.ReportEvent micPass, "Fund Code To", fundCodeToValue
		reporter.ReportEvent micPass, "Buy Amount", buyAmountValue
		reporter.ReportEvent micPass, "indicationBuySell", indicationBuySellValue
		Else
		reporter.ReportEvent micFail, "Profile From", riskProfileFromValue
		reporter.ReportEvent micFail, "Profile To", riskProfileToValue
		reporter.ReportEvent micFail, "Fund Code From", fundCodeFromValue
		reporter.ReportEvent micFail, "Fund Code To", fundCodeToValue
		reporter.ReportEvent micFail, "Buy Amount", buyAmountValue
		reporter.ReportEvent micFail, "indicationBuySell", indicationBuySellValue
		End If
	
ElseIf Data("sellAmount_flag")="Y" AND Data("goal_Req")="" AND Data("goalAmount_Req")="" Then 
	
	indiBuySellStart=instr(1,API_Response,"indicationBuySell")
	indiBuySellValueStart=indiBuySellStart+22
	indiBuySellValueEnd=instr(indiBuySellValueStart,API_Response,",")-2
	indiBuySellValueLen=indiBuySellValueEnd-indiBuySellValueStart
	indiBuySellValue=Mid(API_Response,indiBuySellValueStart,indiBuySellValueLen)
	
	indicationSellAllStart=instr(1,API_Response,"indicationSellAll")
	indicationSellAllValueStart=indicationSellAllStart+22
	indicationSellAllValueEnd=instr(indicationSellAllValueStart,API_Response,",")-2
	indicationSellAllValueLen=indicationSellAllValueEnd-indicationSellAllValueStart
	indicationSellAllValue=Mid(API_Response,indicationSellAllValueStart,indicationSellAllValueLen)
	
		If indiBuySellValue=Data("indicationBuySell") AND indicationSellAllValue=Data("indicationSellAll") Then
		
		reporter.ReportEvent micPass, "indicationBuySell", indiBuySellValue
		reporter.ReportEvent micPass, "indicationSellAll", indicationSellAllValue
		Else
		reporter.ReportEvent micFail, "indicationBuySell", indiBuySellValue
		reporter.ReportEvent micFail, "indicationSellAll", indicationSellAllValue
		End If
		
ElseIf Data("buyAmount_flag")="Y" AND Data("goal_Req")="" AND Data("goalAmount_Req")="" Then 
	
	indiBuySellStart=instr(1,API_Response,"indicationBuySell")
	indiBuySellValueStart=indiBuySellStart+22
	indiBuySellValueEnd=instr(indiBuySellValueStart,API_Response,",")-2
	indiBuySellValueLen=indiBuySellValueEnd-indiBuySellValueStart
	indiBuySellValue=Mid(API_Response,indiBuySellValueStart,indiBuySellValueLen)
	
	indicationSellAllStart=instr(1,API_Response,"indicationSellAll")
	indicationSellAllValueStart=indicationSellAllStart+22
	indicationSellAllValueEnd=instr(indicationSellAllValueStart,API_Response,",")-2
	indicationSellAllValueLen=indicationSellAllValueEnd-indicationSellAllValueStart
	indicationSellAllValue=Mid(API_Response,indicationSellAllValueStart,indicationSellAllValueLen)
	
		If indiBuySellValue=Data("indicationBuySell") AND indicationSellAllValue=Data("indicationSellAll") Then
		
		reporter.ReportEvent micPass, "indicationBuySell", indiBuySellValue
		reporter.ReportEvent micPass, "indicationSellAll", indicationSellAllValue
		Else
		reporter.ReportEvent micFail, "indicationBuySell", indiBuySellValue
		reporter.ReportEvent micFail, "indicationSellAll", indicationSellAllValue
		End If		
		
		
		
ElseIf (Data("buyAmount_flag")<>"" AND Data("goal_Req")<>"" AND Data("goalAmount_Req")<>"") Then  
	
	indiBuySellStart=instr(1,API_Response,"indicationBuySell")
	indiBuySellValueStart=indiBuySellStart+22
	indiBuySellValueEnd=instr(indiBuySellValueStart,API_Response,",")-2
	indiBuySellValueLen=indiBuySellValueEnd-indiBuySellValueStart
	indiBuySellValue=Mid(API_Response,indiBuySellValueStart,indiBuySellValueLen)
	
	indicationSellAllStart=instr(1,API_Response,"indicationSellAll")
	indicationSellAllValueStart=indicationSellAllStart+22
	indicationSellAllValueEnd=instr(indicationSellAllValueStart,API_Response,",")-2
	indicationSellAllValueLen=indicationSellAllValueEnd-indicationSellAllValueStart
	indicationSellAllValue=Mid(API_Response,indicationSellAllValueStart,indicationSellAllValueLen)
	
	goalStart=instr(1,API_Response,"goalSettings")
	goalValueStart=goalStart+27
	goalValueEnd=instr(goalValueStart,API_Response,",")-2
	goalValueLen=goalValueEnd-goalValueStart
	goalValue=Mid(API_Response,goalValueStart,goalValueLen)
	
	goalAmountStart=instr(1,API_Response,"goalAmount")
	goalAmountValueStart=goalAmountStart+15
	goalAmountValueEnd=instr(goalAmountValueStart,API_Response,",")-3
	goalAmountValueLen=goalAmountValueEnd-goalAmountValueStart
	goalAmountValue=Mid(API_Response,goalAmountValueStart,goalAmountValueLen)
	
		If indiBuySellValue=Data("indicationBuySell") AND indicationSellAllValue=Data("indicationSellAll") AND goalValue=Data("goal_Req") AND goalAmountValue=Data("goalAmount_Req")Then
		
		reporter.ReportEvent micPass, "indicationBuySell", indiBuySellValue
		reporter.ReportEvent micPass, "indicationSellAll", indicationSellAllValue
		reporter.ReportEvent micPass, "goal_Req", goalValue
		reporter.ReportEvent micPass, "Updated Goal Amount", goalAmountValue
		Else
		reporter.ReportEvent micFail, "indicationBuySell", indiBuySellValue
		reporter.ReportEvent micFail, "indicationSellAll", indicationSellAllValue
		reporter.ReportEvent micFail, "Updated Goal", goalValue
		reporter.ReportEvent micFail, "Updated Goal Amount", goalAmountValue
		End If
		
		
ElseIf (Data("sellAmount_flag")<>"" AND Data("goal_Req")<>"" AND Data("goalAmount_Req")<>"") Then  
	
	indiBuySellStart=instr(1,API_Response,"indicationBuySell")
	indiBuySellValueStart=indiBuySellStart+22
	indiBuySellValueEnd=instr(indiBuySellValueStart,API_Response,",")-2
	indiBuySellValueLen=indiBuySellValueEnd-indiBuySellValueStart
	indiBuySellValue=Mid(API_Response,indiBuySellValueStart,indiBuySellValueLen)
	
	indicationSellAllStart=instr(1,API_Response,"indicationSellAll")
	indicationSellAllValueStart=indicationSellAllStart+22
	indicationSellAllValueEnd=instr(indicationSellAllValueStart,API_Response,",")-2
	indicationSellAllValueLen=indicationSellAllValueEnd-indicationSellAllValueStart
	indicationSellAllValue=Mid(API_Response,indicationSellAllValueStart,indicationSellAllValueLen)
	
	goalStart=instr(1,API_Response,"goalSettings")
	goalValueStart=goalStart+27
	goalValueEnd=instr(goalValueStart,API_Response,",")-2
	goalValueLen=goalValueEnd-goalValueStart
	goalValue=Mid(API_Response,goalValueStart,goalValueLen)
	
	goalAmountStart=instr(1,API_Response,"goalAmount")
	goalAmountValueStart=goalAmountStart+15
	goalAmountValueEnd=instr(goalAmountValueStart,API_Response,",")-3
	goalAmountValueLen=goalAmountValueEnd-goalAmountValueStart
	goalAmountValue=Mid(API_Response,goalAmountValueStart,goalAmountValueLen)
	
		If indiBuySellValue=Data("indicationBuySell") AND indicationSellAllValue=Data("indicationSellAll") AND goalValue=Data("goal_Req") AND goalAmountValue=Data("goalAmount_Req")Then
		
		reporter.ReportEvent micPass, "indicationBuySell", indiBuySellValue
		reporter.ReportEvent micPass, "indicationSellAll", indicationSellAllValue
		reporter.ReportEvent micPass, "Updated Goal", goalValue
		reporter.ReportEvent micPass, "Updated Goal Amount", goalAmountValue
		Else
		reporter.ReportEvent micFail, "indicationBuySell", indiBuySellValue
		reporter.ReportEvent micFail, "indicationSellAll", indicationSellAllValue
		reporter.ReportEvent micFail, "Updated Goal", goalValue
		reporter.ReportEvent micFail, "Updated Goal Amount", goalAmountValue
		End If		
		

ElseIf (Data("switchOrder")="Y" AND Data("ExistingPeriodic")="Y" AND Data("periodicUpdate")="N") Then


		newInstructTypePos=instr(1,API_Response,"PBO")
		oldInstructTypePos=instr(1,API_Response,"PBV")
		
	   	cleanUpInstructionPos=instr(1,API_Response,"cleanupInstruction")
		cleanUpInstructionStart=cleanUpInstructionPos+21                                                                                 
		cleanUpInstructionEnd=instr(cleanUpInstructionStart,API_Response,"}}")+2
		cleanUpInstructionLen=cleanUpInstructionEnd-cleanUpInstructionStart
		cleanUpInstructionValue=Mid(API_Response,cleanUpInstructionStart,cleanUpInstructionLen)
	
		indicationSwitchPos=instr(1,API_Response,"indicationSwitch")
		indicationSwitchStart=indicationSwitchPos+21                                                                                 
		indicationSwitchEnd=instr(indicationSwitchStart,API_Response,",")-3
		indicationSwitchLen=indicationSwitchEnd-indicationSwitchStart
		indicationSwitchValue=Mid(API_Response,indicationSwitchStart,indicationSwitchLen)
		
		indicationExplicitChangePos=instr(1,API_Response,"indicationExplicitChange")
		indicationExplicitChangeStart=indicationExplicitChangePos+29                                                                                 
		indicationExplicitChangeEnd=instr(indicationExplicitChangeStart,API_Response,",")-2
		indicationExplicitChangeLen=indicationExplicitChangeEnd-indicationExplicitChangeStart
		indicationExplicitChangeValue=Mid(API_Response,indicationExplicitChangeStart,indicationExplicitChangeLen)
		
				
		If(newInstructTypePos<>"" AND oldInstructTypePos<>"" AND (indicationExplicitChangeValue="false") AND (indicationSwitchValue="true")) Then
					
		reporter.ReportEvent micPass, "Clean Up Instruction", cleanUpInstructionValue
		reporter.ReportEvent micPass, "Indication Switch", indicationSwitchValue
		reporter.ReportEvent micPass, "indicationExplicitChange", indicationExplicitChangeValue
		Else
		reporter.ReportEvent micFail, "Clean Up Instruction", cleanUpInstructionValue
		reporter.ReportEvent micFail, "Indication Switch", indicationSwitchValue
		reporter.ReportEvent micFail, "indicationExplicitChange", indicationExplicitChangeValue
		End If

ElseIf (Data("switchOrder")="Y" AND Data("ExistingPeriodic")="Y" AND Data("periodicUpdate")="Y") Then

		newInstructTypePos=instr(1,API_Response,"PBO")
		oldInstructTypePos=instr(1,API_Response,"PBV")

	   	cleanUpInstructionPos=instr(1,API_Response,"cleanupInstruction")
		cleanUpInstructionStart=cleanUpInstructionPos+21                                                                                 
		cleanUpInstructionEnd=instr(cleanUpInstructionStart,API_Response,"}}")+2
		cleanUpInstructionLen=cleanUpInstructionEnd-cleanUpInstructionStart
		cleanUpInstructionValue=Mid(API_Response,cleanUpInstructionStart,cleanUpInstructionLen)
	
		indicationSwitchPos=instr(1,API_Response,"indicationSwitch")
		indicationSwitchStart=indicationSwitchPos+21                                                                                 
		indicationSwitchEnd=instr(indicationSwitchStart,API_Response,",")-3
		indicationSwitchLen=indicationSwitchEnd-indicationSwitchStart
		indicationSwitchValue=Mid(API_Response,indicationSwitchStart,indicationSwitchLen)
		
		indicationExplicitChangePos=instr(1,API_Response,"indicationExplicitChange")
		indicationExplicitChangeStart=indicationExplicitChangePos+29                                                                                 
		indicationExplicitChangeEnd=instr(indicationExplicitChangeStart,API_Response,",")-2
		indicationExplicitChangeLen=indicationExplicitChangeEnd-indicationExplicitChangeStart
		indicationExplicitChangeValue=Mid(API_Response,indicationExplicitChangeStart,indicationExplicitChangeLen)
		
		If (newInstructTypePos<>"" AND oldInstructTypePos<>"" AND indicationSwitchValue="true" AND indicationExplicitChangeValue="true") Then
					
		reporter.ReportEvent micPass, "Clean Up Instruction", cleanUpInstructionValue
		reporter.ReportEvent micPass, "Indication Switch", indicationSwitchValue
		reporter.ReportEvent micPass, "indicationExplicitChange", indicationExplicitChangeValue
		Else
		reporter.ReportEvent micFail, "Clean Up Instruction", cleanUpInstructionValue
		reporter.ReportEvent micFail, "Indication Switch", indicationSwitchValue
		reporter.ReportEvent micFail, "indicationExplicitChange", indicationExplicitChangeValue
		End If
		
ElseIf (Data("switchOrder")="Y" AND Data("ExistingPeriodic")="N" AND Data("periodicUpdate")="Y") Then

		newInstructTypePos=instr(1,API_Response,"PBO")
		oldInstructTypePos=instr(1,API_Response,"PBV")
	   	
	   	periodicInvestFundInstructPos=instr(1,API_Response,"periodicInvestmentFundInstructions")
		periodicInvestFundInstructStart=periodicInvestFundInstructPos+37                                                                                 
		periodicInvestFundInstructEnd=instr(periodicInvestFundInstructStart,API_Response,"}}")+2
		periodicInvestFundInstructLen=periodicInvestFundInstructEnd-periodicInvestFundInstructStart
		periodicInvestFundInstructValue=Mid(API_Response,periodicInvestFundInstructStart,periodicInvestFundInstructLen)
	
		indicationSwitchPos=instr(1,API_Response,"indicationSwitch")
		indicationSwitchStart=indicationSwitchPos+21                                                                                 
		indicationSwitchEnd=instr(indicationSwitchStart,API_Response,",")-3
		indicationSwitchLen=indicationSwitchEnd-indicationSwitchStart
		indicationSwitchValue=Mid(API_Response,indicationSwitchStart,indicationSwitchLen)
		
		indicationExplicitChangePos=instr(1,API_Response,"indicationExplicitChange")
		indicationExplicitChangeStart=indicationExplicitChangePos+29                                                                                 
		indicationExplicitChangeEnd=instr(indicationExplicitChangeStart,API_Response,",")-2
		indicationExplicitChangeLen=indicationExplicitChangeEnd-indicationExplicitChangeStart
		indicationExplicitChangeValue=Mid(API_Response,indicationExplicitChangeStart,indicationExplicitChangeLen)
		
		If (newInstructTypePos<>"" AND oldInstructTypePos=0 AND indicationSwitchValue="true" AND indicationExplicitChangeValue="true") Then
					
		reporter.ReportEvent micPass, "periodicInvestFundInstruct", periodicInvestFundInstructValue
		reporter.ReportEvent micPass, "Indication Switch", indicationSwitchValue
		reporter.ReportEvent micPass, "indicationExplicitChange", indicationExplicitChangeValue
		Else
		reporter.ReportEvent micFail, "periodicInvestFundInstruct", periodicInvestFundInstructValue
		reporter.ReportEvent micFail, "Indication Switch", indicationSwitchValue
		reporter.ReportEvent micFail, "indicationExplicitChange", indicationExplicitChangeValue
		End If		
		
ElseIf (Data("goal_Req")="Y" AND Data("goalAmount_Req")="Y" AND Data("targetDate")="Y") Then

		goalSettingsPos=instr(1,API_Response,"goalSettings")
		goalSettingsStart=goalSettingsPos+15                                                                                 
		goalSettingsEnd=instr(goalSettingsStart,API_Response,"}")+1
		goalSettingsLen=goalSettingsEnd-goalSettingsStart
		goalSettingsValue=Mid(API_Response,goalSettingsStart,goalSettingsLen)
		
					
		If (goalSettingsPos<>"") Then
			
		reporter.ReportEvent micPass, "Goal Settings", goalSettingsValue
		Else
		reporter.ReportEvent micFail, "Goal Settings", goalSettingsValue
		
			
		End If
		
ElseIf Data("buyAmount_Req")=0 Then
	
	    investmentFundTPSDTOPos=instr(1,API_Response,"investmentFundTPSDTO")
		itemIdStart=instr(1,API_Response,"itemId")
		itemIdValueStart=itemIdStart+9
		itemIdValueEnd=instr(itemIdStart,API_Response,",")-1
		itemIdValueLen=itemIdValueEnd-itemIdValueStart
		itemIdValue=Mid(API_Response,itemIdValueStart,itemIdValueLen)
	
		If investmentFundTPSDTOPos = 0 Then
		
		reporter.ReportEvent micPass, "Updated Sign Item Id after buy Amount removal", itemIdValue
		Else
		reporter.ReportEvent micFail, "Updated Sign Item Id", itemIdValue
		End If
		
End If

	
End Function


Function FNC_pendingOrders(API_Response)

If Data("actionName")="" Then
			
	selectedRiskProfStart=instr(1,API_Response,"selectedRiskProfile")
	selectedRiskProfValueStart=selectedRiskProfStart+22
	selectedRiskProfValueEnd=instr(selectedRiskProfValueStart,API_Response,",")-1
	selectedRiskProfValueLen=selectedRiskProfValueEnd-selectedRiskProfValueStart
	selectedRiskProfValue=Mid(API_Response,selectedRiskProfValueStart,selectedRiskProfValueLen)
		
	signItemIdStart=instr(1,API_Response,"signItemId")
	signItemIdValueStart=signItemIdStart+13
	signItemIdValueEnd=instr(signItemIdValueStart,API_Response,",")-1
	signItemIdValueLen=signItemIdValueEnd-signItemIdValueStart
	signItemIdValue=Mid(API_Response,signItemIdValueStart,signItemIdValueLen)
		
		If selectedRiskProfValue=Data("selectedRiskProfile") AND signItemIdValue <> ""Then
		
		reporter.ReportEvent micPass, "Selected Risk Profile for current Settings", selectedRiskProfValue
		reporter.ReportEvent micPass, "Sign Item Id PF Settings", signItemIdValue
		Else
		reporter.ReportEvent micFail, "Selected Risk Profile for current Settings", selectedRiskProfValue
		reporter.ReportEvent micFail, "Sign Item Id PF Settings", signItemIdValue
		End If	
		
ElseIf Data("selectedRiskProfile")<>"" AND Data("buyAmount_Req")<>"" Then

'	selectedRiskProfStart=instr(1,API_Response,"selectedRiskProfile")
'	selectedRiskProfValueStart=selectedRiskProfStart+22
'	selectedRiskProfValueEnd=instr(selectedRiskProfValueStart,API_Response,",")-1
'	selectedRiskProfValueLen=selectedRiskProfValueEnd-selectedRiskProfValueStart
'	selectedRiskProfValue=Mid(API_Response,selectedRiskProfValueStart,selectedRiskProfValueLen)
		
	buyAmountStart=instr(1,API_Response,"buyAmount")
	buyAmountValueStart=buyAmountStart+21
	buyAmountValueEnd=instr(buyAmountValueStart,API_Response,".")
	buyAmountValueLen=buyAmountValueEnd-buyAmountValueStart
	buyAmountValue=Mid(API_Response,buyAmountValueStart,buyAmountValueLen)
		
		If selectedRiskProfValue=Data("selectedRiskProfile") OR buyAmountValue=Data("buyAmount_Req") Then
		
'		reporter.ReportEvent micPass, "Switched Profile from Pending Orders", selectedRiskProfValue
		reporter.ReportEvent micPass, "One Time Deposit from Pending Orders ", buyAmountValue
		Else
'		reporter.ReportEvent micFail, "Switched Profile from Pending Orders", selectedRiskProfValue
		reporter.ReportEvent micFail, "One Time Deposit from Pending Orders ", buyAmountValue
		End If	


ElseIf Data("sellAmount_Req")<>"" Then

	sellAmountStart=instr(1,API_Response,"sellAmount")
	sellAmountValueStart=sellAmountStart+22
	sellAmountValueEnd=instr(sellAmountValueStart,API_Response,".")
	sellAmountValueLen=sellAmountValueEnd-sellAmountValueStart
	sellAmountValue=Mid(API_Response,sellAmountValueStart,sellAmountValueLen)
	
		If sellAmountValue=Data("sellAmount_Req") Then
		
		reporter.ReportEvent micPass, "One Time withdrawal from Pending Orders", sellAmountValue
		Else
		reporter.ReportEvent micFail, "One Time withdrawal from Pending Orders", sellAmountValue
		End If	
		
End If

End Function

'*****************************************End of Beleggen2.0***************************************


'************************ideal reporting starts here *************************************'

Function FNC_StandardZoekscreen()	

	If Browser("iDealReporting").Page("iDealReporting").WebElement("iDeal transactie zoek tool").Exist(10) and Browser("iDealReporting").Page("iDealReporting").WebElement("Standaard zoek").Exist(10) Then
		Call FNC_captureScreenShotComponent(TRUE,"Login into GHIA environement","User is able to login successfully")
    If Browser("iDealReporting").Page("iDealReporting").WebElement("StandardZoeksection").Exist(10) Then		
			If Browser("iDealReporting").Page("iDealReporting").WebElement("StandardZoeksection").WebElement("Standard Zoek header").Exist(10) and Browser("iDealReporting").Page("iDealReporting").WebElement("StandardZoeksection").WebElement("Standard Zoek Content").Exist(10) and Browser("iDealReporting").Page("iDealReporting").WebElement("StandardZoeksection").WebEdit("TransactionID").Exist(10) and Browser("iDealReporting").Page("iDealReporting").WebElement("StandardZoeksection").Link("Zoek").Exist(10) Then
				Call FNC_captureScreenShotComponent(TRUE,"Click on Standard Zoek tab","User is able to see below fields: Standard zoek header,Text is displayed - 'Vul het 16-cijferige iDeal transactienummer (beginnend met 0020, 0030, 0050, 0090, 0170, 1120 of 1150) in en klik op de Zoek - knop.' and Zoek link correctly")
				Browser("iDealReporting").Page("iDealReporting").WebElement("StandardZoeksection").WebEdit("TransactionID").Set Data("TransactionID")				
				Browser("iDealReporting").Page("iDealReporting").WebElement("StandardZoeksection").Link("Zoek").Click
			Else
			
				Call FNC_captureScreenShotComponent(FALSE,"Click on Standard Zoek tab","User is not able to see below fields: Standard zoek header,Text is not displayed - 'Vul het 16-cijferige iDeal transactienummer (beginnend met 0020, 0030, 0050, 0090, 0170, 1120 of 1150) in en klik op de Zoek - knop.' and Zoek link correctly")
			    Reporter.ReportEvent micFail,"User should be able to see below fields: Standard zoek header,Text should be displayed - 'Vul het 16-cijferige iDeal transactienummer (beginnend met 0020, 0030, 0050, 0090, 0170, 1120 of 1150) in en klik op de Zoek - knop.' and Zoek link correctly", "User is not able to see below fields: Standard zoek header,Text is not displayed - 'Vul het 16-cijferige iDeal transactienummer (beginnend met 0020, 0030, 0050, 0090, 0170, 1120 of 1150) in en klik op de Zoek - knop.' and Zoek link correctly"
			End If
		Else
		
			Call FNC_captureScreenShotComponent(FALSE,"Click on Standard Zoek tab","User is not able to see below fields: Standard zoek header,Text is not displayed - 'Vul het 16-cijferige iDeal transactienummer (beginnend met 0020, 0030, 0050, 0090, 0170, 1120 of 1150) in en klik op de Zoek - knop.' and Zoek link correctly")
			   Reporter.ReportEvent micFail,"User should be able to see below fields: Standard zoek header,Text should be displayed - 'Vul het 16-cijferige iDeal transactienummer (beginnend met 0020, 0030, 0050, 0090, 0170, 1120 of 1150) in en klik op de Zoek - knop.' and Zoek link correctly", "User is not able to see below fields: Standard zoek header,Text is not displayed - 'Vul het 16-cijferige iDeal transactienummer (beginnend met 0020, 0030, 0050, 0090, 0170, 1120 of 1150) in en klik op de Zoek - knop.' and Zoek link correctly"
		End If
	Else
	
		Call FNC_captureScreenShotComponent(FALSE,"Login into GHIA environment","User is not able to login successfully")
		Reporter.ReportEvent micFail,"User is not able to login successfully"
    
    End If
End Function

Function FNC_VerifyStandardZoek_Zoekresultaten() 

	Dim scolumnname, scolumnvalue,j,i,rowcount,icount
	If Browser("iDealReporting").Page("iDealReporting").WebElement("Zoek resultaten").Exist(10) and Browser("iDealReporting").Page("iDealReporting").WebTable("Zoek resultaten").Exist(10) Then
		Call FNC_captureScreenShotComponent(TRUE,"Enter valid Transaction ID and click on Zoek button","User is able to see the details of Transaction ID under Zoek resultaten section.")
	'Verifying details for first column
		For j=1 To 2 Step 1			
			rowcount=Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Zoek resultaten").RowCount)
			If j=2 Then
				icount = rowcount-3
			Else
				icount = rowcount-1	
			End If
		    For i=2 To icount Step 2	
				scolumnname = Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Zoek resultaten").GetCellData(i,j))
			    scolumnvalue = Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Zoek resultaten").GetCellData(i+1,j))
			    If scolumnname <> "" Then					
					Call FNC_captureScreenShotComponent(TRUE,"Verify the Transaction details - "& scolumnname &"","Transaction details viz "& scolumnname &" is displayed with value "& scolumnvalue &"")
			    Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify the Transaction details - "& scolumnname &"","Transaction details viz "& scolumnname &" is not displayed with value "& scolumnvalue &"")
			    End If	
		    Next
		Next
		
		'Verifying details for third column				
			rowcount=Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Zoek resultaten").RowCount)			
		    For i=4 To rowcount-2 Step 4	
				scolumnname = Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Zoek resultaten").GetCellData(i,3))
			    scolumnvalue = Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Zoek resultaten").GetCellData(i+1,3))
			    If scolumnname <> "" Then					
					Call FNC_captureScreenShotComponent(TRUE,"Verify the Transaction details - "& scolumnname &"","Transaction details viz "& scolumnname &" is displayed with value "& scolumnvalue &"")
			    Else			    	
					Call FNC_captureScreenShotComponent(FALSE,"Verify the Transaction details - "& scolumnname &"","Transaction details viz "& scolumnname &" is not displayed with value "& scolumnvalue &"")
			    End If	
		    Next
		
	Else
		Call FNC_captureScreenShotComponent(FALSE,"Enter valid Transaction ID and click on Zoek button","User should be able to see the details of Transaction ID under Zoek resultaten section.","User is not able to see the details of Transaction ID under Zoek resultaten section.")
	End If
	
End Function

Function FNC_VerifyTrafficHistory() 	

	Dim rowcount,i,scolumnname,scolumnvalue
	Dim sCReqrequesttype,iCReqrequesttype,sCResrequesttype,iCResrequesttype,sMsignRequestType,iMsignResRequesttype
	If Browser("iDealReporting").Page("iDealReporting").WebElement("StandardZoeksection").Link("Details").Exist(10) Then
		Browser("iDealReporting").Page("iDealReporting").WebElement("StandardZoeksection").Link("Details").Click
		If Browser("iDealReporting").Page("iDealReporting").WebElement("Traffic history").Exist(10) and Browser("iDealReporting").Page("iDealReporting").WebTable("Traffic history").Exist(10) Then
			Call FNC_captureScreenShotComponent(TRUE,"Click on Details button.","User is able to see Traffic history section at the bottom.")
		    'Verifying request tyoe and timestamp under Traffic history
		    rowcount=Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Traffic history").RowCount)
			For i=4 To rowcount Step 1			
				scolumnname = Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Traffic history").GetCellData(i,1))
				scolumnvalue = Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Traffic history").GetCellData(i,2))
				If scolumnname <> "" or scolumnvalue <> "" Then				
					Call FNC_captureScreenShotComponent(TRUE,"Verify request type "& scolumnname &" and Timestamp displayed under traffic history","Request Type "& scolumnname &" is displayed with Timestamp "& scolumnvalue &"")
					'Call TestStatus("Verify request type "& scolumnname &" and Timestamp displayed under traffic history", "Request type and Timestamp should be displayed successfully", "Request Type "& scolumnname &" is displayed with Timestamp "& scolumnvalue &"",0, "Ideal Reporting", "")					
					If instr(scolumnname,"C. Issuer") <> 0 Then
						sCReqrequesttype = scolumnname
						iCReqrequesttype = i			
					End If
					If instr(scolumnname,"C'. Issuer") <> 0 Then
						sCResrequesttype = scolumnname
						iCResrequesttype = i
					End If
					If scolumnname = "" Then
						sMsignRequestType = "M.SIGN_TRX_XML"
						iMsignResRequesttype = i
					End If				
				Else
			
					Call FNC_captureScreenShotComponent(FALSE,"Verify request type "& scolumnname &" and Timestamp displayed under traffic history","Request Type "& scolumnname &" is not displayed with Timestamp "& scolumnvalue &"")
				End If			
			Next
			Environment("RequestType") = sCReqrequesttype&";"&sCResrequesttype&";"&sMsignRequestType
			Environment("RequestTypeCol") = iCReqrequesttype&";"&iCResrequesttype&";"&iMsignResRequesttype

		Else
		
			Call FNC_captureScreenShotComponent(FALSE,"Click on Details button.","User is not able to see Traffic history section at the bottom.")
		End If
	Else
		Call FNC_captureScreenShotComponent(FALSE,"Click on Details button.","Details button is not displayed.")
	End If
	
End Function

Function FNC_VerifyDetailedTrafficHistory()
	Dim sRequestType,sRequestTypeColumn,sRequestTypeValue,iRequestColValue,icount,Webobj,scontent,sTransactionID
	sRequestType = Environment("RequestType")
	sRequestTypeColumn = Environment("RequestTypeCol")
	sRequestTypeValue = Split(sRequestType, ";")
	iRequestColValue = Split(sRequestTypeColumn, ";")
	
	If Data("DataValidationCReq") = "Y" Then
		
		For icount = 0 To 1 Step 1
        'Clicking C. IssuerTrxReq
	    Set Webobj = Browser("iDealReporting").Page("iDealReporting").WebTable("Traffic history").ChildItem(iRequestColValue(icount),1,"WebElement",0)
	    Webobj.Click
	    wait 1,500
	    If Browser("iDealReporting").Page("iDealReporting").WebElement("Transaction details XML messages").Exist(10) or Browser("iDealReporting").Page("iDealReporting").WebElement("XmlContent").Exist(10) Then
			Call FNC_captureScreenShotComponent(TRUE,"Click on "& sRequestTypeValue(icount) &" request type","User is able to view Transaction details XML messages as pop-up.")
		    scontent = Trim(Browser("iDealReporting").Page("iDealReporting").WebElement("XmlContent_firefox").GetROProperty("innertext"))
		    If scontent <> "" Then
		    	Call FNC_Capture_IdealReportingTransactionID(scontent)
		    	If Data("TransactionID") <> "" Then
		    		If StrComp(Environment("TransactionID"),Data("TransactionID")) = 0 Then
					    Call FNC_captureScreenShotComponent(TRUE,"Verify Transaction ID displayed in "& sRequestTypeValue(icount) &" Transaction details XML messages pop-up","Transaction ID is displayed "& Environment("TransactionID") &" in "& sRequestTypeValue(icount) &" Transaction details XML messages pop-up")
					    Browser("iDealReporting").Page("iDealReporting").Image("Close").Click
			    	Else
				    	
					    Call FNC_captureScreenShotComponent(FALSE,"Verify Transaction ID displayed in "& sRequestTypeValue(icount) &" Transaction details XML messages pop-up","Transaction ID is not displayed "& Environment("TransactionID") &" in "& sRequestTypeValue(icount) &" Transaction details XML messages pop-up")
		        	End If
		       	Else		       		
					sTransactionID = "00"&Environment("TransactionId")		
		       		If StrComp(Environment("TransactionID"),sTransactionID) = 0 Then
					    Call FNC_captureScreenShotComponent(TRUE,"Verify Transaction ID displayed in "& sRequestTypeValue(icount) &" Transaction details XML messages pop-up","Transaction ID is displayed "& Environment("TransactionID") &" in "& sRequestTypeValue(icount) &" Transaction details XML messages pop-up")
					    Browser("iDealReporting").Page("iDealReporting").Image("Close").Click
			    	Else
					    Call FNC_captureScreenShotComponent(FALSE,"Verify Transaction ID displayed in "& sRequestTypeValue(icount) &" Transaction details XML messages pop-up","Transaction ID is not displayed "& Environment("TransactionID") &" in "& sRequestTypeValue(icount) &" Transaction details XML messages pop-up")					    
		        	End If
		    	End If	    	
			Else
		    	Call FNC_captureScreenShotComponent(FALSE,"Click on "& sRequestTypeValue(icount) &" request type","User is not able to view Transaction details XML messages as pop-up.")
		    End If
		Else
			Call FNC_captureScreenShotComponent(FALSE,"Click on "& sRequestTypeValue(icount) &" request type","User is not able to view Transaction details XML messages as pop-up.")
	  	End If	
	  Next	
	
	End If
	
	If Data("DataValidationSignReq") = "Y" Then
		'Clicking M. Sign_TRX_XML
	    Set Webobj = Browser("iDealReporting").Page("iDealReporting").WebTable("Traffic history").ChildItem(iRequestColValue(2),1,"WebElement",0)
	    Webobj.Click
	    wait 1,500
		If Browser("iDealReporting").Page("iDealReporting").WebElement("XmlContentArchiving").Exist(10) or Browser("iDealReporting").Page("iDealReporting").WebElement("XmlContent").Exist(10) Then

			Call FNC_captureScreenShotComponent(TRUE,"Click on "& sRequestTypeValue(2) &" request type","User is able to view Archival pop-up.")
		    'The below condition is varying due to browser-- If - for IE and elseif for firefox
		    If Browser("iDealReporting").Page("iDealReporting").WebElement("XmlContent").Exist(10) Then
		    	scontent = Trim(Browser("iDealReporting").Page("iDealReporting").WebElement("XmlContent").GetROProperty("innertext"))
		    	ElseIf Browser("iDealReporting").Page("iDealReporting").WebElement("XmlContentArchiving").Exist Then
		    	scontent = Trim(Browser("iDealReporting").Page("iDealReporting").WebElement("XmlContentArchiving").GetROProperty("innertext"))
		    End If
		    scontent = Trim(Browser("iDealReporting").Page("iDealReporting").WebElement("XmlContentArchiving").GetROProperty("innertext"))
		    If scontent <> "" Then
		    	If instr(scontent,"archivingDetails") <> 0 Then
		    		Call FNC_captureScreenShotComponent(TRUE,"Verify archival details displayed in "& sRequestTypeValue(2) &" Archival pop-up","Archival details is displayed in "& sRequestTypeValue(2) &" Archival pop-up")
					Browser("iDealReporting").Page("iDealReporting").Image("Close").Click
				Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify archival details displayed in "& sRequestTypeValue(2) &" Archival pop-up","Archival details is not displayed in "& sRequestTypeValue(2) &" Archival pop-up")
		    	End If
		    Else
				Call FNC_captureScreenShotComponent(FALSE,"Verify archival details displayed in "& sRequestTypeValue(2) &" Archival pop-up","Archival details is not displayed in "& sRequestTypeValue(2) &" Archival pop-up")
		    End If
		Else
			Call FNC_captureScreenShotComponent(FALSE,"Click on "& sRequestTypeValue(2) &" request type","User is not able to view Archival pop-up.")
	  	End If	
	End If
End Function

Function FNC_ExtensiveSearchscreen()	
 
 	Dim sstartdate,sstartdatesplit,sstartday,sstartmonth,sstartyear
	Dim senddate,senddatesplit,sendday,sendmonth,sendyear
	
	If Browser("iDealReporting").Page("iDealReporting").WebElement("iDeal transactie zoek tool").Exist(10) and Browser("iDealReporting").Page("iDealReporting").WebElement("Extensive search").Exist(10) Then
		Call FNC_captureScreenShotComponent(TRUE,"Login into GHIA environement","User is able to login successfully")
		Browser("iDealReporting").Page("iDealReporting").WebElement("Extensive search").Click
		If Browser("iDealReporting").Page("iDealReporting").WebTable("Extensivesearchsection").Exist(10) Then		
			If Browser("iDealReporting").Page("iDealReporting").WebTable("Extensivesearchsection").WebElement("Extensive search header").Exist(10) and Browser("iDealReporting").Page("iDealReporting").WebTable("Extensivesearchsection").WebElement("Extensive Search Content").Exist(10) and Browser("iDealReporting").Page("iDealReporting").WebTable("Extensivesearchsection").WebEdit("MerchantID").Exist(10) and Browser("iDealReporting").Page("iDealReporting").WebTable("Extensivesearchsection").WebEdit("AcquirerID").Exist(10) and Browser("iDealReporting").Page("iDealReporting").WebTable("Extensivesearchsection").Link("Search").Exist(10) Then
				Call FNC_captureScreenShotComponent(TRUE,"Click on Extensive search tab","User is able to see below fields: Extensive search header,Text is displayed - 'In dit scherm kun je zoeken op verschillende manieren. De datum is altijd verplicht, tijdstip is optioneel. Als je een mMrchant ID of een Acquirer ID hebt kun je deze gebruiken om gerichter te zoeken. Merchant ID en Acquirer ID zijn optioneel, net als message type.', Merchant ID,Sub ID,Acquirer ID,Start date & Time,End date & Time,Message type drop down and Search button correctly")
				If Data("MerchantID") <> "" Then
				   Browser("iDealReporting").Page("iDealReporting").WebTable("Extensivesearchsection").WebEdit("MerchantID").Set Data("MerchantID")
				End If
				
				If Data("SubID") <> "" Then
				   Browser("iDealReporting").Page("iDealReporting").WebTable("Extensivesearchsection").WebEdit("SubID").Set Data("SubID")
				End If
				
				If Data("AquirerID") <> "" Then
				   Browser("iDealReporting").Page("iDealReporting").WebTable("Extensivesearchsection").WebEdit("AcquirerID").Set Data("AquirerID")
				End If
				
				If Data("StartDate") <> "" Then
					sstartdate = Trim(Data("StartDate"))
					'Splitting start date in terms on day,month & year
					sstartdatesplit = Split(sstartdate, "-")
					sstartday = sstartdatesplit(0)
					sstartmonth = sstartdatesplit(1)
					sstartyear = sstartdatesplit(2)
				   	Browser("iDealReporting").Page("iDealReporting").WebTable("Extensivesearchsection").WebEdit("StartDD").Set sstartday
					Browser("iDealReporting").Page("iDealReporting").WebTable("Extensivesearchsection").WebEdit("StartMM").Set sstartmonth
					Browser("iDealReporting").Page("iDealReporting").WebTable("Extensivesearchsection").WebEdit("StartYYYY").Set sstartyear
				End If
				
				If Data("EndDate") <> "" Then
					senddate = Trim(Data("EndDate"))
					'Splitting end date in terms on day,month & year
					senddatesplit = Split(senddate, "-")
					sendday = senddatesplit(0)
					sendmonth = senddatesplit(1)
					sendyear = senddatesplit(2)
				   	Browser("iDealReporting").Page("iDealReporting").WebTable("Extensivesearchsection").WebEdit("EndDD").Set sendday
					Browser("iDealReporting").Page("iDealReporting").WebTable("Extensivesearchsection").WebEdit("EndMM").Set sendmonth
					Browser("iDealReporting").Page("iDealReporting").WebTable("Extensivesearchsection").WebEdit("EndYYYY").Set sendyear
				End If
				
				If Data("StartTime") <> "" Then
					sstarttime = Trim(Data("StartTime"))
					'Splitting end date in terms on day,month & year
					sstarttimesplit = Split(sstarttime, ":")
					sstarthour = sstarttimesplit(0)
					sstartminute = sstarttimesplit(1)					
				   	Browser("iDealReporting").Page("iDealReporting").WebTable("Extensivesearchsection").WebEdit("StartHH").Set sstarthour
					Browser("iDealReporting").Page("iDealReporting").WebTable("Extensivesearchsection").WebEdit("StartMIN").Set sstartminute
				End If
				
				If Data("EndTime") <> "" Then
					sendtime = Trim(Data("EndTime"))
					'Splitting end date in terms on day,month & year
					sendtimesplit = Split(sendtime, ":")
					sendhour = sendtimesplit(0)
					sendminute = sendtimesplit(1)					
				   	Browser("iDealReporting").Page("iDealReporting").WebTable("Extensivesearchsection").WebEdit("EndHH").Set sendhour
					Browser("iDealReporting").Page("iDealReporting").WebTable("Extensivesearchsection").WebEdit("EndMIN").Set sendminute
				End If
				
				If Data("MessageType") <> "" Then
				   Browser("iDealReporting").Page("iDealReporting").WebTable("Extensivesearchsection").WebList("MessageType").Select Data("MessageType")
				End If
								
				Browser("iDealReporting").Page("iDealReporting").WebTable("Extensivesearchsection").Link("Search").Click				
			Else
				Call FNC_captureScreenShotComponent(FALSE,"Click on Extensive search tab","User is not able to see below fields: Extensive search header,Text is displayed - 'In dit scherm kun je zoeken op verschillende manieren. De datum is altijd verplicht, tijdstip is optioneel. Als je een mMrchant ID of een Acquirer ID hebt kun je deze gebruiken om gerichter te zoeken. Merchant ID en Acquirer ID zijn optioneel, net als message type.', Merchant ID,Sub ID,Acquirer ID,Start date & Time,End date & Time,Message type drop down and Search button correctly")
			End If
		Else
			Call FNC_captureScreenShotComponent(FALSE,"Click on Extensive search tab","User is not able to see below fields: Extensive search header,Text is displayed - 'In dit scherm kun je zoeken op verschillende manieren. De datum is altijd verplicht, tijdstip is optioneel. Als je een mMrchant ID of een Acquirer ID hebt kun je deze gebruiken om gerichter te zoeken. Merchant ID en Acquirer ID zijn optioneel, net als message type.', Merchant ID,Sub ID,Acquirer ID,Start date & Time,End date & Time,Message type drop down and Search button correctly")
		End If
	Else
		Call FNC_captureScreenShotComponent(FALSE,"Login into GHIA environement","User is not able to login successfully")
	End If
End Function

Function FNC_VerifyExtensiveSearch_Searchresults() 

	Dim scolumnname, scolumnvalue,i,rowcount,j

	If Browser("iDealReporting").Page("iDealReporting").WebElement("Search results").Exist(10) and Browser("iDealReporting").Page("iDealReporting").WebTable("Search results").Exist(10) Then
		Call FNC_captureScreenShotComponent(TRUE,"Enter a valid Merchant ID and correct Start and End Date and click on Search button","User is able to see below details: Transaction ID,Message time stamp,Message type,Merchant ID,Sub ID and Amount under Search result section")
		        	
	    'Verifying Merchant details   
	    For i=1 To 6 Step 1
	    	scolumnname = Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Search results").GetCellData(2,(i*2)-1))
	    	scolumnvalue = Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Search results").GetCellData(4,i))	        				
	    	sTransactionID = Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Search results").GetCellData(4,1))
	    	Environment("TransactionId") = sTransactionID
	    	If scolumnname <> "" Then
	    		Call FNC_captureScreenShotComponent(TRUE,"Verify the Merchant details - "& scolumnname &"","Merchant details viz "& scolumnname &" is displayed with value "& scolumnvalue &"")
			Else
				Call FNC_captureScreenShotComponent(FALSE,"Verify the Merchant details - "& scolumnname &"","Merchant details viz "& scolumnname &" is not displayed with value "& scolumnvalue &"")
	    	End If			
	    Next 
	    
	    'Code added for finding M.Sign Trx
	    If Data("DataValidationSignReq") = "Y" Then
	    	rowcount = Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Search results").RowCount)
	    	For j = 4 To rowcount Step 1
	    		scolumnvalue = Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Search results").GetCellData(j,3))
				If scolumnvalue = "" Then
					sTransactionID = Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Search results").GetCellData(j,1))
					Environment("TransactionId") = sTransactionID
					Exit For
				End If 	    		
	    	Next 
	    End If
	Else
		Call FNC_captureScreenShotComponent(FALSE,"Enter a valid Merchant ID and correct Start and End Date and click on Search button","User is not able to see below details: Transaction ID,Message time stamp,Message type,Merchant ID,Sub ID and Amount under Search result section")
	End If
	
End Function

Function FNC_VerifyExtensiveSearch_Searchresults() 

	Dim scolumnname, scolumnvalue,i,rowcount,j

	If Browser("iDealReporting").Page("iDealReporting").WebElement("Search results").Exist(10) and Browser("iDealReporting").Page("iDealReporting").WebTable("Search results").Exist(10) Then
		Call FNC_captureScreenShotComponent(TRUE,"Enter a valid Merchant ID and correct Start and End Date and click on Search button","User is able to see below details: Transaction ID,Message time stamp,Message type,Merchant ID,Sub ID and Amount under Search result section")
		        	
	    'Verifying Merchant details   
	    For i=1 To 6 Step 1
	    	scolumnname = Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Search results").GetCellData(2,(i*2)-1))
	    	scolumnvalue = Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Search results").GetCellData(4,i))	        				
	    	sTransactionID = Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Search results").GetCellData(4,1))
	    	Environment("TransactionId") = sTransactionID
	    	If scolumnname <> "" Then
	    		Call FNC_captureScreenShotComponent(TRUE,"Verify the Merchant details - "& scolumnname &"","Merchant details viz "& scolumnname &" is displayed with value "& scolumnvalue &"")
			Else
				Call FNC_captureScreenShotComponent(FALSE,"Verify the Merchant details - "& scolumnname &"","Merchant details viz "& scolumnname &" is not displayed with value "& scolumnvalue &"")
	    	End If			
	    Next 
	    
	    'Code added for finding M.Sign Trx
	    If Data("DataValidationSignReq") = "Y" Then
	    	rowcount = Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Search results").RowCount)
	    	For j = 4 To rowcount Step 1
	    		scolumnvalue = Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Search results").GetCellData(j,3))
				If scolumnvalue = "" Then
					sTransactionID = Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Search results").GetCellData(j,1))
					Environment("TransactionId") = sTransactionID
					Exit For
				End If 	    		
	    	Next 
	    End If
	Else
		Call FNC_captureScreenShotComponent(FALSE,"Enter a valid Merchant ID and correct Start and End Date and click on Search button","User is not able to see below details: Transaction ID,Message time stamp,Message type,Merchant ID,Sub ID and Amount under Search result section")
	End If
	
End Function

Function FNC_VerifyExtensiveSearch_Transactiondetails() 

	Dim scolumnname, scolumnvalue,j,i,rowcount,icount

	sTransactionID = Environment("TransactionId")
	
	If Browser("iDealReporting").Page("iDealReporting").WebElement("html tag:=TD","innertext:="&sTransactionID,"index:=0").Exist(10) Then
		Browser("iDealReporting").Page("iDealReporting").WebElement("html tag:=TD","innertext:="&sTransactionID,"index:=0").Click  
		If Browser("iDealReporting").Page("iDealReporting").WebElement("Search results: transaction").Exist(10) and Browser("iDealReporting").Page("iDealReporting").WebTable("Search results: transaction").Exist(10) Then
			Call FNC_captureScreenShotComponent(TRUE,"Click on transaction id "& sTransactionID &"","User is able to see Search results: transaction information section with transaction details displayed correctly")
			'Verifying details for first column
			For j=1 To 2 Step 1			
				rowcount=Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Search results: transaction").RowCount)
				If j=2 Then
					icount = rowcount-3
				Else
					icount = rowcount-1	
				End If
			    For i=2 To icount Step 2	
					scolumnname = Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Search results: transaction").GetCellData(i,j))
				    scolumnvalue = Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Search results: transaction").GetCellData(i+1,j))
				    If scolumnname <> "" Then					
						Call FNC_captureScreenShotComponent(TRUE,"Verify the Transaction details - "& scolumnname &"","Transaction details viz "& scolumnname &" is displayed with value "& scolumnvalue &"")
				    Else
						Call FNC_captureScreenShotComponent(FALSE,"Verify the Transaction details - "& scolumnname &"","Transaction details viz "& scolumnname &" is not displayed with value "& scolumnvalue &"")
				    End If	
			    Next
			Next

			'Verifying details for third column				
			rowcount=Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Search results: transaction").RowCount)			
		    For i=4 To rowcount-2 Step 4	
				scolumnname = Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Search results: transaction").GetCellData(i,3))
			    scolumnvalue = Trim(Browser("iDealReporting").Page("iDealReporting").WebTable("Search results: transaction").GetCellData(i+1,3))
			    If scolumnname <> "" Then					
					Call FNC_captureScreenShotComponent(TRUE,"Verify the Transaction details - "& scolumnname &"","Transaction details viz "& scolumnname &" is displayed with value "& scolumnvalue &"")
			    Else
					Call FNC_captureScreenShotComponent(FALSE,"Verify the Transaction details - "& scolumnname &"","Transaction details viz "& scolumnname &" is not displayed with value "& scolumnvalue &"")
			    End If	
		    Next
		
		Else
			Call FNC_captureScreenShotComponent(TRUE,"Click on transaction id "& sTransactionID &"","User is not able to see Search results: transaction information section with transaction details displayed correctly")
		End If
  	Else
			Call FNC_captureScreenShotComponent(TRUE,"Click on transaction id "& sTransactionID &"","User is not able to see Search results: transaction information section with transaction details displayed correctly")
	End If	
End Function

Function FNC_ExtensiveSearch_XlsDownload()
	If Browser("iDealReporting").Page("iDealReporting").WebTable("Search results").Link("xls").Exist(10) Then
		Browser("iDealReporting").Page("iDealReporting").WebTable("Search results").Link("xls").Click
		
		If Browser("iDealReporting").WinObject("Notification").Exist or Browser("iDealReporting").Dialog("Opening IdealSupport.xls").Exist(10) Then
			Call FNC_captureScreenShotComponent(TRUE,"Click on xls button","XLS download pop-up is displayed")
			Browser("iDealReporting").WinObject("Notification").WinButton("Dropdown").Click
			Browser("iDealReporting").WinMenu("ContextMenu").Select "Save as"				
			Browser("iDealReporting").Dialog("Save As").WaitProperty "visible",True,75000
			
			If Browser("iDealReporting").Dialog("Save As").Exist Then
				Wait 1,500

				Filepath = "C:\LogFiles\ATAF\ATAF\Channels_Services\Result\" & Data("TestCase_ID")
				Browser("iDealReporting").Dialog("Save As").WinEdit("File name:").Set Filepath
				Browser("iDealReporting").Dialog("Save As").WinButton("Save").Click
				Wait 1,500									
				FileLocation = "C:\LogFiles\ATAF\ATAF\Channels_Services\Result\"& Data("TestCase_ID") &".xls"
				Set fso=createobject("Scripting.FileSystemObject")					
					Browser("cbn Browser").Dialog("Save As").WinEdit("File name:").Set Filepath
					Browser("cbn Browser").Dialog("Save As").WinButton("Save").Click
				Wait 1,500
				If fso.FileExists(FileLocation) or Browser("iDealReporting").WinObject("Notification").Static("Notification bar Text").Exist Then
					Call FNC_captureScreenShotComponent(true,"User should be able to download Xls document","Xls document downloaded succesfully") 					
					If fso.FileExists(FileLocation) Then
						fso.DeleteFile(FileLocation)
					End If
 				Else
					Call FNC_captureScreenShotComponent(false,"User should be able to download Xls document","Xls document not downloaded succesfully")
				End If
			Else
				Call FNC_captureScreenShotComponent(false,"User should be able to download Xls document","Xls document not downloaded succesfully")
			End If		 
		Else
		   	Call FNC_captureScreenShotComponent(False,"Click on xls button","XLS download pop-up is not displayed")
		   	Exit Function
		End If
	Else
	   	Call FNC_captureScreenShotComponent(False,"Click on xls button","XLS link is not displayed")
	   	Exit Function
	End If
End Function


Function FNC_Capture_IdealReportingTransactionID(scontent)
	Stat = 1
	PositionofTransactionID = (InStr(Stat,scontent,"transactionID"))
	PositionofstartTransactionID = PositionofTransactionID+14
	SearchEndofTransactionID = PositionofTransactionID+15
	'' search for the end of Transaction ID  
	PositionofEndTransactionID = (InStr(SearchEndofTransactionID,scontent,"<"))
	TransactionIDPositions = PositionofEndTransactionID - PositionofstartTransactionID
	'' Capture the SourceID
	TransactionID = (Mid(scontent,PositionofstartTransactionID,TransactionIDPositions))
	Environment("TransactionID") = TransactionID
End Function

Function FNC_EmandatesTestMerchant()
    ebrowserType = Trim(Data("browserType"))
    eissuerId=  Trim(Data("issuerIdvalue"))
    emandateType = Trim(Data("mandateType"))
	elocalInstrument=  Trim(Data("localInstrument"))
	If Trim(Data("emandateflag")) ="Y" Then
		Environment("emandateid")=	left(Year(now),2)&right("0"&month(now),2)&right("0"&hour(now),2)&right("0"&minute(now),2)&right("0"&second(now),2)
    	TestMerchantURL = Environment("Emandates_issuerRegistrionUrl")&eissuerId&"&localInstrument="&elocalInstrument&"&mandateType="&emandateType&"&mandateId="&Environment("emandateid") 
	Else
		debitoraccount=  Trim(Data("debtorAccountNumber"))
		TestMerchantURL = Environment("Emandates_issuerRegistrionUrl")&eissuerId&"&localInstrument="&elocalInstrument&"&mandateType="&emandateType&"&debtorAccount="&debitoraccount&"&mandateId="&Environment("emandateid")
    End If
		SystemUtil.Run ebrowserType,TestMerchantURL,"","","3"
    	Environment("TestMerchantURL") = Browser("Test merchant").Page("Test merchant").WebElement("NewTopaz_URL").GetROProperty("innertext")	
    Environment("TransactionId")=trim(Split(Split(Environment("TestMerchantURL"),"=")(2),"&")(0))
    Reporter.ReportEvent micPass,"Environment of TransactionId-->"&Environment("TransactionId"),Environment("TransactionId")
	Environment("RandomisedString")=trim(Split(Split(Environment("TestMerchantURL"),"=")(1),"&")(0))
	Reporter.ReportEvent micPass,"Environment of RandomisedString-->"&Environment("RandomisedString"),Environment("RandomisedString")
	If Browser("Test merchant").Page("Test merchant").WebElement("NewTopaz_URL").GetROProperty("innertext") <> "" Then
		Call FNC_captureScreenShotComponent(true,"EmandatesTestMerchantURL should be displayed","EmandatesTestMerchantURL is displayed sucessfully") 
    Else
    	Call FNC_captureScreenShotComponent(false,"EmandatesTestMerchantURL should be displayed","EmandatesTestMerchantURL is displayed sucessfully")   
	End if
	Browser("Test merchant").Close
	SystemUtil.CloseProcessByName("chrome.EXE")

End Function
Function FNC_Capture_SignItemDetails_emandates(API_Response,beneficiaryName)
	myarr=split(API_Response,beneficiaryName)
	sourceidpos=instrrev(myarr(0),"sourceId")
	itemIdpos=instrrev(myarr(0),"itemId")
	SignItemItemID= (Mid(API_Response,itemIdpos+9,34))
	SignItemItemID=replace(SignItemItemID,"\","")
	SignItemItemID=replace(SignItemItemID, chr(34), "")
	Environment("SignItemItemID") = SignItemItemID
	SignItemSourceID=(mid(API_Response,sourceidpos+11,3))
	Environment("signItem_sourceId") = SignItemSourceID
	Environment("signItem_sourceId")=SignItemSourceID
	Environment("sepaPaymentInstruction_id")=SignItemItemID
End Function

Function FNC_EmandateMerchantStatus()
	ebrowserType = Trim(Data("browserType"))
	elocalInstrument=  Trim(Data("localInstrument"))
 	If Browser("Test merchant").Exist Then
 		Browser("Test merchant").Close
 	End If
 	TestMerchantStatusURL=Environment("Emandates_issuerStatusEnquiryUrl")&Environment("TransactionId")&"&localInstrument="&elocalInstrument
    SystemUtil.Run ebrowserType,TestMerchantStatusURL,"","","3"
    If Browser("Test merchant").Page("Test merchant").WebElement("Open").Exist Then
    	TransactionStatus = Browser("Test merchant").Page("Test merchant").WebElement("Open").GetROProperty("innertext")
    	Reporter.ReportEvent micPass, "TransactionStatus-->"&TransactionStatus, TransactionStatus
	ElseIf Browser("Test merchant").Page("Test merchant").WebElement("NewTopaz_URL").Exist Then
     	TransactionStatus= Browser("Test merchant").Page("Test merchant").WebElement("NewTopaz_URL").GetROProperty("innertext")
     	Reporter.ReportEvent micPass, "TransactionStatus-->"&TransactionStatus, TransactionStatus
     ElseIf Browser("Test merchant").Page("Test merchant").WebElement("Success").Exist Then
     	TransactionStatus=Browser("Test merchant").Page("Test merchant").WebElement("Success").GetROProperty("innertext")
     	Reporter.ReportEvent micPass, "TransactionStatus-->"&TransactionStatus, TransactionStatus
     ElseIf Browser("Test merchant").Page("Test merchant").WebElement("Cancelled").Exist Then
		TransactionStatus= Browser("Test merchant").Page("Test merchant").WebElement("Cancelled").GetROProperty("innertext")
		Reporter.ReportEvent micPass, "TransactionStatus-->"&TransactionStatus, TransactionStatus
     	Else
     	TransactionStatus=""
     	Reporter.ReportEvent micPass, "TransactionStatus-->"&TransactionStatus, TransactionStatus
    End If
    
	If TransactionStatus <> "" Then
		Call FNC_captureScreenShotComponent(true,"Emandates status should be dispalyed","Emandates status is dispalyed")
    Else
    	Call FNC_captureScreenShotComponent(false,"Emandates status should be dispalyed","Emandates status is not dispalyed")
	End if
	Browser("Test merchant").Close
 	SystemUtil.CloseProcessByName("chrome.EXE")
End Function

'--------------------- WDA and BB Portal -----------------------
Function FNC_DeleteCookie()
	Select Case UCase(Environment("browserType"))
	  Case "IE"
	   exeBrowser = "iexplore.exe"
	  Case "FIREFOX"
	   exeBrowser = "firefox.exe"
	  Case "CHROME"
	   exeBrowser = "chrome.exe"
	 End Select
	 SystemUtil.Run exeBrowser,,"","","3"
	 Webutil.DeleteCookies
	 Systemutil.CloseDescendentProcesses
	 Call FNC_captureScreenShotComponent(True, "Cookie should be deleted successfully", "Cookie deleted successfully")
End Function

''Function to clearbrowser cache''
''Created : 13th March 2015
''Owner:Bharat Gurnani

Function FNC_Clearcache()
	Select Case UCase(Environment("browserType"))
	  Case "IE"
	   exeBrowser = "iexplore.exe"
	  Case "FIREFOX"
	   exeBrowser = "firefox.exe"
	  Case "CHROME"
	   exeBrowser = "chrome.exe"
	 End Select
	 SystemUtil.Run exeBrowser,,"","","3"
	 wait 2
	 Browser("creationtime:=0").ClearCache
	 wait 1
	 Systemutil.CloseDescendentProcesses
	 wait 2
	 Call FNC_captureScreenShotComponent(True, "Cache should be cleared successfully", "Cache cleared successfully")
End Function


 'Function to click on Bankmail tab 
 'Created :15th March 2015
 'Owner :Bharat Gurnani
 Function FNC_Bankmailtab()
If Browser("cbn Browser").Page("cbn Page").Link("Bankmail").Exist Then
        Call FNC_logtimeDetails()
    	   Browser("cbn Browser").Page("cbn Page").Link("Bankmail").Click
    	      wait 3
    		    If Browser("Bankmail").Page("Bankmail").WebElement("Ontvangen berichten").exist Then
    	     	  strStep_Desc = "Bankmail tab"
				  Call FNC_captureScreenShotComponent(true,"Bankmail tab should open successfully","Bankmail tab is opened successfully")
				Else
				  Call FNC_captureScreenShotComponent(false,"Bankmail tab should open successfully","Bankmail tab not opened successfully")
		        End If
    End If
End Function

'Function to login into Classic IB Application based on the Softoken Login Type scheme  
''Created :11th March 2015
''Owner :Bharat Gurnani

Function FNC_ClassicIB_SofTokenLogin()
	 browserType = Environment("browserType")
	 EdentifierType = LoginType
	 Select Case UCase(browserType)
	  Case "IE"
	   exeBrowser = "iexplore.exe"
	  Case "FIREFOX"
	   exeBrowser = "firefox.exe"
	  Case "CHROME"
	   exeBrowser = "chrome.exe"
	 End Select
	 
	 SystemUtil.CloseProcessByName(exeBrowser)
	 SystemUtil.Run exeBrowser,Environment("ABN_IB_ClassicIB_FAT_URL"),"","","3"
	 wait 2
	 Select Case UCase(Environment("browserType"))
	  Case "IE"
		   If Dialog("Windows Security").Exist Then
		    While Dialog("Windows Security").Exist
		        Dialog("Windows Security").WinEdit("UserName").Set Trim(Environment("ClassicIB_UserName"))
			    Dialog("Windows Security").WinEdit("Password").SetSecure Trim(Environment("ClassicIB_Password"))
			    Dialog("Windows Security").WinButton("OK").Click
		     	wait 2
		    Wend
		   End If
	  Case "FIREFOX"
		   If Window("Mozilla Firefox").Dialog("Authentication Required").Exist Then
               While Window("Mozilla Firefox").Dialog("Authentication Required").Exist
               	Window("Mozilla Firefox").Dialog("Authentication Required").Activate
                   If Window("Mozilla Firefox").Dialog("Authentication Required").Exist Then
						Set WshShell = CreateObject("WScript.Shell")  
						WshShell.SendKeys Environment("ClassicIB_UserName")
						WshShell.SendKeys "{TAB}"
						WshShell.SendKeys Environment("ClassicIB_Password")
						WshShell.SendKeys "{TAB}"
						WshShell.SendKeys "{ENTER}"
					End If
               Wend
           End If 
	  Case "CHROME"
	  		If Window("Google Chrome").InsightObject("InsightObject").Exist Then
	  		    Set objShell = CreateObject("WScript.Shell")
			    While Window("Google Chrome").InsightObject("InsightObject").Exist		        
				   objShell.SendKeys Environment("ABN_IB_ClassicIB_FAT_UserID")
				   objShell.SendKeys "{TAB}"
				   objShell.SendKeys Environment("ABN_IB_ClassicIB_FAT_Password")
				   objShell.SendKeys "{TAB}"
				   objShell.SendKeys "{ENTER}"			   
			    Wend
			    Set objShell = Nothing
		   End If         
	 End Select 
	 
	 If Browser("cbn Browser").Page("cbn Page").Link("ja, accepteer cookies").Exist then 
	    Browser("cbn Browser").Page("cbn Page").Link("ja, accepteer cookies").Click 
	 End if 

	 If Browser("cbn Browser").Page("cbn Page").WebElement("log in").Exist then 
	    Browser("cbn Browser").Page("cbn Page").WebElement("log in").Click
	 End If
	 If Browser("cbn Browser").Page("cbn Page").WebElement("log in Softtoken").Exist then 
	    Browser("cbn Browser").Page("cbn Page").WebElement("log in Softtoken").Click
	 End If	 
	 Browser("cbn Browser").Page("cbn Page").WebEdit("AccountNumber_Soft").Set Trim(Data("AccountNumber"))
     Browser("cbn Browser").Page("cbn Page").WebEdit("CardNumber_Soft").Set Trim(Data("CardNumber"))
     
     Set objshell=CreateObject("Wscript.shell")
     wait 2
	 Browser("cbn Browser").Page("cbn Page").WebEdit("Identificationcode").Click
	 objshell.SendKeys Trim(Data("Identificationcode1")) & "~"
	 wait 1
	 Browser("cbn Browser").Page("cbn Page").WebEdit("identificationcode1").Click
	 objshell.SendKeys Trim(Data("Identificationcode2")) & "~"
	 wait 1
	 Browser("cbn Browser").Page("cbn Page").WebEdit("identificationcode2").Click
	 objshell.SendKeys Trim(Data("Identificationcode3")) & "~"
	 wait 1
	 Browser("cbn Browser").Page("cbn Page").WebEdit("identificationcode3").Click
	 objshell.SendKeys Trim(Data("Identificationcode4")) & "~"
	 wait 1
	 Browser("cbn Browser").Page("cbn Page").WebEdit("identificationcode4").Click
	 objshell.SendKeys Trim(Data("Identificationcode5")) & "~"
	 wait 1
	 If Browser("cbn Browser").Page("cbn Page").WebButton("Soft_log in").Exist Then
	 	Browser("cbn Browser").Page("cbn Page").WebButton("Soft_log in").Click
	 End If
	 
	 wait 2
	 
	 Browser("cbn Browser").Page("cbn Page").Sync
	 
	 If Browser("cbn Browser").Page("cbn Page").Link("Logout").Exist Then  
	    wait 5
			strStep_Desc = "Soft Token GUI Login"
		    Call FNC_captureScreenShotComponent(True, "cbn Soft Token Login homepage should open successfully", "cbn soft token login homepage is opened successfully")
		Else
		    Call FNC_captureScreenShotComponent(False, "cbn Soft Token Login homepage should open successfully", "cbn soft token login homepage is not opened succussfully")
     End If
     
	 If Data("BrowserUrl")<>"" Then
	         Call FNC_logtimeDetails()
			 Browser("cbn Browser").Navigate Trim(Data("BrowserUrl"))
			 wait 3
		     If Browser("Tools").Page("mcf-transparent_Page").Exist Then
		     		strStep_Desc = "WDA widget industry page"
					Call FNC_captureScreenShotComponent(True,"WDA navigation page should open successfully", "WDA navigation page is opened successfully")
		     Else
		     		Call FNC_captureScreenShotComponent(False, "WDA navigation page should open successfully", "WDA navigation page is not opened successfully")    
		     End If
		     Wait 3
			 SystemUtil.CloseProcessByName(exeBrowser)
			 Set objShell=nothing
	 End If	 
End Function

'----------------------------- Payment alert ------------------------------------------------------
'' Function to validate different types of payment alerts
''Created :25 th March 2015
''Owner :Bharat Gurnani

'Function to navigate to Betaalert screen
Function FNC_Paymentalert_basicdetails()
	If Browser("Prive - cbn").Page("Prive - cbn").Link("Tools").Exist(5) Then 
	   Browser("Prive - cbn").Page("Prive - cbn").Link("Tools").Click
	Else
	   Exit Function
	End If 

    If Browser("Tools").Page("Tools").WebElement("Tools").Exist Then
  	   Call FNC_captureScreenShotComponent(True,"Tools tab should be opened successfully","Tools tab is opened successfully")
  	Else
   	   Call FNC_captureScreenShotComponent(False,"Tools tab should be opened successfully","Tools tab is not opened successfully")
   	   Exit Function
	End If  	 
    
	If Browser("Tools").Page("Tools").Link("Betaalalerts").Exist Then 
	   Browser("Tools").Page("Tools").Link("Betaalalerts").Click
	End If

    If Browser("cbn Browser").Page("cbn Page").WebElement("Betaalalerts").Exist Then
	   Call FNC_captureScreenShotComponent(True,"Betaalerts menu  should be displayed successfully","Betaalerts menu is displayed correctly")	   
     Else
   	   Call FNC_captureScreenShotComponent(False,"Betaalerts menu  should be displayed successfully","Betaalerts menu is not displayed correctly")
	   Exit Function
    End If  	
  
	If Browser("cbn Browser").Page("cbn Page").Image("Betaalert link").Exist Then 
  	   Browser("cbn Browser").Page("cbn Page").Image("Betaalert link").Click
  	End If 

    If Browser("cbn Browser").Page("cbn Page").WebElement("algemene instellingen").Exist  Then
			Browser("cbn Browser").Page("cbn Page").WebEdit("mobileeditbox").Click  
	    	Browser("cbn Browser").Page("cbn Page").WebEdit("mobileeditbox").Set Trim(Data("MobileNo"))
	    	Browser("cbn Browser").Page("cbn Page").WebEdit("emaileditbox").Click
	    	Browser("cbn Browser").Page("cbn Page").WebEdit("emaileditbox").Set Trim(Data("EmailId"))
	    	Browser("cbn Browser").Page("cbn Page").Image("ok_betaalert").Click
	    	
			If Browser("cbn Browser").Page("cbn Page").WebElement("Betaalalerts instellingen").Exist Then
			Call FNC_captureScreenShotComponent(True,"Betaalalerts instellingen [stap 1 van 3] screen","User should navigate to Betaalalerts instellingen [stap 1 van 3] screen successfully")	           
	    	 Else
	   	 	   Call FNC_captureScreenShotComponent(False,"Betaalalerts instellingen [stap 1 van 3] screen","User is not navigated to Betaalalerts instellingen [stap 1 van 3] screen successfully")			   
	  		End If				         
     Else
		   If Trim(Data("ErrorMessageFlag"))=""  Then
		        If Browser("cbn Browser").Page("cbn Page").Image("wijzigen").Exist Then
				   Browser("cbn Browser").Page("cbn Page").Image("wijzigen").Click
				End If  
			  	If Browser("cbn Browser").Page("cbn Page").WebElement("Betaalalerts instellingen").Exist Then
				    Reporter.ReportEvent micPass, "User should navigate to Betaalalerts instellingen [stap 1 van 3] screen successfully", "User navigated to Betaalalerts instellingen [stap 1 van 3] screen successfully"
			  	  Else
					Reporter.ReportEvent micFail, "User should navigate to Betaalalerts instellingen [stap 1 van 3] screen successfully", "User is not navigated to Betaalalerts instellingen [stap 1 van 3] screen successfully"
				End If		  	
		   End If
	End If 
End Function

''Function to select payment alert type
Function FNC_Paymentalertype()
	Select Case Trim(Data("TypeofAlert"))	 
	 Case "saldo"
		If Browser("cbn Browser").Page("cbn Page").WebCheckBox("saldoalertType").Exist Then
	       Browser("cbn Browser").Page("cbn Page").WebCheckBox("saldoalertType").Click
	       Call FNC_captureScreenShotComponent(True,"Saldo check box click event","User selected the saldo checkbox successfully") 
	    Else   
	       Exit Function
		End If  

	 Case "afschrijvingen"
	    If Browser("cbn Browser").Page("cbn Page").WebCheckBox("afschrijvingenalertType").Exist Then
           Browser("cbn Browser").Page("cbn Page").WebCheckBox("afschrijvingenalertType").Click
           Call FNC_captureScreenShotComponent(True,"Afschrijvingen check box click event","User selected the Afschrijvingen checkbox successfully")           
        Else   
	       Exit Function
        End If 
	 
	 Case "inkomende"
	    If Browser("cbn Browser").Page("cbn Page").WebElement("inkomendestatictext").Exist Then
	       Call FNC_captureScreenShotComponent(True,"Verstuur alert static text should be present", "Verstuur alert static text is present on screen")
		Else
		   Call FNC_captureScreenShotComponent(False,"Verstuur alert static text should be present", "Verstuur alert static text is not present on screen")
	       Exit Function
	    End If
	   
	    If Browser("cbn Browser").Page("cbn Page").WebCheckBox("inkomendealertType").Exist Then
	       Browser("cbn Browser").Page("cbn Page").WebCheckBox("inkomendealertType").Click
	       Call FNC_captureScreenShotComponent(True,"User should be able to click Inkomende check box", "User selected the Inkomende  checkbox successfully")
	    Else   
	       Exit Function
		End If  
		
	    inkomendetextfield1=Trim(Browser("cbn Browser").Page("cbn Page").WebEdit("inkomendefield1").GetROProperty("max length"))
		inkomendetextfield2=Trim(Browser("cbn Browser").Page("cbn Page").WebEdit("inkomendefield2").GetROProperty("max length"))
		inkomendetextfield3=Trim(Browser("cbn Browser").Page("cbn Page").WebEdit("inkomendefield3").GetROProperty("max length"))
		inkomendetextfield4=Trim(Browser("cbn Browser").Page("cbn Page").WebEdit("inkomendefield4").GetROProperty("max length"))
		inkomendetextfield5=Trim(Browser("cbn Browser").Page("cbn Page").WebEdit("inkomendefield5").GetROProperty("max length"))
		
		
		If StrComp(inkomendetextfield1,(Trim(Data("inkomendefieldlength"))))=0 Then
		   If StrComp(inkomendetextfield2,(Trim(Data("inkomendefieldlength"))))=0 Then
		      If StrComp(inkomendetextfield3,(Trim(Data("inkomendefieldlength"))))=0 Then
		        If StrComp(inkomendetextfield4,(Trim(Data("inkomendefieldlength"))))=0 Then
		          If StrComp(inkomendetextfield5,(Trim(Data("inkomendefieldlength"))))=0 Then
			          Call FNC_captureScreenShotComponent(True,"Inkomende text fields length should be of max length 10","Inkomende text fields length is 10") 
			       Else
			          
			          Call FNC_captureScreenShotComponent(False,"Inkomende text fields length should be of max length 10","Inkomende text fields length is not 10") 
		          End If
		        End If
		      End If 
		   End If
	    End If
	 
	 
	 Case "bijschrijvingen"
	    If Browser("cbn Browser").Page("cbn Page").WebCheckBox("bijschrijvingenalertType").Exist Then
		   Browser("cbn Browser").Page("cbn Page").WebCheckBox("bijschrijvingenalertType").Click
		   Call FNC_captureScreenShotComponent(True, "User should be able to click bijschrijvingen checkbox", "User selected the bijschrijvingen checkbox successfully")
	    Else   
	       Exit Function
		End If 
		
	 Case "inkomendesp"	
	      
	    If Browser("cbn Browser").Page("cbn Page").WebCheckBox("inkomendespalertType").Exist Then
	       Browser("cbn Browser").Page("cbn Page").WebCheckBox("inkomendespalertType").Click
	       Call FNC_captureScreenShotComponent(True,"Inkomende spoedoverboeking check box click event","User should be able to click Inkomende spoedoverboeking checkbox") 		   
	     Else   
	       Exit Function
		End If  
	 
	 Case "Error Message"
  	   If Browser("cbn Browser").Page("cbn Page").WebElement("Betaalert_errormessage").Exist Then
		   If StrComp(Browser("cbn Browser").Page("cbn Page").WebElement("Betaalert_errormessage").GetROProperty("innertext"),Trim(Data("ErrorMessageNotification")),0)=0 Then
		       Call FNC_captureScreenShotComponent(True,"Verifying Beta alert errormessage","Beta alert errormessage should be displayed correctly") 		       
		     Else
		   	   
		   	   Call FNC_captureScreenShotComponent(False,"Verifying Beta alert errormessage","Beta alert errormessage is not displayed correctly")
			   Exit Function
		   End If
	   End If
	  	
	   If Browser("cbn Browser").Page("cbn Page").Link("Log uit").Exist Then
          Browser("cbn Browser").Page("cbn Page").Link("Log uit").Click
       End If
    
	   If Browser("cbn Browser").Page("cbn Page").Link("Log in").Exist Then
	        Call FNC_captureScreenShotComponent(True,"Validating log out","User navigated to Log in screen")	        
		Else
		    
		    Call FNC_captureScreenShotComponent(False,"Validating log out","User navigated to Log in screen")
		    Exit Function 	
	   End If
	
    Select Case UCase(browserType)
	  Case "IE"
	   exeBrowser = "iexplore.exe"
	  Case "FIREFOX"
	   exeBrowser = "firefox.exe"
	  Case "CHROME"
	   exeBrowser = "chrome.exe"
    End Select	    
    SystemUtil.CloseProcessByName(exeBrowser)			
	End Select 	 
End Function 

'Function to enter payment alert type specific details on screen
Function FNC_PaymentAlertTypedetails()
Select Case Trim(Data("TypeofAlert"))	
 Case "saldo"
	 If Trim(Data("MobileNo"))<>""  Then
 	   saldodropdownvalue="+31 6"& Trim(Data("MobileNo"))
 	   Environment("saldodropdownvalue")=saldodropdownvalue
	 Else
	   saldodropdownvalue=Trim(Data("EmailId"))
	   Environment("saldodropdownvalue")=saldodropdownvalue
	 End If
	 
	 Browser("cbn Browser").Page("cbn Page").WebEdit("saldolowerLimit").Set Trim(Data("saldolowerLimit"))
	 Browser("cbn Browser").Page("cbn Page").WebEdit("saldoupperLimit").Set Trim(Data("saldoupperLimit"))
	 Browser("cbn Browser").Page("cbn Page").WebList("saldodropdown").Select (saldodropdownvalue) 
	 If Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Exist Then
	    Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Click
	 End If 
	 wait 3
	 Call FNC_captureScreenShotComponent(True,"Validating Saldo details","Saldo user details entered successfully")
	 
 Case "bijschrijvingen"
	 If Trim(Data("MobileNo"))<>""  Then
	 	bijschrijvingendropdownvalue="+31 6"& Trim(Data("MobileNo"))
	 	Environment("bijschrijvingendropdownvalue")=bijschrijvingendropdownvalue
	 Else
	 	bijschrijvingendropdownvalue=Trim(Data("EmailId"))
	 End If 
 
	 Browser("cbn Browser").Page("cbn Page").WebEdit("bijschrijvingentextbox").Set Trim(Data("bijschrijvingentextbox"))
	 Browser("cbn Browser").Page("cbn Page").WebList("bijschrijvingendropdown").Select bijschrijvingendropdownvalue
	 If Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Exist Then
	    Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Click
	    Call FNC_captureScreenShotComponent(True,"ok & verder button should be present","ok & verder button is present") 
	 End If 
	 wait 3
	 Call FNC_captureScreenShotComponent(True,"Validating bijschrijvingen details","bijschrijvingen user details entered successfully")
	  
 Case "inkomende" 
     If Trim(Data("inkomendeflag"))<>"" Then
        Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Click        
    Else
	    If Trim(Data("MobileNo"))<>""  Then
		   inkomendedropdownvalue="+31 6"& Trim(Data("MobileNo"))
		   Environment("inkomendedropdownvalue")=inkomendedropdownvalue
		Else
		   inkomendedropdownvalue=Trim(Data("EmailId"))
		   Environment("inkomendedropdownvalue")=inkomendedropdownvalue
		End If 
		Browser("cbn Browser").Page("cbn Page").WebEdit("inkomendefield1").Set Trim(Data("inkomendefield1"))
		Browser("cbn Browser").Page("cbn Page").WebEdit("inkomendefield2").Set Trim(Data("inkomendefield2"))
		Browser("cbn Browser").Page("cbn Page").WebEdit("inkomendefield3").Set Trim(Data("inkomendefield3"))
		Browser("cbn Browser").Page("cbn Page").WebEdit("inkomendefield4").Set Trim(Data("inkomendefield4"))
		Browser("cbn Browser").Page("cbn Page").WebEdit("inkomendefield5").Set Trim(Data("inkomendefield5"))
	    Browser("cbn Browser").Page("cbn Page").WebList("inkomendedropdown_First").Select (inkomendedropdownvalue)
	    If Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Exist Then
	       Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Click
	       Call FNC_captureScreenShotComponent(True,"ok & verder button should be present","ok & verder button is present") 
	    End If 
	    wait 3
		Call FNC_captureScreenShotComponent(True,"Validating inkomende details","inkomende user details entered successfully")		
	End If
	
 Case "afschrijvingen" 	
    If Trim(Data("MobileNo"))<>""  Then
	 	afschrijvingendropdownvalue="+31 6"& Trim(Data("MobileNo"))
	 Else
	 	afschrijvingendropdownvalue=Trim(Data("EmailId"))
	 	Environment("afschrijvingendropdownvalue")=afschrijvingendropdownvalue
	End If 
    Browser("cbn Browser").Page("cbn Page").WebEdit("afschrijvingentextbox").Set Trim(Data("afschrijvingentextbox"))
    Browser("cbn Browser").Page("cbn Page").WebList("afschrijvingendropdown").Select (afschrijvingendropdownvalue)
	If Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Exist Then
	   Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Click
	End If
	wait 3
	Call FNC_captureScreenShotComponent(True,"Validating afschrijvingen details","afschrijvingen user details entered successfully")
	
 Case "inkomendesp"	
    If Trim(Data("MobileNo"))<>""  Then
	 	inkomendespdropdownvalue="+31 6"& Trim(Data("MobileNo"))
	 	Environment("inkomendespdropdownvalue")=inkomendespdropdownvalue
	 Else
	 	inkomendespdropdownvalue=Trim(Data("EmailId"))
	 	Environment("inkomendespdropdownvalue")=inkomendespdropdownvalue
	End If 
    Browser("cbn Browser").Page("cbn Page").WebList("inkomendespdropdown").Select(inkomendespdropdownvalue)
        If Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Exist Then
	   Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Click
	End If
	wait 3
	Call FNC_captureScreenShotComponent(True,"Validating inkomende spoedoverboeking details","Inkomende spoedoverboeking user details should be entered successfully")	
 End Select 
End Function

'Function to excute payment alert type specific flow
Function FNC_Paymentalertypeflow()
	Select Case Trim(Data("TypeofAlert"))
 	Case "saldo" 	
 	mobilenovalidatefield="+31 6"&Trim(Data("MobileNo"))&" (privé)"
 	EmailIdvalidatefield = Data("EmailId")
	If Browser("cbn Browser").Page("cbn Page").WebElement("Samenvatting Betaalalerts").Exist Then 
	    Call FNC_captureScreenShotComponent(True,"Samenvatting Betaalalerts [stap 2 van 3]  screen","User navigated to Samenvatting Betaalalerts [stap 2 van 3] screen successfully")	    
	 Else
	    Call FNC_captureScreenShotComponent(False,"Samenvatting Betaalalerts [stap 2 van 3]  screen","User is not navigated to Samenvatting Betaalalerts [stap 2 van 3] screen successfully")
	   Exit Function
	End If 

	strcurrrencySaldolowerlimit=Browser("cbn Browser").Page("cbn Page").WebElement("EvalSaldolowerlimit").GetROProperty("innertext")
    convertedstrcurrencySaldolowerlimit=FNC_Convertcurrency(strcurrrencySaldolowerlimit)
 	If StrComp(Trim(convertedstrcurrencySaldolowerlimit),Trim(Data("saldolowerLimit")))=0 Then
 	   Reporter.ReportEvent micPass,"Validating saldo lower limit","saldo lower limit: " & convertedstrcurrencySaldolowerlimit 	 
     Else
   	   Reporter.ReportEvent micFail,"Validating saldo lower limit","saldo lower limit: " & convertedstrcurrencySaldolowerlimit
	End If

    strcurrrencySaldoupperlimit=Browser("cbn Browser").Page("cbn Page").WebElement("EvalSaldoupperlimit").GetROProperty("innertext")
    convertedstrcurrencySaldoupperlimit=FNC_Convertcurrency(strcurrrencySaldoupperlimit)
    If StrComp(Trim(convertedstrcurrencySaldoupperlimit),Trim(Data("saldoupperLimit")))=0 Then
 	    Reporter.ReportEvent micPass,"Validating saldo upper limit","saldo upper limit: " & convertedstrcurrencySaldoupperlimit
 	Else
	    Reporter.ReportEvent micFail,"Validating saldo upper limit","saldo upper limit: " & convertedstrcurrencySaldoupperlimit
	End If

    Evalmobilenovalue=Trim(Browser("cbn Browser").Page("cbn Page").WebElement("Evalmobileno").GetROProperty("innertext"))
    mobilenovalidatevalue="+31 6"&Trim(Data("MobileNo"))
    If Strcomp(Evalmobilenovalue,mobilenovalidatevalue)=0 Then
		Reporter.ReportEvent micPass,"Validating saldo mobile number","saldo mobile number: " & Evalmobilenovalue
	Else
	    Reporter.ReportEvent micFail,"Validating saldo mobile number","saldo mobile number: " & Evalmobilenovalue
	End If
	
	If Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Exist Then 
	   Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Click
	End If 
       
    Call FNC_Paymentalert_Signin() 
    
    If Browser("cbn Browser").Page("cbn Page").WebElement("Paymentalert_SMS").Exist Then
        Call FNC_captureScreenShotComponent(True,"SMS text verified","SMS text is displayed correctly")
    Else
   	    Call FNC_captureScreenShotComponent(False,"SMS text verified","SMS text is not displayed correctly")
	End If 
   
    If Browser("cbn Browser").Page("cbn Page").Image("Paymentalert_magnify").Exist Then
        Call FNC_captureScreenShotComponent(True,"Magnify button verified","Magnify button is displayed correctly")
   	    Browser("cbn Browser").Page("cbn Page").Image("Paymentalert_magnify").Click 
	Else
   	    Call FNC_captureScreenShotComponent(False,"Magnify button verified","Magnify button is not displayed correctly")
	End If 

    If Browser("cbn Browser").Page("cbn Page").WebElement("Betaalalert gegevens").Exist Then
	    Reporter.ReportEvent micPass,"Betaalalert gegeven screen should be displayed successfully", "Betaalalert gegeven screen is displayed correctly"
	 Else
	    Reporter.ReportEvent micFail,"Betaalalert gegeven screen should be displayed successfully", "Betaalalert gegeven screen is displayed correctly"
	    Exit Function
    End If
   	   
    Betaalalertgegsalertype=Lcase(Trim(Browser("cbn Browser").Page("cbn Page").WebTable("betaalalertgegevens").GetCellData(1,2))) 
    If Strcomp(Betaalalertgegsalertype,Lcase(Trim(Data("TypeofAlert"))))=0 Then
	    Call FNC_captureScreenShotComponent(True,"The User should be able to capture the Alert Type limit successfully","The Alert Type limit is captured successfully")
     Else
	    Call FNC_captureScreenShotComponent(False,"The User is not able to capture the Alert Type limit successfully","The Alert Type limit is not captured successfully")
    End If
	   	   
    strcurrrencySaldolowerlimit=Browser("cbn Browser").Page("cbn Page").WebElement("EvalSaldolowerlimit").GetROProperty("innertext")
    convertedstrcurrencySaldolowerlimit=FNC_Convertcurrency(strcurrrencySaldolowerlimit)	    	
    If StrComp(Trim(convertedstrcurrencySaldolowerlimit),Trim(Data("saldolowerLimit")))=0 Then
	    Call FNC_captureScreenShotComponent(True,"The User should be able to capture the SaldoLower limit successfully","The SaldoLower limit is captured successfully")
	 Else
	    Call FNC_captureScreenShotComponent(False,"The User is not able to capture the SaldoLower limit successfully","The SaldoLower limit is not captured successfully")
    End If

    strcurrrencySaldoupperlimit=Browser("cbn Browser").Page("cbn Page").WebElement("EvalSaldoupperlimit").GetROProperty("innertext")
    convertedstrcurrencySaldoupperlimit=FNC_Convertcurrency(strcurrrencySaldoupperlimit)
    If StrComp(Trim(convertedstrcurrencySaldoupperlimit),Trim(Data("saldoupperLimit")))=0 Then
 	    Call FNC_captureScreenShotComponent(True,"The User should be able to capture the Saldoupper limit successfully","The Saldoupper limit is captured successfully")
    Else
   	    Call FNC_captureScreenShotComponent(False,"The User is not able to capture the Saldoupper limit successfully","The Saldoupper limit is not captured successfully")
    End If   	   
 
    Betaalalertgegevensmobilevalue=Trim(Browser("cbn Browser").Page("cbn Page").WebElement("Betaalalertgegevensmobile").GetROProperty("innertext"))
    If Strcomp (Betaalalertgegevensmobilevalue,mobilenovalidatefield)=0 Then
   	    Call FNC_captureScreenShotComponent(True,"The User should be able to capture the mobile number successfully","The mobile number is captured successfully")
    Else
   	    Call FNC_captureScreenShotComponent(Fail,"The User is not be able to capture the mobile number successfully","The mobile number is not captured successfully")
    End If

    If Browser("cbn Browser").Page("cbn Page").Image("Betaalalertgegevensterug").Exist Then
       Browser("cbn Browser").Page("cbn Page").Image("Betaalalertgegevensterug").Click
    End If
    
    If Browser("cbn Browser").Page("cbn Page").WebElement("Betaalalerts").Exist Then
	    Reporter.ReportEvent micPass ,"Betaalerts menu  should be displayed successfully", "Betaalerts menu is displayed correctly"
     Else
   	    Reporter.ReportEvent micFail ,"Betaalerts menu  should be displayed successfully", "Betaalerts menu is not displayed"
	    Exit Function
    End If  
      
    If Browser("cbn Browser").Page("cbn Page").Image("wijzigen").Exist Then
	   Browser("cbn Browser").Page("cbn Page").Image("wijzigen").Click
    End If 
  
	If Browser("cbn Browser").Page("cbn Page").WebElement("Betaalalerts instellingen").Exist Then
 	    Reporter.ReportEvent micPass,"User should navigate to Betaalalerts instellingen [stap 1 van 3] screen successfully", "User navigated to Betaalalerts instellingen [stap 1 van 3] screen successfully"
     Else
   	    Reporter.ReportEvent micFail,"User should navigate to Betaalalerts instellingen [stap 1 van 3] screen successfully", "User is not navigated to Betaalalerts instellingen [stap 1 van 3] screen successfully"
	    Exit Function
	End If 
    
    saldoalertTypevalue=Trim(Browser("cbn Browser").Page("cbn Page").WebCheckBox("saldoalertType").GetROProperty("checked"))
	If Strcomp (saldoalertTypevalue,Trim(Data("Checkboxprefilledvalue")))=0 Then
        Reporter.ReportEvent micPass,saldoalertTypevalue,Trim(Data("Checkboxprefilledvalue"))
     Else
   	    Reporter.ReportEvent micFail,saldoalertTypevalue,Trim(Data("Checkboxprefilledvalue"))
	End If 
 
	strcurrrencySaldolowerlimit = Browser("cbn Browser").Page("cbn Page").WebEdit("saldolowerLimit").GetROProperty("value")
	If StrComp(Trim(convertedstrcurrencySaldolowerlimit),Trim(Data("saldolowerLimit")))=0 Then
	    Reporter.ReportEvent micPass,Trim(convertedstrcurrencySaldolowerlimit),Trim(Data("saldolowerLimit"))
	 Else
 	    Reporter.ReportEvent micFail,Trim(convertedstrcurrencySaldolowerlimit),Trim(Data("saldolowerLimit"))
	End If
	strcurrrencySaldoupperlimit = Browser("cbn Browser").Page("cbn Page").WebEdit("saldoupperLimit").GetROProperty("value")
	If StrComp(Trim(convertedstrcurrencySaldoupperlimit),Trim(Data("saldoupperLimit")))=0 Then
	    Reporter.ReportEvent micPass,Trim(convertedstrcurrencySaldoupperlimit),Trim(Data("saldoupperLimit"))
	 Else
	    Reporter.ReportEvent micFail,Trim(convertedstrcurrencySaldoupperlimit),Trim(Data("saldoupperLimit"))
	End If   	   
  
    saldodropdownvalue=Trim(Browser("cbn Browser").Page("cbn Page").WebList("saldodropdown").GetROProperty("selection"))
    If Strcomp(saldodropdownvalue,Trim(Environment("saldodropdownvalue")))=0 Then
	    Reporter.ReportEvent micPass,saldodropdownvalue,Trim(Environment("saldodropdownvalue"))
     Else
	    Reporter.ReportEvent micFail,saldodropdownvalue,Trim(Environment("saldodropdownvalue"))
    End If 

	Browser("cbn Browser").Page("cbn Page").WebEdit("saldolowerLimit").Set Trim(Data("updatedsaldolowerlimit"))
	Browser("cbn Browser").Page("cbn Page").WebEdit("saldoupperLimit").Set Trim(Data("updatedsaldoupperlimit"))
	Browser("cbn Browser").Page("cbn Page").WebList("saldodropdown").Select(Environment("saldodropdownvalue"))
	Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Click

	If Browser("cbn Browser").Page("cbn Page").WebElement("Samenvatting Betaalalerts").Exist Then 
		Reporter.ReportEvent micPass,"User should navigate to Samenvatting Betaalalerts screen successfully", "User navigated to Samenvatting Betaalalerts screen successfully"
    Else
		Reporter.ReportEvent micFail,"User should navigate to Samenvatting Betaalalerts screen successfully", "User navigated to Samenvatting Betaalalerts screen successfully"
		Exit Function
	End If 
 
	If Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Exist Then
	   Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Click
	End If 

	Call FNC_Paymentalert_Signin()
    
    
 Case "bijschrijvingen" 
   mobilenovalidatefield="+31 6"&Trim(Data("MobileNo"))&" (privé)"
   EmailIdvalidatefield = Data("EmailId")

   If Browser("cbn Browser").Page("cbn Page").WebElement("Samenvatting Betaalalerts").Exist Then 
	   Call FNC_captureScreenShotComponent(True,"The User should be directed to Samenvatting Betaalalerts [stap 2 van 3]  screen successfully","The User is directed to Samenvatting Betaalalerts [stap 2 van 3]  screen successfully") 
	Else
	   Call FNC_captureScreenShotComponent(False,"The User should be directed to Samenvatting Betaalalerts [stap 2 van 3]  screen successfully","The User is not directed to Samenvatting Betaalalerts [stap 2 van 3]  screen successfully") 
	   Exit Function
   End If 

   strcurrrencybijschrijvingen= Browser("cbn Browser").Page("cbn Page").WebElement("bijschrijvingentextbox").GetROProperty("innertext")
   convertedstrcurrencybijschrijvingen=FNC_Convertcurrency(strcurrrencybijschrijvingen)
   If StrComp(Trim(convertedstrcurrencybijschrijvingen),Trim(Data("bijschrijvingentextbox")))=0 Then
 	   Call FNC_captureScreenShotComponent(True,"The User should be able to capture the Verstuur alert bij bijschrijving vanaf successfully","The Verstuur alert bij bijschrijving vanaf is captured successfully and  Verstuur alert bij bijschrijving vanaf is:" & convertedstrcurrencybijschrijvingen) 
     Else
   	   Call FNC_captureScreenShotComponent(False,"The User should be able to capture the Verstuur alert bij bijschrijving vanaf successfully","The Verstuur alert bij bijschrijving vanaf is not captured successfully and  Verstuur alert bij bijschrijving vanaf is:" & convertedstrcurrencybijschrijvingen) 
   End If

   If Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Exist Then 
	  Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Click
   End If 
       
   Call FNC_Paymentalert_Signin() 
   
	If Browser("cbn Browser").Page("cbn Page").WebElement("Paymentalert_Email").Exist Then
	  Call FNC_captureScreenShotComponent(True,"Inkomende spoedoverboeking statictext email validation","Inkomende spoedoverboeking statictext email should be displayed successfully")    
    Else
   	  Call FNC_captureScreenShotComponent(False,"Inkomende spoedoverboeking statictext email validation","Inkomende spoedoverboeking statictext email should be displayed successfully")
	End If 	
    	
   If Browser("cbn Browser").Page("cbn Page").Image("Paymentalert_magnify").Exist Then
   	   Reporter.ReportEvent micPass,"Magnify button should be displayed successfully", "Magnify button is displayed correctly"
   	   Browser("cbn Browser").Page("cbn Page").Image("Paymentalert_magnify").Click 
	Else
   	   Reporter.ReportEvent micFail,"Magnify button should be displayed successfully", "Magnify button is displayed correctly"
   End If  	
    	
   If Browser("cbn Browser").Page("cbn Page").WebElement("Betaalalert gegevens").Exist Then
	   Reporter.ReportEvent micPass,"Betaalalert gegeven screen should be displayed successfully", "Betaalalert gegeven screen is displayed correctly"
    Else
	   Reporter.ReportEvent micFail,"Betaalalert gegeven screen should be displayed successfully", "Betaalalert gegeven screen is displayed correctly"
   End If 	
    	 	
   Betaalalertgegsalertype=Lcase(Trim(Browser("cbn Browser").Page("cbn Page").WebTable("betaalalertgegevens").GetCellData(1,2))) 
	If Strcomp(Betaalalertgegsalertype,Lcase(Trim(Data("TypeofAlert"))))=0 Then
	  Call FNC_captureScreenShotComponent(True,"Validating alert type","alert type is:" & Betaalalertgegsalertype)
	Else
	  Call FNC_captureScreenShotComponent(False,"Validating alert type","alert type is:" & Betaalalertgegsalertype)
	End If 	
     
   strcurrrencybijschrijvingenteditbox=Browser("cbn Browser").Page("cbn Page").WebElement("validatebijschrijvingenteditbox").GetROProperty("innertext")
   convertedstrcurrencybijschrijvingenteditbox=FNC_Convertcurrency(strcurrrencybijschrijvingenteditbox)
	    	
    If StrComp(Trim(convertedstrcurrencybijschrijvingenteditbox),Trim(Data("bijschrijvingentextbox")))=0 Then
	  Reporter.ReportEvent micPass,"Validating bijschrijvingent editbox","bijschrijvingent editbox: " & convertedstrcurrencybijschrijvingenteditbox
	Else
	  Reporter.ReportEvent micFail,"Validating bijschrijvingent editbox","bijschrijvingent editbox: " & convertedstrcurrencybijschrijvingenteditbox
	End If
      
 Case "inkomende" 
     
   mobilenovalidatefield="+31 6"&Trim(Data("MobileNo"))&" (privé)"
   EmailIdvalidatefield = Data("EmailId") & " (privé)"

   If Browser("cbn Browser").Page("cbn Page").WebElement("Samenvatting Betaalalerts").Exist Then 
	   Call FNC_captureScreenShotComponent(True,"The User should be directed to Samenvatting Betaalalerts [stap 2 van 3]  screen successfully","The User is directed to Samenvatting Betaalalerts [stap 2 van 3]  screen successfully") 
	Else
	   Call FNC_captureScreenShotComponent(False,"The User should be directed to Samenvatting Betaalalerts [stap 2 van 3]  screen successfully","The User is not directed to Samenvatting Betaalalerts [stap 2 van 3]  screen successfully") 
	   Exit Function
   End If 
    
   inkomendetextfiledvalues=Browser("cbn Browser").Page("cbn Page").WebElement("inkomendetextfiledvalues").GetROProperty("innertext")
    
   Evalinkomendetextfiled1=mid(inkomendetextfiledvalues,1,10)
   If Strcomp(Evalinkomendetextfiled1,Trim(Data("inkomendefield1")))=0 Then 
	   Call FNC_captureScreenShotComponent(True,"The User should be able to capture inkomendefield1 value successfully","User is able to capture inkomendefield1 value successfully and inkomendefield1 is:" & Evalinkomendetextfiled1) 
	Else
	   Call FNC_captureScreenShotComponent(False,"The User should be able to capture inkomendefield1 value successfully","User is not able to capture inkomendefield1 value successfully and inkomendefield1 is:" & Evalinkomendetextfiled1) 
   End If
	
   Evalinkomendetextfiled2=mid(inkomendetextfiledvalues,11,10)
   If Strcomp(Evalinkomendetextfiled2,Trim(Data("inkomendefield2")))=0 Then 
	   Call FNC_captureScreenShotComponent(True,"The User should be able to capture inkomendefield2 value successfully","User is able to capture inkomendefield2 value successfully and inkomendefield2 is:" & Evalinkomendetextfiled2) 
	Else
	   Call FNC_captureScreenShotComponent(False,"The User should be able to capture inkomendefield1 value successfully","User is not able to capture inkomendefield1 value successfully and inkomendefield2 is:" & Evalinkomendetextfiled1) 
	End If
	
   Evalinkomendetextfiled3=mid(inkomendetextfiledvalues,21,10)
   If Strcomp(Evalinkomendetextfiled3,Trim(Data("inkomendefield3")))=0 Then 
	   Call FNC_captureScreenShotComponent(True,"The User should be able to capture inkomendefield3 value successfully","User is able to capture inkomendefield3 value successfully and inkomendefield3 is:" & Evalinkomendetextfiled3) 
	Else
	   Call FNC_captureScreenShotComponent(False,"The User should be able to capture inkomendefield3 value successfully","User is able to capture inkomendefield3 value successfully and inkomendefield3 is:" & Evalinkomendetextfiled3) 
  End If
	
   Evalinkomendetextfiled4=mid(inkomendetextfiledvalues,31,10)
   If Strcomp(Evalinkomendetextfiled4,Trim(Data("inkomendefield4")))=0 Then 
	   Call FNC_captureScreenShotComponent(True,"The User should be able to capture inkomendefield4 value successfully","User is able to capture inkomendefield4 value successfully and inkomendefield4 is:" & Evalinkomendetextfiled4) 	   
	Else
	   Call FNC_captureScreenShotComponent(False,"The User should be able to capture inkomendefield4 value successfully","User is able to capture inkomendefield4 value successfully and inkomendefield4 is:" & Evalinkomendetextfiled4) 	   
   End If
	
   Evalinkomendetextfiled5=mid(inkomendetextfiledvalues,41,10)
   If Strcomp(Evalinkomendetextfiled5,Trim(Data("inkomendefield5")))=0 Then 
	   Call FNC_captureScreenShotComponent(True,"The User should be able to capture inkomendefield5 value successfully","User is able to capture inkomendefield5 value successfully and inkomendefield5 is:" & Evalinkomendetextfiled5) 	   
	Else
	   Call FNC_captureScreenShotComponent(False,"The User should be able to capture inkomendefield5 value successfully","User is able to capture inkomendefield5 value successfully and inkomendefield5 is:" & Evalinkomendetextfiled5) 	   
   End If

   Evalinkomendeemailid=Browser("cbn Browser").Page("cbn Page").WebElement("Evalinkomendeemailid").GetROProperty("innertext")
   If Strcomp(Evalinkomendeemailid,Trim(Data("EmailId")))=0 Then 
	   Call FNC_captureScreenShotComponent(True,"The User should be able to capture EmailId successfully","User is able to capture EmailId successfully and EmailId is:" & Evalinkomendeemailid) 
	Else
	   Call FNC_captureScreenShotComponent(False,"The User should be able to capture EmailId successfully","User is able to capture EmailId successfully and EmailId is:" & Evalinkomendeemailid) 	   
   End If

   If Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Exist Then 
	   Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Click
   End If 
       
   Call FNC_Paymentalert_Signin() 

   If Browser("cbn Browser").Page("cbn Page").WebElement("Paymentalert_Email").Exist Then 
       Call FNC_captureScreenShotComponent(True,"Inkomende statictext email should be displayed successfully","Inkomende static text email is displayed correctly") 
    Else
   	   Call FNC_captureScreenShotComponent(False,"Inkomende statictext email should be displayed successfully","Inkomende static text email is displayed correctly")	   
   End If 
   
   If Browser("cbn Browser").Page("cbn Page").Image("Paymentalert_magnify").Exist Then
   	   Reporter.ReportEvent micPass,"Magnify button should be displayed successfully", "Magnify button is displayed correctly" 
   	   Browser("cbn Browser").Page("cbn Page").Image("Paymentalert_magnify").Click 
	Else
   	   Reporter.ReportEvent micFail,"Magnify button should be displayed successfully", "Magnify button is displayed correctly"
   End If  	
    	
   If Browser("cbn Browser").Page("cbn Page").WebElement("Betaalalert gegevens").Exist Then
	  Reporter.ReportEvent micPass,"Betaalalert gegeven screen should be displayed successfully", "Betaalalert gegeven screen is displayed correctly"
    Else
	  Reporter.ReportEvent micFail,"Betaalalert gegeven screen should be displayed successfully", "Betaalalert gegeven screen is displayed correctly"
   End If 	
   
   inkomendetextfiledvalues=Browser("cbn Browser").Page("cbn Page").WebElement("inkomendetextfiledvalues").GetROProperty("innertext")
   Environment("inkomendetextfiledvalues")=inkomendetextfiledvalues
    
   Betaalalertgegsalertype=Lcase(Trim(Browser("cbn Browser").Page("cbn Page").WebTable("betaalalertgegevens").GetCellData(1,2))) 
   If Strcomp(Betaalalertgegsalertype,Lcase(Trim(Data("inkomendealertstring"))))=0 Then
	  Call FNC_captureScreenShotComponent(True,"Validating alert type","alert type is:" & Betaalalertgegsalertype) 	  
    Else
	  Call FNC_captureScreenShotComponent(False,"Validating alert type","alert type is:" & Betaalalertgegsalertype) 
	End If 
   If Instr(1,inkomendetextfiledvalues,Trim(Data("inkomendefield1")))>0 Then 
      Reporter.ReportEvent micPass,Evalinkomendetextfiled1,Trim(Data("inkomendefield1"))
   Else
      Reporter.ReportEvent micFail,Evalinkomendetextfiled1,Trim(Data("inkomendefield1"))
   End If
	
	If Instr(1,inkomendetextfiledvalues,Trim(Data("inkomendefield2")))>0 Then 
	   Reporter.ReportEvent micPass,Evalinkomendetextfiled2,Trim(Data("inkomendefield2"))
	 Else
	   Reporter.ReportEvent micFail,Evalinkomendetextfiled2,Trim(Data("inkomendefield2"))
	End If
	
	If Instr(1,inkomendetextfiledvalues,Trim(Data("inkomendefield3")))>0 Then 
	    Reporter.ReportEvent micPass,Evalinkomendetextfiled3,Trim(Data("inkomendefield3"))
	 Else
	    Reporter.ReportEvent micFail,Evalinkomendetextfiled3,Trim(Data("inkomendefield3"))
	End If
	
    If Instr(1,inkomendetextfiledvalues,Trim(Data("inkomendefield4")))>0 Then 
	    Reporter.ReportEvent micPass,Evalinkomendetextfiled4,Trim(Data("inkomendefield4"))
	 Else
	    Reporter.ReportEvent micFail,Evalinkomendetextfiled4,Trim(Data("inkomendefield4"))
	End If
	
	If Instr(1,inkomendetextfiledvalues,Trim(Data("inkomendefield5")))>0 Then 
	    Reporter.ReportEvent micPass,Evalinkomendetextfiled5,Trim(Data("inkomendefield5"))
	 Else
	    Reporter.ReportEvent micFail,Evalinkomendetextfiled5,Trim(Data("inkomendefield5"))
	End If
   
    If Trim(Data("inkomendeflag"))<>"" Then        
        Exit Function   	
    End If
     
Case "afschrijvingen"
    mobilenovalidatefield="+31 6"&Trim(Data("MobileNo"))&" (zakelijk)"
 	EmailIdvalidatefield = Data("EmailId") & " (zakelijk)"
 	
	If Browser("cbn Browser").Page("cbn Page").WebElement("Samenvatting Betaalalerts").Exist Then 
	    Call FNC_captureScreenShotComponent(True,"Samenvatting Betaalalerts [stap 2 van 3]  screen","User navigated to Samenvatting Betaalalerts [stap 2 van 3] screen successfully")	    
	 Else
	    Call FNC_captureScreenShotComponent(False,"Samenvatting Betaalalerts [stap 2 van 3]  screen","User is not navigated to Samenvatting Betaalalerts [stap 2 van 3] screen successfully")
	    Exit Function
	End If 
 	 	
	strcurrrencyafschrijvingen= Browser("cbn Browser").Page("cbn Page").WebElement("Evalafschrijvingentextbox").GetROProperty("innertext")
    convertedstrcurrencyafschrijvingen=FNC_Convertcurrency(strcurrrencyafschrijvingen)
 	If StrComp(Trim(convertedstrcurrencyafschrijvingen),Trim(Data("afschrijvingentextbox")))=0 Then
 	    Reporter.ReportEvent micPass,"Afschrijvingen text box validation","Afschrijvingen text box : " & convertedstrcurrencyafschrijvingen
 	Else
   	    Reporter.ReportEvent micFail,"Afschrijvingen text box validation","Afschrijvingen text box : " & convertedstrcurrencyafschrijvingen
	End If

    Evalafschrijvingenemailid=Trim(Browser("cbn Browser").Page("cbn Page").WebElement("Evalafschrijvingenemailid").GetROProperty("innertext"))
    If Strcomp(Evalafschrijvingenemailid,Trim(Data("EmailId")))=0 Then
	    Reporter.ReportEvent micPass,"Afschrijvingen email id validation","Afschrijvingen email id : " & Evalafschrijvingenemailid
	Else
	    Reporter.ReportEvent micFail,"Afschrijvingen email id validation","Afschrijvingen email id : " & Evalafschrijvingenemailid
	End If
	
	If Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Exist Then 
	   Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Click
	End If 
       
    Call FNC_Paymentalert_Signin()
    
   If Browser("cbn Browser").Page("cbn Page").WebElement("Paymentalert_Email").Exist Then 
       Call FNC_captureScreenShotComponent(True,"Afschrijvingen statictext email validation","Afschrijvingen static text email is displayed correctly")
   Else
   	   Call FNC_captureScreenShotComponent(Fail,"Afschrijvingen statictext email validation","Afschrijvingen static text email is not displayed correctly")
	End If 	
    	
   If Browser("cbn Browser").Page("cbn Page").Image("Paymentalert_magnify").Exist Then
   	   Reporter.ReportEvent micPass,"Magnify button should be displayed successfully", "Magnify button is displayed correctly"
   	   Browser("cbn Browser").Page("cbn Page").Image("Paymentalert_magnify").Click 
	Else
   	   Reporter.ReportEvent micFail,"Magnify button should be displayed successfully", "Magnify button is displayed correctly"
   End If  	
    	
   If Browser("cbn Browser").Page("cbn Page").WebElement("Betaalalert gegevens").Exist Then
	   Reporter.ReportEvent micPass,"Betaalalert gegeven screen should be displayed successfully", "Betaalalert gegeven screen is displayed correctly"
    Else
	   Reporter.ReportEvent micFail,"Betaalalert gegeven screen should be displayed successfully", "Betaalalert gegeven screen is displayed correctly"
   End If 
     
   Betaalalertgegsalertype=Lcase(Trim(Browser("cbn Browser").Page("cbn Page").WebTable("betaalalertgegevens").GetCellData(1,2))) 
   If Strcomp(Betaalalertgegsalertype,Lcase(Trim(Data("TypeofAlert"))))=0 Then
	   Reporter.ReportEvent micPass,Betaalalertgegsalertype, Lcase(Trim(Data("TypeofAlert")))
    Else
	   Reporter.ReportEvent micFail,Betaalalertgegsalertype, Lcase(Trim(Data("TypeofAlert")))
   End If 	  
   
   strcurrrencyafschrijvingen= Browser("cbn Browser").Page("cbn Page").WebElement("Evalafschrijvingentextbox").GetROProperty("innertext")
   convertedstrcurrencyafschrijvingen=FNC_Convertcurrency(strcurrrencyafschrijvingen)
   If StrComp(Trim(convertedstrcurrencyafschrijvingen),Trim(Data("afschrijvingentextbox")))=0 Then
 	   Call FNC_captureScreenShotComponent(True,"Validating Afschrijvingen textbox","Afschrijvingen textbox :" & convertedstrcurrencyafschrijvingen)
 	Else
   	   Call FNC_captureScreenShotComponent(False,"Validating Afschrijvingen textbox","Afschrijvingen textbox :" & convertedstrcurrencyafschrijvingen)
	End If
     
   Evalafschrijvingenemailid=Browser("cbn Browser").Page("cbn Page").WebElement("Evalafschrijvingenemailid").GetROProperty("innertext")
   If Strcomp(Evalafschrijvingenemailid,Trim(Data("EmailId")))=0 Then
	   Reporter.ReportEvent micPass,"Validating Afschrijvingen emailid","Afschrijvingen emailid: " & Evalafschrijvingenemailid
	Else
	   Reporter.ReportEvent micFail,"Validating Afschrijvingen emailid","Afschrijvingen emailid: " & Evalafschrijvingenemailid	   
   End If 

   If Browser("cbn Browser").Page("cbn Page").Image("Betaalalertgegevensterug").Exist Then
      Browser("cbn Browser").Page("cbn Page").Image("Betaalalertgegevensterug").Click
   End If
    
   If Browser("cbn Browser").Page("cbn Page").WebElement("Betaalalerts").Exist Then
	   Reporter.ReportEvent micPass,"Betaalerts menu  should be displayed successfully", "Betaalerts menu is displayed correctly"
    Else
   	   Reporter.ReportEvent micFail,"Betaalerts menu  should be displayed successfully", "Betaalerts menu is not displayed"
	   Exit Function
   End If  
 
	
Case "inkomendesp"
    mobilenovalidatefield="+31 6"&Trim(Data("MobileNo"))&" (privé)"
 	EmailIdvalidatefield = Data("EmailId") & " (privé)"
 	
	If Browser("cbn Browser").Page("cbn Page").WebElement("Samenvatting Betaalalerts").Exist Then
	   Call FNC_captureScreenShotComponent(True,"Samenvatting Betaalalerts [stap 2 van 3]  screen","User should navigate to Samenvatting Betaalalerts [stap 2 van 3] screen successfully") 
	Else
	   Call FNC_captureScreenShotComponent(False,"Samenvatting Betaalalerts [stap 2 van 3]  screen","User should navigate to Samenvatting Betaalalerts [stap 2 van 3] screen successfully")
	   Exit Function
	End If 
	
	Eval_inkomendesp_emailidvalue=Browser("cbn Browser").Page("cbn Page").WebElement("Evalinkomendeemailid").GetROProperty("innertext")
	If Strcomp(Trim(Eval_inkomendesp_emailidvalue),Trim(Data("EmailId")))=0 Then 
	   Call FNC_captureScreenShotComponent(True,"Validating email Id","email Id is :" & Eval_inkomendesp_emailidvalue) 
	Else
	   Call FNC_captureScreenShotComponent(False,"Validating email Id","email Id is :" & Eval_inkomendesp_emailidvalue)
	End If
	
	If Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Exist Then 
	   Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Click
	End If 
       
    Call FNC_Paymentalert_Signin()
    
    If Browser("cbn Browser").Page("cbn Page").WebElement("Paymentalert_Email").Exist Then
	  Call FNC_captureScreenShotComponent(True,"Inkomende spoedoverboeking statictext email validation","Inkomende spoedoverboeking statictext email should be displayed successfully")    
    Else
   	  Call FNC_captureScreenShotComponent(False,"Inkomende spoedoverboeking statictext email validation","Inkomende spoedoverboeking statictext email should be displayed successfully")
	End If 	
    	
    If Browser("cbn Browser").Page("cbn Page").Image("Paymentalert_magnify").Exist Then
   	   Reporter.ReportEvent micPass,"Magnify button should be displayed successfully", "Magnify button is displayed correctly"
   	   Browser("cbn Browser").Page("cbn Page").Image("Paymentalert_magnify").Click 
	Else
   	 	Reporter.ReportEvent micFail,"Magnify button should be displayed successfully", "Magnify button is displayed correctly"
    End If
   
    If Browser("cbn Browser").Page("cbn Page").WebElement("Betaalalert gegevens").Exist Then
	   Reporter.ReportEvent micPass,"Betaalalert gegeven screen should be displayed successfully", "Betaalalert gegeven screen is displayed correctly"
    Else
	   Reporter.ReportEvent micFail,"Betaalalert gegeven screen should be displayed successfully", "Betaalalert gegeven screen is displayed correctly"
    End If 
     
    Betaalalertgegsalertype=Lcase(Trim(Browser("cbn Browser").Page("cbn Page").WebTable("betaalalertgegevens").GetCellData(1,2))) 
    If Strcomp(Betaalalertgegsalertype,Lcase(Trim(Data("inkomendealertstring"))))=0 Then
	   Call FNC_captureScreenShotComponent(True,"Validating alert type","alert type is :" & Betaalalertgegsalertype)
	Else
	   Call FNC_captureScreenShotComponent(False,"Validating alert type","alert type is :" & Betaalalertgegsalertype)
	End If 	  
   
    Eval_inkomendesp_emailidvalue=Browser("cbn Browser").Page("cbn Page").WebElement("Evalinkomendeemailid").GetROProperty("innertext")
	If Strcomp(Trim(Eval_inkomendesp_emailidvalue),Trim(Data("EmailId")))=0 Then 
	   Call FNC_captureScreenShotComponent(True,"Validating email Id","email id is :" & Eval_inkomendesp_emailidvalue)
	Else
	   Call FNC_captureScreenShotComponent(False,"Validating email Id","email id is :" & Eval_inkomendesp_emailidvalue)
	End If
	
Select Case UCase(browserType)
	  Case "IE"
	   exeBrowser = "iexplore.exe"
	  Case "FIREFOX"
	   exeBrowser = "firefox.exe"
	  Case "CHROME"
	   exeBrowser = "chrome.exe"
End Select	 
    SystemUtil.CloseProcessByName(exeBrowser)
 	End Select
End Function

'Function to sign on for any payment alert type
Function FNC_Paymentalert_Signin()
	If Browser("cbn Browser").Page("cbn Page").WebElement("Verzenden Betaalalerts").Exist Then
	   Call FNC_captureScreenShotComponent(True,"User should navigate to Verzenden Betaalalerts [stap 3 van 3]  screen successfully","User is navigated to Verzenden Betaalalerts [stap 3 van 3]  screen successfully") 
	 Else
	   Call FNC_captureScreenShotComponent(False,"User should navigate to Verzenden Betaalalerts [stap 3 van 3]  screen successfully","User is not navigated to Verzenden Betaalalerts [stap 3 van 3]  screen successfully") 
	   Exit Function
    End If
    ED1SignOnCode = Browser("cbn Browser").Page("cbn Page").WebElement("Paymentalertchallengecode").GetROProperty("innertext")
    Select Case UCase(Environment("browserType"))
      Case "IE"
       exeBrowser = "iexplore.exe"
      Case "FIREFOX"
       exeBrowser = "firefox.exe"
      Case "CHROME"
       exeBrowser = "chrome.exe"
    End Select
	SystemUtil.Run exeBrowser,Environment("ED1_URL"),"","","3"
	Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").Sync
	Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("AccountNumber").Set Trim(Data("AccountNumber"))
	Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("SequenceNumber").Set Trim(Data("CardNumber"))
	Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("Challenge").Set ED1SignOnCode
	Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebButton("GenerateResponse").Click
	ED1_Response = Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebElement("ED1_Response").GetROProperty("innertext")
	wait 2
	ED1_SignONResponse = Mid(ED1_Response,4,6)
	Browser("E.dentifier-1 simulator").Close
	Wait 1
	Browser("cbn Browser").Page("cbn Page").WebEdit("Paymentalertresponse").Set ED1_SignONResponse							
	Browser("cbn Browser").Page("cbn Page").WebElement("OK").Click
    
    If Browser("cbn Browser").Page("cbn Page").WebElement("Bevestiging instellingen").Exist Then 
	    Call FNC_captureScreenShotComponent(True,"User should navigate to Bevestiging instellingen Betaalalerts  screen successfully", "User navigated to Bevestiging instellingen Betaalalerts  screen ")
	  Else
	   	Call FNC_captureScreenShotComponent(False,"User should navigate to Bevestiging instellingen Betaalalerts  screen successfully", "User is not navigated to Bevestiging instellingen Betaalalerts screen ")
		Exit Function
    End If 
    	
    Bevestiginginstellingencheckvalue=Trim(Browser("cbn Browser").Page("cbn Page").WebElement("Bevestiginginstellingencheck").GetROProperty("innertext"))
    If Strcomp(Bevestiginginstellingencheckvalue,Trim(Data("ErrorMessageNotification")))=0 Then
        Reporter.ReportEvent micPass, Bevestiginginstellingencheckvalue, Trim(Data("ErrorMessageNotification"))
      Else
   	 	Reporter.ReportEvent micFail,Bevestiginginstellingencheckvalue, Trim(Data("ErrorMessageNotification"))
    End If
   
   If Browser("cbn Browser").Page("cbn Page").Link("Tools").Exist Then
      Browser("cbn Browser").Page("cbn Page").Link("Tools").Click
   End If
    
    Wait 2
	 
	If Browser("cbn Browser").Page("cbn Page").WebElement("Tools").Exist Then
  	   Reporter.ReportEvent micPass,"Tools tab should be opened successfully", "Tools tab is opened successfully"
    Else
   	   Reporter.ReportEvent micFail,"Tools tab should be opened successfully", "Tools tab is not opened successfully"
   	   Exit Function
	End If  	 
    
	If Browser("cbn Browser").Page("cbn Page").Link("Betaalalerts").Exist Then 
	   Browser("cbn Browser").Page("cbn Page").Link("Betaalalerts").Click
	End If 
	
    If Browser("cbn Browser").Page("cbn Page").WebElement("Betaalalerts").Exist Then
	   Reporter.ReportEvent micPass,"Betaalerts menu  should be displayed successfully", "Betaalerts menu is displayed correctly"
    Else
   	   Reporter.ReportEvent micFail,"Betaalerts menu  should be displayed successfully", "Betaalerts menu is not displayed"
	   Exit Function
    End If 
End Function

' Name : Smita Lokhande
' Function to delete Payment Alerts for all the cases

'Function to delete afschrijvingen payment laert type  
 Function FNC_Deletepaymentalert()
	If Browser("cbn Browser").Page("cbn Page").Link("Tools").Exist Then
      Browser("cbn Browser").Page("cbn Page").Link("Tools").Click
   	End If
   
	If Browser("cbn Browser").Page("cbn Page").Link("Betaalalerts").Exist Then 
	   Browser("cbn Browser").Page("cbn Page").Link("Betaalalerts").Click
	End If
	
	If Browser("cbn Browser").Page("cbn Page").Image("wijzigen").Exist Then
	   Browser("cbn Browser").Page("cbn Page").Image("wijzigen").Click
	End If 
	If Browser("cbn Browser").Page("cbn Page").WebElement("Betaalalerts instellingen").Exist Then
 	   Reporter.ReportEvent micPass,"User should navigate to Betaalalerts instellingen [stap 1 van 3] screen successfully", "User navigated to Betaalalerts instellingen [stap 1 van 3] screen successfully"
    Else
   	   Reporter.ReportEvent micFail,"User should navigate to Betaalalerts instellingen [stap 1 van 3] screen successfully", "User is not navigated to Betaalalerts instellingen [stap 1 van 3] screen successfully"
	   Exit Function
	End If 

Select case Trim(Data("TypeofAlert"))
   Case "afschrijvingen" 
	
	afschrijvingenalertTypevalue=Trim(Browser("cbn Browser").Page("cbn Page").WebCheckBox("afschrijvingenalertType").GetROProperty("checked"))
    If Strcomp (afschrijvingenalertTypevalue,Trim(Data("Checkboxprefilledvalue")))=0 Then
       Reporter.ReportEvent micPass,afschrijvingenalertTypevalue,Trim(Data("Checkboxprefilledvalue"))
    Else
   	   Reporter.ReportEvent micFail,afschrijvingenalertTypevalue,Trim(Data("Checkboxprefilledvalue"))
	End If 
	
    If Browser("cbn Browser").Page("cbn Page").WebCheckBox("afschrijvingenalertType").Exist Then
       Browser("cbn Browser").Page("cbn Page").WebCheckBox("afschrijvingenalertType").Click
	End If	  
      
    If Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Exist Then
	   Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Click
    End If 
    
    If Browser("cbn Browser").Page("cbn Page").WebElement("Samenvatting Betaalalerts").Exist Then 
		Reporter.ReportEvent micPass,"User should navigate to Samenvatting Betaalalerts screen successfully", "User navigated to Samenvatting Betaalalerts screen successfully"
    Else
		Reporter.ReportEvent micFail,"User should navigate to Samenvatting Betaalalerts screen successfully", "User navigated to Samenvatting Betaalalerts screen successfully"
		Exit Function
	End If 
    Call FNC_ValidateErrorMessage()
   
       If Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Exist Then
		  Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Click
	   End If 
	 Call FNC_Paymentalert_Signin()
  	 afschrijvingen_alertvalue=Trim(Browser("cbn Browser").Page("cbn Page").WebTable("betaalalerts op rekening").GetCellData(4,2))
	   If Strcomp(afschrijvingen_alertvalue,Trim(Data("afschrijvingenalertvalue")))=0 Then
		   Reporter.ReportEvent micPass,afschrijvingen_alertvalue,Trim(Data("afschrijvingenalertvalue"))
		 Else
		   Reporter.ReportEvent micFail,afschrijvingen_alertvalue,Trim(Data("afschrijvingenalertvalue"))
	    End If
	
Case "saldo"	
		
	    saldoalertTypevalue=Trim(Browser("cbn Browser").Page("cbn Page").WebCheckBox("saldoalertType").GetROProperty("checked"))
	    If Strcomp (saldoalertTypevalue,Trim(Data("Checkboxprefilledvalue")))=0 Then
	       Browser("cbn Browser").Page("cbn Page").WebCheckBox("saldoalertType").Click	    
		End If 
		
		If Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Exist Then 
	   		Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Click
		End If 
       
        If Browser("cbn Browser").Page("cbn Page").WebElement("Samenvatting Betaalalerts").Exist Then
	   		Call FNC_captureScreenShotComponent(True,"Samenvatting Betaalalerts [stap 2 van 3]  screen","User should navigate to Samenvatting Betaalalerts [stap 2 van 3] screen successfully") 
		Else
	   		Call FNC_captureScreenShotComponent(False,"Samenvatting Betaalalerts [stap 2 van 3]  screen","User should navigate to Samenvatting Betaalalerts [stap 2 van 3] screen successfully")
	   		Exit Function
		End If 	
       
        Call FNC_ValidateErrorMessage()
       
        If Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Exist Then 
	   		Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Click
		End If 
       
    	Call FNC_Paymentalert_Signin()
       
       	saldo_alertvalue=Trim(Browser("cbn Browser").Page("cbn Page").WebTable("betaalalerts op rekening").GetCellData(3,2))
	    If Strcomp(saldo_alertvalue,"niet ingesteld")=0 Then
			Reporter.ReportEvent micPass,"saldo_alertvalue: ",saldo_alertvalue
		 Else
		   Reporter.ReportEvent micFail,"saldo_alertvalue :",saldo_alertvalue
	    End If 
    
  Case "bijschrijvingen"  
  
       bijschrijvingenalertTypevalue=Trim(Browser("cbn Browser").Page("cbn Page").WebCheckBox("bijschrijvingenalertType").GetROProperty("checked"))
	    If Strcomp (bijschrijvingenalertTypevalue,Trim(Data("Checkboxprefilledvalue")))=0 Then
	       Browser("cbn Browser").Page("cbn Page").WebCheckBox("bijschrijvingenalertType").Click	    
		End If 
		
		If Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Exist Then 
	   		Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Click
		End If 
       
        If Browser("cbn Browser").Page("cbn Page").WebElement("Samenvatting Betaalalerts").Exist Then
	   		Call FNC_captureScreenShotComponent(True,"Samenvatting Betaalalerts [stap 2 van 3]  screen","User should navigate to Samenvatting Betaalalerts [stap 2 van 3] screen successfully") 
		Else
	   		Call FNC_captureScreenShotComponent(False,"Samenvatting Betaalalerts [stap 2 van 3]  screen","User should navigate to Samenvatting Betaalalerts [stap 2 van 3] screen successfully")
	   		Exit Function
		End If 	
        Call FNC_ValidateErrorMessage()
        If Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Exist Then 
	   		Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Click
		End If 
        Call FNC_Paymentalert_Signin()
        bijschrijvingen_alertvalue=Trim(Browser("cbn Browser").Page("cbn Page").WebTable("betaalalerts op rekening").GetCellData(5,2))
	    If Strcomp(bijschrijvingen_alertvalue,"niet ingesteld")=0 Then
			Reporter.ReportEvent micPass,"bijschrijvingen_alertvalue: ",bijschrijvingen_alertvalue
		 Else
		   Reporter.ReportEvent micFail,"bijschrijvingen_alertvalue :",bijschrijvingen_alertvalue
	    End If 
	    
	Case "inkomende"
		
		inkomendealertTypevalue=Trim(Browser("cbn Browser").Page("cbn Page").WebCheckBox("inkomendealertType").GetROProperty("checked"))
	    If Strcomp (inkomendealertTypevalue,Trim(Data("Checkboxprefilledvalue")))=0 Then
	       Browser("cbn Browser").Page("cbn Page").WebCheckBox("inkomendealertType").Click	    
		End If 
		
		If Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Exist Then 
	   		Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Click
		End If 
       
        If Browser("cbn Browser").Page("cbn Page").WebElement("Samenvatting Betaalalerts").Exist Then
	   		Call FNC_captureScreenShotComponent(True,"Samenvatting Betaalalerts [stap 2 van 3]  screen","User should navigate to Samenvatting Betaalalerts [stap 2 van 3] screen successfully") 
		Else
	   		Call FNC_captureScreenShotComponent(False,"Samenvatting Betaalalerts [stap 2 van 3]  screen","User should navigate to Samenvatting Betaalalerts [stap 2 van 3] screen successfully")
	   		Exit Function
		End If 	
        Call FNC_ValidateErrorMessage()
        If Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Exist Then 
	   		Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Click
		End If 
        Call FNC_Paymentalert_Signin()
        inkomende_alertvalue=Trim(Browser("cbn Browser").Page("cbn Page").WebTable("betaalalerts op rekening").GetCellData(6,2))
	    If Strcomp(inkomende_alertvalue,"niet ingesteld")=0 Then
			Reporter.ReportEvent micPass,"inkomende_alertvalue: ",inkomende_alertvalue
		 Else
		   Reporter.ReportEvent micFail,"inkomende_alertvalue :",inkomende_alertvalue
	    End If

Case "inkomendesp"
		
		inkomendespalertTypevalue=Trim(Browser("cbn Browser").Page("cbn Page").WebCheckBox("inkomendespalertType").GetROProperty("checked"))
	    If Strcomp (inkomendespalertTypevalue,Trim(Data("Checkboxprefilledvalue")))=0 Then
	       Browser("cbn Browser").Page("cbn Page").WebCheckBox("inkomendespalertType").Click	    
		End If 
		
		If Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Exist Then 
	   		Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Click
		End If 
       
        If Browser("cbn Browser").Page("cbn Page").WebElement("Samenvatting Betaalalerts").Exist Then
	   		Call FNC_captureScreenShotComponent(True,"Samenvatting Betaalalerts [stap 2 van 3]  screen","User should navigate to Samenvatting Betaalalerts [stap 2 van 3] screen successfully") 
		Else
	   		Call FNC_captureScreenShotComponent(False,"Samenvatting Betaalalerts [stap 2 van 3]  screen","User should navigate to Samenvatting Betaalalerts [stap 2 van 3] screen successfully")
	   		Exit Function
		End If 	
        Call FNC_ValidateErrorMessage()
        If Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Exist Then 
	   		Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Click
		End If 
        Call FNC_Paymentalert_Signin()
        inkomendesp_alertvalue=Trim(Browser("cbn Browser").Page("cbn Page").WebTable("betaalalerts op rekening").GetCellData(7,2))
	    If Strcomp(inkomendesp_alertvalue,"niet ingesteld")=0 Then
			Reporter.ReportEvent micPass,"inkomendesp_alertvalue: ",inkomendesp_alertvalue
		 Else
		   Reporter.ReportEvent micFail,"inkomendesp_alertvalue :",inkomendesp_alertvalue
	    End If


  End Select 
 End Function
 
 'Function to convert currency into integer

Function FNC_Convertcurrency(str)
	Dim arr,temp,pos
	strlength=Len(str)
	ReDim arr(strlength-1)
	temp=""
	pos=4
	
	For i=0 To UBound(arr)
		arr(i)=mid(str,pos,1)
		If arr(i)<>"." Then
			temp=temp&arr(i)
			End If
		pos=pos+1
	Next
	
	FNC_Convertcurrency=Trim(temp)
	
End Function

'Function to update and verify email id for for any payment alert type 
Function FNC_Paymentalert_editemailid()  
	If Browser("cbn Browser").Page("cbn Page").Image("paymentalert_editemailid1").Exist Then
		   Browser("cbn Browser").Page("cbn Page").Image("paymentalert_editemailid1").Click
	End If  

	If Browser("cbn Browser").Page("cbn Page").WebElement("algemene instellingen").Exist  Then
		 Reporter.ReportEvent micPass ,"User should be navigated to Algemene instellingen screen  displayed successfully", "User navigated to Algemene instellingen screen successfully"
	 Else
		 Reporter.ReportEvent micFail,"User should be navigated to Algemene instellingen screen  displayed successfully", "User not navigated to Algemene instellingen screen successfully"
		 Exit Function	
	End If 	
	
	Browser("cbn Browser").Page("cbn Page").WebEdit("emaileditbox").Set Trim(Data("EmailId"))
    Browser("cbn Browser").Page("cbn Page").Image("ok_betaalert").Click
	
	Call FNC_ValidateErrorMessage()
	
	If Browser("cbn Browser").Page("cbn Page").Image("Terug").Exist Then
	   Browser("cbn Browser").Page("cbn Page").Image("Terug").Click
	End If
	
	If Browser("cbn Browser").Page("cbn Page").WebElement("Betaalalerts instellingen").Exist Then
       Call FNC_captureScreenShotComponent(True,"Samenvatting Betaalalerts [stap 1 van 3]  screen","User navigated to Samenvatting Betaalalerts [stap 1 van 3] screen successfully")
    Else
		Call FNC_captureScreenShotComponent(False,"Samenvatting Betaalalerts [stap 1 van 3]  screen","User navigated to Samenvatting Betaalalerts [stap 1 van 3] screen successfully")
	    Exit Function
    End If 
   
    If Browser("cbn Browser").Page("cbn Page").Image("paymentalert_editemailid1").Exist Then
	   Browser("cbn Browser").Page("cbn Page").Image("paymentalert_editemailid1").Click
	End If  
	
	If Browser("cbn Browser").Page("cbn Page").WebElement("algemene instellingen").Exist  Then
	   Call FNC_captureScreenShotComponent(True,"Algemene instellingen screen","User navigated to Algemene instellingen screen successfully")
	Else
	   
	   Call FNC_captureScreenShotComponent(False,"Algemene instellingen screen","User is not navigated to Algemene instellingen screen successfully")
	   Exit Function	
	End If 
	
	Browser("cbn Browser").Page("cbn Page").WebEdit("emaileditbox").Set Trim(Data("Editemailid1"))
	Browser("cbn Browser").Page("cbn Page").WebEdit("emaileditbox2").Set Trim(Data("Editemailid2"))
    Browser("cbn Browser").Page("cbn Page").Image("ok_betaalert").Click

	If Browser("cbn Browser").Page("cbn Page").WebElement("Betaalalerts instellingen").Exist Then
       Call FNC_captureScreenShotComponent(True,"Samenvatting Betaalalerts [stap 1 van 3]  screen","User navigated to Samenvatting Betaalalerts [stap 1 van 3] screen successfully")
    Else
	   Call FNC_captureScreenShotComponent(False,"Samenvatting Betaalalerts [stap 1 van 3]  screen","User is not navigated to Samenvatting Betaalalerts [stap 1 van 3] screen successfully")
	   Exit Function
    End If 
	
   emailid1_value=Browser("cbn Browser").Page("cbn Page").WebTable("algemene instellingen").GetCellData(2,2)
   verifyemailid1_value=Trim(Data("Editemailid1"))&" (privé)"	
   If Strcomp(Trim(verifyemailid1_value),Trim(emailid1_value))=0 Then 
	  Call FNC_captureScreenShotComponent(True,"Validating Email id1","Email id1 :" & verifyemailid1_value)
	Else
	  Call FNC_captureScreenShotComponent(False,"Validating Email id1","Email id1 :" & verifyemailid1_value)
	End If

   emailid2_value=Browser("cbn Browser").Page("cbn Page").WebTable("algemene instellingen").GetCellData(3,2)
   verifyemailid2_value=Trim(Data("Editemailid2")) &" (privé)"    
   If Strcomp(Trim(verifyemailid2_value),Trim(emailid2_value))=0 Then 
	   Call FNC_captureScreenShotComponent(True,"Validating Email id2","Email id2 :" & verifyemailid2_value)
	Else
	   Call FNC_captureScreenShotComponent(False,"Validating Email id2","Email id2 :" & verifyemailid2_value)
	End If
	
   If Browser("cbn Browser").Page("cbn Page").Image("paymentalert_editemailid2").Exist Then
	  Browser("cbn Browser").Page("cbn Page").Image("paymentalert_editemailid2").Click
   End If 	
   
   If Browser("cbn Browser").Page("cbn Page").WebElement("algemene instellingen").Exist  Then
	   Reporter.ReportEvent micPass ,"User should be navigated to Algemene instellingen screen  displayed successfully", "User navigated to Algemene instellingen screen successfully"
	 Else
	   Reporter.ReportEvent micFail,"User should be navigated to Algemene instellingen screen  displayed successfully", "User not navigated to Algemene instellingen screen successfully"
	   Exit Function	
   End If 
	
   Browser("cbn Browser").Page("cbn Page").WebEdit("emaileditbox2").Set Trim(Data("Updateemailid2"))
   Browser("cbn Browser").Page("cbn Page").Image("ok_betaalert").Click	
   
   If Browser("cbn Browser").Page("cbn Page").WebElement("Betaalalerts instellingen").Exist Then
       Reporter.ReportEvent micPass ,"User should navigate to Betaalalerts instellingen [stap 1 van 3] screen successfully", "User navigated to Betaalalerts instellingen [stap 1 van 3] screen successfully"
	Else
	   Reporter.ReportEvent micFail,"User should navigate to Betaalalerts instellingen [stap 1 van 3] screen successfully", "User is not navigated to Betaalalerts instellingen [stap 1 van 3] screen successfully"
	   Exit Function
   End If
	
   emailid1_value=Browser("cbn Browser").Page("cbn Page").WebTable("algemene instellingen").GetCellData(2,2)
   verifyemailid1_value=Trim(Data("Editemailid1"))&" (privé)"	
   If Strcomp(Trim(verifyemailid1_value),Trim(emailid1_value))=0 Then 
	   Call FNC_captureScreenShotComponent(True,"Validating Email id1","Email id1 :" & verifyemailid1_value)
	Else
	   Call FNC_captureScreenShotComponent(False,"Validating Email id1","Email id1 :" & verifyemailid1_value)
	End If

   emailid2_value=Browser("cbn Browser").Page("cbn Page").WebTable("algemene instellingen").GetCellData(3,2)
   verifyemailid2_value="ERROR: The specified cell does not exist."    
   If Strcomp(Trim(verifyemailid2_value),Trim(emailid2_value))=0 Then 
	  Call FNC_captureScreenShotComponent(True,"Validating Email id2","Email id2 :" & verifyemailid2_value)
	Else
	  Call FNC_captureScreenShotComponent(False,"Validating Email id2","Email id2 :" & verifyemailid2_value)
	End If
 End Function

'Function to update and verify mobile number for any payment alert type 
Function FNC_Paymentalert_editmobileno()
    If Browser("cbn Browser").Page("cbn Page").Image("paymentalert_editmobile").Exist Then
	   Browser("cbn Browser").Page("cbn Page").Image("paymentalert_editmobile").Click
	End If  

	If Browser("cbn Browser").Page("cbn Page").WebElement("algemene instellingen").Exist  Then
		Call FNC_captureScreenShotComponent(True,"Algemene instellingen screen","User should be navigated to Algemene instellingen screen  displayed successfully") 
	 Else
	   Call FNC_captureScreenShotComponent(False,"Algemene instellingen screen","User should be navigated to Algemene instellingen screen  displayed successfully") 
	   Exit Function	
	End If 	
	
	Browser("cbn Browser").Page("cbn Page").WebEdit("mobileeditbox").Set Trim(Data("MobileNo"))
    Browser("cbn Browser").Page("cbn Page").Image("ok_betaalert").Click
    
    Call FNC_ValidateErrorMessage()
    
	If Browser("cbn Browser").Page("cbn Page").Image("Terug").Exist Then
	   Browser("cbn Browser").Page("cbn Page").Image("Terug").Click
	End If
	
	If Browser("cbn Browser").Page("cbn Page").WebElement("Betaalalerts instellingen").Exist Then
		Call FNC_captureScreenShotComponent(True,"Betaalalerts instellingen [stap 1 van 3] screen","User should navigate to Betaalalerts instellingen [stap 1 van 3] screen successfully") 
     Else
	   Call FNC_captureScreenShotComponent(False,"Betaalalerts instellingen [stap 1 van 3] screen","User should navigate to Betaalalerts instellingen [stap 1 van 3] screen successfully")
	   Exit Function
    End If
   
    If Browser("cbn Browser").Page("cbn Page").Image("paymentalert_editmobile").Exist Then
	   Browser("cbn Browser").Page("cbn Page").Image("paymentalert_editmobile").Click
	End If  
	
	If Browser("cbn Browser").Page("cbn Page").WebElement("algemene instellingen").Exist  Then
	   Reporter.ReportEvent micPass ,"User should be navigated to Algemene instellingen screen  displayed successfully", "User navigated to Algemene instellingen screen successfully"
	 Else
	   Reporter.ReportEvent micFail,"User should be navigated to Algemene instellingen screen  displayed successfully", "User not navigated to Algemene instellingen screen successfully"
	   Exit Function	
	End If 
	
	Browser("cbn Browser").Page("cbn Page").WebEdit("mobileeditbox").Set Trim(Data("Editmobileno1"))
	Browser("cbn Browser").Page("cbn Page").WebEdit("mobileeditbox2").Set Trim(Data("Editmobileno2"))
    Browser("cbn Browser").Page("cbn Page").Image("ok_betaalert").Click
    
    If Browser("cbn Browser").Page("cbn Page").WebElement("Betaalalerts instellingen").Exist Then
       Reporter.ReportEvent micPass ,"User should navigate to Betaalalerts instellingen [stap 1 van 3] screen successfully", "User navigated to Betaalalerts instellingen [stap 1 van 3] screen successfully"
	 Else
	   Reporter.ReportEvent micFail,"User should navigate to Betaalalerts instellingen [stap 1 van 3] screen successfully", "User is not navigated to Betaalalerts instellingen [stap 1 van 3] screen successfully"
	   Exit Function
    End If 
    
    mobileno1_value=Browser("cbn Browser").Page("cbn Page").WebTable("algemene instellingen").GetCellData(1,2)
    verifymobileno1_value="+31 6"&Trim(Data("Editmobileno1"))&" (privé)"	
    If Strcomp(Trim(verifymobileno1_value),Trim(mobileno1_value))=0 Then 
	   Call FNC_captureScreenShotComponent(True,"Validating Mobile no 1","Mobile no 1 is:" & mobileno1_value)
	Else
	   Call FNC_captureScreenShotComponent(False,"Validating Mobile no 1","Mobile no 1 is:" & mobileno1_value)
	End If

    mobileno2_value=Browser("cbn Browser").Page("cbn Page").WebTable("algemene instellingen").GetCellData(2,2)
    verifymobileno2_value="+31 6"&Trim(Data("Editmobileno2"))&" (privé)"    
    If Strcomp(Trim(verifymobileno2_value),Trim(mobileno2_value))=0 Then 
	   Call FNC_captureScreenShotComponent(True,"Validating Mobile no 2","Mobile no 2 is:" & mobileno2_value)
	 Else
	   Call FNC_captureScreenShotComponent(False,"Validating Mobile no 2","Mobile no 2 is:" & mobileno2_value)
	End If
	
    If Browser("cbn Browser").Page("cbn Page").Image("paymentalert_editmobile2").Exist Then
	   Browser("cbn Browser").Page("cbn Page").Image("paymentalert_editmobile2").Click
    End If 	
   
    If Browser("cbn Browser").Page("cbn Page").WebElement("algemene instellingen").Exist  Then
	   Call FNC_captureScreenShotComponent(True,"Algemene instellingen screen","User should be navigated to Algemene instellingen screen  displayed successfully") 
	Else
	   Call FNC_captureScreenShotComponent(False,"Algemene instellingen screen","User should be navigated to Algemene instellingen screen  displayed successfully") 
	   Exit Function	
    End If 
	
    Browser("cbn Browser").Page("cbn Page").WebEdit("mobileeditbox2").Set Trim(Data("Updatemobileno2"))
    Browser("cbn Browser").Page("cbn Page").Image("ok_betaalert").Click	
   
    If Browser("cbn Browser").Page("cbn Page").WebElement("Betaalalerts instellingen").Exist Then
        Call FNC_captureScreenShotComponent(True,"Betaalalerts instellingen [stap 1 van 3] screen","User should navigate to Betaalalerts instellingen [stap 1 van 3] screen successfully") 
     Else
	    Call FNC_captureScreenShotComponent(False,"Betaalalerts instellingen [stap 1 van 3] screen","User should navigate to Betaalalerts instellingen [stap 1 van 3] screen successfully") 
	    Exit Function
    End If
	
    mobileno1_value=Browser("cbn Browser").Page("cbn Page").WebTable("algemene instellingen").GetCellData(1,2)
    verifymobileno1_value="+31 6"&Trim(Data("Editmobileno1"))&" (privé)"
    If Strcomp(Trim(verifymobileno1_value),Trim(mobileno1_value))=0 Then 
	    Call FNC_captureScreenShotComponent(True,"Validating Mobile no 1","Mobile no 1 is:" & mobileno1_value)
	 Else
	    Call FNC_captureScreenShotComponent(False,"Validating Mobile no 1","Mobile no 1 is:" & mobileno1_value)
	End If
    
    mobileno2_value=Browser("cbn Browser").Page("cbn Page").WebTable("algemene instellingen").GetCellData(2,2)
    verifymobileno2_value=Trim(Data("Editemailid1"))&" (privé)"
    If Strcomp(Trim(verifymobileno2_value),Trim(mobileno2_value))=0 Then 
	    Call FNC_captureScreenShotComponent(True,"Validating Mobile no 2","Mobile no2 value should not be present")
	Else
	    Call FNC_captureScreenShotComponent(False,"Validating Mobile no 2","Mobile no2 value should not be present")
	End If 
End Function
	
	
'Function to check and update prefilled values for payment alert type inkomende.
 Function FNC_Paymentalertinkomendeupdate()
	Browser("cbn Browser").Page("cbn Page").Image("Terug").Click
	wait 2
    If Browser("cbn Browser").Page("cbn Page").WebElement("Betaalalerts").Exist Then
	  Call FNC_captureScreenShotComponent(True,"Betaalerts menu  should be displayed successfully","Betaalerts menu is displayed correctly") 
	Else
	  Call FNC_captureScreenShotComponent(False,"Betaalerts menu  should be displayed successfully","Betaalerts menu is not displayed correctly")
	  Exit Function
    End If  

	If Browser("cbn Browser").Page("cbn Page").Image("wijzigen").Exist Then
	   Browser("cbn Browser").Page("cbn Page").Image("wijzigen").Click
	End If 
 
	If Browser("cbn Browser").Page("cbn Page").WebElement("Betaalalerts instellingen").Exist Then
	  Call FNC_captureScreenShotComponent(True,"Betaalalerts instellingen [stap 1 van 3] screen","User should navigate to Betaalalerts instellingen [stap 1 van 3] screen successfully")
	Else
	  Call FNC_captureScreenShotComponent(False,"Betaalalerts instellingen [stap 1 van 3] screen","User is not navigated to Betaalalerts instellingen [stap 1 van 3] screen successfully")
	  Exit Function
	End If 
	
    If Instr(1,Trim(Environment("inkomendetextfiledvalues")),Trim(Data("inkomendefield1")))>0 Then 
	   Call FNC_captureScreenShotComponent(True,"Validating prefilled inkomendetextfiled1","Prefilled inkomendetextfiled1 validated successfully")
	Else
	  Call FNC_captureScreenShotComponent(False,"Validating prefilled inkomendetextfiled1","Prefilled inkomendetextfiled1 is not validated successfully")
	End If
	
	If Instr(1,Trim(Environment("inkomendetextfiledvalues")),Trim(Data("inkomendefield2")))>0 Then 
	   Call FNC_captureScreenShotComponent(True,"Validating prefilled inkomendetextfiled2","Prefilled inkomendetextfiled2 validated successfully")
	Else
	   Call FNC_captureScreenShotComponent(False,"Validating prefilled inkomendetextfiled2","Prefilled inkomendetextfiled2 is not validated successfully")
	End If
	
	If Instr(1,Trim(Environment("inkomendetextfiledvalues")),Trim(Data("inkomendefield3")))>0 Then 
	   Call FNC_captureScreenShotComponent(True,"Validating prefilled inkomendetextfiled3","Prefilled inkomendetextfiled3 validated successfully")
	Else
	   Call FNC_captureScreenShotComponent(False,"Validating prefilled inkomendetextfiled3","Prefilled inkomendetextfiled3 is not validated successfully")
	End If
	
	If Instr(1,Trim(Environment("inkomendetextfiledvalues")),Trim(Data("inkomendefield4")))>0 Then 
	   Call FNC_captureScreenShotComponent(True,"Validating prefilled inkomendetextfiled4","Prefilled inkomendetextfiled4 validated successfully")
	Else
	   Call FNC_captureScreenShotComponent(False,"Validating prefilled inkomendetextfiled4","Prefilled inkomendetextfiled4 not validated successfully")
	End If
		
	If Instr(1,Trim(Environment("inkomendetextfiledvalues")),Trim(Data("inkomendefield5")))>0 Then 
	   Call FNC_captureScreenShotComponent(True,"Validating prefilled inkomendetextfiled5","Prefilled inkomendetextfiled5 validated successfully")
	Else
	   Call FNC_captureScreenShotComponent(False,"Validating prefilled inkomendetextfiled5","Prefilled inkomendetextfiled5 not validated successfully")
	End If
	wait 1
	
	inkomendedropdownvalue="+31 6"& Trim(Data("MobileNo"))
	Browser("cbn Browser").Page("cbn Page").WebEdit("inkomendefield1").Set Trim(Data("updatedinkomendefield1"))
	Browser("cbn Browser").Page("cbn Page").WebEdit("inkomendefield2").Set Trim(Data("updatedinkomendefield2"))
	Browser("cbn Browser").Page("cbn Page").WebEdit("inkomendefield3").Set Trim(Data("updatedinkomendefield3"))
	Browser("cbn Browser").Page("cbn Page").WebEdit("inkomendefield4").Set Trim(Data("updatedinkomendefield4"))
	Browser("cbn Browser").Page("cbn Page").WebEdit("inkomendefield5").Set Trim(Data("updatedinkomendefield5"))
	Browser("cbn Browser").Page("cbn Page").WebList("inkomendedropdown").Select(inkomendedropdownvalue)
	Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Click

    mobilenovalidatefield="+31 6"&Trim(Data("MobileNo"))&" (privé)"
    EmailIdvalidatefield = Data("EmailId") & " (privé)"

	If Browser("cbn Browser").Page("cbn Page").WebElement("Samenvatting Betaalalerts").Exist Then 
	   Call FNC_captureScreenShotComponent(True,"Samenvatting Betaalalerts [stap 2 van 3]  screen","User should navigate to Samenvatting Betaalalerts [stap 2 van 3] screen successfully")
	Else
	   Call FNC_captureScreenShotComponent(False,"Samenvatting Betaalalerts [stap 2 van 3]  screen","User is not navigated to Samenvatting Betaalalerts [stap 2 van 3] screen successfully")
	   Exit Function
	End If 
    
    inkomendetextfiledvalues=Browser("cbn Browser").Page("cbn Page").WebElement("inkomendetextfiledvalues").GetROProperty("innertext")
    
    Evalinkomendetextfiled1=mid(inkomendetextfiledvalues,1,10)
    If Strcomp(Evalinkomendetextfiled1,Trim(Data("updatedinkomendefield1")))=0 Then 
	   Call FNC_captureScreenShotComponent(True,"Validating inkomendetextfiled1","inkomendetextfiled1 is :" & Evalinkomendetextfiled1)
	Else
	   Call FNC_captureScreenShotComponent(False,"Validating inkomendetextfiled1","inkomendetextfiled1 is :" & Evalinkomendetextfiled1)
	End If
	
	Evalinkomendetextfiled2=mid(inkomendetextfiledvalues,11,10)
	If Strcomp(Evalinkomendetextfiled2,Trim(Data("updatedinkomendefield2")))=0 Then 
	   Call FNC_captureScreenShotComponent(True,"Validating inkomendetextfiled2","inkomendetextfiled2 is :" & Evalinkomendetextfiled2)
	Else
	   Call FNC_captureScreenShotComponent(False,"Validating inkomendetextfiled2","inkomendetextfiled1 is :" & Evalinkomendetextfiled2)
	End If
	
	Evalinkomendetextfiled3=mid(inkomendetextfiledvalues,21,10)
	 If Strcomp(Evalinkomendetextfiled3,Trim(Data("updatedinkomendefield3")))=0 Then 
	   Call FNC_captureScreenShotComponent(True,"Validating inkomendetextfiled3","inkomendetextfiled1 is :" & Evalinkomendetextfiled3)
	 Else
	   Call FNC_captureScreenShotComponent(False,"Validating inkomendetextfiled3","inkomendetextfiled1 is :" & Evalinkomendetextfiled3)
	 End If
	
	Evalinkomendetextfiled4=mid(inkomendetextfiledvalues,31,10)
    If Strcomp(Evalinkomendetextfiled4,Trim(Data("updatedinkomendefield4")))=0 Then 
	   Call FNC_captureScreenShotComponent(True,"Validating inkomendetextfiled4","inkomendetextfiled1 is :" & Evalinkomendetextfiled4)
	 Else
	   Call FNC_captureScreenShotComponent(False,"Validating inkomendetextfiled4","inkomendetextfiled1 is :" & Evalinkomendetextfiled4)
	End If
	
	Evalinkomendetextfiled5=mid(inkomendetextfiledvalues,41,10)
	If Strcomp(Evalinkomendetextfiled5,Trim(Data("updatedinkomendefield5")))=0 Then 
	   Call FNC_captureScreenShotComponent(True,"Validating inkomendetextfiled5","inkomendetextfiled1 is :" & Evalinkomendetextfiled5)
	 Else
	   Call FNC_captureScreenShotComponent(False,"Validating inkomendetextfiled5","inkomendetextfiled1 is :" & Evalinkomendetextfiled5)
	 End If

    If Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Exist Then 
	   Browser("cbn Browser").Page("cbn Page").Image("ok & verder").Click
    End If

End Function 
	
	
  'Function to verify the updation done for payment alert type : Inkomende
Function FNC_Paymentalert_inkomendeupdatechecks()
	Call FNC_Paymentalert_Signin()
    
    If Browser("cbn Browser").Page("cbn Page").WebElement("Paymentalert_Email").Exist Then
	  Call FNC_captureScreenShotComponent(True,"Inkomende spoedoverboeking statictext email validation","Inkomende spoedoverboeking statictext email should be displayed successfully")    
    Else
   	  Call FNC_captureScreenShotComponent(False,"Inkomende spoedoverboeking statictext email validation","Inkomende spoedoverboeking statictext email should be displayed successfully")
	End If
	   
   If Browser("cbn Browser").Page("cbn Page").Image("Paymentalert_magnify").Exist Then
	   Call FNC_captureScreenShotComponent(True,"Magnify button verified","Magnify button should be displayed successfully")
	   Browser("cbn Browser").Page("cbn Page").Image("Paymentalert_magnify").Click 
	Else
	   Call FNC_captureScreenShotComponent(False,"Magnify button not verified","Magnify button should be displayed successfully")
	End If  	
		
   If Browser("cbn Browser").Page("cbn Page").WebElement("Betaalalert gegevens").Exist Then
	   Call FNC_captureScreenShotComponent(True,"Betaalalert gegeven screen","Betaalalert gegeven screen should be displayed successfully")
	Else
	   Call FNC_captureScreenShotComponent(False,"Betaalalert gegeven screen","Betaalalert gegeven screen is not displayed successfully")
	End If 	
   
   inkomendetextfiledvalues=Browser("cbn Browser").Page("cbn Page").WebElement("inkomendetextfiledvalues").GetROProperty("innertext")
	
   Betaalalertgegsalertype=Lcase(Trim(Browser("cbn Browser").Page("cbn Page").WebTable("betaalalertgegevens").GetCellData(1,2))) 
   If Strcomp(Betaalalertgegsalertype,Lcase(Trim(Data("inkomendealertstring"))))=0 Then
	   Call FNC_captureScreenShotComponent(True,"Validating alert type","alert type validated successfully")
	Else
	   Call FNC_captureScreenShotComponent(False,"Validating alert type","alert type not validated successfully")
	End If 
	
   If Instr(1,inkomendetextfiledvalues,Trim(Data("inkomendefield1")))>0 Then 
	   Call FNC_captureScreenShotComponent(True,"Validating inkomendetextfiled1","inkomendetextfiled1 validated successfully")
	Else
	   Call FNC_captureScreenShotComponent(False,"Validating inkomendetextfiled1","inkomendetextfiled1 not validated successfully")
	End If
	
   If Instr(1,inkomendetextfiledvalues,Trim(Data("inkomendefield2")))>0 Then 
	   Call FNC_captureScreenShotComponent(True,"Validating inkomendetextfiled2","inkomendetextfiled2 validated successfully")
	Else
	   Call FNC_captureScreenShotComponent(False,"Validating inkomendetextfiled2","inkomendetextfiled2 not validated successfully")
	End If
	
   If Instr(1,inkomendetextfiledvalues,Trim(Data("inkomendefield3")))>0 Then 
	   Call FNC_captureScreenShotComponent(True,"Validating inkomendetextfiled3","inkomendetextfiled3 validated successfully")
	Else
	   Call FNC_captureScreenShotComponent(False,"Validating inkomendetextfiled3","inkomendetextfiled3 not validated successfully")
	End If
	
   If Instr(1,inkomendetextfiledvalues,Trim(Data("inkomendefield4")))>0 Then 
	   Call FNC_captureScreenShotComponent(True,"Validating inkomendetextfiled4","inkomendetextfiled4 validated successfully")
	Else
	   Call FNC_captureScreenShotComponent(False,"Validating inkomendetextfiled4","inkomendetextfiled4 not validated successfully")
	End If
   
   If Instr(1,inkomendetextfiledvalues,Trim(Data("inkomendefield5")))>0 Then 
	   Call FNC_captureScreenShotComponent(True,"Validating inkomendetextfiled5","inkomendetextfiled5 validated successfully")
	Else
	   Call FNC_captureScreenShotComponent(False,"Validating inkomendetextfiled5","inkomendetextfiled5 not validated successfully")
	End If
   	    
 End Function
 
'''''''iDEAL Test Tool''''
'Function to validate invalid certificates of issuer 
Function FNC_ValidateInvalidCertificate()
	
	Browser("iTT").Page("iTT").WebElement("Test_Automation").Click
	Browser("iTT").Page("iTT").WebElement("Acquirer2Issuer Certificate").Click
	Browser("iTT").Page("iTT").Link("Browse for a file to insert").Click
	Browser("iTT").Page("iTT").WebFile("browsebutton").Set Ucase(Data("CertficatePath"))
	Set objShell = CreateObject("WScript.Shell")
	objShell.SendKeys "{ENTER}"
	wait 2
	Browser("iTT").Page("iTT").WebButton("Read").Click
	wait 3
	If Browser("iTT").Page("iTT").WebElement("Unable to read a valid").Exist Then
		actualmsg=	Browser("iTT").Page("iTT").WebElement("Unable to read a valid").GetROProperty("innertext")
		If Ucase(actualmsg) = Ucase(Data("ErrorDetail")) Then
		Browser("iTT").Page("iTT").WebElement("Unable to read a valid").highlight
			Call FNC_captureScreenShotComponent(True,"Invalid Certificate details are available","Invalid Certificate details are available")
			Reporter.ReportEvent micPass,"Invalid Certificate details are available","Invalid Certificate details are available"
			
		Else
			Call FNC_captureScreenShotComponent(False,"Invalid Certificate details are not available","Invalid Certificate details are not available")
			Reporter.ReportEvent micFail, "Invalid Certificate details are not available","Invalid Certificate details are not available"
			Exit function
		End If
	End If	
End Function

Function FNC_IdealSigInForVerifyingTransactions()
	SetCurrentRowForComponent TestCase_ID, arrTestData_Reference(1)
    Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").RefreshObject
    If  Data("TransactionType")="Open" Then
    	Call FNC_captureScreenShotComponent(True,"IdealSighin Page should be available","IdealSighin Page is available")
	    Reporter.ReportEvent micPass, "iDEALSignIn-->iDEAL - Bevestiging page should be available", "iDEALSignIn has done succesfully and is available"
	    Exit Function
    End If
    wait 2
   
    If Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebRadioGroup("edentifierType").Exist Then
       Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebRadioGroup("edentifierType").Select Data("edentifierType")
       Call FNC_captureScreenShotComponent(True,"edentifierType should available","edentifierType is present")
      Reporter.ReportEvent micPass, "edentifierType-->edentifierType should available", "edentifierType is present"
    Else
      Call FNC_captureScreenShotComponent(False,"edentifierType should available","edentifierType is not present")
      Reporter.ReportEvent micFail, "edentifierType-->edentifierType should available", "edentifierType is not present"
       Exit Function
    End If
    Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebEdit("accountNumber").Set Data("AccountNumber")
    Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebEdit("cardNumber").Set Data("CardNumber")
    Call FNC_captureScreenShotComponent(True,"AccountNumber and CardNumber should be entered for SignIn","AccountNumber and CardNumber entered successfully for SignIn")
    Reporter.ReportEvent micPass, "AccountNumber and CardNumber should be entered for SignIn", "AccountNumber and CardNumber entered successfully for SignIn"
  	Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").Image("Ok & Verder").Click
  
    ED1challenge = Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebElement("challenge").GetROProperty("innertext")
    SystemUtil.Run "iexplore.exe",Environment("ED1_URL"),"","","3"
    Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").Sync
    Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("AccountNumber").Set Data("AccountNumber")
    Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("SequenceNumber").Set Data("CardNumber")
    Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("Challenge").Set ED1challenge
    Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebButton("GenerateResponse").Click
    ED1_Response = Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebElement("ED1_Response").GetROProperty("innertext")
    Call FNC_captureScreenShotComponent(True,"Response Is generated","Response Is generated")
    Reporter.ReportEvent micPass, "Response generated==>"&ED1_Response, "Response generated==>"&ED1_Response
    
    ED1_Response = Mid(ED1_Response,4,6)
    wait 1
    Browser("E.dentifier-1 simulator").Close
    Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebEdit("response").WaitProperty "visible", True, 10000
    Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebEdit("response").Set ED1_Response
    Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").Image("verzenden").Click
    
    If  Data("TransactionType")="Insuffiecient" Then
      	If Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebElement("iDEAL - Rekening selecteren").Exist Then
      		 AvailableDebitAccounts=Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebList("selectedDebitAccount").GetROProperty("items count")
     		For count = 1 To AvailableDebitAccounts Step 1
      		  debitAccount = Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebList("selectedDebitAccount").GetItem(count)
  			  Stringlength=len(debitAccount)
  			For ic =1  To Stringlength Step 1
  			  If mid(debitAccount,ic,4)="0,00" Then
  			  Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebList("selectedDebitAccount").Select debitAccount	
  			Exit For
  		End If
  		Next
     Next
    End if
   Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").Image("verzenden_Pay").Click
   If Browser("cbn iDEAL - foutpagina").Page("cbn iDEAL - foutpagina").WebElement("insufficientfunds").Exist and Browser("cbn iDEAL - foutpagina").Page("cbn iDEAL - foutpagina").WebElement("iDEALlogoSmall").Exist Then
   	ActualErrorDescription=Browser("cbn iDEAL - foutpagina").Page("cbn iDEAL - foutpagina").WebElement("insufficientfunds").GetROProperty("innertext")
	ActualErrorMessage= Browser("cbn iDEAL - foutpagina").Page("cbn iDEAL - foutpagina").WebElement("iDEALlogoSmall").GetROProperty("innertext")
   If not (strcomp(ActualErrorDescription,"Opdracht (nog) niet uitgevoerd i.v.m. onvoldoende saldo op de rekening.") and strcomp(ActualErrorMessage,"Er is een fout opgetreden"))   Then
    Call FNC_captureScreenShotComponent(True,"InSuffiecient Funds Error Message Details should be available","InSuffiecient Funds Error Message Details are available")
    Reporter.ReportEvent micPass, "InSuffiecient Funds Error Message Details should be available", "InSuffiecient Funds Error Message Details are available"
	Browser("cbn iDEAL - foutpagina").Close
	Else
	Call FNC_captureScreenShotComponent(False,"InSuffiecient Funds Error Message Details should be available","InSuffiecient Funds Error Message Details are not available")
	Reporter.ReportEvent micFail, "InSuffiecient Funds Error Message Details should be available", "InSuffiecient Funds Error Message Details are not available"
   		Browser("cbn iDEAL - foutpagina").Close
   	End If
   End If
ElseIf Data("TransactionType")="Success" Then
   If Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebElement("iDEAL - Rekening selecteren").Exist Then
       AvailableDebitAccounts=Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebList("selectedDebitAccount").GetROProperty("items count")
       debitAccount = Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebList("selectedDebitAccount").GetItem(AvailableDebitAccounts)
       Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebList("selectedDebitAccount").Select debitAccount
       Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").Image("verzenden_Pay").Click
       If Browser("iDEAL - Bevestiging").Page("iDEAL - Bevestiging").Image("bestelling_afronden").Exist Then
          Environment("TransactionNumber") = Browser("iDEAL - Bevestiging").Page("iDEAL - Bevestiging").WebTable("leverancier").GetCellData(6,2)
          Call FNC_captureScreenShotComponent(True,"Payment Successful Message Details should be available","Payment Successful Message are available")
          Reporter.ReportEvent micPass, "Payment Successful Message Details should be available", "Payment Successful Message are available"
		 Browser("iDEAL - Bevestiging").Page("iDEAL - Bevestiging").Image("bestelling_afronden").Click
		Exit Function
		Else
		Call FNC_captureScreenShotComponent(False,"Payment Successful Message Details should be available","Payment Successful Message are not available")
		Call FNC_captureScreenShotComponent(False,"Payment Successful Message Details should be available","Payment Successful Message are not available")
		Reporter.ReportEvent micFail, "Payment Successful Message Details should be available", "Payment Successful Message are not available"
       Exit Function
       End if
    End if
    
    ElseIf Data("TransactionType")="Cancel" Then
    If Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebElement("iDEAL - Rekening selecteren").Exist Then
       Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").Image("annuleren").Click
       Call FNC_captureScreenShotComponent(True,"iDEAL - Rekening selecteren page should be available","iDEAL - Rekening selecteren page is available")
       Reporter.ReportEvent micPass, "iDEAL - Rekening selecteren page should be available", "iDEAL - Rekening selecteren page is available"
       Exit function
       Else
        Call FNC_captureScreenShotComponent(False,"iDEAL - Rekening selecteren page should be available","iDEAL - Rekening selecteren page is not available")
       Reporter.ReportEvent micFail, "iDEALSignIn", "iDEAL - Rekening selecteren page should be available", "iDEAL - Rekening selecteren page is not available"
	Exit function       
    End If   
    Else
   Reporter.ReportEvent micFail, "TransactionType-->TransactionType should be available in testData", "TransactionType is not availablein testdata"
End if 
End Function

Function FNC_ValidatePaymentStatusThroughStatusEnquiryURL()
	
	 If Data("ValidateError")="Y" Then
		oldTOPAZPAYMENT_URL=Environment("TOPAZPAYMENT_URL")
		Environment("newTOPAZPAYMENT_URL")=oldTOPAZPAYMENT_URL&""&Environment("NewTopazTransId")
		SystemUtil.CloseProcessByName("iexplore.exe")
		SystemUtil.Run "iexplore.exe",Environment("newTOPAZPAYMENT_URL"),"","","3"
	wait 3
		If Browser("Test merchant").Page("Test merchant").WebElement("Open").Exist Then
			msg=Browser("Test merchant").Page("Test merchant").WebElement("Open").GetROProperty("innertext")
			Environment("paymentstatus")=msg
			Call FNC_captureScreenShotComponent(True,"PAYMENT STATUS should be available","PAYMENT STATUS ==>" & Environment("paymentstatus"))
			Reporter.ReportEvent micPass, "PAYMENT STATUS-->PAYMENT STATUS should be available", "PAYMENT STATUS ==>" & Environment("paymentstatus")
			Exit Function
		ElseIf Browser("Test merchant").Page("Test merchant").WebElement("Cancelled").Exist Then
			msg=Browser("Test merchant").Page("Test merchant").WebElement("Cancelled").GetROProperty("innertext")
			Environment("paymentstatus")=msg
			Call FNC_captureScreenShotComponent(True,"PAYMENT STATUS should be available","PAYMENT STATUS ==>" & Environment("paymentstatus"))
			Reporter.ReportEvent micPass, "PAYMENT STATUS-->PAYMENT STATUS should be available", "PAYMENT STATUS ==>" & Environment("paymentstatus")
			Exit Function
		Else
			Call FNC_captureScreenShotComponent(False,"PAYMENT STATUS should be available","PAYMENT STATUS verification failed")
			Reporter.ReportEvent micFail, "PAYMENT STATUS-->PAYMENT STATUS should be available", "PAYMENT STATUS verification failed"
			Exit Function
		End If
	End if
		oldTOPAZPAYMENT_URL=Environment("TOPAZPAYMENT_URL")
		Environment("newTOPAZPAYMENT_URL")=oldTOPAZPAYMENT_URL&""&Environment("TransactionNumber")
		SystemUtil.CloseProcessByName("firefox.exe")
		wait 2
		SystemUtil.Run "firefox.exe",Environment("newTOPAZPAYMENT_URL"),"","","3"
		wait 2
		msg=Browser("Test merchant").Page("Test merchant").WebElement("Success").GetROProperty("innertext")
		Environment("paymentstatus")=msg
		If Environment("paymentstatus") <>""  Then
			Call FNC_captureScreenShotComponent(True,"PAYMENT STATUS should be available","PAYMENT STATUS ==>"& Environment("paymentstatus"))
			Reporter.ReportEvent micPass, "PAYMENT STATUS-->PAYMENT STATUS should be available", "PAYMENT STATUS ==>" & Environment("paymentstatus")
		Else
			Call FNC_captureScreenShotComponent(False,"PAYMENT STATUS should be available","PAYMENT STATUS verification failed")
			Reporter.ReportEvent micFail, "PAYMENT STATUS-->PAYMENT STATUS should be available", "PAYMENT STATUS verification failed"
		End If
 
End Function

Function FNC_ValidateFieldsAfterSigIn()
    
    If Data("Currency")<>"" Then
        If Environment("Currency") = Data("Currency") Then
          Call FNC_captureScreenShotComponent(True,Data("Currency"),Environment("Currency"))
          Reporter.ReportEvent micPass, "Validate Currency==>" & Data("Currency"), "Validate Currency==>" &Environment("Currency")
        Else
       	  Call FNC_captureScreenShotComponent(False,Data("Currency"),Environment("Currency"))
          Reporter.ReportEvent micFail, "Validate Currency==>" & Data("Currency"), "Validate Currency==>" &Environment("Currency")
          Exit Function
        End If
    End If
End Function

Function FNC_SelectPaymentBankForInvalidScenarios()
    
    Browser("IssuersList").Page("IssuersList").WebList("PaymentBank").Select Trim(Data("PaymentBank"))
    Browser("IssuersList").Page("IssuersList").WebButton("Continue").Click
    If Browser("Failure").Page("Failure").WebElement("TransactionFailed").Exist Then
      ActErrorCode = Browser("Failure").Page("Failure").WebElement("ErrorCode").GetROProperty("innertext")
      Reporter.ReportEvent micPass, "ErrorCode==>" & ActErrorCode,"ErrorCode==>" & ActErrorCode
      ErrorDetail = Browser("Failure").Page("Failure").WebElement("ErrorDetail").GetROProperty("innertext")
      Reporter.ReportEvent micPass, "ErrorDetail==>" & ErrorDetail,"ErrorDetail==>" & ErrorDetail
      If ActErrorCode = Data("ErrorCode") Then
      	Call FNC_captureScreenShotComponent(True, Data("ErrorCode"),ActErrorCode & " " & "==>" & " " & ErrorDetail)
        Reporter.ReportEvent micPass, "SelectPaymentBankForInvalidScenarios==>" & Data("ErrorCode"), ActErrorCode & " " & "==>" & " " & ErrorDetail
      Else
      	Call FNC_captureScreenShotComponent(False, Data("ErrorCode"),ActErrorCode & " " & "==>" & " " & ErrorDetail)
        Reporter.ReportEvent micFail, "SelectPaymentBankForInvalidScenarios==>" & Data("ErrorCode"), ActErrorCode & " " & "==>" & " " & ErrorDetail
      End If
    End If    
    Browser("Failure").Close
    Wait 2
End Function

''''Funtion to login in to SMT

Function FNC_SMTLogin()
    SystemUtil.Run "iexplore.exe",Environment("SMT_URL"),"","","3"
    Wait 2
    Browser("iDEAL").Page("iDEAL").WebEdit("username").Set Environment("SMT_UserName")
    Browser("iDEAL").Page("iDEAL").WebEdit("password").SetSecure Environment("SMT_Password")
    Browser("iDEAL").Page("iDEAL").WebButton("Verzenden").Click
    If Browser("iDEAL").Page("iDEAL").WebElement("System Management Tool").Exist Then
    	Call FNC_captureScreenShotComponent(True,"SMT login should be done successfully","login has done successfully for SMT")
        Reporter.ReportEvent micPass, "SMTLogin-->SMT login should be done successfully ", "login has done successfully for SMT"
    Else
    	Call FNC_captureScreenShotComponent(False,"SMT login has failed","login has failed for SMT")
        Reporter.ReportEvent micFail,"SMTLogin-->MT login has failed", "login has failed for SMT"
    End If
End Function

''' Function to login in to Topez

Function FNC_TopazLogin()
    SystemUtil.Run "firefox.exe",Environment("TOPAZ_URL"),"","","3"
    Environment("NewTopazURL") = Browser("Test merchant").Page("Test merchant").WebElement("NewTopaz_URL").GetROProperty("innertext") 
     Reporter.ReportEvent micPass, "New Topaz URL==>" &Environment("NewTopazURL"), "New Topaz URL==>" &Environment("NewTopazURL")
	Environment("NewTopazTransId")=Split(Split(Environment("NewTopazURL"),"=")(1),"&")(0) 
	systemutil.CloseProcessByName("firefox.exe")
    SystemUtil.Run "firefox.exe",Environment("NewTopazURL"),"","","3"
    If Dialog("Authentication Required").Exist Then
               While Dialog("Authentication Required").Exist     
              If Dialog("Authentication Required").Exist Then
						Set WshShell = CreateObject("WScript.Shell") 
						WshShell.SendKeys Environment("ClassicIB_UserName")
						WshShell.SendKeys "{TAB}"
						WshShell.SendKeys Environment("ClassicIB_Password")
						WshShell.SendKeys "{TAB}"
						WshShell.SendKeys "{ENTER}"
					End If
               Wend
           End If
    Wait 3
    If Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").Exist Then
   	   Call FNC_captureScreenShotComponent(True,"Topaz Login should be done successfully","login has done successfully for Topaz")
       Reporter.ReportEvent micPass, "TopazLogin-->iDEAL - Aankoop betalen page should be displayed","login has done successfully for Topaz"
    Else
       Call FNC_captureScreenShotComponent(False,"iDEAL - Aankoop betalen page should be displayed","login has failed for Topaz")
       Reporter.ReportEvent micFail, "TopazLogin-->iDEAL - Aankoop betalen page should be displayed", "login has failed for Topaz"
    End If
End Function

''''Function to Verify Transaction status from SMT link
Function FNC_VerifyTransactionStatusInSMT()
    
    If Browser("iDEAL").Page("iDEAL").Link("Payments").Exist Then
       Browser("iDEAL").Page("iDEAL").Link("Payments").Click
       Call FNC_captureScreenShotComponent(True,"Payments link is available","Payments link is available")
       Reporter.ReportEvent micPass, "Payments link is available","Payments link is available"
    Else
       Call FNC_captureScreenShotComponent(False,"Payments link is not available","Payments link is not available")
       Reporter.ReportEvent micFail, "Payments link is not available","Payments link is not available"
       Exit Function
    End If
    If Data("TransationIDComparision")<>"" Then
      Browser("iDEAL").Page("iDEAL").WebList("TransationIDComparision").Select Data("TransationIDComparision")
    End If
    Browser("iDEAL").Page("iDEAL").WebEdit("TransationIDCriteria").Set Environment("TransactionNumber")
    Wait 2
    Browser("iDEAL").Page("iDEAL").WebButton("Search").Click
    Wait 2  
    If Browser("iDEAL").Page("iDEAL").WebTable("Transaction Details").Exist Then
        TransactionID = Browser("iDEAL").Page("iDEAL").WebTable("Transaction Details").GetCellData(2,1)
        ActualTransactionStatus = Browser("iDEAL").Page("iDEAL").WebTable("Transaction Details").GetCellData(2,13)
        If Trim(Ucase(ActualTransactionStatus))=Trim(Ucase(Data("TransationStatus"))) Then
           Call FNC_captureScreenShotComponent(True,"Transaction Status"  &Environment("TransactionNumber") & " ==> " & Data("TransationStatus"), TransactionID & " ==> " & ActualTransactionStatus)
           Reporter.ReportEvent micPass, "Transaction Status==>"&Environment("TransactionNumber") & " ==> " & Data("TransationStatus"), TransactionID & " ==> " & ActualTransactionStatus
        Else
           Call FNC_captureScreenShotComponent(False, "Transaction Status" &Data("TransationStatus"), ActualTransactionStatus)
           Reporter.ReportEvent micFail, "Transaction Status==>" &Data("TransationStatus"), "Transaction Status==>" &ActualTransactionStatus
        End If
        If TransactionID = Trim(Environment("TransactionNumber")) Then
          Call FNC_captureScreenShotComponent(True,Environment("TransactionNumber"), TransactionID)
          Reporter.ReportEvent micPass, "Transaction ID==>"&Environment("TransactionNumber"), "Transaction ID==>"& TransactionID
        Else
          Call FNC_captureScreenShotComponent(False,Environment("TransactionNumber"), TransactionID)
          Reporter.ReportEvent micFail, "Transaction ID==>"& Environment("TransactionNumber"), "Transaction ID==>"& TransactionID
        End If
    Else
    	 Call FNC_captureScreenShotComponent(False,"Transaction Details should be available", "Transaction Details are not available")
         Reporter.ReportEvent micFail, "Transaction Details should be available ", "Transaction Details are not available"
    End If
End Function

''Function to validate language of the string
Function FNC_ValidateLanguage()
    
    Wait 2
    Select Case Data("LanguageFromPage")
        Case "E.dentifier"            
        	If Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebElement("LanguageValidate").Exist Then
        		ActualString = Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebElement("LanguageValidate").GetROProperty("innertext")
        		If Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebElement("iDEAL - Aankoop betalen").Exist Then
        		ActualString = Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebElement("iDEAL - Aankoop betalen").GetROProperty("innertext")
        		message_text="De webwinkel heeft voor u een betaalopdracht klaargezet. Controleer of het slotje in uw browser aanwezig is enu een verbinding hebt met cbn. U kunt nu betalen. Daarna keert u terug naar de webwinkel."
        		Call FNC_captureScreenShotComponent(True,"Message Text==>"&message_text,"Actual String==>"&ActualString)
        		Reporter.ReportEvent micPass, "Message Text==>"&message_text,"Actual String==>"&ActualString
        	ElseIf Browser("iDEAL - Pay your order").Page("iDEAL - Pay your order").WebElement("LanguageValidate").Exist Then
        		ActualString = Browser("iDEAL - Pay your order").Page("iDEAL - Pay your order").WebElement("LanguageValidate").GetROProperty("innertext")
        		message_text="The webshop has prepared a payment order for you. Check the presence of the little padlock in your browser and that you have a connection with cbn. You can pay now using your cbn account. Afterwards you will return to the webshop."
        	End If
        End If	
           
       Case "SignIn"     
    End Select
    If ucase(ActualString) = ucase(message_text)Then
    	Call FNC_captureScreenShotComponent(True,"Message Text==>"&message_text,"Actual String==>"&ActualString)
        Reporter.ReportEvent micPass, "Message Text==>"&message_text,"Actual String==>"&ActualString
    Else
    	Call FNC_captureScreenShotComponent(False,"Message Text==>"&message_text,"Actual String==>"&ActualString)
        Reporter.ReportEvent micFail, "Message Text==>"&message_text,"Actual String==>"&ActualString
    End If
End Function
''
Function FNC_ValidatingCrossActions()
SystemUtil.Run "FIREFOX.EXE",Environment("NewTopazURL"),"","","3"
		If Dialog("Authentication Required").Exist Then
               While Dialog("Authentication Required").Exist     
              If Dialog("Authentication Required").Exist Then
						Set WshShell = CreateObject("WScript.Shell") 
						WshShell.SendKeys Environment("ClassicIB_UserName")
						WshShell.SendKeys "{TAB}"
						WshShell.SendKeys Environment("ClassicIB_Password")
						WshShell.SendKeys "{TAB}"
						WshShell.SendKeys "{ENTER}"
					End If
               Wend
           End If
          wait 3
If Browser("cbn iDEAL - foutpagina").Page("cbn iDEAL - foutpagina").WebElement("U hebt reeds betaald!").Exist and Browser("cbn iDEAL - foutpagina").Page("cbn iDEAL - foutpagina").WebElement("iDEALlogoSmall").Exist Then
	ActualErrorDescription=Browser("cbn iDEAL - foutpagina").Page("cbn iDEAL - foutpagina").WebElement("U hebt reeds betaald!").GetROProperty("innertext")
	ActualMessage=Browser("cbn iDEAL - foutpagina").Page("cbn iDEAL - foutpagina").WebElement("iDEALlogoSmall").GetROProperty("innertext")
	ExpectedErrorDescription="U hebt reeds betaald!"
	ExpectedMessage="Er is een fout opgetreden"
	If not (strcomp(ActualErrorDescription,ExpectedErrorDescription) and strcomp(ActualMessage,ExpectedMessage)) Then
		Call FNC_captureScreenShotComponent(True,"Error details should be available","Error details are available")
		Reporter.ReportEvent micPass,"Error details should be available", "Error details are available"
	Else
		Call FNC_captureScreenShotComponent(False,"Error details should be available","Error details are not available")
		Reporter.ReportEvent micFail, "Error details should be available", "Error details are not available"
	End If
Else
Call FNC_captureScreenShotComponent(False,"Error details should be available","Error Details Page is not availabl")
Reporter.ReportEvent micFail, "Error Details Page should be available", "Error Details Page is not available"
End If  
End Function
''
Function FNC_ValidatingExpirationPeriodForLessThanOneMinute()
    Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").RefreshObject
    If Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebRadioGroup("edentifierType").Exist Then
       Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebRadioGroup("edentifierType").Select Data("edentifierType")
       Call FNC_captureScreenShotComponent(True,"edentifierType should available","edentifierType is present")
       Reporter.ReportEvent micPass, "edentifierType should available", "edentifierType is present"
    Else
       Call FNC_captureScreenShotComponent(False,"edentifierType should available","edentifierType is not present")
       Reporter.ReportEvent micFail, "edentifierType", "edentifierType should available", "edentifierType is not present"
       Exit Function
    End If
    'wait(240)
    Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebEdit("accountNumber").Set Data("AccountNumber")
    Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebEdit("cardNumber").Set Data("CardNumber")
     Call FNC_captureScreenShotComponent(True,"AccountNumber and CardNumber entered successfully","AccountNumber and CardNumber entered successfully")
	 Reporter.ReportEvent micPass, "AccountNumber and CardNumber entered successfully", "AccountNumber and CardNumber entered successfully"
    Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").Image("Ok & Verder").Click
    wait(1200)
    If Browser("cbn iDEAL - foutpagina").Page("cbn iDEAL - foutpagina").WebElement("ERROR_MESSAGE").Exist Then
    	actualErrormsg= Browser("cbn iDEAL - foutpagina").Page("cbn iDEAL - foutpagina").WebElement("ERROR_MESSAGE").GetROProperty("innertext")	
    	expectedErrormsg="Er is te veel tijd verstreken na het aanbieden van de betaling. Ga terug naar de webwinkel en voer de betaling opnieuw uit."
    	If not strcomp(actualErrormsg,expectedErrormsg) Then
    		Call FNC_captureScreenShotComponent(True,"Expiration error details should be available","Expiration error details are available")
    		Reporter.ReportEvent micPass, "Expiration error details should be available", "Expiration error details are available"
    	Else
    		Call FNC_captureScreenShotComponent(False,"Expiration error details should be available","Expiration error details are not available")
    		Reporter.ReportEvent micFail, "Expiration error details should be available", "Expiration error details are not available"
    	End If
    Else
    	Call FNC_captureScreenShotComponent(False,"Expiration error Message page  should be available","Expiration error Message page is not available")
    	Reporter.ReportEvent micFail, "Expiration error Message page  should be available", "Expiration error Message page is not available"
 	End if
End Function
''
Function FNC_iDEAL_Logo()
	
	If Browser("IssuersList").Page("IssuersList").Image("iDEAL").Exist Then
		Call FNC_captureScreenShotComponent(True,"iDEALLogo should be displayed successfully ","iDEALLogo is successfully ")
       Reporter.ReportEvent micPass,"iDEALLogo-->iDEALLogo should be displayed successfully ", "iDEALLogo has displayed successfully"
    Else
    	Call FNC_captureScreenShotComponent(False,"iDEALLogo should be displayed successfully ","iDEALLogo has not displayed ") 
       Reporter.ReportEvent micPass,"iDEALLogo-->iDEALLogo should be displayed successfully ", "iDEALLogo has not displayed successfully"      
    End If
End Function
''
Function FNC_ED2_iDEALLogin()          
	Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").RefreshObject
    PurchaseIdBeforeSign = Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebTable("leverancier").GetCellData(2,2)
    'Wait 2
    If Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebRadioGroup("edentifierType").Exist Then
       Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebRadioGroup("edentifierType").Select Data("edentifierType")
    	Call FNC_captureScreenShotComponent(True,"edentifierType 2 should available ","edentifierType 2 is selected ")
    	Reporter.ReportEvent micPass, "edentifierType-->edentifierType 2 should available", "edentifierType 2 is selected"
    Else
    	Call FNC_captureScreenShotComponent(False,"edentifierType should available ","edentifierType 2 is not present ")
	    Reporter.ReportEvent micFail, "edentifierType-->edentifierType should available", "edentifierType 2 is not present"
       Exit Function
    End If
    wait 2
    Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebEdit("accountNumber").Set Data("AccountNumber")
    Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebEdit("cardNumber").Set Data("CardNumber")
    Call FNC_captureScreenShotComponent(True,"AccountNumber and CardNumber should be entered","AccountNumber and CardNumber entered successfully")
    Reporter.ReportEvent micPass, "AccountNumber and CardNumber entered successfully", "AccountNumber and CardNumber entered successfully"
  	Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").Image("Ok & Verder").Click
      Wait 3
    ED2challenge = Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebElement("challenge").GetROProperty("innertext")
    Call FNC_captureScreenShotComponent(True,"challenge is generated","challenge is generated")
    Reporter.ReportEvent micPass, "Challenge generated==>" &ED2challenge, "Challenge generated==>" &ED2challenge
    SystemUtil.Run "iexplore.exe",Environment("ED2_URL"),"","","3"
    Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").Sync
	Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebEdit("AccountNumber").Set Data("AccountNumber")
	Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebEdit("SequenceNumber").Set Data("CardNumber")
	Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebEdit("Challenge").Set ED2challenge
	Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebRadioGroup("Unconnected").Select "UNC"
	Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebRadioGroup("Send").Select "SIGN"
	Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebButton("GenerateResponse").Click
	ED_Response = Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebElement("ED2_Response").GetROProperty("innertext")
	Call FNC_captureScreenShotComponent(True,"Response Is generated","Response Is generated")
	Reporter.ReportEvent micPass, "Response generated==>" &ED_Response, "Response generated==>" &ED_Response
    Browser("E.dentifier-2 simulator").Close
    ED_Response = Mid(ED_Response,11,8)
    Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebEdit("response").Set ED_Response
    Wait 2
    Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").Image("verzenden").Click
	
  If Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebElement("iDEAL - Rekening selecteren").Exist Then
       AvailableDebitAccounts=Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebList("selectedDebitAccount").GetROProperty("items count")
       debitAccount = Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebList("selectedDebitAccount").GetItem(AvailableDebitAccounts)
       Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").WebList("selectedDebitAccount").Select debitAccount
       Browser("iDEAL - Aankoop betalen").Page("iDEAL - Aankoop betalen").Image("verzenden_Pay").Click
       If Browser("iDEAL - Bevestiging").Page("iDEAL - Bevestiging").Image("bestelling_afronden").Exist Then
          Environment("TransactionNumber") = Browser("iDEAL - Bevestiging").Page("iDEAL - Bevestiging").WebTable("leverancier").GetCellData(6,2)
          Environment("IBAN") = Browser("iDEAL - Bevestiging").Page("iDEAL - Bevestiging").WebTable("leverancier").GetCellData(2,2)
          Environment("Date") = Browser("iDEAL - Bevestiging").Page("iDEAL - Bevestiging").WebTable("leverancier").GetCellData(4,2)
          Environment("Currency") = Browser("iDEAL - Bevestiging").Page("iDEAL - Bevestiging").WebElement("amount").GetROProperty("innertext")
          Environment("PurchaseIdAfterSign") = Browser("iDEAL - Bevestiging").Page("iDEAL - Bevestiging").WebTable("leverancier").GetCellData(3,2)
		If Data("DateFormat")="Y" Then
                Set regEx = New RegExp 
              regEx.Pattern = "(0[1-9]|[12][0-9]|3[01])[-]0[1-9]|1[012][-](19|20)[0-9][0-9]"
              regEx.IgnoreCase = True 
              regEx.Global = True  
              Matches = regEx.Test(Environment("Date"))
              If Matches = "True" Then
               Call FNC_captureScreenShotComponent(True,"ValidateDateformat should be displayed","ValidateDateformat is  displayed==>"&Environment("Date"))
               Reporter.ReportEvent micPass, "ValidateDateformat", "DD-MM-YYYY==>" & Environment("Date")
              Else
              Call FNC_captureScreenShotComponent(False,"ValidateDateformat should be displayed","ValidateDateformat is not  displayed==>"&Environment("Date"))
               Reporter.ReportEvent micFail, "ValidateDateformat", "DD-MM-YYYY==>"& Environment("Date")
              End If
          End If
          If Environment("PurchaseIdAfterSign")<>"" Then
             If PurchaseIdBeforeSign = Environment("PurchaseIdAfterSign") Then
             	 Call FNC_captureScreenShotComponent(True,"PurchaseIdBeforeSign should be displayed==>"&PurchaseIdBeforeSign,"PurchaseIdBeforeSign is displayed==>"&Environment("PurchaseIdAfterSign"))
                 Reporter.ReportEvent micPass, "PurchaseIdBeforeSign should be displayed==>" & PurchaseIdBeforeSign, "PurchaseIdBeforeSign is displayed==>" & Environment("PurchaseIdAfterSign")
             Else
                Call FNC_captureScreenShotComponent(False,"PurchaseIdBeforeSign should be displayed==>"&PurchaseIdBeforeSign,"PurchaseIdBeforeSign is not displayed==>"&Environment("PurchaseIdAfterSign"))
                Reporter.ReportEvent micFail, "PurchaseIdBeforeSign should be displayed==>"& PurchaseIdBeforeSign, "PurchaseIdBeforeSign is not displayed==>" &Environment("PurchaseIdAfterSign")
                Exit Function
             End If
          Else
          	Call FNC_captureScreenShotComponent(False,"PurchaseId should be not null","PurchaseIdBeforeSign is not displayed==>"&Environment("PurchaseIdAfterSign"))
            Reporter.ReportEvent micFail, "PurchaseId should be not null", "PurchaseIdBeforeSign is not displayed==>" & Environment("PurchaseIdAfterSign")
            Exit Function
          End If
          If Environment("TransactionNumber") <>"" Then
          	 Call FNC_captureScreenShotComponent(True,"Transaction Number should be not null","Transaction Number is  displayed==>"&Environment("TransactionNumber"))
             Reporter.ReportEvent micPass, "iDEALSignIn -->Transaction Number should be not null", "Transaction Number ==>" & Environment("TransactionNumber")
          Else
          	Call FNC_captureScreenShotComponent(False,"Transaction Number should be not null","Transaction Number is  displayed==>"&Environment("TransactionNumber"))
            Reporter.ReportEvent micFail, "iDEALSignIn-->Transaction Number should be not null", "Transaction Number ==>" & Environment("TransactionNumber")
            Exit Function
          End If
          If Environment("IBAN") <>"" Then
          	 Call FNC_captureScreenShotComponent(True,"iDEAL - Bevestiging page should be available","IBAN ==>"&Environment("IBAN"))
             Reporter.ReportEvent micPass, "iDEALSignIn-->iDEAL - Bevestiging page should be available", "IBAN ==>" & Environment("IBAN")
          End If
          If Environment("Currency") <>"" Then
          	Call FNC_captureScreenShotComponent(True,"iDEAL - Bevestiging page should be available","Currency ==>"&Environment("Currency"))
            Reporter.ReportEvent micPass,"iDEALSignIn-->iDEAL - Bevestiging page should be available", "Currency ==>" & Environment("Currency")
          End If
          Call FNC_captureScreenShotComponent(True,"iDEAL - Bevestiging page should be available","iDEALSignIn has done succesfully")
          Reporter.ReportEvent micPass, "iDEALSignIn-->iDEAL - Bevestiging page should be available", "iDEALSignIn has done succesfully"
       Else
       	 Call FNC_captureScreenShotComponent(False,"iDEAL - Bevestiging page should be available","iDEALSignIn has failed.")
         Reporter.ReportEvent micFail, "iDEALSignIn-->iDEAL - Bevestiging page should be available", "iDEALSignIn has failed"
       End If
    Else
    	Call FNC_captureScreenShotComponent(False,"iDEAL - Rekening selecteren page should be available","iDEAL - Rekening selecteren page is not available")
        Reporter.ReportEvent micFail, "iDEALSignIn-->iDEAL - Rekening selecteren page should be available", "iDEAL - Rekening selecteren page is not available"
    End If   
End Function

Function FNC_ValidatingTimesStampInReports()
		
		Browser("iTT").Page("iTT").Link("Stop Run All").Click
		Browser("iTT").Page("iTT").Image("Transaction Protocol").Click
		Browser("iTT").Page("iTT").Link("Run").Click
		TestRunIdMsg=Browser("iTT").Page("iTT").WebElement("This run will be logged").GetROProperty("innertext")
		Reporter.ReportEvent micPass, "TestRun Id Msg==>"&TestRunIdMsg,  "TestRun Id Msg==>"&TestRunIdMsg	
		Browser("iTT").Page("iTT").WebButton("OK").Click
		wait(3)
		Browser("iTT").Page("iTT").Image("Reports").Click
		 Set myRegExp = New RegExp
		 myRegExp.Global = True
		 myRegExp.Pattern = "[^\d]"
		TestRunId = myRegExp.Replace(TestRunIdMsg,"")
		Reporter.ReportEvent micPass, "TestRun Id==>"&TestRunId,  "TestRun Id==>"&TestRunId	
		wait(2)		
		If Browser("Reports").Page("Reports").WebCheckBox("TestRunIDCheckBox").Exist(3) and Browser("Reports").Page("Reports").WebEdit("TestRunId").Exist Then
			Browser("Reports").Page("Reports").WebCheckBox("TestRunIDCheckBox").Set "ON"
			Browser("Reports").Page("Reports").WebEdit("TestRunId").Set TestRunId
			Call FNC_captureScreenShotComponent(True,"TestRunIDCheckBox and TestRunID should be displayed", "TestRunIDCheckBox and TestRunID should is displayed")
			Reporter.ReportEvent micPass, "TestRunIDCheckBox and TestRunID is displayed",  "TestRunIDCheckBox and TestRunID is displayed"
		Else
			Call FNC_captureScreenShotComponent(False,"TestRunIDCheckBox and TestRunID should be displayed", "TestRunIDCheckBox and TestRunID is not displayed")			
			Reporter.ReportEvent micPass, "TestRunIDCheckBox and TestRunID is NOT displayed",  "TestRunIDCheckBox and TestRunID is NOT displayed"
		End If	
		Browser("Reports").Page("Reports").WebButton("Show Results").Click
		Reporter.ReportEvent micPass, "Show Results button should be available", "Show Results button is available"
		wait(2)
		Browser("Reports").Page("Reports").Link("View Details").Click
		Reporter.ReportEvent micPass, "View Details link should be available", "View Details link is available"
		wait(2)
		Browser("creationtime:=0").Close
		wait(2)
		Browser("Reports").Page("Reports").WebCheckBox("xmlcheckbox").Click
		wait(2)
		If not Browser("Reports").Page("Reports").WebElement("restimestamp").Exist and not Browser("Reports").Page("Reports").WebElement("reqtimestamp").Exist Then
		Call FNC_captureScreenShotComponent(True,"Time Stamp details should be available","Time Stamp details should be available")
		Reporter.ReportEvent micPass, "Time Stamp details should be available", "Time Stamp details are available"
		Else
		Call FNC_captureScreenShotComponent(False,"Time Stamp details should be available","Time Stamp details are not available")
		Reporter.ReportEvent micFail, "Time Stamp details should be available", "Time Stamp details are not available"
		End If
		
		AcquirerTrxReq = Browser("Reports").Page("Reports").WebElement("AcquirerTrxReq").GetROProperty("innertext")
		AcquirerTrxRes = Browser("Reports").Page("Reports").WebElement("AcquirerTrxRes").GetROProperty("innertext")

		If AcquirerTrxReq <> "" Then
			Reporter.ReportEvent micPass, "AcquirerTrxReq==>"&AcquirerTrxReq, "AcquirerTrxReq==>"&AcquirerTrxReq
		End If	
		If AcquirerTrxRes <> "" Then
			Reporter.ReportEvent micPass, "AcquirerTrxReq==>"&AcquirerTrxRes, "AcquirerTrxReq==>"&AcquirerTrxRes
		End If	
		
End Function
'######################################### DIRECT SALES ##############################################################
'Function to navigate to the Direct sales screen
Function FNC_Navigate_LenenProduct()
	Browser("Foutmelding").Page("Bankieren - cbn_2").Link("Beheer").Click 
	If Browser("Foutmelding").Page("Bankieren - cbn_3").WebElement("Beheer").Exist Then
			Browser("Foutmelding").Page("Bankieren - cbn_3").Link("Nieuw product aanvragen").Click
		Call FNC_captureScreenShotComponent(True,"Nieuw product aanvragen Exists","Nieuw product aanvragen Exists")
		Reporter.ReportEvent micPass, "Nieuw product aanvragen Exists","Nieuw product aanvragen Exists"
	Else 
		Call FNC_captureScreenShotComponent(False,"Nieuw product aanvragen NOT Exists","Nieuw product aanvragen NOT Exists")
		Reporter.ReportEvent micFail, "Nieuw product aanvragen NOT Exists","Nieuw product aanvragen NOT Exists"	
	End If
	If Browser("Foutmelding").Page("cbn Producten aanvragen").WebElement("Producten aanvragen").Exist Then
	    Call FNC_captureScreenShotComponent(True,"Product aanvragen Exists","Product aanvragen Exists")
		Reporter.ReportEvent micPass, "Product aanvragen Exists","Product aanvragen Exists"
        Select Case LTrim(Data("LoanType"))
	    	Case "flexible"
		    	  Browser("cbn Browser").Page("cbn Page").Link("Flexibel Krediet aanvragen").Click
		    	   Call FNC_captureScreenShotComponent(True,"Flexibel Krediet link exists","Flexibel Krediet link exists")
				  Reporter.ReportEvent micPass, "Flexibel Krediet link exists","Flexibel Krediet link exists"
		    	  If Data("Mouseovercontent")<>"" Then
		    	  Call FNC_captureScreenShotComponent(true,"Validate_Mouseovercontent should done successfully","Validate_Mouseovercontent is done successfully")
		    	  Reporter.ReportEvent micPass, "Validate_Mouseovercontent should done successfully","Validate_Mouseovercontent is done successfully"
		    	  Call FNC_Validate_Mouseovercontent()
		    		Exit Function
		    	End If
				If Browser("cbn Browser").Page("cbn Page").WebElement("datainvalid").Exist Then
					Call FNC_captureScreenShotComponent(false,"Need to Update test data","Data is not updated")
					Reporter.ReportEvent micFail, "Product aanvragen Exists","Product aanvragen Exists"
					Exit Function
				End If
		    	If Browser("cbn Browser").Page("cbn Page").WebElement("Flexibel Krediet").Exist Then
		    		Call FNC_captureScreenShotComponent(true,"Flexibel Krediet Page should open successfully","Flexibel Krediet Page is opened succussfully")
		    		Reporter.ReportEvent micPass, "Flexibel Krediet Page should open successfully","Flexibel Krediet Page should open successfully"
		    	Else
					Call FNC_captureScreenShotComponent(false,"Flexibel Krediet Page should open successfully","Flexibel Krediet Page is not opened succussfully")
					Reporter.ReportEvent micFail, "Flexibel Krediet Page should open successfully","Flexibel Krediet Page should open successfully"
				End If
					
	    	Case "Prive"
		    	Browser("cbn Browser").Page("cbn Page").Link("Privélimiet Plus aanvragen").Click
		    	 	Call FNC_captureScreenShotComponent(True,"Privélimiet Plus link exists","Privélimiet Plus link exists")
				Reporter.ReportEvent micPass, "Privélimiet Plus link exists","Privélimiet Plus link exists"
		    	If Data("Mouseovercontent")<>"" Then
		    		Call FNC_captureScreenShotComponent(true,"Validate_Mouseovercontent should done successfully","Validate_Mouseovercontent is done successfully")
		    		Reporter.ReportEvent micPass, "Validate_Mouseovercontent should done successfully","Validate_Mouseovercontent should done successfully"
		    		Call FNC_Validate_Mouseovercontent
		    		Exit Function
		    	End If
		    	If Browser("cbn Browser").Page("cbn Page").WebElement("datainvalid").Exist Then
					Call FNC_captureScreenShotComponent(false,"Need to Update test data","Data is not updated")
					Reporter.ReportEvent micFail, "Need to Update test data","Need to Update test data"
					Exit Function
				End If
		    	If Browser("cbn Browser").Page("cbn Page").WebElement("Privélimiet Plus").Exist Then
		    		Call FNC_captureScreenShotComponent(true,"Privélimiet Plus Page should open successfully","Privélimiet Plus Page is opened succussfully")
		    		Reporter.ReportEvent micPass, "Privélimiet Plus Page should open successfully","Privélimiet Plus Page should open successfully"
		    	Else
					Call FNC_captureScreenShotComponent(false,"Privélimiet Plus Page should open successfully","Privélimiet Plus Page is not opened succussfully")
					Reporter.ReportEvent micFail, "Privélimiet Plus Page should open successfully","Privélimiet Plus Page should not open successfully"
					End If
					
	    	Case "student"
		    	   	Browser("Foutmelding").Page("cbn Producten aanvragen").Link("Studentenlimiet aanvragen").Click
		    	   	Call FNC_captureScreenShotComponent(true,"Studentenlimiet link Exists","Studentenlimiet link Exists")
		    	Reporter.ReportEvent micPass, "Studentenlimiet link Exists","Studentenlimiet link Exists"
		    	
		    	If Browser("cbn Browser").Page("cbn Page").WebElement("datainvalid").Exist Then
					Call FNC_captureScreenShotComponent(false,"Need to Update test data","Data is not updated")
					Reporter.ReportEvent micFail, "Need to Update test data","Need to Update test data"
					Exit Function
				End If
		    	
		    	If Browser("Foutmelding").Page("cbn Studentenlimiet").WebElement("Studentenlimiet").Exist Then
		    		Call FNC_captureScreenShotComponent(true,"Studentenlimiet Plus Page should open successfully","Studentenlimiet Plus Page is opened succussfully")
		    		Reporter.ReportEvent micPass, "Studentenlimiet Plus Page should open successfully", "Studentenlimiet Plus Page is opened succussfully"
		    	Else
					Call FNC_captureScreenShotComponent(false,"Studentenlimiet Plus Page should open successfully","Studentenlimiet Plus Page is not opened succussfully")
					Reporter.ReportEvent micFail, "Studentenlimiet Plus should open successfully", "Studentenlimiet Plus is not opened succussfully"
		    		End If	  
		    		
	    	Case "personal"
		    	Browser("cbn Browser").Page("cbn Page").Link("Persoonlijke Lening aanvragen").Click
		    	
		    	Call FNC_captureScreenShotComponent(true,"Persoonlijke Lening aanvragen link Exists","Persoonlijke Lening aanvragen link Exists")
		    	Reporter.ReportEvent micPass, "Persoonlijke Lening aanvragen link Exists","Persoonlijke Lening aanvragen link Exists"
		    	
		    	If Data("Mouseovercontent")<>"" Then
		    		Call FNC_captureScreenShotComponent(true,"Validate_Mouseovercontent should done successfully","Validate_Mouseovercontent is done successfully")
		    		Reporter.ReportEvent micPass, "Validate_Mouseovercontent should done successfully","Validate_Mouseovercontent is done successfully"
		    		Call FNC_Validate_Mouseovercontent
		    		Exit Function
		    	End If
		    	If Browser("cbn Browser").Page("cbn Page").WebElement("datainvalid").Exist Then
					Call FNC_captureScreenShotComponent(false,"Need to Update test data","Data is not updated")
					Reporter.ReportEvent micFail, "Need to Update test data","Flexibel Krediet Page"
					Exit Function
				End If
		    	If Browser("cbn Browser").Page("cbn Page").WebElement("Persoonlijke Lening").Exist Then
		    		Call FNC_captureScreenShotComponent(true,"Persoonlijke Lening Page should open successfully","Persoonlijke Lening Page is opened succussfully")
		    		Reporter.ReportEvent micPass, "Persoonlijke Lening Page should open successfully", "Persoonlijke Lening Page is opened succussfully"
		    	Else
					Call FNC_captureScreenShotComponent(false,"Persoonlijke Lening Page should open successfully","Persoonlijke Lening Page is not opened succussfully")
					Reporter.ReportEvent micFail, "Persoonlijke Lening should open successfully", "Persoonlijke Lening is not opened succussfully"
		    	End If    	   			
	End Select
Else
	Call FNC_captureScreenShotComponent(false,"Producten aanvragen Page should open successfully","Producten aanvragen Page is not opened succussfully")
	Reporter.ReportEvent micFail, "Producten aanvragen page should be opened succesfully", "Producten aanvragen page is not opened succesfully"
End If
End Function

Function FNC_NavigationtoPlaceLoan()
	Dim StrAllItems
	Wait 10
	If Browser("cbn Browser").Page("cbn Page").WebList("businessContactNumber").Exist Then
	   StrAllItems=Split((Browser("cbn Browser").Page("cbn Page").WebList("businessContactNumber").GetRoproperty("all items")),";")
	   Browser("cbn Browser").Page("cbn Page").WebList("businessContactNumber").Select StrAllItems(1)
	   Browser("cbn Browser").Page("cbn Page").Image("OK").Click
	   Browser("cbn Browser").Page("cbn Page").Sync
	End IF 
	wait 4
	   Browser("cbn Browser").Page("cbn Page").Image("accepteren").Click
'######### below is for student#######
If Data("LoanType") = "student" Then
	wait 4
	If Browser("Foutmelding").Page("cbn Studentenlimiet").WebElement("Studentenlimiet").Exist Then
			Browser("Foutmelding").Page("cbn Studentenlimiet").Image("Accepteren").Click
			Call FNC_captureScreenShotComponent(True,"Loan form should appear", "Loan form has appeared")
			Reporter.ReportEvent micPass, "Loan form should appear", "Loan form has appeared"
	Else
		Reporter.ReportEvent micFail, "Need to check the test data", "Need to check the test data"
	End If
End If
'######### above is for student#######
wait 2	
End Function

Function FNC_Place_Flexible_Private_PersonalLoan()
Dim StrAllItems,totalitemcount,Strallitemsinmonths
		If Browser("cbn Browser").Page("cbn Page").WebElement("Flexibel Krediet").Exist or Browser("cbn Browser").Page("cbn Page").WebElement("Privélimiet Plus").Exist or Browser("cbn Browser").Page("cbn Page").WebElement("Persoonlijke Lening").Exist or Browser("cbn Browser").Page("cbn Page").WebElement("Producten").Exist Then
		 If Browser("cbn Browser").Page("cbn Page").WebList("contractNumber").Exist Then
			StrAllItems=Split((Browser("cbn Browser").Page("cbn Page").WebList("contractNumber").GetRoproperty("all items")),";")
			Browser("cbn Browser").Page("cbn Page").WebList("contractNumber").Select StrAllItems(1)
		 Else
			If Data("AccountNumberRedemption") <> "" Then
			Browser("cbn Browser").Page("cbn Page").WebEdit("accountNumberRedemption").Set Trim(Data("AccountNumberRedemption"))
			Reporter.ReportEvent micPass,"AccountNumberRedemption data is set","AccountNumberRedemption data is set"
		 End If
		End If
		If Data("RequestedAmount") <> "" Then
			Browser("cbn Browser").Page("cbn Page").WebEdit("requestedAmount").Set Trim(Data("RequestedAmount"))
			Reporter.ReportEvent micPass,"RequestedAmount data is set","RequestedAmount data is set"
		End If
		If Data("Goal") <> "" Then
			Browser("cbn Browser").Page("cbn Page").WebList("goal").Select Trim(Data("Goal"))
			Reporter.ReportEvent micPass,"Goal data is set","Goal data is set"
		End If
		If Data("RedemptionMethod") <> "" Then
			Browser("cbn Browser").Page("cbn Page").WebRadioGroup("redemptionMethod").Select Trim(Data("RedemptionMethod")) 
			Reporter.ReportEvent micPass, "redemptionMethod data is set", "redemptionMethod data is set"
		End If
		If Data("RequestedDurationInMonths")<> "" Then
			Browser("cbn Browser").Page("cbn Page").WebList("requestedDurationInMonths").Select Trim(Data("RequestedDurationInMonths"))
			totalitemcount = Browser("cbn Browser").Page("cbn Page").WebList("requestedDurationInMonths").getroproperty("items count")
			Strallitemsinmonths = Split((Browser("cbn Browser").Page("cbn Page").WebList("requestedDurationInMonths").getroproperty("all items")),";")
			If Strallitemsinmonths (totalitemcount-1) = "48 maanden" Then
				strStep_Desc="Max months limit for personal loan"
    	        Call FNC_captureScreenShotComponent(true,"Max months limit  for personal loan should be 48 months", "Max months limit is 48 months")
    	        Reporter.ReportEvent micPass, "Max months limit  for personal loan should be 48 months", "Max months limit is" & Strallitemsinmonths(totalitemcount-1)
			End If
		End If
		If Data("Bankpass") <> "" Then
			Browser("cbn Browser").Page("cbn Page").WebRadioGroup("bankpass").Select Lcase(Trim(Data("Bankpass")))
			Reporter.ReportEvent micPass,"Bankpass data is set","Bankpass data is set"
		End If
		If Browser("cbn Browser").Page("cbn Page").WebList("residenceType").Exist Then
			If Data("ResidenceType") <> "" Then
			      Browser("cbn Browser").Page("cbn Page").WebList("residenceType").Select Trim(Data("ResidenceType"))
		    	  Reporter.ReportEvent micPass,"residenceType data is set","residenceType data is set"
		    End If
		End If
		
		If Data("EmploymentType") <> "" Then
			Browser("cbn Browser").Page("cbn Page").WebList("employmentType").Select Trim(Data("EmploymentType"))
			Reporter.ReportEvent micPass,"employmentType data is set","employmentType data is set"
		End If
		If Data("HoursPerWeek") <> "" Then
			Browser("cbn Browser").Page("cbn Page").WebEdit("hoursPerWeek").Set Trim(Data("HoursPerWeek"))
			Reporter.ReportEvent micPass,"HoursPerWeek data is set","HoursPerWeek data is set"
		End If
		If Data("Profession") <> "" Then
			Browser("cbn Browser").Page("cbn Page").WebEdit("profession").Set Trim(Data("Profession"))
			Reporter.ReportEvent micPass,"Profession data is set","Profession data is set"
		End If
		If Data("Employer") <> "" Then
			Browser("cbn Browser").Page("cbn Page").WebEdit("employer").Set Trim(Data("Employer"))
			Reporter.ReportEvent micPass,"EmployedEmployerInCity data is set","Employer data is set"
		End If
		If Data("EmployedInCity") <> "" Then
			Browser("cbn Browser").Page("cbn Page").WebEdit("employedInCity").Set Trim(Data("EmployedInCity"))
			Reporter.ReportEvent micPass,"EmployedInCity data is set","EmployedInCity data is set"
		End If
		wait 3
		If Data("StartDateEmployment") <> "" Then
			Browser("cbn Browser").Page("cbn Page").WebEdit("startDateEmployment").Set Trim(Data("StartDateEmployment"))
			Reporter.ReportEvent micPass,"StartDateEmployment data is set","StartDateEmployment data is set"
		End If
	
		If Data("GrossIncome") <> "" Then
			Browser("cbn Browser").Page("cbn Page").WebEdit("grossIncome").Set Trim(Data("GrossIncome"))
			Reporter.ReportEvent micPass,"GrossIncome data is set","GrossIncome data is set"
		End If
	
		If Data("IncomeOnABNAMROAccount") <> "" Then
			Browser("cbn Browser").Page("cbn Page").WebRadioGroup("incomeOnABNAMROAccount").Select Lcase(Trim(Data("IncomeOnABNAMROAccount")))
			Reporter.ReportEvent micPass,"IncomeOnABNAMROAccount data is set","IncomeOnABNAMROAccount data is set"
		End If
		If Data("Alimony") <> "" Then
			Browser("cbn Browser").Page("cbn Page").WebEdit("alimony").Set Trim(Data("Alimony"))
			Reporter.ReportEvent micPass,"Alimony data is set","Alimony data is set"
		End If
		If Data("DebtIBG") <> "" Then
			Browser("cbn Browser").Page("cbn Page").WebEdit("debtIBG").Set Trim(Data("DebtIBG"))
			Reporter.ReportEvent micPass,"DebtIBG data is set","DebtIBG data is set"
		End If
		If Data("MaritalStatus") <> "" Then
			Browser("cbn Browser").Page("cbn Page").WebList("maritalStatus").Select Trim(Data("MaritalStatus"))
			Reporter.ReportEvent micPass,"MaritalStatus data is set","MaritalStatus data is set"
		End If
		If Data("LivingSituation") <> "" Then
			Browser("cbn Browser").Page("cbn Page").WebRadioGroup("livingSituation").Select Trim(Data("LivingSituation"))
			Reporter.ReportEvent micPass,"LivingSituation data is set","LivingSituation data is set"
			Select Case Trim(Data("LivingSituation"))
			Case "1"
				Browser("cbn Browser").Page("cbn Page").WebEdit("livingsincewhenK").Set Trim(Data("LivingSinceWhen"))
				Reporter.ReportEvent micPass,"LivingSinceWhen data is set","LivingSinceWhen data is set"
				Browser("cbn Browser").Page("cbn Page").WebEdit("monthlyLivingCostK").Set Trim(Data("MonthlyLivingCost"))
				Reporter.ReportEvent micPass,"MonthlyLivingCost data is set","MonthlyLivingCost data is set"
			Case "2"
				Browser("cbn Browser").Page("cbn Page").WebEdit("livingsincewhenH").Set Trim(Data("LivingSinceWhen"))
				Reporter.ReportEvent micPass,"LivingSinceWhen data is set","EmployedInCity data is set"
				Browser("cbn Browser").Page("cbn Page").WebEdit("monthlyLivingCostH").Set Trim(Data("MonthlyLivingCost"))			
				Reporter.ReportEvent micPass,"MonthlyLivingCost data is set","MonthlyLivingCost data is set"
			Case "3"
				Browser("cbn Browser").Page("cbn Page").WebEdit("livingsincewhenI").Set Trim(Data("LivingSinceWhen"))
				Reporter.ReportEvent micPass,"LivingSinceWhen data is set","LivingSinceWhen data is set"
				Browser("cbn Browser").Page("cbn Page").WebEdit("monthlyLivingCostI").Set Trim(Data("MonthlyLivingCost"))			
				Reporter.ReportEvent micPass,"MonthlyLivingCost data is set","MonthlyLivingCost data is set"
			End Select
		End If	
		If Data("PhoneNumber") <> "" Then
			Browser("cbn Browser").Page("cbn Page").WebEdit("phoneNumber").Set Trim(Data("PhoneNumber"))
			Reporter.ReportEvent micPass,"PhoneNumber data is set","PhoneNumber data is set"
		End If
			Browser("cbn Browser").Page("cbn Page").Image("OK").Click
			strStep_Desc="Placing" & Data("LoanType")  &"Loan request" 
    	Call FNC_captureScreenShotComponent(true,"Loan details page should filled successfully","Loan details Page is filled succussfully")
    	Reporter.ReportEvent micPass, "Placing" & Data("LoanType")  &"Loan request" , "RequestedAmount is " & "==>" & Data("RequestedAmount")
        If Data("ErrorMessageCode") <> "" Then
			Call FNC_ValidateErrorMessage()
        Else
			Call FNC_Verify_PopUpWarning()
        End If
	End If 
End Function

Function FNC_Summary_directsales()
	If Data("Editon") <> "" Then
		Browser("cbn Browser").Page("cbn Page").Image("Bewerken").Click
           If Dialog("Authentication Required").Exist Then
               While Dialog("Authentication Required").Exist     
              If Dialog("Authentication Required").Exist Then
						Set WshShell = CreateObject("WScript.Shell") 
						WshShell.SendKeys Environment("ClassicIB_UserName")
						WshShell.SendKeys "{TAB}"
						WshShell.SendKeys Environment("ClassicIB_Password")
						WshShell.SendKeys "{TAB}"
						WshShell.SendKeys "{ENTER}"
					End If
               Wend
           End If
		   Call FNC_captureScreenShotComponent(True,"ClassicIB Login is successfull","ClassicIB Login is successfull") 
			Reporter.ReportEvent micPass ,"ClassicIB Login is successfull", "ClassicIB Login is successfull"      
     
		wait 2
		If Data("NewRequestedAmount") <> "" Then
			Browser("cbn Browser").Page("cbn Page").WebEdit("requestedAmount").Set Trim(Data("NewRequestedAmount"))
			Browser("cbn Browser").Page("cbn Page").Image("OK en terug naar overzicht").Click
		wait 2
		End If
	
	End If

	If Browser("cbn Browser").Page("cbn Page").Image("Ok & Versturen").Exist Then ' prive and fliexible
	    Browser("cbn Browser").Page("cbn Page").Image("Ok & Versturen").Click
	    Reporter.ReportEvent micPass, "cbn Browser-Page-Ok & Versturen","cbn Browser-Page-Ok & Versturen"
	ElseIf Browser("Tools").Page("cbn <p>Producten</p>_2").Image("Image").Exist Then
	       Browser("Tools").Page("cbn <p>Producten</p>_2").Image("Image").Click 
	       Reporter.ReportEvent micPass, "Tools-cbn <p>Producten</p>_2-Image","Tools-cbn <p>Producten</p>_2-Image"
	ElseIf Browser("Tools").Page("cbn <p>Producten</p>_2").Image("Image_2").Exist Then
	       Browser("Tools").Page("cbn <p>Producten</p>_2").Image("Image_2").Click
	       Reporter.ReportEvent micPass, "Tools-cbn <p>Producten</p>_2-Image_2","Tools-cbn <p>Producten</p>_2-Image_2"
	ElseIf Browser("Foutmelding").Page("cbn Studentenlimiet").Image("Ok & Versturen").Exist Then ' student
	       Browser("Foutmelding").Page("cbn Studentenlimiet").Image("Ok & Versturen").Click ' student
	       Reporter.ReportEvent micPass, "Foutmelding-cbn Studentenlimiet-Ok & Versturen","Foutmelding-cbn Studentenlimiet-Ok & Versturen"
	End If
	
	wait 2
	Call FNC_ValidateErrorMessage()
	Wait 2

If Browser("cbn Browser").Page("cbn Page").Image("OK").Exist Then
	Browser("cbn Browser").Page("cbn Page").Image("OK").Click
	Browser("cbn Browser").Page("cbn Page").Sync
ElseIf Browser("Foutmelding").Page("cbn Studentenlimiet").Image("OK").Exist Then
	Browser("Foutmelding").Page("cbn Studentenlimiet").Image("OK").Exist
	Reporter.ReportEvent micPass, "Sluiten Button is disabled for few seconds", "Sluiten Button is disabled for few seconds"
End IF	
     If Dialog("Opening Kredietovereenkomst_fl").Exist Then
        While Dialog("Opening Kredietovereenkomst_fl").Exist     
           If Dialog("Opening Kredietovereenkomst_fl").Exist Then
				Set WshShell = CreateObject("WScript.Shell") 
				WshShell.SendKeys "{ENTER}"
				WshShell.SendKeys "{TAB}"
				WshShell.SendKeys "{ENTER}"
			 End If
        Wend 
        Call FNC_captureScreenShotComponent(true,"PDF File should be generated and saved properly","PDF File is generated and saved properly")
     	Reporter.ReportEvent micPass,"PDF File should be generated and saved properly", "PDF File is generated and saved properly"
     	   Else 
     	Call FNC_captureScreenShotComponent(false,"PDF File should be generated and saved properly", "PDF File is not generated and saved properly")
     	Reporter.ReportEvent micFail,"PDF File should be generated and saved properly","PDF File is not generated and saved properly"    	  
    End If
End Function

Function FNC_CancelFromStatusAanvragen()
 If Browser("cbn Browser").Page("cbn Page").Link("Beheer").Exist then
    	Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
	If Dialog("Authentication Required").Exist Then
        While Dialog("Authentication Required").Exist     
           If Dialog("Authentication Required").Exist Then
				Set WshShell = CreateObject("WScript.Shell") 
				WshShell.SendKeys Environment("ClassicIB_UserName")
				WshShell.SendKeys "{TAB}"
				WshShell.SendKeys Environment("ClassicIB_Password")
				WshShell.SendKeys "{TAB}"
				WshShell.SendKeys "{ENTER}"
			End If
        Wend
    End If
		   Call FNC_captureScreenShotComponent(True,"ClassicIB Login is successfull","ClassicIB Login is successfull") 
		   Reporter.ReportEvent micPass, "ClassicIB Login is successfull", "ClassicIB Login is successfull"      
wait 3
	   
	If Browser("cbn Browser").Page("cbn Page").WebElement("Beheer").Exist Then
    wait 2

	   If Browser("cbn Browser").Page("cbn Page").Link("Lopende aanvragen").Exist Then 'flexible and personal
	      Browser("cbn Browser").Page("cbn Page").Link("Lopende aanvragen").Click
	   ElseIf Browser("Beheer").Page("Beheer").Link("Lopende aanvragen").Exist Then
        	Browser("Beheer").Page("Beheer").Link("Lopende aanvragen").Click ' prive
       End If 	
        wait 3
		Set objTable = Browser("cbn Browser").Page("cbn Page").WebTable("Lopende aanvragen leningen")
		rowValues = Data("TableColumnValues")
	    columnNames = Data("TableColumnNames")	
		If FNC_WebTable_Event(objTable,1,columnNames,rowValues,"Link","6","","") <> "" Then
			Call FNC_captureScreenShotComponent(true,"The order should be displayed in Status aanvraag", "the order is displayed in Status aanvraag")
			Reporter.ReportEvent micPass, "The order should be displayed in Status aanvraag", "the order is displayed in Status aanvraag"
		Else	
			Call FNC_captureScreenShotComponent(false,"The order should be displayed in Status aanvraag", "The order is not displayed in Status aanvraag")
			Reporter.ReportEvent micFail, "The order should be displayed in Status aanvraag", "The order is not displayed in Status aanvraag"
		End If	
    End If
End If
'##### below is Student code ####
If Data("LoanType") = "student" Then
	If Browser("Foutmelding").Page("cbn Producten aanvragen").Link("Beheer").Exist Then
      Browser("Foutmelding").Page("cbn Producten aanvragen").Link("Beheer").Click
      wait 3
      Browser("Foutmelding").Page("Bankieren - cbn_3").Link("Lopende aanvragen").Click
	  wait 3
	   Set objTable = Browser("Foutmelding").Page("cbn Status aanvraag").WebTable("Lopende aanvragen leningen")
		rowValues = Data("TableColumnValues")
	    columnNames = Data("TableColumnNames")	
		If FNC_WebTable_Event(objTable,1,columnNames,rowValues,"Link","6","","") <> "" Then
			Call FNC_captureScreenShotComponent(true,"The order should be displayed in Status aanvraag", "the order is displayed in Status aanvraag")
			Reporter.ReportEvent micPass, "The order should be displayed in Status aanvraag", "the order is displayed in Status aanvraag"
		Else	
			Call FNC_captureScreenShotComponent(false,"The order should be displayed in Status aanvraag", "The order is not displayed in Status aanvraag")
			Reporter.ReportEvent micFail, "The order should be displayed in Status aanvraag", "The order is not displayed in Status aanvraag"
		End If	
	End If 
End If
'##### above Student code ####
End Function

Function FNC_Validate_Mouseovercontent()
	Dim Rownumber
	Rownumber = Trim(Data("Rownumber"))
	Set Obj=Browser("cbn Browser").Page("cbn Page").WebTable(""&Trim(Data("TableName"))&"")
	mouseoverdata=(Browser("cbn Browser").Page("cbn Page").WebTable(""&Trim(Data("TableName"))&"").GetCellData(Rownumber,1))
    DataMatch = False
	If InStr(1,MouseOverData,Trim(Data("Mouseovercontent")),Vbtextcompare) > 0 Then			
			DataMatch = True
		Else
			DataMatch = False
	
	End If
	If DataMatch = True Then
   	   Reporter.ReportEvent micPass, MouseOverData &"AT "& Rownumber &"of Table" & Trim(Data("TableName")), "Validate_Mouseovercontent" &Trim(Data("Mouseovercontent"))
    Else
	  Reporter.ReportEvent micFail, "Validate_Mouseovercontent==>" &MouseOverData, "Validate_Mouseovercontent==>" & Trim(Data("Mouseovercontent"))
   End If	
End Function

Function FNC_ValidateErrorMessage()
	Dim errActual,errDescription
	
	If Browser("cbn Browser").Page("cbn Page").Image("Error Message").Exist Then
		errActual = Browser("cbn Browser").Page("cbn Page").Image("Error Message").GetROProperty("alt")
			If Trim(UCase(errActual)) = Trim(UCase(Data("ErrorMessageCode"))) Then
			Reporter.ReportEvent micPass,"Error Validation==>",errActual & " has occured which is as expected"
		Else
			
			Reporter.ReportEvent micFail,"Error Validation==>",errActual & " has occured which is not as expected"
		End If
	End If	
End Function

'Function to Validate the PopUp Window.
Function FNC_Verify_PopUpWarning()
   Dim ActualErrDescription
   
	Wait 5	   
   ActualErrDescription=FNC_Trimmer(Browser("cbn Browser").GetDialogText)
   If Trim(UCase(ActualErrDescription)) = Trim(UCase(FNC_Trimmer(Data("PoPUpErr")))) Then
	  Reporter.ReportEvent micPass, "Error Message==>" &Trim(Data("PoPUpErr")), "Actual Error Description==>" &ActualErrDescription
	  Browser("cbn Browser").HandleDialog micOK   	  
   Else
  
	  Reporter.ReportEvent micFail, "Error Message==>" &Trim(Data("PoPUpErr")), "Actual Error Description==>" &ActualErrDescription
   End If
End Function

'Function to perform an event action on the webtable
Function FNC_WebTable_Event(objTable,rowHearder,columnNames,rowValues,objClass,objCol,GetRowData,rowDataValues)
	ColIndx = ""
	DataMatch = False
	arrcolumnNames = Split(columnNames,";")
	arrRowValues = Split(rowValues,";")
	columnCount = objTable.columnCount(1)
	rowCount = objTable.RowCount	
	For Nm = 0 To UBound(arrcolumnNames)
		For col = 1 To ColumnCount
			colName = objTable.GetCellData(rowHearder,col)
			If UCase(Trim(colName)) = UCase(Trim(arrcolumnNames(Nm))) Then
				ColIndx = ColIndx & ";" & col
				Exit For
			End If
		Next
	Next
	ColIndx = Mid(ColIndx,2,Len(ColIndx))
	arrColIndx = Split(ColIndx,";")
	For iRow = 2 To rowCount
		For iCol = 0 To UBound(arrColIndx)
			If iCol = 0 Then
				lenVal = Len(arrRowValues(iCol))
				rowData = Mid(objTable.GetCellData(iRow, arrColIndx(iCol)),1,lenVal)
			Else
				rowData = Trim(objTable.GetCellData(iRow, arrColIndx(iCol)))
			End If
			If FNC_Trimmer(rowData) = FNC_Trimmer(arrRowValues(iCol)) Then
				DataMatch = True
			Else
				DataMatch = False
				Exit For
			End If
		Next
		If DataMatch = True Then
			RowNumber = iRow
			Exit For
		End If
	Next
	FNC_WebTable_Event = RowNumber
	If GetRowData <> "" Then
		arrGetRowData = Split(GetRowData,";")
		For irow = 0 To UBound(arrGetRowData)
			For col = 1 To ColumnCount
				If UCase(Trim(objTable.GetCellData(rowHearder,col))) = UCase(Trim(arrGetRowData(irow))) Then
					dataColIndx = dataColIndx & ";" & col
					Exit For
				End If
			Next
		Next
		dataColIndx = Mid(dataColIndx,2,Len(dataColIndx))
		arrdataColIndx = Split(dataColIndx,";")
		For idx = 0 To UBound(arrdataColIndx)
			rowDataValues = rowDataValues & ";" & objTable.GetCellData(RowNumber, arrdataColIndx(idx))
		Next
		rowDataValues = Mid(rowDataValues,2,Len(rowDataValues))
	End If
	'Link Click
	If objClass <> "" and objCol <> ""  Then
		Set WebObj = objTable.ChildItem(RowNumber, objCol, objClass, 0)
		Select Case objClass
			Case "WebCheckBox"
				WebObj.Set "ON"
			Case "Link","Image","Button","WebElement"
				WebObj.Click
			Case "WebList"
				WebObj.Select Data("List_Value")			
		End Select
		wait 2
	End If
End Function

Function FNC_Trimmer(strKeyword)
	strKeyword=Replace(strKeyword,vbNewLine,"")
	strKeyword=Replace(strKeyword,vblf,"")
	strKeyword=Replace(strKeyword,VbCrLf,"")
	strKeyword=Replace(strKeyword,VbCr,"")
	strKeyword=Trim(strKeyword)
	FNC_Trimmer=strKeyword
End Function

Function FNC_Sluiten_Button()
	If Browser("cbn Browser").Page("cbn Page").Image("sluiten").Exist Then
		Call FNC_captureScreenShotComponent(true,"SluitenButton should display successfully", "SluitenButton is displayed successfully")
		Reporter.ReportEvent micPass, "SluitenButton-->SluitenButton should display successfully", "SluitenButton is displayed successfully"
	Else
		Call FNC_captureScreenShotComponent(false,"SluitenButton should display successfully", "SluitenButton is not displayed")
		Reporter.ReportEvent micFail, "SluitenButton-->SluitenButton should display successfully", "SluitenButton is not displayed"

	End If
Browser("cbn Browser").Page("cbn Page").Image("sluiten").Click
Wait 1
	If Browser("cbn Browser").Page("cbn Page").WebElement("Producten aanvragen").Exist Then
		Call FNC_captureScreenShotComponent(true,"SluitenButton should clicked successfully", "SluitenButton is clicked successfully")
		Reporter.ReportEvent micPass, "SluitenButton Click-->SluitenButton should clicked successfully", "SluitenButton is clicked successfully"
	Else
		Call FNC_captureScreenShotComponent(false,"SluitenButton should clicked successfully", "SluitenButton is not clicked")
		Reporter.ReportEvent micFail, "SluitenButton Click-->SluitenButton should clicked successfully", "SluitenButton is not clicked"
	End If
End Function

Function FNC_ValidateCentralPrinting ()
	
	     If Browser("cbn Browser").Page("cbn Page").Link("Beheer").Exist Then
	     Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
	      wait 3
		 Browser("cbn Browser").Page("cbn Page").Link("Lopende aanvragen").Click
		 Call FNC_captureScreenShotComponent(true,"Lopende aanvragen clicked", "Lopende aanvragen clicked")
		Reporter.ReportEvent micPass, "Lopende aanvragen clicked", "Lopende aanvragen clicked"
	End If
			 If  Browser("cbn Browser").Page("cbn Page").Link("Per post ontvangen").Exist Then
		 Browser("cbn Browser").Page("cbn Page").Link("Per post ontvangen").Click
		 Call FNC_captureScreenShotComponent(true,"Per post ontvangen clicked", "Per post ontvangenn clicked")
		 Reporter.ReportEvent micPass, "Per post ontvangen clicked", "Per post ontvangen clicked"
	    End If
		Browser("cbn Browser").Page("cbn Page").Sync

		If Browser("cbn Browser").Page("cbn Page").WebElement("Lopende aanvragen leningen").Exist Then
		  Call FNC_captureScreenShotComponent(true,"Central Printing validation should work successfully","Central Printing worked successfully")
		  Reporter.ReportEvent micPass, "Central Printing-->Central Printing validation should work successfully", "Central Printing worked successfully"
		Else
		Call FNC_captureScreenShotComponent(false,"Central Printing validation should work successfully","Central Printing is not worked succussfully")
		 Reporter.ReportEvent micFail, "Central Printing-->Central Printing validation should work successfully", "Central Printing is not worked succussfully"
		End If
End Function

Function FNC_Place_StudentLoan()
	Dim StrAllItems
	If Browser("Foutmelding").Page("cbn Studentenlimiet").WebElement("Studentenlimiet").Exist Then
		    	Reporter.ReportEvent micPass, "Student limit page exists", "Student limit page exists"
    	 If  Data("EducationType") <> "" Then 
    	 	 Browser("Foutmelding").Page("cbn Studentenlimiet").WebRadioGroup("Education").Select Trim(Data("EducationType"))
	   	 	 Reporter.ReportEvent micPass, "educationType==>" &Data("EducationType"), "educationType==>" &Data("EducationType")
    	 	Select Case Trim(Data("EducationType"))
    	 		Case "01"
    	 				Browser("Foutmelding").Page("cbn Studentenlimiet").WebRadioGroup("FinancialAssistance").Select Lcase(Trim(Data("FinanceIBGHW")))
						Reporter.ReportEvent micPass, "FinanceIBGHW==>" &Data("FinanceIBGHW"), "FinanceIBGHW==>" &Data("FinanceIBGHW")   	 				
						Browser("Foutmelding").Page("cbn Studentenlimiet").WebEdit("StudentLoan").Set Trim(Data("DebtIBGHW"))
						Reporter.ReportEvent micPass, "DebtIBGHW==>" &Data("DebtIBGHW"), "DebtIBGHW==>" &Data("DebtIBGHW")
    	 		Case "02" or "03"
    	 				Browser("Foutmelding").Page("cbn Studentenlimiet").WebRadioGroup("FinancialAssistance").Select Lcase(Trim(Data("FinanceIBGHW")))
    	 				Reporter.ReportEvent micPass, "FinanceIBGHW==>" &Data("FinanceIBGHW"), "FinanceIBGHW==>" &Data("FinanceIBGHW")
    	 				Browser("Foutmelding").Page("cbn Studentenlimiet").WebEdit("StudentLoan").Set Trim(Data("DebtIBGHW"))    	 			
    	 				Reporter.ReportEvent micPass, "DebtIBGHW==>" &Data("DebtIBGHW"), "DebtIBGHW==>" &Data("DebtIBGHW")
    	 	End Select
    	End If

			StrAllItems=Split((Browser("Foutmelding").Page("cbn Studentenlimiet").WebList("ContractNumber").GetRoproperty("all items")),";")
			Browser("Foutmelding").Page("cbn Studentenlimiet").WebList("ContractNumber").Select StrAllItems(1)
			Reporter.ReportEvent micPass, "Contract Number is selected", "Contract Number is selected"
			
		If Data("RequestedAmount") <> "" Then
			Browser("Foutmelding").Page("cbn Studentenlimiet").WebEdit("MaximumLimit").Set Trim(Data("RequestedAmount"))
			Reporter.ReportEvent micPass, "RequestedAmount==>" &Data("RequestedAmount"), "RequestedAmount==>" &Data("RequestedAmount")
		End If
		
		If Data("Goal") <> "" Then
			Browser("Foutmelding").Page("cbn Studentenlimiet").WebList("Goal").Select Trim(Data("Goal"))
			Reporter.ReportEvent micPass, "Goal==>" &Data("Goal"), "Goal==>" &Data("Goal")
		End If
		
		If Data("PhoneNumber") <> "" Then
			Browser("Foutmelding").Page("cbn Studentenlimiet").WebEdit("TelePhone").Set Trim(Data("PhoneNumber"))
			Reporter.ReportEvent micPass, "Phone Number==>" &Data("PhoneNumber"), "Phone Number==>" &Data("PhoneNumber")
		End If
			Browser("Foutmelding").Page("cbn Studentenlimiet").Image("OK").Click
			Call FNC_captureScreenShotComponent(True,"Student loan form is filled","Student loan form is filled")
    		Reporter.ReportEvent micPass, "Student Loan request has been placed", "RequestedAmount is " & "==>" & Data("RequestedAmount")
        Call FNC_ValidateErrorMessage()
	End If
End Function

'#######################################<--WRIST-->#############################################
Function FNC_BalanceThroughSMS()
	
	URL = Data("URL")
    SystemUtil.Run "iexplore.exe",URL,"","","3"
    if Browser("Browser").Page("Page").WebElement("Balance").Exist Then
    	Value = Browser("Browser").Page("Page").WebElement("Balance").GetROProperty("innertext")
    	ReturnCode = Mid(Value,12,2)
    	Balance = Mid(Value,23,6)
    	Environment("Balance") = Balance
		Call FNC_captureScreenShotComponent(True,"BalanceThroughSMS should be displayed","BalanceThroughSMS is displayed") 
	Else 
		Call FNC_captureScreenShotComponent(False,"BalanceThroughSMS should be displayed","BalanceThroughSMS failed to display") 
   End If   
		Browser("Browser").Close		

End Function

Function FNC_VerifyBalance()
	Dim BasePage, objAcct, AccountList, AcctIdx, AcctTitle, AcctText
	SetCurrentRowForComponent TestCase_ID, arrTestData_Reference(1)
	Wait 0,500
	Browser("cbn Browser").Refresh
	Wait 2,500
	Set BasePage = Browser("cbn Browser").Page("cbn Page")
	Set objAcct = Description.Create() 
	objAcct("micClass").Value = "WebElement"
	objAcct("class").Value = "mcf-subcontent mcf-account mcf-tl mcf-apub" 
	objAcct("html tag").Value = "LI"
	Wait 2,500
	AccountList = BasePage.ChildObjects(objAcct).Count
	For AcctIdx = 0 To AccountList-1
		AcctTitle = BasePage.ChildObjects(objAcct)(AcctIdx).GetROProperty("title")
		AcctText = BasePage.ChildObjects(objAcct)(AcctIdx).GetROProperty("innertext")		
		If Instr(1, AcctText,Data("SearchAccountNumber"), vbTextCompare) > 0 Then
			Amount = Mid(split(AcctText,",")(0),2)&","&Left(split(AcctText,",")(1),2)
			If Trim(Amount) = Environment("Balance") Then
				Call FNC_captureScreenShotComponent(True,"VerifyBalance should be displayed","VerifyBalance should is displayed") 
				Reporter.ReportEvent micPass, "VerifyBalance"&Environment("Balance"), "Amount"&Amount
				Exit For
			Else
				Call FNC_captureScreenShotComponent(False,"VerifyBalance should be displayed","VerifyBalance should is displayed") 
				Reporter.ReportEvent micFail, "VerifyBalance"&Environment("Balance"), "Amount"&Amount
			End If
		End If
	Next
End Function 

Function FNC_ValidateMutationAmount()
	If Browser("cbn Browser").Page("cbn Page").WebElement("Mijn rekeningen").Exist Then
		 Set BasePage = Browser("Rekeningen Overzicht").Page("Rekeningen Overzicht") 
		 Call FNC_captureScreenShotComponent(True,"Mijn rekeningen exists","Mijn rekeningen exists")
    	Reporter.ReportEvent micPass, "Mijn rekeningen exists", "Mijn rekeningen exists"
    Else
    	Call FNC_captureScreenShotComponent(False,"Mijn rekeningen does not exists","Mijn rekeningen does not exists")
    	Reporter.ReportEvent micFail, "Mijn rekeningen does not exists", "Mijn rekeningen does not exists"
	End If
	Set objAcct = Description.Create() 
	objAcct("micClass").Value = "WebElement"
	objAcct("class").Value = "mcf-subcontent mcf-account mcf-tl mcf-apub" 
	objAcct("html tag").Value = "LI"
	Wait 2,500
	AccountList = BasePage.ChildObjects(objAcct).Count
	For AcctIdx = 0 To AccountList-1
		AcctTitle = BasePage.ChildObjects(objAcct)(AcctIdx).GetROProperty("title")
		AcctText = BasePage.ChildObjects(objAcct)(AcctIdx).GetROProperty("innertext")
		If AcctTitle = Data("OverviewType") and Instr(1, AcctText,Data("SearchAccountNumber"), vbTextCompare) > 0 Then
			objAcct("innertext").Value = AcctText
            Wait 2,500
			BasePage.WebElement(objAcct).Click
			Wait 5
			Exit For
		End If
	Next
	
	If Browser("Tools").Page("Bij en Afschrijvingen").WebElement("Amount").Exist Then
		Amount = Browser("Tools").Page("Bij en Afschrijvingen").WebElement("Amount").GetROProperty("innertext")
	End If
	
	If Environment("Amount") = Trim(Replace(Amount,"€","")) Then 
		Call FNC_captureScreenShotComponent(True,"Amount matched successfully","Amount matched successfully")
    	Reporter.ReportEvent micPass, "Amount matched successfully", "Amount matched successfully"
    Else
		Call FNC_captureScreenShotComponent(True,"Amount matched failed","Amount matched failed")
    	Reporter.ReportEvent micPass, "Amount matched failed", "Amount matched failed"
	End If
End Function
'#######################################<--End of WRIST-->#############################################

'-------------------------------------------------- E-Archive ---------------------------------------

'Function to make payment through Overboeking
Function FNC_Overboeking_Above_Limit()
            Set wshShell = CreateObject("WScript.Shell")
            Browser("cbn Browser").Page("cbn Page").WebElement("nieuwe overboeking").Click
            wait 2
            Browser("Overboeken").Page("Overboeken").WebEdit("amount-amountTotal_edit").Set Data("minPrice")
            Browser("Overboeken").Page("Overboeken").WebEdit("nameBeneficiary").Set Data("Land")
            Browser("Overboeken").Page("Overboeken").WebEdit("accountNumberBeneficiary").Set Data("SearchAccountNumber")
            Browser("Overboeken").Page("Overboeken").WebEdit("transferDescription").Set Data("Land")
            Browser("Overboeken").Page("Overboeken").WebButton("verder").Click
            Browser("Overboeken").Page("Overboeken").WebEdit("decimals-amountTotal").Click
            wshShell.SendKeys "{DELETE}"
            wshShell.SendKeys "{DELETE}"
			Wait 10
		If Browser("Overboeken").Page("Overboeken").WebElement("Extra controle").Exist Then
            Call FNC_captureScreenShotComponent(true,"Overboeken should be displayed","Overboeken is dispalyed")
        Else
            Call FNC_captureScreenShotComponent(false,"Overboeken should be displayed","Overboeken is not dispalyed")
            wait 2
            ED1SignOnCode = Browser("Overboeken").Page("Overboeken").WebElement("SignOn_Code").GetROProperty("innertext")
            SystemUtil.Run "iexplore.exe",Environment("ClassicIB_ED1_Simulator_URL"),"","","3"
            Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").Sync
            Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("AccountNumber").Set Data("AccountNumber")
            Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("SequenceNumber").Set Data("CardNumber")
            Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("Challenge").Set ED1SignOnCode
            Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebButton("GenerateResponse").Click
            ED1_Response = Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebElement("ED1_Response").GetROProperty("innertext")
            ED1_SignONResponse = Mid(ED1_Response,4,6)
            Browser("Overboeken").Page("Overboeken").WebEdit("firstResponse").Set ED1_SignONResponse
            Browser("Overboeken").Page("Overboeken").WebButton("volgende").Click
            Browser("E.dentifier-1 simulator").Close
        End If
            Set wshShell = Nothing 
End Function

Function FNC_Sign_Basket3()
    Dim ED1SignOnCode, ED1_SignONResponse
    If Dialog("Windows Security").Exist Then
       While Dialog("Windows Security").Exist
		Dialog("Windows Security").WinEdit("UserName").Set Environment("ClassicIB_UserName")
        Dialog("Windows Security").WinEdit("Password").SetSecure Environment("ClassicIB_Password")
        Dialog("Windows Security").WinButton("OK").Click
        wait 0,500
       Wend
    End If
    If Browser("Actielijst").Page("Actielijst").WebElement("Takenlijst").Exist Then
     	If Data("SignOnStocks") = "ALL" Then
            Browser("Actielijst").Page("Actielijst").WebCheckBox("SignON_WebCheckBox").Set "on"
            Browser("Actielijst").Page("Actielijst").WebButton("alles selecteren en verzenden").Click
            Browser("Actielijst").Page("Actielijst").WebButton("verzenden").WaitProperty "visible",True,10000
        Else
            Set objTable = Browser("Actielijst").Page("Actielijst").WebTable("Naam")
            Call FNC_WebTable_Event(objTable,1,"Naam",Data("FundName"),"WebCheckBox",1,"","")
            Browser("Actielijst").Page("Actielijst").WebButton("geselecteerde taken verzenden").Click
        End If
    End If
    
   If Browser("Overboeken").Page("Overboeken").WebElement("Samenvatting overboeking").Exist Then
        Reporter.ReportEvent micPass, "Takenlijst (samenvatting) should be displayed", "Takenlijst (samenvatting) is dispalyed"
        If Browser("Overboeken").Page("Overboeken").Exist Then
            wait 2
            ED1SignOnCode = Browser("Tools").Page("Overboeken").WebElement("sign").GetROProperty("innertext")
            SystemUtil.Run "iexplore.exe",Environment("ClassicIB_ED1_Simulator_URL"),"","","3"
            Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").Sync
            Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("AccountNumber").Set Data("AccountNumber")
            Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("SequenceNumber").Set Data("CardNumber")
            Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("Challenge").Set ED1SignOnCode
            Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebButton("GenerateResponse").Click
            ED1_Response = Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebElement("ED1_Response").GetROProperty("innertext")
            wait 2
            ED1_SignONResponse = Mid(ED1_Response,4,6)
            Browser("E.dentifier-1 simulator").Close
            Wait 1
            Browser("Overboeken").Page("Overboeken").WebEdit("response").Set ED1_SignONResponse    
          Browser("Overboeken").Page("Overboeken").WebElement("Verzenden").Click
            Wait 3
            If Browser("Overboeken").Page("Overboeken").Link("Rekeningen").Exist Then
            Browser("Overboeken").Page("Overboeken").Link("Rekeningen").Click
            Else
            Browser("cbn Browser").Page("cbn Page").Link("Rekeningen").Click
            End If 
            If Dialog("Windows Security").Exist Then
            While Dialog("Windows Security").Exist
               Dialog("Windows Security").WinEdit("UserName").Set Environment("ClassicIB_UserName")
            Dialog("Windows Security").WinEdit("Password").Set Environment("ClassicIB_Password")
            Dialog("Windows Security").WinButton("OK").Click
            wait 0,500
            Wend
            End If
            Wait 4
            Browser("Rekeningen Overzicht").Refresh
            If Dialog("Windows Security").Exist Then
            While Dialog("Windows Security").Exist
               Dialog("Windows Security").WinEdit("UserName").Set Environment("ClassicIB_UserName")
            Dialog("Windows Security").WinEdit("Password").Set Environment("ClassicIB_Password")
            Dialog("Windows Security").WinButton("OK").Click
            wait 0,500
            Wend
            End If
            Wait 7
            If GetAccountCount > 0 Then
                Call FNC_captureScreenShotComponent(true,"Mijn rekeningen Page should open successfully","Mijn rekeningen Page is opened succussfully")            
            Else
                Call FNC_captureScreenShotComponent(false,"Mijn rekeningen Page should open successfully","Mijn rekeningen Page is opened succussfully")
            End If
        End If
     End If
    If Browser("Actielijst").Page("Actielijst").WebElement("Takenlijst (samenvatting)").Exist Then
        Reporter.ReportEvent micPass, "Takenlijst (samenvatting) should be displayed", "Takenlijst (samenvatting) is dispalyed"
        Browser("Actielijst").Page("Actielijst").WebButton("verzenden").Click
        Browser("Actielijst").Page("Actielijst").WebElement("Opdracht verzenden").WaitProperty "visible", True, 15000
        If Browser("Actielijst").Page("Actielijst").WebElement("Opdracht verzenden").Exist Then
            Wait 2
            ED1SignOnCode = Browser("Actielijst").Page("Actielijst").WebElement("sign").GetROProperty("innertext")
            SystemUtil.Run "iexplore.exe",Environment("ClassicIB_ED1_Simulator_URL"),"","","3"
            Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").Sync
            Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("AccountNumber").Set Data("AccountNumber")
            Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("SequenceNumber").Set Data("CardNumber")
            Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("Challenge").Set ED1SignOnCode
            Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebButton("GenerateResponse").Click
            ED1_Response = Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebElement("ED1_Response").GetROProperty("innertext")
            wait 2
            ED1_SignONResponse = Mid(ED1_Response,4,6)
            Browser("E.dentifier-1 simulator").Close
            Wait 1
            Browser("Actielijst").Page("Actielijst").WebEdit("response").Set ED1_SignONResponse                    
            Browser("Actielijst").Page("Actielijst").WebElement("Verzenden").Click
        
            Wait 3
            Browser("cbn Browser").Page("cbn Page").Link("Rekeningen").Click
            If Dialog("Windows Security").Exist Then
            While Dialog("Windows Security").Exist
               Dialog("Windows Security").WinEdit("UserName").Set Environment("ClassicIB_UserName")
            Dialog("Windows Security").WinEdit("Password").Set Environment("ClassicIB_Password")
            Dialog("Windows Security").WinButton("OK").Click
            wait 0,500
            Wend
            End If            
            Wait 4
            Browser("Rekeningen Overzicht").Refresh
            If Dialog("Windows Security").Exist Then
            While Dialog("Windows Security").Exist
               Dialog("Windows Security").WinEdit("UserName").Set Environment("ClassicIB_UserName")
            Dialog("Windows Security").WinEdit("Password").Set Environment("ClassicIB_Password")
            Dialog("Windows Security").WinButton("OK").Click
            wait 0,500
            Wend
            End If
            Wait 7
            If GetAccountCount > 0 Then        
                Reporter.ReportEvent micPass, "Mijn rekeningen Page should open successfully", "Mijn rekeningen Page is opened succussfully"
            Else
                Reporter.ReportEvent micFail, "Mijn rekeningen Page should open successfully", "Mijn rekeningen Page is not opened succussfully"
        End If
     End If
    End If
   SystemUtil.CloseProcessByName("firefox.exe")
End Function

Function FNC_Bankmail_DSnA()
        Browser("cbn Browser").Page("cbn Page").Link("Bankmail").Click
        wait 4
        Browser("Bankmail").Page("Bankmail").WebElement("Nieuw Bericht").Click
        wait 0,500
        Browser("Bankmail").Page("Bankmail").WebEdit("bankmail-MessageSelectSubjectO").Set("Sample Text")
        Browser("Bankmail").Page("Bankmail").WebEdit("bankmail-MessageContent").Set("Sample Text")
        Browser("Bankmail").Page("Bankmail").WebButton("Bericht versturen").Click
        wait 2
        Browser("Bankmail").Page("Bankmail").WebElement("Verzonden berichten").Click
    If Browser("Bankmail").Page("Bankmail").WebElement("DSA_Element").Exist Then
        Call FNC_captureScreenShotComponent(true,"Record should be available under Verzonden berichten","The record is available under Verzonden berichten")
    Else
        Call FNC_captureScreenShotComponent(true,"Record should be available under Verzonden berichten","The record is not available under Verzonden berichten")
    End If    
        Browser("Bankmail").Close
End Function

'Function to perform an event action on the webtable
Function FNC_WebTable_Event(objTable,rowHearder,columnNames,rowValues,objClass,objCol,GetRowData,rowDataValues)
    ColIndx = ""
    DataMatch = False
    arrcolumnNames = Split(columnNames,";")
    arrRowValues = Split(rowValues,";")
    columnCount = objTable.columnCount(1)
    rowCount = objTable.RowCount    
    For Nm = 0 To UBound(arrcolumnNames)
        For col = 1 To ColumnCount
            colName = objTable.GetCellData(rowHearder,col)
            If UCase(Trim(colName)) = UCase(Trim(arrcolumnNames(Nm))) Then
                ColIndx = ColIndx & ";" & col
                Exit For
            End If
        Next
    Next
    ColIndx = Mid(ColIndx,2,Len(ColIndx))
    arrColIndx = Split(ColIndx,";")
    For iRow = 2 To rowCount
        For iCol = 0 To UBound(arrColIndx)
            If iCol = 0 Then
                lenVal = Len(arrRowValues(iCol))
                rowData = Mid(objTable.GetCellData(iRow, arrColIndx(iCol)),1,lenVal)
            Else
                rowData = Trim(objTable.GetCellData(iRow, arrColIndx(iCol)))
            End If
            If Trimmer(rowData) = Trimmer(arrRowValues(iCol)) Then
                DataMatch = True
            Else
                DataMatch = False
                Exit For
            End If
        Next
        If DataMatch = True Then
            RowNumber = iRow
            Exit For
        End If
    Next
    WebTable_Event = RowNumber
    If GetRowData <> "" Then
        arrGetRowData = Split(GetRowData,";")
        For irow = 0 To UBound(arrGetRowData)
            For col = 1 To ColumnCount
                If UCase(Trim(objTable.GetCellData(rowHearder,col))) = UCase(Trim(arrGetRowData(irow))) Then
                    dataColIndx = dataColIndx & ";" & col
                    Exit For
                End If
            Next
        Next
        dataColIndx = Mid(dataColIndx,2,Len(dataColIndx))
        arrdataColIndx = Split(dataColIndx,";")
        For idx = 0 To UBound(arrdataColIndx)
            rowDataValues = rowDataValues & ";" & objTable.GetCellData(RowNumber, arrdataColIndx(idx))
        Next
        rowDataValues = Mid(rowDataValues,2,Len(rowDataValues))
    End If
    'Link Click
    If objClass <> "" and objCol <> ""  Then
        Set WebObj = objTable.ChildItem(RowNumber, objCol, objClass, 0)
        Select Case objClass
            Case "WebCheckBox"
                WebObj.Set "ON"
            Case "Link","Image","Button","WebElement"
                WebObj.Click
            Case "WebList"
                WebObj.Select Data("List_Value")            
                
        End Select
        wait 1,500
    End If
End Function
'-------------------------------------------------- End of E-Archive -----------------------------------------------------
'***********************************************   IBOA ***************************************************************************************************************************
'Function to navigate to the customer overview screen
Function FNC_Navigate_CustomerOverview()
	Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
	wait 5
	If Browser("Beheer").Page("Beheer").WebElement("Beheer").Exist Then
		Browser("Beheer").Page("Beheer").Link("Al uw producten op een").Click
	End If
	Browser("cbn Browser").Page("cbn Page").WebElement("Mijn overzicht").WaitProperty "visible",True,15000
	If Browser("cbn Browser").Page("cbn Page").WebElement("Mijn overzicht").Exist Then
		Call FNC_captureScreenShotComponent(true,"Mijn overzicht Page should open successfully","Mijn overzicht Page is opened succussfully") 	
	Else
		Call FNC_captureScreenShotComponent(false,"Mijn overzicht Page should open successfully","Mijn overzicht Page is not opened succussfully") 
	End If
End Function

'Function to navigate Download Financial Page
Function FNC_Navigate_DownloadFinancialPage()
   Dim objTable
   Set objTable = Browser("cbn Browser").Page("cbn Page").WebTable("CustomerViewAccountList")
   If Trim(Data("Rekeningnummer")) <> "" Then
	  rowCustViewAcctList  = FNC_WebTable_Event(objTable,1,"soort;Rekeningnummer",Data("Soort") & ";" & Data("Rekeningnummer"),"","","rekeningnummer;saldo/waarde", rowValues)
   Else 
	  rowCustViewAcctList  = FNC_WebTable_Event(objTable,1,"soort",Data("Soort"),"","","rekeningnummer;saldo/waarde", rowValues)
   End If
   If rowCustViewAcctList <> "" Then
	If UCase(Trim(Data("NavigationType"))) = "LINK" Then
		Set optiesTable = objTable.ChildItem(rowCustViewAcctList,6,"WebTable",0)
		Set optiesLink = optiesTable.ChildItem(3,2,"Link",0)
		optiesLink.click	
	End If
   End If   
   If Browser("cbn Browser").Page("cbn Page").WebElement("Downloaden afschriften").Exist Then		
		call GEN_CreateScreenShot(micPass, "Download transcripts and financial overview Page is opened succussfully")
   Else
		call GEN_CreateScreenShot(micFail, "Download transcripts and financial overview Page is not opened succussfully")
   End If	
End Function

'Function to Validate Fields in Downloaden afschriften en financieel jaaroverzicht Page
Function FNC_DownloadTranscriptsAndFinancialOverview_ValidateFields()
	Dim ActualSelectedProductTypeValue,ExpectedSelectedProductType
	If Browser("cbn Browser").Page("cbn Page").WebElement("Downloaden afschriften").Exist Then
	   If Data("SelectedProductType")<>"" Then
	   	 ActualSelectedProductTypeValue=Browser("cbn Browser").Page("cbn Page").WebList("SelectedProductType").GetROProperty("default value") 
         ExpectedSelectedProductType=Data("SelectedProductType")
         If ActualSelectedProductTypeValue=ExpectedSelectedProductType Then
         	call GEN_CreateScreenShot (micPass, ActualSelectedProductTypeValue)
		 Else
            call GEN_CreateScreenShot (micFail, ActualSelectedProductTypeValue)
		 End If
	   End If
	End If
End Function

'Function to validate PDF download in IBOA
Function FNC_Validate_DownloadPDF()
    Dim objTable
    browserType = Environment("browserType")
    If Browser("cbn Browser").Page("cbn Page").Image("PDF File").Exist Then
      Browser("cbn Browser").Page("cbn Page").Image("PDF File").Click
      Wait 1,500    		
    Else
    Call FNC_captureScreenShotComponent(false,"PDF file is not available","PDF file is not available")      
      Exit Function
    End If
    Select Case UCase(browserType)
	   	 Case"IE"
	   		If Browser("cbn Browser").Dialog("File Download").Exist Then
			   call GEN_CreateScreenShot (micPass, "Pdf document downloaded succesfully")
			   Browser("cbn Browser").Dialog("File Download").WinButton("Cancel").Click
			   Wait 0,500
			   
			ElseIf Browser("cbn Browser").WinObject("Notification").Exist Then
				Browser("cbn Browser").WinObject("Notification").WinButton("Dropdown").Click
				Browser("cbn Browser").WinMenu("ContextMenu").Select "Save as"
				
				Browser("cbn Browser").Dialog("Save As").WaitProperty "visible",True,75000
				If Browser("cbn Browser").Dialog("Save As").Exist Then
					Wait 1,500
					Filepath = "X:\ATAF\Channels_Services\Document\"&TestCase_ID
					Browser("cbn Browser").Dialog("Save As").WinEdit("File name:").Set Filepath
					Browser("cbn Browser").Dialog("Save As").WinButton("Save").Click
					Wait 1,500									
					FileLocation = "X:\ATAF\Channels_Services\Document\"&TestCase_ID&".pdf"
					Set fso=createobject("Scripting.FileSystemObject")					
					Wait 1,500
					If fso.FileExists(FileLocation) or Browser("cbn Browser").WinObject("Notification").Static("Notification bar Text").Exist Then
						call GEN_CreateScreenShot (micPass, "Pdf document downloaded succesfully")
						If fso.FileExists(FileLocation) Then
							fso.DeleteFile(FileLocation)
						End If
	 				Else
						call GEN_CreateScreenShot (micFail, "Pdf document not downloaded succesfully")
					End If
				End If		 
			Else
			   call GEN_CreateScreenShot (micFail, "Pdf document not downloaded succesfully")
			   Exit Function
			End If
		  Case "FIREFOX"
			If Window("Mozilla Firefox").Dialog("Opening").Exist Then
				Window("Mozilla Firefox").Dialog("Opening").Activate
				set mySendKeys = CreateObject("WScript.shell")
				mySendKeys.SendKeys("{DOWN}")
				wait 2
				mySendKeys.SendKeys("{ENTER}")
				wait 2
				Filepath = "X:\ATAF\Channels_Services\Document\" & TEST_SCENARIO_NAME
				Dialog("Enter name of file").WinEdit("File name").Set Filepath
				Wait 1,500	
				wait 2	
				FileLocation = "X:\ATAF\Channels_Services\Document\" & TEST_SCENARIO_NAME & ".PDF"
				Set fso=createobject("Scripting.FileSystemObject")
				If fso.FileExists(FileLocation) Then
				 	fso.DeleteFile(FileLocation)
				End If
				Dialog("Enter name of file").WinButton("Save").Click
				Wait 5
				If fso.FileExists(FileLocation) Then
				 	call GEN_CreateScreenShot (micPass, "Pdf document downloaded succesfully")
				Else
					call GEN_CreateScreenShot (micFail, "Pdf document not downloaded succesfully")
				End If
			End If
		  Case "CHROME"
		  	 Window("Google Chrome").Dialog("Save As").WaitProperty "visible",True,75000
			 If Window("Google Chrome").Dialog("Save As").Exist Then
			 	Wait 1,500
			 	Set objShell = CreateObject("WScript.Shell")				   
				Wait 0,500
				objShell.SendKeys "{DEL}"
				Wait 1
				Filepath = "X:\ATAF\Channels_Services\Document\"&TestCase_ID
				Window("Google Chrome").Dialog("Save As").WinEdit("File name:").Set Filepath
				Wait 1,500									
				FileLocation = "X:\ATAF\Channels_Services\Document\"&TestCase_ID&".pdf"
				Set fso=createobject("Scripting.FileSystemObject")
				If fso.FileExists(FileLocation) Then
				 	fso.DeleteFile(FileLocation)
				End If
				Window("Google Chrome").Dialog("Save As").WinButton("Save").Click
				Wait 1,500
				If fso.FileExists(FileLocation) Then
				 	call GEN_CreateScreenShot (micPass, "Pdf document downloaded succesfully")
				Else
					call GEN_CreateScreenShot (micFail, "Pdf document not downloaded succesfully")
				End If
			 End If		     
	 End Select       
End Function

'Function to enter values in Download Financial Page
Function FNC_EnterValuesInDownloadFinancialPage()
    If Browser("cbn Browser").Page("cbn Page").WebElement("Downloaden afschriften").Exist Then
        If Data("SelectedBusinessContact")<>"" Then
           Browser("cbn Browser").Page("cbn Page").WebList("SelectedBusinessContact").Select Data("SelectedBusinessContact")
        End If
        If Data("SelectedProductType")<>"" Then
           Browser("cbn Browser").Page("cbn Page").WebList("SelectedProductType").Select Data("SelectedProductType")
        End If
        If Data("SelectedDocumentType")<>""Then
            Browser("cbn Browser").Page("cbn Page").WebList("SelectedDocumentType").Select Data("SelectedDocumentType")
        End If
        If Data("SearchCriteria")<>""Then
            Browser("cbn Browser").Page("cbn Page").WebRadioGroup("SearchCriteria").Select Data("SearchCriteria")
        End If
        If Data("FromDay")<>""Then
            Browser("cbn Browser").Page("cbn Page").WebEdit("FromDay_IBOA").Set Data("FromDay")
        End If
        If Data("FromMonth")<>"" Then
            Browser("cbn Browser").Page("cbn Page").WebEdit("FromMonth_IBOA").Set Data("FromMonth")
        End If
        If Data("FromYear")<>"" Then
            Browser("cbn Browser").Page("cbn Page").WebEdit("FromYear_IBOA").Set Data("FromYear")
        End If
        If Data("ToDay")<>"" Then
            Browser("cbn Browser").Page("cbn Page").WebEdit("ToDay_IBOA").Set Data("ToDay")
        End If
        If Data("ToMonth")<>"" Then
            Browser("cbn Browser").Page("cbn Page").WebEdit("ToMonth_IBOA").Set Data("ToMonth")
        End If
        If Data("ToYear")<>"" Then
            Browser("cbn Browser").Page("cbn Page").WebEdit("ToYear_IBOA").Set Data("ToYear")
        End If
        If Data("FinoYear")<>"" Then
            Browser("cbn Browser").Page("cbn Page").WebList("finoYear_IBOA").Select Data("FinoYear")
        End If
        Browser("cbn Browser").Page("cbn Page").Image("OK").Click
		Wait 1,500
        If Browser("cbn Browser").Page("cbn Page").Image("PDF File").Exist Then        
            call GEN_CreateScreenShot (micPass, "PDF File displayed successfully for the product"& " ==> " & Data("SelectedProductType"))
		Else
            call GEN_CreateScreenShot (micFail, "PDF File is not displayed successfully for the product"& " ==> " & Data("SelectedProductType"))
		End If          
    End If
End Function

'Function to Navigate to Download Financial Page via Tools
Function FNC_Navigate_DownloadFinancialPageViaTools()	
	Browser("cbn Browser").Page("cbn Page").Link("Tools").Click	
    Select Case UCase(browserType)
	  Case "IE"
		   If Dialog("Windows Security").Exist Then
		    While Dialog("Windows Security").Exist
		        Dialog("Windows Security").WinEdit("UserName").Set Trim(Data("ClassicIB_UserName"))
			    Dialog("Windows Security").WinEdit("Password").SetSecure Trim(Data("ClassicIB_Password"))
			    Dialog("Windows Security").WinButton("OK").Click
		     	wait 2
		    Wend
		   End If
	  Case "FIREFOX"
		   If Dialog("Authentication Required").Page("Authentication Required").Exist Then
               While Dialog("Authentication Required").Page("Authentication Required").Exist       
                   Dialog("Authentication Required").Page("Authentication Required").WebEdit("UserName").Set Trim(Data("ClassicIB_UserName"))
                   Dialog("Authentication Required").Page("Authentication Required").WebEdit("Password").SetSecure Trim(Data("ClassicIB_Password"))
                   Dialog("Authentication Required").Page("Authentication Required").WebButton("OK").Click
               Wend
           End If
      Case "CHROME"
      	  If Window("Google Chrome").InsightObject("InsightObject").Exist Then
                Set objShell = CreateObject("WScript.Shell")
                While Window("Google Chrome").InsightObject("InsightObject").Exist                
                   objShell.SendKeys Environment("ABN_IB_ClassicIB_FAT_UserID")
                   objShell.SendKeys "{TAB}"
                   objShell.SendKeys Environment("ABN_IB_ClassicIB_FAT_Password")
                   objShell.SendKeys "{TAB}"
                   objShell.SendKeys "{ENTER}"               
                Wend
                Set objShell = Nothing
           End If  
    End Select
	If Browser("Tools").Page("Tools").Exist Then
		Browser("Tools").Page("Tools").Link("Afschriften en Fin. jaaroverzi").Click
	ElseIf Browser("cbn Browser").Page("Tools").Exist Then
		Browser("cbn Browser").Page("Tools").Link("Afschriften en Fin. jaaroverzi").Click
	ElseIf Browser("cbn Browser").Page("cbn Page").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Afschriften en Fin. jaaroverzi").Click
	End If
	Browser("cbn Browser").Page("cbn Page").WebElement("Downloaden afschriften").WaitProperty "visible",True,35000
	If Browser("cbn Browser").Page("cbn Page").WebElement("Downloaden afschriften").Exist Then		
		call GEN_CreateScreenShot (micPass, "Download transcripts and financial overview Page is opened succussfully")
	Else
		call GEN_CreateScreenShot (micFail, "Download transcripts and financial overview Page is not opened succussfully")
	End If
End Function

'Function to validate negative scenario in firefox
Function FNC_EnterValuesInDownloadFinancialPage_PopupMessage()
    If Browser("cbn Browser").Page("cbn Page").WebElement("Downloaden afschriften").Exist Then
        If Data("SelectedBusinessContact")<>"" Then
           Browser("cbn Browser").Page("cbn Page").WebList("SelectedBusinessContact").Select Data("SelectedBusinessContact")
        End If
        If Data("SelectedProductType")<>"" Then
           Browser("cbn Browser").Page("cbn Page").WebList("SelectedProductType").Select Data("SelectedProductType")
        End If
        If Data("SelectedDocumentType")<>""Then
            Browser("cbn Browser").Page("cbn Page").WebList("SelectedDocumentType").Select Data("SelectedDocumentType")
        End If
        If Data("SearchCriteria")<>""Then
            Browser("cbn Browser").Page("cbn Page").WebRadioGroup("SearchCriteria").Select Data("SearchCriteria")
        End If
        If Data("FromDay")<>""Then
            Browser("cbn Browser").Page("cbn Page").WebEdit("FromDay_IBOA").Set Data("FromDay")
        End If
        If Data("FromMonth")<>"" Then
            Browser("cbn Browser").Page("cbn Page").WebEdit("FromMonth_IBOA").Set Data("FromMonth")
        End If
        If Data("FromYear")<>"" Then
            Browser("cbn Browser").Page("cbn Page").WebEdit("FromYear_IBOA").Set Data("FromYear")
        End If
        If Data("ToDay")<>"" Then
            Browser("cbn Browser").Page("cbn Page").WebEdit("ToDay_IBOA").Set Data("ToDay")
        End If
        If Data("ToMonth")<>"" Then
            Browser("cbn Browser").Page("cbn Page").WebEdit("ToMonth_IBOA").Set Data("ToMonth")
        End If
        If Data("ToYear")<>"" Then
            Browser("cbn Browser").Page("cbn Page").WebEdit("ToYear_IBOA").Set Data("ToYear")
        End If
        If Data("FinoYear")<>"" Then
            Browser("cbn Browser").Page("cbn Page").WebList("finoYear_IBOA").Select Data("FinoYear")
        End If
        Browser("cbn Browser").Page("cbn Page").Image("OK").Click
        Wait 1,500
		Call FNC_Verify_PopUpWarning() 
    End If
End Function

'Function to validate whether field is disabled or not
Function FNC_Validate_FieldDisableInIBOA()
    Dim Disablevalue,SelectedContract
	If Data("SelectedBusinessContact")<>"" Then
       Browser("cbn Browser").Page("cbn Page").WebList("SelectedBusinessContact").Select Data("SelectedBusinessContact")
       Wait 0,500
    End If
	If Data("SelectedProductType")<>"" Then
       Browser("cbn Browser").Page("cbn Page").WebList("SelectedProductType").Select Data("SelectedProductType")
       Wait 0,500
    End If
    If Data("SearchCriteria")<>"" Then
    	SelectCriteria=Browser("cbn Browser").Page("cbn Page").WebRadioGroup("SearchCriteria").GetROProperty("checked")
        If SelectCriteria=Cint(Data("SearchCriteria")) Then
        	call GEN_CreateScreenShot (micPass,"het laatst verschenen afschrift of overzicht option selected")
		Else
           call GEN_CreateScreenShot (micFail,"het laatst verschenen afschrift of overzicht option not selected")
	    End If
    End If
    If Data("SelectedContract")<>"" Then
    	Disablevalue = Cint(Browser("cbn Browser").Page("cbn Page").WebList("SelectedContract").GetROProperty("disabled"))
    	SelectedContract=Browser("cbn Browser").Page("cbn Page").WebList("SelectedContract").GetROProperty("innertext")
    	If Disablevalue=1 Then
    		call GEN_CreateScreenShot (micPass,Data("SelectedContract") & " fields are disabled.")
		Else
    	   call GEN_CreateScreenShot (micFail,Data("SelectedContract") & " fields are not disabled.")
		End If    	
    End If    
    If Data("SelectedDocumentType")<>"" Then
    	Disablevalue = Browser("cbn Browser").Page("cbn Page").WebList("SelectedContract").GetROProperty("disabled")
    	SelectedContract=Browser("cbn Browser").Page("cbn Page").WebList("SelectedContract").GetROProperty("innertext")
    	If Disablevalue=1 Then
    		call GEN_CreateScreenShot (micPass,Data("SelectedContract") & " fields are disabled.")
		Else
    	    call GEN_CreateScreenShot (micFail,Data("SelectedContract") & " fields are not disabled.")
		End If    
    End If   
    
End Function

Function FNC_Navigate_Vermogensrapportage()
    Dim AccountNumber
	AccountNumber=Browser("cbn Browser").Page("cbn Page").WebTable("depotnummer").GetCellData(3,1)
    If AccountNumber=Data("SearchAccountNumber")<>"" Then
    	call GEN_CreateScreenShot (micPass,AccountNumber & " ==> " & Data("SearchAccountNumber"))
    Else        
        call GEN_CreateScreenShot (micFails,AccountNumber & " ==> " & Data("SearchAccountNumber"))
	End If
    Wait 1
	Browser("cbn Browser").Page("cbn Page").Link("vermogensrapportage").Click
	Wait 2,500
	If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggen - Vermogensrapportage").Exist Then
	   call GEN_CreateScreenShot (micPass,"The User is able to see the Beleggen - Vermogensrapportage page")
	Else	   
	   call GEN_CreateScreenShot (micFail,"The User is not able to see the Beleggen - Vermogensrapportage page")
	End If
End Function


Function FNC_WebTable_Event(objTable,rowHearder,columnNames,rowValues,objClass,objCol,GetRowData,rowDataValues)
	ColIndx = ""
	DataMatch = False
	arrcolumnNames = Split(columnNames,";")
	arrRowValues = Split(rowValues,";")
	columnCount = objTable.columnCount(1)
	rowCount = objTable.RowCount	
	For Nm = 0 To UBound(arrcolumnNames)
		For col = 1 To ColumnCount
			colName = objTable.GetCellData(rowHearder,col)
			If UCase(Trim(colName)) = UCase(Trim(arrcolumnNames(Nm))) Then
				ColIndx = ColIndx & ";" & col
				Exit For
			End If
		Next
	Next
	ColIndx = Mid(ColIndx,2,Len(ColIndx))
	arrColIndx = Split(ColIndx,";")
	For iRow = 2 To rowCount
		For iCol = 0 To UBound(arrColIndx)
			If iCol = 0 Then
				lenVal = Len(arrRowValues(iCol))
				rowData = Mid(objTable.GetCellData(iRow, arrColIndx(iCol)),1,lenVal)
			Else
				rowData = Trim(objTable.GetCellData(iRow, arrColIndx(iCol)))
			End If
			If ATAF_Trimmer(rowData) = ATAF_Trimmer(arrRowValues(iCol)) Then
				DataMatch = True
			Else
				DataMatch = False
				Exit For
			End If
		Next
		If DataMatch = True Then
			RowNumber = iRow
			Exit For
		End If
	Next
	FNC_WebTable_Event = RowNumber
	If GetRowData <> "" Then
		arrGetRowData = Split(GetRowData,";")
		For irow = 0 To UBound(arrGetRowData)
			For col = 1 To ColumnCount
				If UCase(Trim(objTable.GetCellData(rowHearder,col))) = UCase(Trim(arrGetRowData(irow))) Then
					dataColIndx = dataColIndx & ";" & col
					Exit For
				End If
			Next
		Next
		dataColIndx = Mid(dataColIndx,2,Len(dataColIndx))
		arrdataColIndx = Split(dataColIndx,";")
		For idx = 0 To UBound(arrdataColIndx)
			rowDataValues = rowDataValues & ";" & objTable.GetCellData(RowNumber, arrdataColIndx(idx))
		Next
		rowDataValues = Mid(rowDataValues,2,Len(rowDataValues))
	End If
	'Link Click
	If objClass <> "" and objCol <> ""  Then
		Set WebObj = objTable.ChildItem(RowNumber, objCol, objClass, 0)
		Select Case objClass
			Case "WebCheckBox"
				WebObj.Set "ON"
			Case "Link","Image","Button","WebElement"
				WebObj.Click
			Case "WebList"
				WebObj.Select Data("List_Value")			
				
		End Select
		wait 1,500
	End If
End Function
'**************************************************   Customer Overview     **********************************************************************************
'Function to navigate to the customer product details screen
Function FNC_CustomerOverview_ProductDetails()
	
	If Browser("cbn Browser").Page("cbn Page").WebList("KiesEenRekeninghouder").Exist Then
		If Trim(Data("KiesEenRekeninghouder")) <> "" And InStr(1, UCase(Trim(Browser("cbn Browser").Page("cbn Page").WebList("KiesEenRekeninghouder").GetROProperty("default value"))),UCase(Trim(Data("KiesEenRekeninghouder")))) = 0 Then
			Browser("cbn Browser").Page("cbn Page").WebList("KiesEenRekeninghouder").Select Trim(Data("KiesEenRekeninghouder"))
		End If
	End If
	Set objTable = Browser("cbn Browser").Page("cbn Page").WebTable("CustomerViewAccountList")
	If Trim(Data("Rekeningnummer")) <> "" Then
		rowCustViewAcctList  = FNC_WebTable_Event(objTable,1,"soort;Rekeningnummer",Data("Soort") & ";" & Data("Rekeningnummer"),"","","rekeningnummer;saldo/waarde", rowValues)
	Else 
		rowCustViewAcctList  = FNC_WebTable_Event(objTable,1,"soort",Data("Soort"),"","","rekeningnummer;saldo/waarde", rowValues)
	End If
	If rowCustViewAcctList <> "" Then
		If UCase(Trim(Data("NavigationType"))) = "LINK" Then
			Set optiesTable = objTable.ChildItem(rowCustViewAcctList,6,"WebTable",0)
			Set optiesLink = optiesTable.ChildItem(1,2,"Link",0)
			optiesLink.click
		ElseIf UCase(Trim(Data("NavigationType"))) = "IMAGE" Then
			objTable.ChildItem(rowCustViewAcctList,6,"Image",0).click
		End If		
		If rowValues <> "" Then
			Environment("CustViewAcctNum") = Split(rowValues,";")(0)
			Environment("CustViewAmt") = Split(rowValues,";")(1)
		End If		
		If Browser("cbn Browser").Page("cbn Page").WebTable("CustViewProductDetails").Exist Then		
			Call FNC_captureScreenShotComponent(true,"Productdetails Page should open successfully","Productdetails Page is opened succussfully")
		Else
			Call FNC_captureScreenShotComponent(false,"Productdetails Page should open successfully","Productdetails Page is not opened succussfully")
		End If
	Else
		Call FNC_captureScreenShotComponent(false,"Productdetails Page should open successfully","Productdetails Page is not opened succussfully")
	End If
End Function

'Function to capture the customer overview product detail screen
Function FNC_Capture_ProductDetails()
	Dim FieldName, CaptureData, sectionFound
	CaptureData = False
	If Trim(Data("Get_CustomerInfo")) <> "" Then
		rowCount = Browser("cbn Browser").Page("cbn Page").WebTable("CustViewProductDetails").RowCount
		arrData_CustomerInfo = Split(Trim(Data("Get_CustomerInfo")),";")
		For idxVal = 0 To Ubound(arrData_CustomerInfo)
			sectionFound = False
			For iRow = 1 To rowCount
				If Trim(Data("Get_ProductSections")) <> "" Then
					If Trim(Data("Get_ProductSections")) = Trim(Trim(Browser("cbn Browser").Page("cbn Page").WebTable("CustViewProductDetails").GetCellData(iRow,1))) Then
						For secRow = iRow+1 To rowCount
							If Trim(arrData_CustomerInfo(idxVal)) = Trim(Browser("cbn Browser").Page("cbn Page").WebTable("CustViewProductDetails").GetCellData(secRow,1)) Then
								FieldName = FNC_InternalSpaceTrimmer(Trim(arrData_CustomerInfo(idxVal)))
								FieldName = FNC_RemoveSpecialCharacters(FieldName)
								Environment("CustView_" & FieldName) = Trim(Browser("cbn Browser").Page("cbn Page").WebTable("CustViewProductDetails").GetCellData(secRow,2))
								CaptureData = True
								Call FNC_captureScreenShotComponent(true,"Productdetails should be captured successfully","Productdetails is captured successfully")
								sectionFound = True
								Exit For
							Else
								CaptureData = False
							End If
						Next
					Else
						CaptureData = False
					End If
				Else
					If Trim(arrData_CustomerInfo(idxVal)) = Trim(Browser("cbn Browser").Page("cbn Page").WebTable("CustViewProductDetails").GetCellData(iRow,1)) and Trim(Data("Soort")) = "" Then
						FieldName = FNC_InternalSpaceTrimmer(Trim(arrData_CustomerInfo(idxVal)))
						FieldName = FNC_RemoveSpecialCharacters(FieldName)
						Environment("CustView_" & FieldName) = Trim(Browser("cbn Browser").Page("cbn Page").WebTable("CustViewProductDetails").GetCellData(iRow,2))
						CaptureData = True
						Call FNC_captureScreenShotComponent(true,"Productdetails should be captured successfully","Productdetails is captured successfully")
						Exit For
					ElseIf Trim(Data("Soort")) = "PASSEN EN CARDS" Then
						FieldName = InternalSpaceTrimmer(Trim(arrData_CustomerInfo(idxVal)))
						FieldName = RemoveSpecialCharacters(FieldName)
						If Trim(arrData_CustomerInfo(idxVal)) = Trim(Browser("cbn Browser").Page("cbn Page").WebTable("CustViewProductDetails").GetCellData(3,idxVal+1)) Then
							Environment("CustView_" & FieldName) = Trim(Browser("cbn Browser").Page("cbn Page").WebTable("CustViewProductDetails").GetCellData(4,idxVal+1))
						Else 
							Environment("CustView_" & FieldName) = Trim(Browser("cbn Browser").Page("cbn Page").WebTable("CustViewProductDetails").GetCellData(4,idxVal+2))
						End If						
						CaptureData = True
						Call FNC_captureScreenShotComponent(true,"Productdetails should be captured successfully","Productdetails is captured successfully")
						Exit For
					ElseIf Trim(arrData_CustomerInfo(idxVal)) = Trim(Browser("cbn Browser").Page("cbn Page").WebTable("CustViewProductDetails").GetCellData(iRow,1)) and LCase(Trim(Data("Soort"))) = "pensioenaanvulling met variabele rente" and LCase(Trim(arrData_CustomerInfo(idxVal))) = "rekeningnummer" Then
						FieldName = InternalSpaceTrimmer(Trim(arrData_CustomerInfo(idxVal)))
						FieldName = RemoveSpecialCharacters(FieldName)
						Environment("CustView_" & FieldName) = Trim(Browser("cbn Browser").Page("cbn Page").WebTable("CustViewProductDetails").GetCellData(iRow+1,1))
						CaptureData = True
						Call FNC_captureScreenShotComponent(true,"Productdetails should be captured successfully","Productdetails is captured successfully")
						Exit For
					ElseIf Trim(arrData_CustomerInfo(idxVal)) = Trim(Browser("cbn Browser").Page("cbn Page").WebTable("CustViewProductDetails").GetCellData(iRow,1)) and LCase(Trim(Data("Soort"))) = "pensioenaanvulling met variabele rente" and LCase(Trim(arrData_CustomerInfo(idxVal))) <> "rekeningnummer" Then
						FieldName = InternalSpaceTrimmer(Trim(arrData_CustomerInfo(idxVal)))
						FieldName = RemoveSpecialCharacters(FieldName)
						Environment("CustView_" & FieldName) = Trim(Browser("cbn Browser").Page("cbn Page").WebTable("CustViewProductDetails").GetCellData(iRow,2))
						CaptureData = True
						Call FNC_captureScreenShotComponent(true,"Productdetails should be captured successfully","Productdetails is captured successfully")
						Exit For
					ElseIf Trim(Data("Soort")) = "Termijndeposito" Then
						If Browser("cbn Productdetails").Page("cbn Productdetails").WebTable("tenaamstelling").Exist Then
							Browser("cbn Productdetails").Page("cbn Productdetails").Image("overzicht deposito's").Click
						End If
						FieldName = InternalSpaceTrimmer(Trim(arrData_CustomerInfo(idxVal)))
						FieldName = RemoveSpecialCharacters(FieldName)
						If FieldName = "tenaamstelling" Then
						Environment("CustView_" & FieldName) = Trim(Browser("cbn Browser").Page("cbn Page").WebTable("CustViewProductDetails").GetCellData(iRow,2))
						ElseIf  FieldName = "nummer" Then
						Value = Trim(Browser("cbn Browser").Page("cbn Page").WebTable("CustViewProductDetails").GetCellData(iRow+2,2))
						Environment("CustView_" & FieldName) = Left(Value,12)
						Else 
						Environment("CustView_" & FieldName) = Trim(Browser("cbn Browser").Page("cbn Page").WebTable("CustViewProductDetails").GetCellData(iRow+3,2))
						End If						
						CaptureData = True
						Call FNC_captureScreenShotComponent(true,"Productdetails should be captured successfully","Productdetails is captured successfully")
						Exit For
					End If
				End If
				If sectionFound = True Then
					Exit For
				End If
			Next
			If CaptureData = False Then
				Call FNC_captureScreenShotComponent(false,"Productdetails should be captured successfully","Productdetails is not captured successfully")
			End If
		Next
	End If	
End Function

Function FNC_namespace()
	Dim Logedname,Lastlog,str_profilenamelength,int_position
	wait 2,500
	Logedname = Browser("cbn Browser").Page("cbn Page").Link("Logedname").GetROProperty("text")
	Lastlog = Browser("cbn Browser").Page("cbn Page").WebElement("lastlog").GetROProperty("innertext")
	wait 1,500
	arrResult= split(Lastlog,"Laatst")
	str_profilenamelength = len(arrResult(0))
	int_position = Instr(str_profilenamelength,arrResult(0)," ")
	If int_position <> 0 Then
	   Call FNC_captureScreenShotComponent(true,"Verify that there is a space between profile name and the last logon date", "There is a space between profile name and the last logon date") 
	Else
	   Call FNC_captureScreenShotComponent(false,"Verify that there is a space between profile name and the last logon date", "There is no space between profile name and the last logon date") 
	   Exit Function
	End If	  
	Browser("cbn Browser").Page("cbn Page").Link("Tools").Click
	Browser("Tools").Page("Tools").Link("FiNBOX").Click
	wait 0,500	
	If Browser("cbn Browser").Page("cbn Page").WebElement("FiNBOX - nieuwe berichten").Exist Then		
		Call FNC_captureScreenShotComponent(true,"On Finbox page,verify that there is a space between profile name and the last logon date", "There is a space between profile name and the last logon date") 
	Else
	    Call FNC_captureScreenShotComponent(false,"On Finbox page,verify that there is a space between profile name and the last logon date", "There is no space between profile name and the last logon date") 
	End if
End Function

'Function to verify and compare the Customer Overview product details with KBM Info screen
Function FNC_Compare_ProductDetails_KBMInfo()
	Dim KBMInfoFieldName, IBAN_Num, tabColName, colContracten, cntContracten, rekeningnummer, saldo, ABN_AccountNumber
	SystemUtil.Run "iexplore.exe",Environment("ABN_IB_KBMInfo_URL"),"","","3"
	wait 1
	If Dialog("Windows Security").Exist Then
    	While Dialog("Windows Security").Exist
	    	Dialog("Windows Security").WinEdit("UserName").Set Environment("ABN_IB_KBMInfo_UserName")
			Dialog("Windows Security").WinEdit("Password").SetSecure Environment("ABN_IB_KBMInfo_Password")
			Dialog("Windows Security").WinButton("OK").Click
			wait 1
       	Wend
    End If
    Browser("Generiek Menu frameset").Page("Generiek Menu frameset").Link("Nieuwe clientselectie").Click
    Wait 1
    Browser("Generiek Menu frameset").Page("Generiek Menu frameset").Link("Contracten").Click
	Wait 1
    Browser("Generiek Menu frameset").Page("Generiek Menu frameset").WebList("Client zoeken").Select "op contractnummer"
    Browser("Generiek Menu frameset").Page("Generiek Menu frameset").WebEdit("Contractnummer").Set Data("AccountNumber")
	Browser("Generiek Menu frameset").Page("Generiek Menu frameset").Link("zoeken").Click
	Wait 1
    Browser("Generiek Menu frameset").Page("Generiek Menu frameset").Link("akkoord").Click
    Wait 1
    If Trim(Data("KiesEenRekeninghouder")) <> "" Then
    	Browser("klantbeeld uitgebreid").Page("klantbeeld uitgebreid").WebList("SelectedBCID").Select Trim(Data("KiesEenRekeninghouder"))
    	Wait 1
    End If

    'based on the data provided it will select the respective table
    Select Case LCase(Data("KBMInfo_Category"))
    	Case "pakketten"
    		tabColName = "pakketten"
    		Set objTable_KBMInfo = Browser("klantbeeld uitgebreid").Page("klantbeeld uitgebreid").Frame("rightframe").WebTable("betaal")
    		colContracten = 2
		Case "betaalrekeningen"
			tabColName = "betaalrekeningen"
			Set objTable_KBMInfo = Browser("klantbeeld uitgebreid").Page("klantbeeld uitgebreid").Frame("rightframe").WebTable("tenaamstelling")
			colContracten = 3
		Case "garanties"
			tabColName = "garanties"
			Set objTable_KBMInfo = Browser("klantbeeld uitgebreid").Page("klantbeeld uitgebreid").Frame("rightframe").WebTable("tenaamstelling")
			colContracten = 3
		Case "effecten"
			tabColName = "effecten"
			Set objTable_KBMInfo = Browser("klantbeeld uitgebreid").Page("klantbeeld uitgebreid").Frame("rightframe").WebTable("tenaamstelling")
			colContracten = 3
		Case "spaarrekeningen"
			tabColName = "spaarrekeningen"
			Set objTable_KBMInfo = Browser("klantbeeld uitgebreid").Page("klantbeeld uitgebreid").Frame("rightframe").WebTable("tenaamstelling")
			colContracten = 3
		Case "verzekeringen"
			tabColName = "verzekeringen"
			Set objTable_KBMInfo = Browser("klantbeeld uitgebreid").Page("klantbeeld uitgebreid").Frame("rightframe").WebTable("verzekeringen")
			colContracten = 2
		Case "betaaldiensten"
			tabColName = "betaaldiensten"
			Set objTable_KBMInfo = Browser("klantbeeld uitgebreid").Page("klantbeeld uitgebreid").Frame("rightframe").WebTable("betaal")
			colContracten = 2
		Case "interne rekeningen"
			tabColName = "interne rekeningen"
			Set objTable_KBMInfo = Browser("klantbeeld uitgebreid").Page("klantbeeld uitgebreid").Frame("rightframe").WebTable("tenaamstelling")
			colContracten = 3
		Case "kredieten"
			tabColName = "kredieten"
			Set objTable_KBMInfo = Browser("klantbeeld uitgebreid").Page("klantbeeld uitgebreid").Frame("rightframe").WebTable("tenaamstelling")
			colContracten = 2
		Case "hypotheken"
			tabColName = "hypotheken"
			Set objTable_KBMInfo = Browser("klantbeeld uitgebreid").Page("klantbeeld uitgebreid").Frame("rightframe").WebTable("tenaamstelling")
			colContracten = 3			
		Case "deposito's cta"
			tabColName = "deposito's"
			Set objTable_KBMInfo = Browser("klantbeeld uitgebreid").Page("klantbeeld uitgebreid").Frame("rightframe").WebTable("betaal")
			colContracten = 3		
	End Select
    'Create the Table object with the above passed column name
	Set tblContracten = Description.Create() 
	tblContracten("micClass").Value = "WebTable"
	tblContracten("html tag").Value = "TABLE"
	tblContracten("column names").Value = tabColName
    'To click on the matching contract row to view the KBM Info
	If Browser("klantbeeld uitgebreid").Page("klantbeeld uitgebreid").WebTable(tblContracten).Exist Then
		cntContracten = Browser("klantbeeld uitgebreid").Page("klantbeeld uitgebreid").WebTable(tblContracten).RowCount
		For iRow = 1 To cntContracten
			If  Trim(Browser("klantbeeld uitgebreid").Page("klantbeeld uitgebreid").WebTable(tblContracten).GetCellData(iRow,2)) = Trim(UCase(Data("Soort"))) Then
				rekeningnummer = Browser("klantbeeld uitgebreid").Page("klantbeeld uitgebreid").WebTable(tblContracten).GetCellData(iRow,1)
				If rekeningnummer <> "" Then
					If InStr(1,Trim(Environment("CustViewAcctNum")),"NL") > 0 Then
						ABN_AccountNumber = FNC_IBNtoAccountNumber(Trim(Environment("CustViewAcctNum")))
					Else
						ABN_AccountNumber = Trim(Environment("CustViewAcctNum"))
					End If
					If Len(Split(Trim(rekeningnummer),".")(0)) = 2 Then
						lenRekeningnummer = 12
					ElseIf Len(Split(Trim(rekeningnummer),".")(0)) = 3 Then
						lenRekeningnummer = 13
					End If
					If Trim(Mid(rekeningnummer,1,lenRekeningnummer)) = Trim(ABN_AccountNumber) Then
						Browser("klantbeeld uitgebreid").Page("klantbeeld uitgebreid").WebTable(tblContracten).ChildItem(iRow,6,"Image",0).Click
						Select Case LCase(Data("KBMInfo_Category"))
							Case "betaaldiensten"
								If Browser("klantbeeld uitgebreid").Page("klantbeeld uitgebreid").Frame("rightframe").WebTable("rekeningnummernew").Exist Then
									Browser("klantbeeld uitgebreid").Page("klantbeeld uitgebreid").Frame("rightframe").WebTable("rekeningnummernew").ChildItem(2,5,"Image",0).Click
								End If
							End Select
				    End If
				Else
					saldo = Browser("klantbeeld uitgebreid").Page("klantbeeld uitgebreid").WebTable(tblContracten).GetCellData(iRow,4)
					If Trim(saldo) = Trim(Environment("CustViewAmt")) Then
						Browser("klantbeeld uitgebreid").Page("klantbeeld uitgebreid").WebTable(tblContracten).ChildItem(iRow,6,"Image",0).Click
						If Browser("klantbeeld uitgebreid").Page("klantbeeld uitgebreid").Frame("rightframe").WebTable("pas(sen)").Exist Then
							Browser("klantbeeld uitgebreid").Page("klantbeeld uitgebreid").Frame("rightframe").WebTable("pas(sen)").ChildItem(3,6,"Image",0).Click
						End If
					End If
				End If
				
			End If
		Next
    End If
    rowCount = objTable_KBMInfo.RowCount
	arrData_KBMInfo = Split(Trim(Data("Get_CustomerInfo")),";")
	For idxVal = 0 To Ubound(arrData_KBMInfo)
		KBMInfoFieldName = FNC_InternalSpaceTrimmer(Trim(arrData_KBMInfo(idxVal)))	
		For iRow = 1 To rowCount
			'match the field names of Customer Overview product details with the KBM Info details
			Select Case Trim(arrData_KBMInfo(idxVal))
				Case "naam"
					CustView_ProductDetails_Name = "tenaamstelling"
				Case "IBAN nummer"
					CustView_ProductDetails_Name = "IBAN"
				Case "rentepercentage credit"
					CustView_ProductDetails_Name = "rentepercentage credit*"
				Case "debetrentevoet"
					CustView_ProductDetails_Name = "debetrentevoet*"
				Case "rekening"
					CustView_ProductDetails_Name = "rekeningnummer"
				Case "pasnummer"
					CustView_ProductDetails_Name = "nummer"
				Case Else
					CustView_ProductDetails_Name = Trim(arrData_KBMInfo(idxVal))
			End Select
			
			'match the field values of Customer Overview product details with the KBM Info details
			If Trim(CustView_ProductDetails_Name) = Trim(objTable_KBMInfo.GetCellData(iRow,1)) Then
				Select Case  Trim(objTable_KBMInfo.GetCellData(iRow,1))
					Case "soort"
						CustView_ProductDetails_Value = UCase(Split(Trim(Environment("CustView_" & KBMInfoFieldName)),"(")(0))
					Case "IBAN"
						CustView_ProductDetails_Value = FNC_InternalSpaceTrimmer(Trim(Environment("CustView_" & KBMInfoFieldName)))
						IBAN_Num = FNC_InternalSpaceTrimmer(Trim(Environment("CustViewAcctNum")))
						If Trim(objTable_KBMInfo.GetCellData(iRow,3)) = Trim(IBAN_Num) Then
							call GEN_CreateScreenShot (micPass,"KBMInfo_" & CustView_ProductDetails_Name & " : " &Trim(objTable_KBMInfo.GetCellData(iRow,colContracten)))
							Exit For
						Else
							call GEN_CreateScreenShot (micFail,"KBMInfo_" & CustView_ProductDetails_Name & " : " &Trim(objTable_KBMInfo.GetCellData(iRow,colContracten)))
							Exit For
						End If
					Case "saldo"
						CustView_ProductDetails_Value = Trim(Environment("CustView_" & KBMInfoFieldName))
						If Trim(objTable_KBMInfo.GetCellData(iRow,colContracten)) = Trim(Environment("CustViewAmt")) Then
							call GEN_CreateScreenShot (micPass,"KBMInfo_" & CustView_ProductDetails_Name & " : " &Trim(objTable_KBMInfo.GetCellData(iRow,colContracten)))
							Exit For
						Else
							call GEN_CreateScreenShot (micFail,"KBMInfo_" & CustView_ProductDetails_Name & " : " &Trim(objTable_KBMInfo.GetCellData(iRow,colContracten)))
							Exit For
						End If
					Case "nummer"
						If InStr(1,Trim(Environment("CustViewAcctNum")),"NL") > 0 Then
							CustView_ProductDetails_Value = FNC_IBNtoAccountNumber(Trim(Environment("CustViewAcctNum")))
						ElseIf Trim(arrData_KBMInfo(idxVal)) = "pasnummer" Then
							CustView_ProductDetails_Value = Trim(Environment("CustView_" & KBMInfoFieldName))
						Else 
							CustView_ProductDetails_Value = Trim(Environment("CustViewAcctNum"))
						End If
						
					Case Else	'other field values which does not have manipulations
						CustView_ProductDetails_Value = Trim(Environment("CustView_" & KBMInfoFieldName))
				End Select
				
				If Trim(objTable_KBMInfo.GetCellData(iRow,colContracten)) = Trim(CustView_ProductDetails_Value) Then
					call GEN_CreateScreenShot (micPass,"KBMInfo_" & CustView_ProductDetails_Name & " : " &Trim(objTable_KBMInfo.GetCellData(iRow,colContracten)))
					Exit For
				Else
					call GEN_CreateScreenShot (micFail,"KBMInfo_" & CustView_ProductDetails_Name & " : " &Trim(objTable_KBMInfo.GetCellData(iRow,colContracten)))
				End If
				
			End If
		Next
	Next
	Browser("klantbeeld uitgebreid").Close
End Function

Function FNC_Mortgage_ProductDetails()
	If Browser("cbn Browser").Page("cbn Page").WebList("KiesEenRekeninghouder").Exist Then
		If Trim(Data("KiesEenRekeninghouder")) <> "" And InStr(1, UCase(Trim(Browser("cbn Browser").Page("cbn Page").WebList("KiesEenRekeninghouder").GetROProperty("default value"))),UCase(Trim(Data("KiesEenRekeninghouder")))) = 0 Then
			Browser("cbn Browser").Page("cbn Page").WebList("KiesEenRekeninghouder").Select Trim(Data("KiesEenRekeninghouder"))
		End If
	End If
	Set objTable = Browser("cbn Browser").Page("cbn Page").WebTable("CustomerViewAccountList")
	If Trim(Data("Rekeningnummer")) <> "" Then
		rowCustViewAcctList  = FNC_WebTable_Event(objTable,1,"soort;Rekeningnummer",Data("Soort") & ";" & Data("Rekeningnummer"),"","","rekeningnummer;saldo/waarde", rowValues)
	Else 
		rowCustViewAcctList  = FNC_WebTable_Event(objTable,1,"soort",Data("Soort"),"","","rekeningnummer;saldo/waarde", rowValues)
	End If
	If rowCustViewAcctList <> "" Then
		If UCase(Trim(Data("NavigationType"))) = "LINK" Then
			Set optiesTable = objTable.ChildItem(rowCustViewAcctList,6,"WebTable",0)
			Set optiesLink = optiesTable.ChildItem(1,2,"Link",0)
			optiesLink.click
		ElseIf UCase(Trim(Data("NavigationType"))) = "IMAGE" Then
			objTable.ChildItem(rowCustViewAcctList,6,"Image",0).click
		End If		
		If Browser("cbn Browser").Page("cbn Page").WebElement("Mijn hypotheek").Exist Then	
			wait 1		
			call GEN_CreateScreenShot (micPass,"Mortgage Productdetails Page is opened succussfully")
			If Browser("cbn Browser").Page("cbn Page").WebElement("Leningdelen").Exist AND Browser("cbn Browser").Page("cbn Page").WebElement("Overige gegevens").Exist Then
				wait 1
				call GEN_CreateScreenShot (micPass,"Mortgage Products are displayed")
				Browser("cbn Browser").Page("cbn Page").Image("aflossingsvorm icon").Click
				If Browser("cbn Browser").Page("cbn Page").WebElement("Gegevens leningdeel").Exist Then
					wait 1
					call GEN_CreateScreenShot (micPass,"Mortgage Productd Overview Page is displayed")
					If Browser("cbn Browser").Page("cbn Page").WebElement("Algemene informatie").Exist AND Browser("cbn Browser").Page("cbn Page").WebElement("Rente").Exist Then
						call GEN_CreateScreenShot (micPass,"Mortgage Product Overview details are displayed")
					Else 
						call GEN_CreateScreenShot (micFail,"Mortgage Products Overview details are not displayed")
					End If
				Else 
					call GEN_CreateScreenShot (micFail,"Mortgage Productd Overview Page is not displayed")
				End If
			End If
		Else
			call GEN_CreateScreenShot (micFail,"Mortgage Products are not displayed")
		End If
	Else
		call GEN_CreateScreenShot (micFail,"Mortgage Page is not opened succussfully")
	End If
End Function

Function FNC_CustomerOverview_PassDetails()
    Set objTable = Browser("cbn Browser").Page("cbn Page").WebTable("Naam")
    If Trim(Data("Rekeningnummer")) <> "" Then
        rowCustViewAcctList  = FNC_WebTable_Event(objTable,1,"De heer L. Zdchywgplms",Data("Soort") & ";" & Data("Rekeningnummer"),"","","rekeningnummer;saldo/waarde", rowValues)
    Else 
        rowCustViewAcctList  = FNC_WebTable_Event(objTable,1,"soort pas",Data("Soort"),"","","rekeningnummer;saldo/waarde", rowValues)
    End If
    If rowCustViewAcctList <> "" Then
        If UCase(Trim(Data("NavigationType"))) = "LINK" Then
            Set optiesTable = objTable.ChildItem(rowCustViewAcctList,6,"WebTable",0)
            Set optiesLink = optiesTable.ChildItem(1,2,"Link",0)
            optiesLink.click
        ElseIf UCase(Trim(Data("NavigationType"))) = "IMAGE" Then
            objTable.ChildItem(rowCustViewAcctList,7,"Image",0).click
        End If        
        If rowValues <> "" Then
            Environment("CustViewAcctNum") = Split(rowValues,";")(0)
            Environment("CustViewAmt") = Split(rowValues,";")(1)
        End If        
        If Browser("cbn Browser").Page("cbn Page").WebTable("CustViewProductDetails").Exist Then
		    call GEN_CreateScreenShot (micPass,"Productdetails Page is opened succussfully")
		Else
            call GEN_CreateScreenShot (micFail,"Productdetails Page is not opened succussfully")            
	   End If
    Else
        call GEN_CreateScreenShot (micFail,"Productdetails Page is not opened succussfully")
	End If
End Function

Function FNC_InternalSpaceTrimmer(str)
	While Instr(1, str," ") > 0
		str  = Replace(str," ","")
	Wend
	FNC_InternalSpaceTrimmer = str
End Function

Function FNC_RemoveSpecialCharacters(str)
	Dim SpecialCharacters, arrSpecialCharacters
	SpecialCharacters = ".;~;!;@;#;$;%;^;&;*;(;);_;+;`;[;];{;}"
	arrSpecialCharacters = Split(SpecialCharacters,";")
	For idxChr = 0 To UBound(arrSpecialCharacters)
		While Instr(1, str,arrSpecialCharacters(idxChr)) > 0
			str  = Replace(str,arrSpecialCharacters(idxChr),"")
		Wend
	Next
	FNC_RemoveSpecialCharacters = str
End Function

'Function to convert IBAN to Account Number
Function FNC_IBNtoAccountNumber(IBAN)
	Dim numIBAN, AcctNum
	AcctNum = Mid(IBAN,11,12)
	numIBAN = FNC_InternalSpaceTrimmer(AcctNum)
	'íf account number start with zero
	If CInt(Mid(Trim(numIBAN),1,1)) = 0 Then
		idxAcctNum1 = Mid(Trim(numIBAN),2,2)
		idxAcctNum2 = Mid(Trim(numIBAN),4,2)
		idxAcctNum3 = Mid(Trim(numIBAN),6,2)
		idxAcctNum4 = Right(Trim(numIBAN),3)
		FNC_IBNtoAccountNumber = idxAcctNum1 & "." & idxAcctNum2 & "." & idxAcctNum3 & "." & idxAcctNum4
	End If
End Function
''***************************************************************	Fiscal Savings		*****************************************************************************************************************
Function FNC_NavigateFiscal()
	If Browser("Prive - cbn").Page("Prive - cbn").Link("Tools").Exist Then
		Browser("Prive - cbn").Page("Prive - cbn").Link("Tools").Click
	Else
		call GEN_CreateScreenShot (micFail,"Tools link is not visible")
		Exit function
	End If
	If Dialog("Windows Security").Exist Then
		    While Dialog("Windows Security").Exist
		        Dialog("Windows Security").WinEdit("UserName").Set Trim(Data("ClassicIB_UserName","Login"))
			    Dialog("Windows Security").WinEdit("Password").SetSecure Trim(Data("ClassicIB_Password","Login"))
			    Dialog("Windows Security").WinButton("OK").Click
		     	wait 2
		    Wend
		   End If
	If Browser("Tools").Page("Tools").Link("Afschriften en Fin. jaaroverzi").Exist Then
		Browser("Tools").Page("Tools").Link("Afschriften en Fin. jaaroverzi").Click
	Else
		call GEN_CreateScreenShot (micFail,"Afschriften en Fin. jaaroverzi link is not visible")
		Exit function
	End If
	Wait 2
	If Browser("cbn Browser").Page("cbn Page").WebElement("Afschriften en overzichten").Exist Then
		call GEN_CreateScreenShot (micPass,"Downloaden afschriften en financieel jaaroverzicht Page is displayed")
	Else
		call GEN_CreateScreenShot (micFail,"Downloaden afschriften en financieel jaaroverzicht Page is not displayed ")
		Exit function
	End If
End Function

Function FNC_VerifyingPensionDetails()
	If  Browser("cbn Browser").Page("cbn Page").WebList("SelectedProductType").Exist Then
		Browser("cbn Browser").Page("cbn Page").WebList("SelectedProductType").Select trim(Data("FiscalProductType"))
	End If
	Browser("cbn Browser").Page("cbn Downloaden afschrifte").Image("Ok").WaitProperty "visible",True,15000
	If Browser("cbn Browser").Page("cbn Downloaden afschrifte").Image("Ok").Exist Then
		Browser("cbn Browser").Page("cbn Downloaden afschrifte").Image("Ok").Click
	Else
		call GEN_CreateScreenShot (micFail,"Ok Button is not visible")
		Exit function
	End If
	
	If Browser("cbn Browser").Page("cbn Page").Image("PDF File").Exist Then
		Browser("cbn Browser").Page("cbn Page").Image("PDF File").Click
		If Window("Mozilla Firefox").Dialog("Opening").Exist Then
				Window("Mozilla Firefox").Dialog("Opening").Activate
				set mySendKeys = CreateObject("WScript.shell")
				mySendKeys.SendKeys("{DOWN}")
				wait 2
				mySendKeys.SendKeys("{ENTER}")
				wait 2
				Filepath = "X:\ATAF\Channels_Services\Document\" & TEST_SCENARIO_NAME
				Dialog("Enter name of file").WinEdit("File name").Set Filepath
				Wait 1,500	
				wait 2	
				FileLocation = "X:\ATAF\Channels_Services\Document\" & TEST_SCENARIO_NAME & ".PDF"
				Set fso=createobject("Scripting.FileSystemObject")
				If fso.FileExists(FileLocation) Then
				 	fso.DeleteFile(FileLocation)
				End If
				Dialog("Enter name of file").WinButton("Save").Click
				Wait 5
				If fso.FileExists(FileLocation) Then
				 	call GEN_CreateScreenShot (micPass, "Pdf document downloaded succesfully")
				Else
					call GEN_CreateScreenShot (micFail, "Pdf document not downloaded succesfully")
				End If
			End If
	Else
		call GEN_CreateScreenShot (micFail,"Download PDF File Option is not visible")
		Exit function
	End If

End Function
Function FNC_NavigatingBeheerInFiscal()
	Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
	wait 3
	If Dialog("Windows Security").Exist Then
		    While Dialog("Windows Security").Exist
		        Dialog("Windows Security").WinEdit("UserName").Set Trim(Data("ClassicIB_UserName","Login"))
			    Dialog("Windows Security").WinEdit("Password").SetSecure Trim(Data("ClassicIB_Password","Login"))
			    Dialog("Windows Security").WinButton("OK").Click
		     	wait 2
		    Wend
		   End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Al uw producten op een").Exist Then
		Browser("cbn Browser").Page("cbn Page").WebElement("Al uw producten op een").Click
	End If
	Browser("cbn Browser").Page("cbn Page").WebElement("Mijn overzicht").WaitProperty "visible",True,15000
	If Browser("cbn Browser").Page("cbn Page").WebElement("Mijn overzicht").Exist Then		
		call GEN_CreateScreenShot (micPass,"Mijn overzicht Page is opened succussfully")
	Else
		call GEN_CreateScreenShot (micFail,"Mijn overzicht Page is not opened succussfully")
	End If
	End Function
	
Function FNC_VerifyingFiscalDetails()
	Set objTable = Browser("cbn Browser").Page("cbn Page").WebTable("CustomerViewAccountList")
	If Trim(Data("Rekeningnummer")) <> "" Then
	  rowCustViewAcctList  = FNC_WebTable_Event(objTable,1,"soort;Rekeningnummer",Data("Soort") & ";" & Data("Rekeningnummer"),"","","rekeningnummer;saldo/waarde", rowValues)
   Else 
	  rowCustViewAcctList  = FNC_WebTable_Event(objTable,1,"soort",Data("Soort"),"","","rekeningnummer;saldo/waarde", rowValues)
   End If
	If rowCustViewAcctList <> "" Then
		If UCase(Trim(Data("NavigationType"))) = "LINK" Then
			Set optiesTable = objTable.ChildItem(rowCustViewAcctList,6,"WebTable",0)
			Set optiesLink = optiesTable.ChildItem(2,2,"Link",0)
			optiesLink.click
		ElseIf UCase(Trim(Data("NavigationType"))) = "IMAGE" Then
			objTable.ChildItem(rowCustViewAcctList,6,"Image",0).click
		End If		
		If rowValues <> "" Then
			Environment("CustViewAcctNum") = Split(rowValues,";")(0)
			Environment("CustViewAmt") = Split(rowValues,";")(1)
		End If
		If  Browser("cbn Browser").Page("cbn Page").WebList("SelectedProductType").Exist Then
			Browser("cbn Browser").Page("cbn Page").WebList("SelectedProductType").Select trim(Data("FiscalProductType"))

	End If
	Browser("cbn Browser").Page("cbn Downloaden afschrifte").Image("Ok").WaitProperty "visible",True,15000
	If Browser("cbn Browser").Page("cbn Downloaden afschrifte").Image("Ok").Exist Then
		Browser("cbn Browser").Page("cbn Downloaden afschrifte").Image("Ok").Click
	Else
		call GEN_CreateScreenShot (micFail,"Ok Button is not visible")
		Exit function
	End If
		If Browser("cbn Browser").Page("cbn Page").Image("PDF File").Exist Then
			Browser("cbn Browser").Page("cbn Page").Image("PDF File").Click
			If Window("Mozilla Firefox").Dialog("Opening").Exist Then
				Window("Mozilla Firefox").Dialog("Opening").Activate
				set mySendKeys = CreateObject("WScript.shell")
				mySendKeys.SendKeys("{DOWN}")
				wait 2
				mySendKeys.SendKeys("{ENTER}")
				wait 2
				Filepath = "X:\ATAF\Channels_Services\Document\" & TEST_SCENARIO_NAME
				Dialog("Enter name of file").WinEdit("File name").Set Filepath
				Wait 1,500	
				wait 2	
				FileLocation = "X:\ATAF\Channels_Services\Document\" & TEST_SCENARIO_NAME & ".PDF"
				Set fso=createobject("Scripting.FileSystemObject")
				If fso.FileExists(FileLocation) Then
				 	fso.DeleteFile(FileLocation)
				End If
				Dialog("Enter name of file").WinButton("Save").Click
				Wait 5
				If fso.FileExists(FileLocation) Then
				 	call GEN_CreateScreenShot (micPass, "Pdf document downloaded succesfully")
				Else
					call GEN_CreateScreenShot (micFail, "Pdf document not downloaded succesfully")
				End If
			End If
			Else
				call GEN_CreateScreenShot (micFail,"Download PDF File Option is not visible")
				Exit function
		End If
	Else
		call GEN_CreateScreenShot (micFail,"Download PDF File Option is not visible") 
		End If
End Function
''*********************************************       MIFID			******************************************************************
Function FNC_Beleggersprofiel_latest()
	account = trim(Data("SearchAccountNumber"))
	searchaccount = Split(account,";")
	If Browser("cbn Browser").Page("cbn Page").Link("beleggersprofiel").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("beleggersprofiel").Click
	Else
		call GEN_CreateScreenShot (micFail,"beleggersprofiel is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").WebTable("knowledgetable").Exist Then
		Browser("cbn Browser").Page("cbn Page").WebTable("knowledgetable").highlight
		call GEN_CreateScreenShot (micPass,"Deel A: Risicoprofiel per portefeuille webtable is  displayed successfully")
	Else
		call GEN_CreateScreenShot (micFail,"Deel A: Risicoprofiel per portefeuille webtable is not displayed successfully")
	End If
	set obj=Browser("cbn Browser").Page("cbn Page").WebTable("knowledgetable")
	acctext = searchaccount(0)
	eflag=	true
	cname = trim(Data("colname"))
	Call FNC_WebtableInMifid(obj,cname,acctext,eflag)
	mifidate=Environment("deeldate")
	Environment("mifiddateB")=mifidate
	Set obj = Nothing
	set obj=Browser("cbn Browser").Page("cbn Page").WebTable("knowledgetable")
	acctext = searchaccount(1)
	eflag=	true
	cname = trim(Data("colname"))
	Call FNC_WebtableInMifid(obj,cname,acctext,eflag)
	mifidate=Environment("deeldate")
	Environment("mifiddateA")=mifidate
	Set obj = Nothing
End Function

Function FNC_Datum()
	account = trim(Data("SearchAccountNumber"))
	searchaccount = Split(account,";")
	Overview = Trim(Data("OverviewType"))
	OverviewType = Split(Overview,";")
	Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
	If Window("Mozilla Firefox").Dialog("Authentication Required").Exist Then
		       	While Window("Mozilla Firefox").Dialog("Authentication Required").Exist	       		
				  	Dialog("Authentication Required").Page("Authentication Required").WebEdit("UserName").Set Trim(Data("ClassicIB_UserName"))
					Dialog("Authentication Required").Page("Authentication Required").WebEdit("Password").SetSecure Trim(Data("ClassicIB_Password"))
					Dialog("Authentication Required").Page("Authentication Required").WebButton("OK").Click
		       	Wend
	  End If
	  If Browser("Beheer").Page("Beheer").Link("Al uw producten op een").Exist Then
	  	Browser("Beheer").Page("Beheer").Link("Al uw producten op een").Click
	  ElseIf Browser("cbn Browser").Page("cbn Page").WebElement("Al uw producten op een").Exist Then
	  	Browser("cbn Browser").Page("cbn Page").WebElement("Al uw producten op een").Click
	  Else
	  	call GEN_CreateScreenShot (micFail,"Al uw producten op een link not present")
  	  End If
	wait 2,500
	set obj=Browser("cbn Browser").Page("cbn Page").WebTable("mifiddatetbale")
	acctext=searchaccount(0)
	eflag=false
	cname=Trim(Data("colname"))
	Call FNC_WebtableInMifid(obj,cname,acctext,eflag)
	Set obj = Nothing
	set obj= Browser("cbn Browser").Page("cbn Page").WebTable("tenaamstelling")
	acctext = OverviewType(0)
	eflag=true
	cname=Trim(Data("columname"))
	Call FNC_WebtableInMifid(obj,cname,acctext,eflag)
	Environment("mifiddatedeelB")=right(trim(Environment("deeldate")),10)
	Set obj = Nothing
	If Browser("cbn Browser").Page("cbn Page").Image("Terug").Exist(10) Then
		Browser("cbn Browser").Page("cbn Page").Image("Terug").Click
	Else
		call GEN_CreateScreenShot (micFail,"Terug link is not present on Productdetails page")
	End If
	If Browser("cbn Browser").Page("cbn Page").Link("opties").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("opties").Click	
		Browser("cbn Browser").Page("cbn Page").Link("details van dit product").Click
	Else
		call GEN_CreateScreenShot (micFail,"Opties and details van dit product link is not present for Account number "&searchaccount(1))
	End If
	set obj= Browser("cbn Browser").Page("cbn Page").WebTable("tenaamstelling")
	acctext = OverviewType(1)
	eflag=true
	cname=Trim(Data("columname"))
	Call FNC_WebtableInMifid(obj,cname,acctext,eflag)
	Environment("mifiddatedeelA")=right(trim(Environment("deeldate")),10)
	If StrComp(Environment("mifiddatedeelB"),Environment("mifiddateB")) = 0 and StrComp(Environment("mifiddatedeelA"),Environment("mifiddateA")) = 0 Then
		call GEN_CreateScreenShot (micPass,"correct date is present for beleggersprofiel deel A-"&Environment("mifiddatedeelA")&"and for for beleggersprofiel deel B-"&Environment("mifiddatedeelB"))
	Else
	    call GEN_CreateScreenShot (micFail,"correct date is not present for beleggersprofiel deel A-"&Environment("mifiddatedeelA")&"and for for beleggersprofiel deel B-"&Environment("mifiddatedeelB"))
	End If
	Set obj = Nothing
End function

Function FNC_ValidatingMinorBeleggersProfie()
   Browser("cbn Browser").Page("cbn Page").Link("beleggersprofiel").WaitProperty "Visible",True,20000
   If Browser("cbn Browser").Page("cbn Page").Link("beleggersprofiel").Exist Then
      Browser("cbn Browser").Page("cbn Page").Link("beleggersprofiel").Click
   Else
   	  call GEN_CreateScreenShot (micFail,"beleggersprofiel is not  displayed successfully")
	  Exit Function
   End If
   Browser("cbn Browser").Page("cbn Page").Image("minoreditbutton").WaitProperty "Visible",True,10000
   If Browser("cbn Browser").Page("cbn Page").Image("minoreditbutton").Exist Then
   	  Browser("cbn Browser").Page("cbn Page").Image("minoreditbutton").Click
   Else
   	  call GEN_CreateScreenShot (micFail,"minoreditbutton is not  displayed successfully")
    Exit Function
   End If	
   wait 0,500
	Browser("cbn Browser").Page("cbn Page").Image("btOk").Click
	wait 0,500
	Browser("cbn Browser").Page("cbn Page").Image("btOk").Click
	wait 0,500
	Browser("cbn Browser").Page("cbn Page").Image("btOk").Click
	wait 0,500
	If Browser("cbn Browser").Page("cbn Page").Image("btOk").Exist Then
		Browser("cbn Browser").Page("cbn Page").Image("btOk").Click
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Het risicoprofiel is opgeslage").Exist Then
	 call GEN_CreateScreenShot (micPass,"Risicoprofiel per portefeuille updation message is  displayed successfully")	 
	Else
	 call GEN_CreateScreenShot (micFail,"Risicoprofiel per portefeuille updation message is  not displayed successfully")
     Exit Function
	End If		
	If Browser("cbn Browser").Page("cbn Page").Image("minormagnifyingbutton").Exist Then
		Browser("cbn Browser").Page("cbn Page").Image("minormagnifyingbutton").Click
	Else
		call GEN_CreateScreenShot (micFail,"minormagnifyingbutton is  not displayed successfully")
    End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggersprofiel").Exist Then
	   call GEN_CreateScreenShot (micPass,"Answered questions are  displayed successfully")
   	Else
	   call GEN_CreateScreenShot (micFail,"Answered questions are  not displayed successfully")
   	   Exit Function
	End If	
	If Browser("cbn Browser").Page("cbn Page").Image("btBack").Exist Then
	   Browser("cbn Browser").Page("cbn Page").Image("btBack").Click
	Else
	   call GEN_CreateScreenShot (micFail,"Terug Button is not displayed successfully")
   	   Exit Function
	End If
	If Browser("cbn Browser").Page("cbn Page").Image("minorkennisedit").Exist Then
	   Browser("cbn Browser").Page("cbn Page").Image("minorkennisedit").Click	
	Else
	  call GEN_CreateScreenShot (micFail,"Kennis Edit Button is not displayed successfully")
   	End If
	wait 0,500
	If Browser("cbn Browser").Page("cbn Page").Image("btNextPage").Exist Then
			Browser("cbn Browser").Page("cbn Page").Image("btNextPage").Click
	End If	
	wait 0,500
	Browser("cbn Browser").Page("cbn Page").Image("btOk").Click
	wait 0,500
	Browser("cbn Browser").Page("cbn Page").Image("btOk").Click
	wait 0,500
	Browser("cbn Browser").Page("cbn Page").Image("btOk").Click
	wait 0,500
	Browser("cbn Browser").Page("cbn Page").Image("btOk").Click
	wait 0,500
	If Browser("cbn Browser").Page("cbn Page").Image("btOk").Exist Then
		Browser("cbn Browser").Page("cbn Page").Image("btOk").Click
	End If
	wait 0,500
	If Browser("cbn Browser").Page("cbn Page").WebElement("Uw kennis en ervaring").Exist Then
	   call GEN_CreateScreenShot (micPass,"KnowledgeandExperience updation message is  displayed successfully")
   	Else
	   call GEN_CreateScreenShot (micFail,"KnowledgeandExperience updation message is not displayed successfully")
	   Exit Function
	End If
	Browser("cbn Browser").Page("cbn Page").Image("minorknowledgemagnify").Click
	wait 0,500
	If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggersprofiel").Exist Then
	   call GEN_CreateScreenShot (micPass,"Answered questions are  displayed successfully")
 	Else
	   call GEN_CreateScreenShot (micFail,"Answered questions are not displayed successfully")
   	End If
End Function

Function FNC_VerifyingKnowledgeEditButton()
   Browser("cbn Browser").Page("cbn Page").Link("beleggersprofiel").WaitProperty "Visible",True,20000
   If Browser("cbn Browser").Page("cbn Page").Link("beleggersprofiel").Exist Then
        Browser("cbn Browser").Page("cbn Page").Link("beleggersprofiel").Click
    Else
      call GEN_CreateScreenShot (micFail,"beleggersprofiel is not displayed successfully")              
   End If
   wait 2
   If Browser("cbn Browser").Page("cbn Page").Image("editbutton").Exist(10) and Browser("cbn Browser").Page("cbn Page").Image("kenniseditbutton").Exist(10) Then
	   call GEN_CreateScreenShot (micFail,"Knowledge and Experience_Edit Button for deelA and deelB is displayed successfully")
	   Exit function
   else
	   call GEN_CreateScreenShot (micPass,"Knowledge and Experience_Edit Button for deelA and deelB is not displayed successfully")
	   Exit function
   End If
End Function

Function FNC_ModifyingKnowledgeandExperiencequestionnaire()
    Dim DeelAactualMessage,DeelBactualMessage
   Browser("cbn Browser").Page("cbn Page").Link("beleggersprofiel").WaitProperty "Visible",True,20000
   If Browser("cbn Browser").Page("cbn Page").Link("beleggersprofiel").Exist Then
      Browser("cbn Browser").Page("cbn Page").Link("beleggersprofiel").Click
      Wait 1,500
      call GEN_CreateScreenShot (micPass,"Beleggersprofiel page is displayed successfully")
   Else
   	  call GEN_CreateScreenShot (micFail,"Beleggersprofiel page is not displayed successfully")               
      Exit Function
   End If
   Browser("cbn Browser").Page("cbn Page").Image("editbutton").WaitProperty "Visible",True,10000
   If Browser("cbn Browser").Page("cbn Page").Image("editbutton").Exist Then
   	 Browser("cbn Browser").Page("cbn Page").Image("editbutton").Click
   Else
   	 call GEN_CreateScreenShot (micFail,"Beleggersprofiel page is not displayed successfully")
     Exit Function
   End If	
    If Browser("cbn Browser").Page("cbn Page").WebRadioGroup("rselectedAnswers").Exist Then
	    Browser("cbn Browser").Page("cbn Page").WebRadioGroup("rselectedAnswers").Select Data("Selectanswer")
   		wait 0,500
   	End If
	If Browser("cbn Browser").Page("cbn Page").Image("btNextPage").Exist Then
		Browser("cbn Browser").Page("cbn Page").Image("btNextPage").Click
	End If
	wait 0,500
	Browser("cbn Browser").Page("cbn Page").Image("btOk").Click
	wait 0,500
	Browser("cbn Browser").Page("cbn Page").Image("btOk").Click
	wait 0,500
	Browser("cbn Browser").Page("cbn Page").Image("btOk").Click
	If Browser("cbn Browser").Page("cbn Page").Image("btOk").Exist Then
		Browser("cbn Browser").Page("cbn Page").Image("btOk").Click
	End If
	If Browser("cbn Browser").Page("cbn Page").WebList("selectedProfile").Exist Then
		Browser("cbn Browser").Page("cbn Page").Image("btOk").Click
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Het risicoprofiel is opgeslage").Exist Then
	  DeelAactualMessage = Trim(Browser("cbn Browser").Page("cbn Page").WebElement("Het risicoprofiel is opgeslage").GetROProperty("innertext"))
	  call GEN_CreateScreenShot (micPass,"Risicoprofiel per portefeuille updation message for deelA is displayed successfully")
	Else
	  call GEN_CreateScreenShot (micFail,"Risicoprofiel per portefeuille updation message for deelA is not displayed successfully")
      Exit Function
	End If
	Browser("cbn Browser").Page("cbn Page").Image("magnifyingbutton").Click
	wait 0,500
	If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggersprofiel").Exist Then
	   call GEN_CreateScreenShot (micPass,"Answered questions for deelA are displayed successfully")
	Else
	   call GEN_CreateScreenShot (micFail,"Answered questions for deelA are not displayed successfully")
	   Exit Function
	End If
	If Browser("cbn Browser").Page("cbn Page").Image("btBack").Exist Then
	   Browser("cbn Browser").Page("cbn Page").Image("btBack").Click
	Else
	   call GEN_CreateScreenShot (micFail,"Terug Button is not displayed successfully")
	   Exit Function
	End If
	If Browser("cbn Browser").Page("cbn Page").Image("kenniseditbutton").Exist Then
	   Browser("cbn Browser").Page("cbn Page").Image("kenniseditbutton").Click	
	Else
	   call GEN_CreateScreenShot (micFail,"Kennis Edit Button is not displayed successfully")
	End If
	wait 0,500
    If Browser("cbn Browser").Page("cbn Page").WebRadioGroup("rselectedAnswers").Exist Then
	    Browser("cbn Browser").Page("cbn Page").WebRadioGroup("rselectedAnswers").Select Data("Selectanswer")
   		wait 0,500
   	End If
	If Browser("cbn Browser").Page("cbn Page").Image("btNextPage").Exist Then
		Browser("cbn Browser").Page("cbn Page").Image("btNextPage").Click
	End If
	wait 0,500
	Browser("cbn Browser").Page("cbn Page").Image("btOk").Click
	wait 0,500
	Browser("cbn Browser").Page("cbn Page").Image("btOk").Click
	wait 0,500
	Browser("cbn Browser").Page("cbn Page").Image("btOk").Click
	wait 0,500
	If Browser("cbn Browser").Page("cbn Page").Image("btOk").Exist Then
		Browser("cbn Browser").Page("cbn Page").Image("btOk").Click
	End If
	wait 0,500
	If Browser("cbn Browser").Page("cbn Page").Image("btOk").Exist Then
		Browser("cbn Browser").Page("cbn Page").Image("btOk").Click
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Uw kennis en ervaring").Exist Then
	   DeelBactualMessage = Trim(Browser("cbn Browser").Page("cbn Page").WebElement("Uw kennis en ervaring").GetROProperty("innertext"))
	   call GEN_CreateScreenShot (micPass,"KnowledgeandExperience updation message for deelB "& DeelBactualMessage &" is displayed successfully")
	Else
	   call GEN_CreateScreenShot (micFail,"KnowledgeandExperience updation message for deelB is not displayed successfully")
	   Exit Function
	End If
	
	Browser("cbn Browser").Page("cbn Page").Image("knowledgemagnifyingbutton").Click
	wait 0,500
	If Browser("cbn Browser").Page("cbn Page").WebElement("Beleggersprofiel").Exist Then
	   call GEN_CreateScreenShot (micPass,"Answered questions for deelB are displayed successfully")
	Else
		call GEN_CreateScreenShot (micFail,"Answered questions for deelB are not displayed successfully")
	End If
End Function

Function FNC_VerifyingEdit_UpdationOptionInVerm()
	   If Browser("cbn Browser").Page("cbn Page").Link("beleggersprofiel").Exist Then
	        Browser("cbn Browser").Page("cbn Page").Link("beleggersprofiel").Click
	    Else
	    call GEN_CreateScreenShot (micFail,"beleggersprofiel is not present")               
	    End If
	   wait 2
	   If  Browser("cbn Browser").Page("cbn Page").WebTable("aandelenorder_mifid").Exist then 
	   call GEN_CreateScreenShot (micPass,"VERM_VMBX_VMBA_VMBT is  not displayed successfully")
	   Exit function
	   else
	   call GEN_CreateScreenShot (micFail,"VERM_VMBX_VMBA_VMBT is  displayed successfully")
	   Exit function
	   End If
End Function

Function FNC_VerifyingEditButtonInSTAndVM()
	If Browser("cbn Browser").Page("cbn Page").Link("Beheer").Exist Then
	   Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
	Else
	   call GEN_CreateScreenShot (micPass,"Beheer Link is not displayed successfully")
	   Exit function
	End If
	If Browser("Beheer").Page("Beheer").WebElement("Al uw producten op een").Exist Then
	   Browser("Beheer").Page("Beheer").WebElement("Al uw producten op een").Click
	Else
	   call GEN_CreateScreenShot (micFail,"Al uw producten op een is not displayed successfully")
	   Exit function
	End If
	set obj=Browser("cbn Browser").Page("cbn Page").WebTable("mifidKlantafsprakentable")
	acctext=Trim(Data("SearchAccountNumber"))
	eflag=false
	cname=Trim(Data("colname"))
	Call FNC_WebtableInMifid(obj,cname,acctext,eflag)
	If Browser("cbn Browser").Page("cbn Page").Link("hier").Exist Then
	   Browser("cbn Browser").Page("cbn Page").Link("hier").Click	
	Else
		call GEN_CreateScreenShot (micFail,"hier Link is not displayed successfully")
	End If		
	If Browser("cbn Browser").Page("cbn Page").Image("editbutton").Exist(10) and Browser("cbn Browser").Page("cbn Page").Image("kenniseditbutton").Exist(10) Then
	   call GEN_CreateScreenShot (micFail,"Knowledge and Experience_Edit Button for deelA and deelB is displayed successfully")
	   Exit function
   else
	   call GEN_CreateScreenShot (micPass,"Knowledge and Experience_Edit Button for deelA and deelB is not displayed successfully")
	   Exit function
   End If	
End Function

Function FNC_WebtableInMifid(objname,cname,acctext,eflag)
cname=cint(trim(cstr(cname)))
If objname.Exist Then
	Rc = objname.RowCount
	For i = 1 To Rc Step 1
		Cc = objname.ColumnCount(i)
		For j = 1 To Cc Step 1
			cellval=objname.GetCellData(i,j)
			If strcomp(acctext,cellval) = 0 Then
				If eflag=true Then
					datevalu=objname.GetCellData(i,j+cname)
					Environment("deeldate") = trim(datevalu)
					If instr(Environment("deeldate"),"ERROR: The specified cell does not exist.") > 0 Then
					
					Else
						If Environment("deeldate")<> "" Then
							call GEN_CreateScreenShot (micPass,"correct date is  displayed successfully"&Environment("deeldate"))							
						Else
							call GEN_CreateScreenShot (micFail,"correct date is  not displayed successfully"&Environment("deeldate"))							
						End If
						wait 2
						Exit for
					End If						
				Else
					objname.ChildItem(i,j+cname,"Image",0).click
					call GEN_CreateScreenShot (micPass,"Object clicked successfully")
					wait 2
					Exit Function
				End If				
			End If
			Exit For
		Next
	Next 						
Else
	call GEN_CreateScreenShot (micFail,"investmenttable  is not Displayed")	 
End If
End Function
'*********************************************** End of MIfid   ********************************************************************************************
'*****************************SMEMALMOI starts here*************************
'1. Function name:validate_error_MOI
   'Description:Validate the error on page for MOI data

Function FNC_validate_error_MOI()
	Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
	Browser("Beheer").Page("Beheer").Link("Zelf direct online regelen").Click
	Browser("cbn Browser").Page("cbn Page").Link("Bevoegdheden beheren").Click
	If Browser("cbn Browser").Page("cbn Page").Image("Error_moi").Exist then
	  Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
	Else 
	  Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
	End If

End Function

Function FNC_underconstruction_contract()
  	wait 1
	Browser("Accesscontract").Page("overeenkomst toegang").Image("open-/dichtklappen").Click
    Browser("Accesscontract").Page("overeenkomst toegang").Link("wijzigen").Click
	Browser("Accesscontract").Page("overeenkomst toegang").WebEdit("requiredcontractnumber").Set Data("AccountNumber")
	Browser("Accesscontract").Page("overeenkomst toegang").Link("zoeken").Click
	Browser("Accesscontract").Page("overeenkomst toegang").Link("akkoord").Click
	version1=Browser("overeenkomst toegang").Page("overeenkomst toegang").Frame("main").WebTable("actieve versie").GetCellData(3,1)
	rowno1=Browser("overeenkomst toegang").Page("overeenkomst toegang").Frame("main").WebTable("actieve versie").GetRowWithCellText(version1,1)
	Set childobj1=Browser("overeenkomst toegang").Page("overeenkomst toegang").Frame("main").WebTable("actieve versie").ChildItem(rowno1,1,"Link",obj)
	childobj1.Click
	
	if Browser("Accesscontract").Dialog("Message from webpage").Exist then 
	  Browser("Accesscontract").Dialog("Message from webpage").WinButton("OK").Click
	Else 
	End if   
	Browser("Accesscontract").Page("overeenkomst toegang").Image("ok").Click
    wait 0,500
	Browser("Accesscontract").Page("overeenkomst toegang").Image("ok").Click
	Browser("Accesscontract").Page("overeenkomst toegang").WebRadioGroup("radPrintOptions").Select "activatebutnoprint"
	Browser("Accesscontract").Page("overeenkomst toegang").Image("ok").Click

	activationCode=Browser("overeenkomst toegang").Page("overeenkomst toegang").Frame("main").WebElement("activatiecode").GetROProperty ("outertext")
	put_Actcode=trim(split(activationCode,":")(1))
	Environment("put_Actcode")=put_Actcode
    
    If Browser("overeenkomst toegang").Page("overeenkomst toegang").Frame("main").WebElement("activatiecode").Exist Then
      Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")	
	Else 
	  Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
    End If
    wait 1
	Browser("Accesscontract").Close
End Function


Function FNC_activate_contract()
	 wait 1
    Browser("Accesscontract").Page("overeenkomst toegang").Image("open-/dichtklappen").Click
	Browser("Accesscontract").Page("overeenkomst toegang").Link("activeren").Click
    Browser("Accesscontract").Page("overeenkomst toegang").WebEdit("requiredcontractnumber").Set Data("AccountNumber")
	Browser("Accesscontract").Page("overeenkomst toegang").Link("zoeken").Click
	Browser("Accesscontract").Page("overeenkomst toegang").Link("akkoord").Click
	
	getactcode=Environment("put_Actcode")
	
	Browser("Accesscontract").Page("overeenkomst toegang").WebEdit("txtActivationCode").Set trim(getactcode)
	wait 2
	If Browser("Accesscontract").Page("overeenkomst toegang").WebEdit("txtActivationCode").Exist Then
	  Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
	Else
      Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
	End If
	wait 1
	Browser("Accesscontract").Page("overeenkomst toegang").Image("ok").Click
End Function

Function FNC_navigate_Bevoegdhedenbeheren()

	Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
    Browser("Beheer").Page("Beheer").Link("Zelf direct online regelen").Click
    Browser("cbn Browser").Page("cbn Page").Image("tabs_prive_inactive").Click
    Browser("cbn Browser").Page("cbn Page").Link("Bevoegdheden beheren").Click
    If Browser("cbn Browser").Page("cbn Page").WebElement("Bevoegdheden beheren").exist Then
      Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
	Else 
	  Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
	End If
	wait 2
	Browser("cbn Browser").Close
End Function

Function FNC_Malsign()

	Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
    Browser("Beheer").Page("Beheer").Link("Zelf direct online regelen").Click
    Browser("cbn Browser").Page("cbn Page").Image("tabs_prive_inactive").Click
       Browser("cbn Browser").Page("cbn Page").Link("Identificatiecode toestaan").Click
    if Browser("cbn Browser").Page("cbn Page").WebElement("Identificatiecode toestaan").Exist then
      Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")	
	Else 
	  Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
	End If
    
	dropvalue=Browser("cbn Browser").Page("cbn Page").WebList("selectedMalSel").GetROProperty("default value")
	While (Browser("cbn Browser").Page("cbn Page").WebElement("nog verzenden").Exist=false)  
	If dropvalue="Nee, niet toestaan" Then
		Browser("cbn Browser").Page("cbn Page").WebList("selectedMalSel").select("Ja, toestaan")
	Else 
	    Browser("cbn Browser").Page("cbn Page").WebList("selectedMalSel").select("Nee, niet toestaan")
	End If
	wait 2
	Wend
	Browser("cbn Browser").Page("cbn Page").Image("wijzigingen verzenden").Click
	Browser("cbn Browser").Page("cbn Page").Image("btSendAll").Click
	signcode_mal=Browser("cbn Browser").Page("cbn Page").WebElement("chal").GetROProperty("innertext")
	wait 1
	call FNC_edentifierSigning_genericsigning(signcode_mal)
	wait 1
	     If Browser("cbn Browser").Page("cbn Page").WebElement("BeheerOvereenkomst verzenden").Exist then
	       Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
		 Else
		   Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
	     End If
	     wait 1
End Function

Function FNC_view_contract()
    wait 1
	Browser("Accesscontract").Page("overeenkomst toegang").Image("open-/dichtklappen").Click
	Browser("Accesscontract").Page("overeenkomst toegang").Link("raadplegen").Click
	Browser("Accesscontract").Page("overeenkomst toegang").Link("overeenkomst").Click
	Browser("Accesscontract").Page("overeenkomst toegang").WebList("searchtype").Select("op business contactnr")
	Browser("Accesscontract").Page("overeenkomst toegang").WebEdit("requiredbusinesscontactnr").Set Data("AccountNumber")
	Browser("Accesscontract").Page("overeenkomst toegang").Link("zoeken").Click
	Browser("Accesscontract").Page("overeenkomst toegang").Link("akkoord").Click
	version=Browser("overeenkomst toegang").Page("overeenkomst toegang").Frame("main").WebTable("actieve versie").GetCellData(3,1)
    Environment("version")=version
	IF Browser("overeenkomst toegang").Page("overeenkomst toegang").Frame("main").WebTable("actieve versie").Exist Then
		 Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
		 versionNumber= Browser("overeenkomst toegang").Page("overeenkomst toegang").Frame("main").WebTable("actieve versie").GetCellData(3,1)
		 Reporter.ReportEvent micPass ,"the active version is ", ""&versionNumber&""
	 Else 
	     Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
	End If
End Function

Function FNC_close_accesscontract()
   
    If Browser("Accesscontract").Exist Then
    	Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
    	
 	 Else 
	     Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
    End If
    wait 1
End Function
Function FNC_verifyversion()

	prev=Environment("version")
	newPrev=prev+1
	version1=Browser("overeenkomst toegang").Page("overeenkomst toegang").Frame("main").WebTable("actieve versie").GetCellData(3,1)
     If cint(newPrev)=cint(version1) or Browser("overeenkomst toegang").Page("overeenkomst toegang").Frame("main").WebTable("actieve versie").Exist Then
     	Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
	 Else 
	     Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
     End If
		
End Function
'function to - to check all option on MAL screen

Function FNC_check_MALscreen()
	If Browser("cbn Browser").Page("cbn Page").WebElement("Mijn rekeningen").Exist Then
	Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
	End If
	wait 2
	Browser("Beheer").Page("Beheer").Link("Zelf direct online regelen").Click
	wait 0,500
	Browser("cbn Browser").Page("cbn Page").Image("tabs_prive_inactive").Click
	wait 0,500
 If Browser("cbn Browser").Page("cbn Page").WebElement("Services").Exist Then
	   wait 0,500
	   Browser("cbn Browser").Page("cbn Page").Link("Identificatiecode toestaan").Click
End If
		wait 0,500
	
		If Browser("cbn Browser").Page("cbn Page").WebElement("Identificatiecode toestaan").Exist Then
		        
		    If Browser("cbn Browser").Page("cbn Page").WebElement("rekeninghouder").Exist Then
	          Call FNC_captureScreenShotComponent(true,"Field should be present ","Dropdown displayed successfully")
	        Else
	           Call FNC_captureScreenShotComponent(false,"Field should be present ","Dropdown not displayed successfully")
	        End If
	       
	       If Browser("cbn Browser").Page("cbn Page").WebElement("bevoegde").Exist Then
	           Call FNC_captureScreenShotComponent(true,"Coulumn should be present ","Coulumn displayed successfully")
	        Else
	       	   Call FNC_captureScreenShotComponent(false,"Coulumn should be present ","Coulumn not displayed successfully")
	        End If
	        
	        If Browser("cbn Browser").Page("cbn Page").WebElement("gebruik van identificatiecode").Exist Then
	          Call FNC_captureScreenShotComponent(true,"Coulumn should be present ","Coulumn displayed successfully")
	        Else
	           Call FNC_captureScreenShotComponent(false,"Coulumn should be present ","Coulumn not displayed successfully")
	        End If
	        
	        If Browser("cbn Browser").Page("cbn Page").WebElement("in onderhoud").Exist Then
	           Call FNC_captureScreenShotComponent(true,"geen dropdown should be disabled ","geen dropdown is disabled successfully")
		    Else
		       Call FNC_captureScreenShotComponent(false,"geen dropdown should be disabled ","geen dropdown is not disabled successfully")
		    End If
		      
		   End If
		   
		   SystemUtil.CloseProcessByName("firefox.exe")
End Function

Function FNC_close_ABN()

	If Browser("cbn Browser").Exist Then
		Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
	Else 
	  Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
	End If
	Browser("cbn Browser").Close
	
End Function

Function FNC_MOI_limitset()
	Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
	Browser("Beheer").Page("Beheer").Link("Zelf direct online regelen").Click
	Browser("cbn Browser").Page("cbn Page").Image("tabs_prive_inactive").Click
	Browser("cbn Browser").Page("cbn Page").Link("Bevoegdheden beheren").Click
	wait 1
	StrAllItems=Browser("cbn Browser").Page("cbn Page").WebList("selectedContract").GetROProperty("items count")
	For intCounter = 0 to StrAllItems
	mystring=Browser("cbn Browser").Page("cbn Page").WebList("selectedContract").GetItem(intCounter+1)
	myarr=split(mystring," ")
	myvari= myarr(0)
	' Regular expression to fetch only digits
	Set myRegExp = New RegExp
	myRegExp.Global = True
	myRegExp.Pattern = "[^\d]"
	strDigits = myRegExp.Replace(myvari, "")
	
	fla=strcomp(strDigits,Data("parms"),1)
		If not fla Then
		Browser("cbn Browser").Page("cbn Page").WebList("selectedContract").Select(intCounter)
		Exit for
	    End If
    Next
    wait 1
    dropvalue=Browser("cbn Browser").Page("cbn Page").WebList("selectedAuthorisationSel_Mo").GetROProperty("default value")
	If dropvalue="gedeeltelijk" Then
	Browser("cbn Browser").Page("cbn Page").Link("details").Click	
	ElseIf dropvalue="volledig" or dropvalue="geen" Then
		Browser("cbn Browser").Page("cbn Page").WebList("selectedAuthorisationSel_Mo").select("gedeeltelijk")
	End If
	wait 1
	Browser("cbn Browser").Page("cbn Page").Link("instellingen wijzigen").Click
	Browser("cbn Browser").Page("cbn Page").WebRadioGroup("signingAuthorisation_306").Select "4"
	Browser("cbn Browser").Page("cbn Page").WebRadioGroup("numberOfCosigners_new306").Select "1"

Browser("cbn Browser").Page("cbn Page").WebEdit("personalLimit_new421").Set "8000000"
Browser("cbn Browser").Page("cbn Page").Image("okay").Click
    If Environment("browserType") = "FIREFOX"  Then
		Call FNC_captureScreenShotComponent(true,"dialog box should diplayed","dialog box diplayed")
    Elseif Browser("cbn Browser").Dialog("Message from webpage").Exist then
	    Call FNC_captureScreenShotComponent(true,"dialog box should diplayed","dialog box diplayed")
	else
		 Call FNC_captureScreenShotComponent(false,"dialog box diplayed","dialog box not diplayed")
	End If	

	wait 1
	Browser("cbn Browser").Page("cbn Page").WebEdit("personalLimit_new421").Set 240000
	Browser("cbn Browser").Page("cbn Page").Image("okay").Click	
	wait 0,500

	if Browser("cbn Browser").Page("cbn Page").WebElement("bevoegdheden beheren -instellingen").Exist then
	  Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
	Else
	   Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
 	 End if
	 wait 1
	Browser("cbn Browser").Page("cbn Page").Image("OK en terug naar overzicht").Click
	wait 1
	if Browser("cbn Browser").Page("cbn Page").WebElement("Bevoegdheden beheren").Exist then
	   Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
 	Else	
	   Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
 	 End if
	Browser("cbn Browser").Page("cbn Page").Image("wijzigingen verzenden").Click
	wait 0,500
	If Browser("cbn Browser").Page("cbn Page").Image("btSendAll").Exist Then
		Browser("cbn Browser").Page("cbn Page").Image("btSendAll").Click
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("chal").Exist Then
		signcode_mal=Browser("cbn Browser").Page("cbn Page").WebElement("chal").GetROProperty("innertext")
    	wait 1
		FNC_edentifierSigning_genericsigning(signcode_mal)
	     If Browser("cbn Browser").Page("cbn Page").WebElement("BeheerOvereenkomst verzenden").Exist then
	       Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
		 Else 
		   Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
	     End If
	     wait 1
	     Else 
	     Browser("cbn Browser").Close
	  End If
End Function

Function FNC_MOI_viewlimitAC()
	
    wait 1
	Browser("Accesscontract").Page("overeenkomst toegang").Image("open-/dichtklappen").Click
	Browser("Accesscontract").Page("overeenkomst toegang").Link("raadplegen").Click
	Browser("Accesscontract").Page("overeenkomst toegang").Link("overeenkomst").Click
	Browser("Accesscontract").Page("overeenkomst toegang").WebEdit("requiredcontractnumber").Set Data("AccountNumber")
	Browser("Accesscontract").Page("overeenkomst toegang").Link("zoeken").Click
	Browser("Accesscontract").Page("overeenkomst toegang").Link("akkoord").Click
	version1=Browser("overeenkomst toegang").Page("overeenkomst toegang").Frame("main").WebTable("actieve versie").GetCellData(3,1)
	rowno1=Browser("overeenkomst toegang").Page("overeenkomst toegang").Frame("main").WebTable("actieve versie").GetRowWithCellText(version1,1)
	Set childobj1=Browser("overeenkomst toegang").Page("overeenkomst toegang").Frame("main").WebTable("actieve versie").ChildItem(rowno1,1,"Link",obj)
	childobj1.Click
		
	cname=Data("parms") '"R.D.U. Fpcszxez" 
	'Serach for required string in webtable
	rowno=Browser("overeenkomst toegang").Page("overeenkomst toegang").Frame("main").WebTable("bevoegde").GetRowWithCellText(cname,1)
	Set childobj=Browser("overeenkomst toegang").Page("overeenkomst toegang").Frame("main").WebTable("bevoegde").ChildItem(rowno,1,"Link",obj)
	childobj.Click
	wait 1
	Browser("Accesscontract").Page("overeenkomst toegang").Image("Bevoegdheden voor rekeningen").Click
	Browser("Accesscontract").Page("overeenkomst toegang").Link("acctlink").Click
	Browser("Accesscontract").Page("overeenkomst toegang").Link("gespecificeerd").Click
	If Browser("overeenkomst toegang").Page("overeenkomst toegang").Frame("main").WebTable("limieten").Exist then
	 Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
	Else 
	   Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
	End If 

End Function

Function FNC_Set_MOI_With_Sign()
 
   Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
	If Browser("Beheer").Page("Beheer").Link("Bevoegdheden beheren").Exist Then
    	Browser("Beheer").Page("Beheer").Link("Bevoegdheden beheren").Click
    Else
    	Browser("Beheer").Page("Beheer").Link("Zelf direct online regelen").Click
    	wait 1
		Browser("cbn Browser").Page("cbn Page").Image("tabs_prive_inactive").Click
		wait 1
		Browser("cbn Browser").Page("cbn Page").Link("Bevoegdheden beheren").Click
	End If
	wait 1	
    dropvalue=Browser("cbn Browser").Page("cbn Page").WebList("selectedAuthorisationSel_Mo").GetROProperty("default value")
	If dropvalue="gedeeltelijk" Then
		Browser("cbn Browser").Page("cbn Page").Link("details").Click
	
	ElseIf dropvalue="volledig" or dropvalue="geen" Then
		Browser("cbn Browser").Page("cbn Page").WebList("selectedAuthorisationSel_Mo").select("gedeeltelijk")
	End If
    wait 2
    Browser("cbn Browser").Page("cbn Page").Link("instellingen wijzigen").Click
    Browser("cbn Browser").Page("cbn Page").WebRadioGroup("signingAuthorisation_306").Select "4"
Browser("cbn Browser").Page("cbn Page").WebRadioGroup("numberOfCosigners_new306").Select "1"
Browser("cbn Browser").Page("cbn Page").WebEdit("personalLimit_new421").Set "8000000"
	If Browser("cbn Browser").Page("cbn Page").Image("okay").Exist Then
		Browser("cbn Browser").Page("cbn Page").Image("okay").Click	
	Else
		Browser("cbn Browser").Page("cbn Page").Image("ok_Mo").Click
	End If
    	Call FNC_captureScreenShotComponent(true,"dialog box diplayed", "dialog box diplayed")	
	Browser("cbn Browser").Page("cbn Page").WebEdit("personalLimit_new306").Set 240000
	If Browser("cbn Browser").Page("cbn Page").Image("okay").Exist Then
		Browser("cbn Browser").Page("cbn Page").Image("okay").Click	
	Else
		Browser("cbn Browser").Page("cbn Page").Image("ok_Mo").Click
	End If
	wait 0,500
	If Browser("cbn Browser").Page("cbn Page").WebElement("bevoegdheden beheren -instellingen").Exist then
	  Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
	Else 
	   Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
	 End if
	 wait 1
	Browser("cbn Browser").Page("cbn Page").Image("OK en terug naar overzicht").Click
	wait 1
	If Browser("cbn Browser").Page("cbn Page").WebElement("Bevoegdheden beheren").Exist then
       Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
 	Else 
	   Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
	End if
	
	Browser("cbn Browser").Page("cbn Page").Image("wijzigingen verzenden").Click
	wait 0,500
	If Browser("cbn Browser").Page("cbn Page").Image("btSendAll").Exist Then
       Browser("cbn Browser").Page("cbn Page").Image("btSendAll").Click
       wait 4
	End If
	
	If Browser("cbn Browser").Page("cbn Page").WebElement("chal").Exist Then
       signcode_mal=Browser("cbn Browser").Page("cbn Page").WebElement("chal").GetROProperty("innertext")
		wait 1
	  FNC_edentifierSigning_genericsigning(signcode_mal)
	     If Browser("cbn Browser").Page("cbn Page").WebElement("Overeenkomst verzenden").Exist then
	       Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
		 Else 
		   Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
	     End If
	     wait 1
	     Browser("cbn Browser").Close
	     wait 5
    Else 
	     Browser("cbn Browser").Close
    End If      
   End Function  
   
Function FNC_Change_MAL_Sign_TS()
		Dim dropvalue
	Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
 	If Browser("Beheer").Page("Beheer").Link("Bevoegdheden identificatiecode").Exist Then
    	Browser("Beheer").Page("Beheer").Link("Bevoegdheden identificatiecode").Click
    Else
		Browser("Beheer").Page("Beheer").Link("Zelf direct online regelen").Click
	wait 1
		Browser("cbn Browser").Page("cbn Page").Image("tabs_prive_inactive").Click
	wait 1
		Browser("cbn Browser").Page("cbn Page").Link("Identificatiecode toestaan").Click
	End If
    wait 2	

	dropvalue=Browser("cbn Browser").Page("cbn Page").WebList("selectedMalSel").GetROProperty("default value")
    wait 1
	If dropvalue="Nee, niet toestaan" Then
		Browser("cbn Browser").Page("cbn Page").WebList("selectedMalSel").select("Ja, toestaan")
	Else 
	    Browser("cbn Browser").Page("cbn Page").WebList("selectedMalSel").select("Nee, niet toestaan")
	End If 
	 
	Browser("cbn Browser").Page("cbn Page").Image("wijzigingen verzenden").Click
	Browser("cbn Browser").Page("cbn Page").Image("btSendAll").Click
	Wait 2
	signcode_mal=Browser("cbn Browser").Page("cbn Page").WebElement("chal").GetROProperty("innertext")
	
		wait 1
	 FNC_edentifierSigning_genericsigning(signcode_mal)
		wait 1
          If Browser("cbn Browser").Page("cbn Page").WebElement("Overeenkomst verzenden").Exist then
           Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
	     Else
		   Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
	     End If
	     wait 1   
End Function

 Function FNC_MAL_VerifyNewVersion()
    wait 1
	Browser("Accesscontract").Page("overeenkomst toegang").Image("open-/dichtklappen").Click
	Browser("Accesscontract").Page("overeenkomst toegang").Link("raadplegen").Click
	Browser("Accesscontract").Page("overeenkomst toegang").Link("overeenkomst").Click
	Browser("Accesscontract").Page("overeenkomst toegang").WebEdit("requiredcontractnumber").Set Data("AccountNumber")
	Browser("Accesscontract").Page("overeenkomst toegang").Link("zoeken").Click
	Browser("Accesscontract").Page("overeenkomst toegang").Link("akkoord").Click

If Browser("overeenkomst toegang").Page("overeenkomst toegang").Frame("main").WebTable("actieve versie").Exist Then
      Call FNC_captureScreenShotComponent(true,"Active version should be displayed successfully","Active version is displayed succussfully")
  Else
      Call FNC_captureScreenShotComponent(false,"Active version should be displayed successfully","Active version is not displayed succussfully")
    End If 
End Function

   Function FNC_MAL_co()
   	Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
    Browser("Beheer").Page("Beheer").Link("Zelf direct online regelen").Click
    Browser("cbn Browser").Page("cbn Page").Image("tabs_prive_inactive").Click
    Browser("cbn Browser").Page("cbn Page").Link("Identificatiecode toestaan").Click
    if Browser("cbn Browser").Page("cbn Page").WebElement("Identificatiecode toestaan").Exist then
      Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
	Else
	  Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
	End If
    dropvalue=Browser("cbn Browser").Page("cbn Page").WebList("selectedMalSel_Cosign").GetROProperty("default value")
    wait 2
	If dropvalue="Nee, niet toestaan" Then
		Browser("cbn Browser").Page("cbn Page").WebList("selectedMalSel_Cosign").select("Ja, toestaan")
	Else 
	    Browser("cbn Browser").Page("cbn Page").WebList("selectedMalSel_Cosign").select("Nee, niet toestaan")
	End If 
	
	Browser("cbn Browser").Page("cbn Page").Image("wijzigingen verzenden").Click
	If Browser("cbn Browser").Page("cbn Page").Image("btSendAll").Exist Then
	  	Browser("cbn Browser").Page("cbn Page").Image("btSendAll").Click
	  	Wait 2
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("chal").Exist Then
		signcode_mal=Browser("cbn Browser").Page("cbn Page").WebElement("chal").GetROProperty("innertext")
		wait 1
	FNC_edentifierSigning_genericsigning(signcode_mal)
		
	     If Browser("cbn Browser").Page("cbn Page").WebElement("Overeenkomst verzenden").Exist then
 			  Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
 		 Else 
	  		Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
     	 End If   
     End if
     wait 1
   End function
 
 Function FNC_MAL_cosign()
    Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
    Browser("Beheer").Page("Beheer").Link("Zelf direct online regelen").Click
    Browser("cbn Browser").Page("cbn Page").Image("tabs_prive_inactive").Click
    Browser("cbn Browser").Page("cbn Page").Link("Identificatiecode toestaan").Click
    If Browser("cbn Browser").Page("cbn Page").WebElement("Identificatiecode toestaan").Exist then
      Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
	Else 
	  Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
	End If
	dropvalue=Browser("cbn Browser").Page("cbn Page").WebList("selectedMalSel_Cosign").GetROProperty("default value")
    wait 2
	If dropvalue="Nee, niet toestaan" Then
		Browser("cbn Browser").Page("cbn Page").WebList("selectedMalSel_Cosign").select("Ja, toestaan")
	Else 
	    Browser("cbn Browser").Page("cbn Page").WebList("selectedMalSel_Cosign").select("Nee, niet toestaan")
	End If 
	wait 1	
	Browser("cbn Browser").Page("cbn Page").Image("wijzigingen verzenden").Click
	If Browser("cbn Browser").Page("cbn Page").Image("btSendAll").Exist Then
		Browser("cbn Browser").Page("cbn Page").Image("btSendAll").Click
	End If
	Wait 2
	If Browser("cbn Browser").Page("cbn Page").WebElement("chal").Exist Then
		signcode_mal=Browser("cbn Browser").Page("cbn Page").WebElement("chal").GetROProperty("innertext")
		wait 1
	  	FNC_edentifierSigning_genericsigning(signcode_mal)	
	    If Browser("cbn Browser").Page("cbn Page").WebElement("Overeenkomst verzenden").Exist then
 			 Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
 		Else 
	  		 Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
     	End If
     	wait 1
     End If
   End Function

   Function FNC_cosignversion_AC()
	    wait 1
		Browser("Accesscontract").Page("overeenkomst toegang").Image("open-/dichtklappen").Click
		Browser("Accesscontract").Page("overeenkomst toegang").Link("raadplegen").Click
		Browser("Accesscontract").Page("overeenkomst toegang").Link("overeenkomst").Click
		Browser("Accesscontract").Page("overeenkomst toegang").WebEdit("requiredcontractnumber").Set Data("AccountNumber")
		Browser("Accesscontract").Page("overeenkomst toegang").Link("zoeken").Click
		Browser("Accesscontract").Page("overeenkomst toegang").Link("akkoord").Click
		version1=Browser("overeenkomst toegang").Page("overeenkomst toegang").Frame("main").WebTable("actieve versie").GetCellData(3,1)
		If Browser("overeenkomst toegang").Page("overeenkomst toegang").Frame("main").WebTable("actieve versie").Exist Then
		  	Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
 		Else 
	  		 Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
		End If

   End Function

   Function FNC_SME_cosignerfirstandsecond()
		Browser("cbn Browser").Page("cbn Page").Link("Takenlijst").Click
	wait 4
	if Browser("Actielijst").Page("Actielijst").WebElement("cosignnotification").exist or Browser("Actielijst").Page("Actielijst").WebElement("nextcosignnoti").exist then
      Call FNC_captureScreenShotComponent(true,"cosigner should present","cosigner present")
	Else 
		   Call FNC_captureScreenShotComponent(false,"cosigner should present","cosigner not present")
	End if
	Browser("Actielijst").Page("Actielijst").WebCheckBox("WebCheckBox").click
	Browser("Actielijst").Page("Actielijst").WebButton("geselecteerde taken verzenden").Click
	wait 1
	Browser("Actielijst").Page("Actielijst").WebButton("verzenden").Click
	if Browser("Actielijst").Page("Actielijst").WebElement("Opdracht verzenden").exist then
	  wait 4
      ED1SignOnCode = Browser("Actielijst").Page("Actielijst").WebElement("sign").GetROProperty("innertext")
	    wait 1
   FNC_edentifierSigning_takenlist(ED1SignOnCode)
            Else 

				 Call FNC_captureScreenShotComponent(false,"user should on Mijn rekeningen","user is not on Mijn rekeningen")

				 End if
           wait 2  
	  if Browser("Actielijst").Page("Actielijst").WebElement("Medeondertekenaars").exist then
    Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
		 Else 
	 Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
	  End if
	
	 Browser("Actielijst").Page("Actielijst").Link("Ok").Click
	 wait 2
	SystemUtil.CloseProcessByName("firefox.exe")
	wait 2
End Function


Function FNC_SME_lastcosigner()
	Browser("cbn Browser").Page("cbn Page").Link("Takenlijst").Click
	wait 2
	if Browser("Actielijst").Page("Actielijst").WebElement("Takenlijst").exist then	
      Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
	Else 
		   Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
	End if
	Browser("Actielijst").Page("Actielijst").WebCheckBox("WebCheckBox").click
	Browser("Actielijst").Page("Actielijst").WebButton("geselecteerde taken verzenden").Click
	Browser("Actielijst").Page("Actielijst").WebButton("verzenden").Click
	if Browser("Actielijst").Page("Actielijst").WebElement("Opdracht verzenden").exist then
	  wait 4
      ED1SignOnCode = Browser("Actielijst").Page("Actielijst").WebElement("sign").GetROProperty("innertext")
	FNC_edentifierSigning_takenlist(ED1SignOnCode)  
          
             wait 4
            	Call FNC_captureScreenShotComponent(true,"user should on Mijn rekeningen","user is on Mijn rekeningen")
            
        Else 
                 Call FNC_captureScreenShotComponent(false,"user should on Mijn rekeningen","user is not on Mijn rekeningen")
             End if
           wait 2  
		
	SystemUtil.CloseProcessByName("firefox.exe")
End Function

Function FNC_ChangeMAl()
	Dim dropvalue
	
 	Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
Browser("Beheer").Page("Beheer").Link("Zelf direct online regelen").Click

	Browser("cbn Browser").Page("cbn Page").Image("tabs_prive_inactive").Click
	Browser("cbn Browser").Page("cbn Page").Link("Identificatiecode toestaan").Click
	
	Browser("cbn Browser").Page("cbn Page").Link("Toegang tot rekening van").Click
    wait 2	

	dropvalue=Browser("cbn Browser").Page("cbn Page").WebList("selectedMalSel").GetROProperty("default value")
    wait 1
	If dropvalue="Nee, niet toestaan" or dropvalue="No, not allowed" Then
	    Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
		Browser("cbn Browser").Page("cbn Page").WebList("selectedMalSel").Select(0)
	Else 
	    Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
	    Browser("cbn Browser").Page("cbn Page").WebList("selectedMalSel").Select(1)
	End If 
	 If Browser("cbn Browser").Page("cbn Page").Image("wijzigingen verzenden").Exist Then
	 	Browser("cbn Browser").Page("cbn Page").Image("wijzigingen verzenden").Click	
	 ElseIf Browser("cbn Browser").Page("cbn Page").Image("send changes").Exist Then
		Browser("cbn Browser").Page("cbn Page").Image("send changes").Click
	End If
	Browser("cbn Browser").Close
End Function


Function FNC_SetAccessContractWoAct()
Browser("Accesscontract").Page("overeenkomst toegang").Link("overeenkomst toegang").Click
	If Browser("Accesscontract").Page("overeenkomst toegang").Exist Then
	  Browser("Accesscontract").Page("overeenkomst toegang").Link("wijzigen").Click
	  Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
	Else
	Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
	End If
wait 0,500
Browser("Accesscontract").Page("overeenkomst toegang").WebEdit("requiredcontractnumber").Set Data("AccountNumber")
Browser("Accesscontract").Page("overeenkomst toegang").Link("zoeken").Click
wait 0,500
Browser("Accesscontract").Page("overeenkomst toegang").Link("akkoord").Click
wait 0,500

Browser("Accesscontract").Page("overeenkomst toegang").Frame("main").Link("version").Click
Browser("Accesscontract").Dialog("Message from webpage").WinButton("OK").Click

End Function

Function FNC_Verify_Warning()
	Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
    wait 0,500
  
 If Browser("Beheer").Page("Beheer").Link("Wijzigingen verzenden").Exist Then
  	Browser("Beheer").Page("Beheer").Link("Wijzigingen verzenden").Click
  	ElseIf Browser("Beheer").Page("Beheer").WebElement("Productaanvragen verzenden").Exist Then
  	Browser("Beheer").Page("Beheer").WebElement("Productaanvragen verzenden").Click
End If  
  wait 0,500
	 Browser("cbn Browser").Page("cbn Page").Image("btSendAll").Click
	
	signcode_mal=Browser("cbn Browser").Page("cbn Page").WebElement("chal").GetROProperty("innertext")
	wait 1

FNC_edentifierSigning_takenlist(ED1SignOnCode)
	wait 1
	     If Browser("cbn Browser").Page("cbn Page").WebElement("Overeenkomst verzenden").Exist then
	       Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
		 Else
		   Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
	     End If
SystemUtil.CloseProcessByName("firefox.exe")    
    
End Function

Function FNC_Verify_Product_Details()
	
Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click

wait 0,250

Browser("Beheer").Page("Beheer").Link("Al uw producten op een").Click

Browser("cbn Browser").Page("cbn Page").Link("opties_1").Click
Browser("cbn Browser").Page("cbn Page").Link("details van dit product").Click

wait 1
If Browser("cbn Browser").Page("cbn Page").WebElement("Productdetails").Exist Then
Call FNC_captureScreenShotComponent(true,"The Product Details Page should be displayed","The Product details Page is displayed successfully")
Else 
    Call FNC_captureScreenShotComponent(false,"The Product Details Page should be displayed","The Product details Page is not displayed successfully")
End if

SystemUtil.CloseProcessByName("firefox.exe")

End Function

Function FNC_Verify_Transaction_Creation()
	
If Browser("cbn Browser").Page("cbn Page").WebElement("Personaliseren").Exist Then
Call FNC_captureScreenShotComponent(true,"The Transaction should not be created","The Transaction is not created")
Else 
    Call FNC_captureScreenShotComponent(false,"The Transaction should not be created","The Transaction is not created")
End if

SystemUtil.CloseProcessByName("firefox.exe")

End Function

Function FNC_Sign_Cosigner()
  
	Browser("cbn Browser").Page("cbn Page").Link("Takenlijst").Click
    Wait 1
    Browser("Actielijst").Page("Actielijst").Sync
	if Browser("Actielijst").Page("Actielijst").WebElement("cosignnotification").exist or Browser("Actielijst").Page("Actielijst").WebElement("nextcosignnoti").exist then
           Call FNC_captureScreenShotComponent(true,"cosigner ssould present","cosigner present")
	Else 
		   Call FNC_captureScreenShotComponent(false,"cosigner should present","cosigner not present")
	End if
    Browser("Actielijst").Page("Actielijst").WebButton("alles selecteren en verzenden").Click
    Wait 0,500
    Browser("Actielijst").Page("Actielijst").WebButton("verzenden").Click
    Wait 3,500
	
	if Browser("Actielijst").Page("Actielijst").WebElement("Opdracht verzenden").exist then
	  wait 4
      ED1SignOnCode = Browser("Actielijst").Page("Actielijst").WebElement("sign").GetROProperty("innertext")
FNC_edentifierSigning_takenlist(ED1SignOnCode)    
  
            Else 
                 Call FNC_captureScreenShotComponent(false,"user should on takenlijst", "user is not on takenlijst")
             End if
           wait 2  
            If Browser("Actielijst").Page("Actielijst").WebElement("Medeondertekenaars").Exist then
            Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")
	Else 
	        Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")
	End if
    
     Browser("Actielijst").Page("Actielijst").Link("Ok").Click
     ComponentStatus = True
     Browser("Actielijst").Close
End Function
Function FNC_Cosigner2_Sign()
	Browser("cbn Browser").Page("cbn Page").Link("Takenlijst").Click
    Wait 2
    Browser("Actielijst").Page("Actielijst").Sync
     Browser("Actielijst").Page("Actielijst").WebElement("WebElement").Click
	wait 2
    Browser("Actielijst").Page("Actielijst").Link("Bewerken").Click

    Wait 1
    If Browser("Actielijst").Page("Actielijst").WebElement("Opdracht bewerken").Exist Then
    Call FNC_captureScreenShotComponent(true,"verify user is on required page","user is on required page")

    Browser("Actielijst").Page("Actielijst").WebButton("Ja").Click
    
    Wait 2
    Browser("Overboeken").Page("Overboeken").WebEdit("transferDescription").Set("New Value")
    Browser("Overboeken").Page("Overboeken").WebButton("verder").Click
	Browser("Overboeken").Page("Overboeken").WebButton("later verzenden").Click
wait 1
    Browser("Actielijst").Page("Actielijst").Link("Takenlijst").Click

    Wait 2
    Browser("Actielijst").Page("Actielijst").Sync
    Wait 2
    if Browser("Actielijst").Page("Actielijst").WebElement("cosignnotification").exist or Browser("Actielijst").Page("Actielijst").WebElement("nextcosignnoti").exist then
      Call FNC_captureScreenShotComponent(true,"cosigner should present","cosigner present")
 Else 
	   Call FNC_captureScreenShotComponent(false,"cosigner should present","cosigner not present")
	End if
	wait 2
	 Else 
    Call FNC_captureScreenShotComponent(false,"verify user is on required page","user is not on required page")

    End If
	
    Browser("Actielijst").Close	
    
End Function
Function FNC_Login_Create_Access()
	Browser("cbn Browser").Page("cbn Page").Link("Takenlijst").Click
	 Wait 2
	 If Browser("Actielijst").Page("Actielijst").WebButton("alles selecteren en verzenden").Exist Then
	 Call FNC_captureScreenShotComponent(true,"The Required Page should be displayed","The Required page is displayed successfully")
 Else 
     Call FNC_captureScreenShotComponent(false,"The Required Page should not be displayed","The Required page is not displayed")
    End If
     
     If Browser("Actielijst").Page("Actielijst").WebElement("Verwijderen").Exist Then
      Browser("Actielijst").Page("Actielijst").WebElement("WebElement").Click
	Call FNC_captureScreenShotComponent(true,"The Delete Icon should be present","The Delete Icon is displayed successfully")
	wait 0,250
     If Browser("Actielijst").Page("Actielijst").Link("Bewerken").Exist Then
     Call FNC_captureScreenShotComponent(true,"The Edit Icon should be present","The Edit Icon are displayed successfully")
 Else 
     Call FNC_captureScreenShotComponent(false,"The Edit And Delete Icon should be present","The Edit And Delete Icon are not displayed")
     End If
     End If
     Browser("Actielijst").Close
End Function
'Author - Nilesh
'***** Validating view access***
Function FNC_Login_View_Access()
	
	Browser("cbn Browser").Page("cbn Page").Link("Takenlijst").Click
	
	 Wait 2
    Browser("Actielijst").Page("Actielijst").Sync
     Browser("Actielijst").Page("Actielijst").WebElement("WebElement").Click
	
	wait 0,250
	
    If Browser("Actielijst").Page("Actielijst").WebElement("Verwijderen").Exist Then
      Call FNC_captureScreenShotComponent(true," Delete Icon should be present","Delete Icon is displayed successfully")
  Else 
  	  Call FNC_captureScreenShotComponent(false,"Delete Icon should be present","Delete Icon is not displayed")
    End If
   
     Browser("Actielijst").Page("Actielijst").WebElement("Verwijderen").Click
     
     wait 0,250
     
     Browser("Actielijst").Page("Actielijst").WebButton("Ja").Click

     If Browser("Actielijst").Page("Actielijst").WebElement("Verwijderen mislukt").Exist Then
         
         Call FNC_captureScreenShotComponent(true,"The Warning should be successfully displayed","The warning is  displayed successfully")
    Else 
         Call FNC_captureScreenShotComponent(false,"The Warning should not be successfully displayed","The warning is not displayed")
    End If
     Browser("Actielijst").Close
		
End Function
' Author - Nilesh

'**** Login Sign Access**
Function FNC_Login_Sign_Access()

	Browser("cbn Browser").Page("cbn Page").Link("Takenlijst").Click
	
	wait 1
	
	Browser("Actielijst").Page("Actielijst").Sync
     Browser("Actielijst").Page("Actielijst").WebElement("WebElement").Click
	wait 2
	
	If Browser("Actielijst").Page("Actielijst").Link("Bewerken").Exist Then
     Call FNC_captureScreenShotComponent(false,"The Edit Button should be present","The Edit button is displayed successfully")
 Else 
     Call FNC_captureScreenShotComponent(true,"The Edit Button should not be present","The Edit button is not displayed")
     End If

    Browser("Actielijst").Page("Actielijst").WebElement("Verwijderen").Click
     
     wait 0,250
     
     Browser("Actielijst").Page("Actielijst").WebButton("Ja").Click
     
     If Browser("Actielijst").Page("Actielijst").WebElement("Verwijderen mislukt").Exist Then
     Call FNC_captureScreenShotComponent(true,"The Warning should be successfully displayed","The warning is  displayed successfully")
  Else 
     Call FNC_captureScreenShotComponent(false,"The Warning should not be successfully displayed", "The warning is not displayed")
     End If
     
     Browser("Actielijst").Page("Actielijst").WebCheckBox("WebCheckBox").Set("on")
     Browser("Actielijst").Page("Actielijst").WebButton("geselecteerde taken verzenden").Click
     Browser("Actielijst").Page("Actielijst").WebButton("verzenden").Click
    wait 2
    if Browser("Actielijst").Page("Actielijst").WebElement("Opdracht verzenden").exist then
	  wait 4
      ED1SignOnCode = Browser("Actielijst").Page("Actielijst").WebElement("sign").GetROProperty("innertext")
FNC_edentifierSigning_takenlist(ED1SignOnCode)
            Call FNC_captureScreenShotComponent(true,"user should on Mijn rekeningen","user is on Mijn rekeningen")
       Else 
            Call FNC_captureScreenShotComponent(false,"user should on Mijn rekeningen","user is not on Mijn rekeningen")
             
             End if
        
		SystemUtil.CloseProcessByName("firefox.exe")        
 End Function

Function FNC_edentifierSigning_takenlist(ED1SignOnCode)
		 
		EdentifierType = Environment("EdentifierType")
    	 If Environment("EdentifierType") = "ED1" Then
	  	SystemUtil.Run "iexplore.exe",Environment("ED1_URL"),"","","3"
		Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").Sync
		Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("AccountNumber").Set Data("AccountNumber")
		Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("SequenceNumber").Set Data("CardNumber")
		Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("Challenge").Set ED1SignOnCode
		Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebButton("GenerateResponse").Click
		ED1_Response = Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebElement("ED1_Response").GetROProperty("innertext")
		ED1_SignONResponse = Mid(ED1_Response,4,6)
		Browser("E.dentifier-1 simulator").Close
		Browser("cbn Browser").Page("cbn Page").WebEdit("response_srv").Set ED1_SignONResponse
		Browser("cbn Browser").Page("cbn Page").WebElement("OK").Click
		wait 1
		ElseIf Environment("EdentifierType") = "ED2" Then
		SystemUtil.Run "iexplore.exe",Environment("ED2_URL"),"","","3"
		      Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebEdit("AccountNumber").Set Data("AccountNumber")
     		  Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebEdit("SequenceNumber").Set Data("CardNumber")
		      Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebRadioGroup("Unconnected").Select "UNC"
		      Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebEdit("Challenge").Set ED1SignOnCode
		      Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebRadioGroup("Send").Select "SIGN"
		      Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebButton("GenerateResponse").Click
			Wait 0,500
			  ED_Response = Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebElement("ED2_Response").GetROProperty("innertext")
			  ED_Response = Trim(Mid(ED_Response,11,8))
			  
			  Browser("E.dentifier-2 simulator").Close
			  Browser("Actielijst").Page("Actielijst").WebEdit("response").Set ED_Response
			  Browser("Actielijst").Page("Actielijst").WebElement("Verzenden").Click

		wait 1

		 End If
 End Function
		 
		 
Function FNC_edentifierSigning_genericsigning(signcode_mal)
		 EdentifierType = Environment("EdentifierType")
    	 If Environment("EdentifierType") = "ED1" Then
	  	SystemUtil.Run "iexplore.exe",Environment("ED1_URL"),"","","3"
		Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").Sync
		Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("AccountNumber").Set Data("AccountNumber")
		Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("SequenceNumber").Set Data("CardNumber")
		Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("Challenge").Set signcode_mal
		Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebButton("GenerateResponse").Click
		ED1_Response = Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebElement("ED1_Response").GetROProperty("innertext")
		ED1_SignONResponse = Mid(ED1_Response,4,6)
		Browser("E.dentifier-1 simulator").Close
		Browser("cbn Browser").Page("cbn Page").WebEdit("response_srv").Set ED1_SignONResponse
		Browser("cbn Browser").Page("cbn Page").WebElement("OK").Click
		wait 1
		ElseIf Environment("EdentifierType") = "ED2" Then
		SystemUtil.Run "iexplore.exe",Environment("ED2_URL"),"","","3"
		      Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebEdit("AccountNumber").Set Data("AccountNumber")
     		  Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebEdit("SequenceNumber").Set Data("CardNumber")
		      Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebRadioGroup("Unconnected").Select "UNC"
		      Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebEdit("Challenge").Set signcode_mal
		      Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebRadioGroup("Send").Select "SIGN"
		      Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebButton("GenerateResponse").Click
			Wait 0,500
			  ED_Response = Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebElement("ED2_Response").GetROProperty("innertext")
			  ED_Response = Trim(Mid(ED_Response,11,8))
			  Browser("E.dentifier-2 simulator").Close
			  Browser("cbn Browser").Page("cbn Page").WebEdit("e2UnconnectedResponse").Set ED_Response
			  Browser("cbn Browser").Page("cbn Page").WebElement("OK & Verzenden").Click

		wait 1

		 End If
End Function


'*****************************SMEMALMOI ends here*************************
Function FNC_clearBrowserCacheAndCookies()
	
	 Select Case UCase(Environment("browserType"))
      Case "IE"
       SystemUtil.Run "iexplore.exe","","","","3"
      Case "FIREFOX"
       SystemUtil.Run "firefox.exe","","","","3"
	  End Select  
	wait 3
	Set oShell = CreateObject("WScript.Shell")
	oShell.SendKeys "+^{DEL}" 
	wait 2
	oShell.SendKeys "{ENTER}"
	wait 3
	
	 Select Case UCase(Environment("browserType"))
      Case "IE"
       SystemUtil.CloseProcessByName("iexplore.exe")
      Case "FIREFOX"
       SystemUtil.CloseProcessByName("firefox.exe")
	  End Select

 	'SystemUtil.CloseProcessByName(Environment("browserType"))
	  
End Function

Function FNC_getPaymentModelId(API_Response, alias)

	positionofSignItemPaymentbeneficiary = ((InStr(1,API_Response,alias))-38)

	PositionofSourceID = (InStr(positionofSignItemPaymentbeneficiary,API_Response,"id"))
	PositionofstartSourceID = PositionofSourceID+4
	SearchEndofSourceID = PositionofSourceID+5
	'' search for the end of SourceID  position related to this transaction
	PositionofEndSourceID = (InStr(SearchEndofSourceID,API_Response,""""))
	SourceIDPositions = (PositionofEndSourceID - PositionofstartSourceID)-1
	'' Capture the SourceID
	SignItemSourceID = (Mid(API_Response,PositionofstartSourceID,SourceIDPositions))
	Environment("PaymentModelId") = SignItemSourceID

End Function

Function FNC_getObjectCount(API_Response)
	Count=0
	startPosition = 1
	For Iterator = 1 To 1000 Step 1
	'StartPosition of "relatedDirectDebit"
	startPosition = instr(startPosition,API_Response,"relatedDirectDebit")
	'Logic to exit for loop
	If startPosition=0 Then
		'Assigning Count value
		Environment("ObjectCount")=Count
		'Exiting for loop
		Exit for
	End If
	startPosition = startPosition+5
	'Incrementing Count by 1 for every iteration
	Count=Count+1
Next
End Function

Function FNC_Capture_Status_getDirectDebitExecutionRule_directSigningIndicator(API_Response, creditorId)

''Search for the beneficiary name position
positionofScheduledPaymentbeneficiary = (InStr(API_Response,creditorId))
'' search for the sourceID position related to this transaction

PositionoftypeofStatus = (InStr(positionofScheduledPaymentbeneficiary,API_Response,"status"))
searchPosinitionofIDend = PositionoftypeofStatus+15
PosinitionofIDstart = PositionoftypeofStatus+11

'' search for the end of Status position related to this transaction
PosinitionofIDend = (InStr(searchPosinitionofIDend,API_Response,""""))
IDPositions = PosinitionofIDend - PosinitionofIDstart
'' Capture the Status
StatusofSDD = (Mid(API_Response,PosinitionofIDstart,IDPositions))
 Environment("Status_SDD") = StatusofSDD
 
StartofresourcetypeID = positionofScheduledPaymentbeneficiary-250
 PositionoftypeofResourceType = (InStr(StartofresourcetypeID,API_Response,"id"))
 searchPosinitionofIDendID = PositionoftypeofResourceType+20
PosinitionofIDstartID = PositionoftypeofResourceType+15
'' search for the end of ID position related to this transaction
searchPosinitionofIDendID = (InStr(searchPosinitionofIDendID,API_Response,""""))
IDPositionsID = searchPosinitionofIDendID - PosinitionofIDstartID
'' Capture the Status
IDofSDD = (Mid(API_Response,PosinitionofIDstartID,IDPositionsID))
 Environment("ID_SDD") = IDofSDD
 
 End function

Function FNC_Navigate_Services()
	Dim filename
	
	browserType = Environment("browserType")
	Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
	If UCase(browserType) = "IE" Then
		Browser("Beheer").Page("Beheer").Link("Zelf direct online regelen").Click
	ElseIf UCase(browserType) = "CHROME" Then
		Browser("Beheer").Page("Beheer").Link("Zelf direct online regelen").Click
	End If
	Browser("cbn Browser").Page("cbn Page").Image("Tabs_zakelijk").Click
	Browser("cbn Browser").Page("cbn Page").Link("E.dentifier2 software").Click
	Browser("cbn Browser").Page("cbn Page").Frame("mcp-wid-editorialcontent-ifram").Link("Direct downloaden").Click
	Wait 4,500
	Filepath = "X:\ATAF\Channels_Services\Result\"&TEST_SCENARIO_NAME
	Wait 3,500
	If UCase(browserType) = "IE" Then
		If Dialog("0% of setup_0200.exe from").Dialog("File Download - Security").WinButton("Save").Exist Then
			wait 3
			Dialog("0% of setup_0200.exe from").Dialog("File Download - Security").WinButton("Save").Click
			wait 1
			Dialog("0% of setup_0200.exe from").Dialog("Save As").WinEdit("File name:").Set Filepath
	   		Dialog("0% of setup_0200.exe from").Dialog("Save As").WinButton("Save").Click
	   		Dialog("Download complete").WinButton("Close").Click
	    	Call FNC_captureScreenShotComponent(true,"Download E,dentifier2 Software should happen successfully","Download of E.dentifier2 happened successfully") 
	    	
	    ElseIf Browser("cbn Browser").WinObject("Notification").Exist Then
	    	Browser("cbn Browser").WinObject("Notification").WinButton("Dropdown").Click
			Browser("cbn Browser").WinMenu("ContextMenu").Select "Save as"
			Wait 2,500
			Browser("cbn Browser").Dialog("Save As").WaitProperty "visible",True,75000
			If Browser("cbn Browser").Dialog("Save As").Exist Then
				Wait 2,500				
				Filepath = "X:\ATAF\Channels_Services\Result\"&TEST_SCENARIO_NAME
				Browser("cbn Browser").Dialog("Save As").WinEdit("File name:").Set Filepath
				Browser("cbn Browser").Dialog("Save As").WinButton("Save").Click
				Wait 3,500									
				FileLocation = "X:\ATAF\Channels_Services\Result\"&TEST_SCENARIO_NAME&".exe"
				Set fso=createobject("Scripting.FileSystemObject")		
				Wait 3,500
				If fso.FileExists(FileLocation) or Browser("cbn Browser").WinObject("Notification").Static("Notification bar Text").Exist Then
					Call FNC_captureScreenShotComponent(true,"E,dentifier2 Software should be downloaded successfully","E.dentifier2 software is downloaded successfully")
					If fso.FileExists(FileLocation) Then
						fso.DeleteFile(FileLocation)
					End If
 				Else
					Call FNC_captureScreenShotComponent(false,"E,dentifier2 Software should be downloaded successfully","E.dentifier2 software is downloaded successfully") 
				End If
	 		Else
				Call FNC_captureScreenShotComponent(false,"E,dentifier2 Software should be downloaded successfully","E.dentifier2 software is downloaded successfully") 
			End If

		End If
				
	ElseIf UCase(browserType) = "CHROME" Then
		Window("Google Chrome").Dialog("Save As").WaitProperty "visible",True,75000
		If Window("Google Chrome").Dialog("Save As").Exist Then
			Set objShell = CreateObject("WScript.Shell")				   
			Wait 3,500
			objShell.SendKeys "{DEL}"
			Wait 3,500
			Window("Google Chrome").Dialog("Save As").WinEdit("File name:").Set Filepath
	    	Wait 3,500									
			FileLocation = "X:\ATAF\Channels_Services\Result\"&TEST_SCENARIO_NAME&".exe"
			Set fso=createobject("Scripting.FileSystemObject")
			If fso.FileExists(FileLocation) Then
			 	fso.DeleteFile(FileLocation)
			End If
			Wait 5,500
			Window("Google Chrome").Dialog("Save As").WinButton("Save").Click
			Wait 15,000
			If fso.FileExists(FileLocation) Then
				Wait 2,500
				Call FNC_captureScreenShotComponent(true,"E,dentifier2 Software should be downloaded successfully","E.dentifier2 software is downloaded successfully")
				Exit Function
			Else
				Call FNC_captureScreenShotComponent(false,"E,dentifier2 Software should be downloaded successfully","E.dentifier2 software is not downloaded successfully") 
			End If	    	
		Else
			Call FNC_captureScreenShotComponent(false,"E,dentifier2 Software should be downloaded successfully","E.dentifier2 software is not downloaded successfully") 
		End If
	
	End If
End Function
 
 Function FNC_ValidatingGeoblocking()
	If Browser("cbn Browser").Page("cbn Page").Link("Beheer").Exist Then 
		   Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
	Call FNC_captureScreenShotComponent(True,"User should navigate to Beheer Page","User navigate to Beheer page successfully") 
	    Reporter.ReportEvent micPass, "User should navigate to Beheer Page","User navigate to Beheer page successfully"
	Else
	 Call FNC_captureScreenShotComponent(False,"Beheer link should be displayed","Beheer link is displayed") 
	 Reporter.ReportEvent micFail, "Beheer link should be displayed","Beheer link is displayed"
	End If
      If Browser("Tools").Page("Bankieren - cbn_3").WebElement("Instellingen overboeken buitenland").Exist Then
    	Browser("Tools").Page("Bankieren - cbn_3").WebElement("Instellingen overboeken buitenland").Click
		Call FNC_captureScreenShotComponent(True,"Instellingen overboeken navigated successfully","Instellingen overboeken navigated successfully") 
	    Reporter.ReportEvent micPass, "Instellingen overboeken navigated successfully","Instellingen overboeken navigated successfully"
    Else
	  	Call FNC_captureScreenShotComponent(False,"Instellingen overboeken should be displayed","Instellingen overboeken should be displayed") 
	  Reporter.ReportEvent micFail, "Instellingen overboeken should be displayed","Instellingen overboeken should be displayed"
	End If 
	If Data("ValidateError")="Y" Then
		If Browser("cbn Browser").Page("cbn Page").WebElement("BeheerBetaalprofiel Buitenland").Exist Then
			Browser("cbn Browser").Page("cbn Page").WebElement("BeheerBetaalprofiel Buitenland").Click
			If Browser("cbn Browser").Page("cbn Page").Image("Ok & Naar Verzenden").Exist Then
	   			Browser("cbn Browser").Page("cbn Page").Image("Ok & Naar Verzenden").Click
	   		   Call FNC_captureScreenShotComponent(True,"User clicked on Ok & Naar Verzenden","User clicked on Ok & Naar Verzenden") 
	   		   Reporter.ReportEvent micPass, "User clicked on Ok & Naar Verzenden","User clicked on Ok & Naar Verzenden successfully"
			Else 
			   Call FNC_captureScreenShotComponent(False,"User did not click on Ok & Naar Verzenden","User did not click on Ok & Naar Verzenden") 
	   		   Reporter.ReportEvent micFail, "User did not click on Ok & Naar Verzenden","User did not click on Ok & Naar Verzenden"
	   		   Exit function
			End If 
		Else
			   Call FNC_captureScreenShotComponent(False,"User should navigate to BeheerBetaalprofiel Page","User not navigated to BeheerBetaalprofiel Page") 
			   Reporter.ReportEvent micFail, "User should navigate to BeheerBetaalprofiel Page","User not navigated to BeheerBetaalprofiel Page"
		   		Exit Function
		End If
	End If
End Function


Function FNC_NavigationToGeoblocking()
	Call FNC_logtimeDetails()
	If Browser("cbn Browser").Page("cbn Page").Link("Beheer").Exist Then 
	   	Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
		If Browser("Beheer").Page("Beheer").WebElement("Beheer").Exist Then
			Call FNC_captureScreenShotComponent(TRUE,"Beheer Page Navigation","User is able to navigate to Beheer page successfully")
		  Else
		   Call FNC_captureScreenShotComponent(FALSE,"Beheer Page Navigation","User is not able to navigate to Beheer page")
		   Exit Function
		End If 
	End If
	
	If Browser("Beheer").Page("Beheer").Link("Instellingen overboeken").Exist Then 
	   Browser("Beheer").Page("Beheer").Link("Instellingen overboeken").Click
		If Browser("cbn Browser").Page("cbn Page").WebElement("BeheerBetaalprofiel Buitenland").Exist Then 
		   Call FNC_captureScreenShotComponent(TRUE,"BeheerBetaalprofiel Page Navigation","User is able to navigate to BeheerBetaalprofiel page successfully")
		Else
		   Call FNC_captureScreenShotComponent(FALSE,"BeheerBetaalprofiel Page Navigation","User is not able to navigate to BeheerBetaalprofiel page")
		   Exit Function
		End If
	End If 

End Function

Function FNC_SetGeoblockvalues ()
	Dim objTable,rowValues,columnNames
	Set objTable = Browser("cbn Browser").Page("cbn Page").WebTable("Betaalprofiel Buitenland overboeken")
	rowValues = Data("TableColumnValues")
	columnNames = Data("TableColumnNames")	
	Call FNC_WebTable_Event(objTable,1,columnNames,rowValues,"WebList","7","","")
	
	If Browser("cbn Browser").Page("cbn Page").Image("Ok & Naar Verzenden").Exist Then
	   Browser("cbn Browser").Page("cbn Page").Image("Ok & Naar Verzenden").Click
	End If 
	
	Wait 2
	
	If Data("ErrorMessageCode") <>"" Then
		FNC_ValidateErrorMessage ()	
	End If

	If Data("Geoflag") <>"" Then
		Select Case UCase(browserType)
			  Case "IE"
			   exeBrowser = "iexplore.exe"
			  Case "FIREFOX"
			   exeBrowser = "firefox.exe"
			  Case "CHROME"
			   exeBrowser = "chrome.exe"
		    End Select	 
		SystemUtil.CloseProcessByName(exeBrowser)
	End If
End Function
	
Function FNC_Geoblocking_Signin ()
	Dim challenge,ED1_Response,ED1_SignONResponse
	If Browser("cbn Browser").Page("cbn Page").WebElement("FFChal").Exist Then
		challenge=Browser("cbn Browser").Page("cbn Page").WebElement("FFChal").GetROProperty("innertext")
    Else
		challenge=Browser("cbn Browser").Page("cbn Page").WebElement("chal").GetROProperty("innertext")
	End If
	wait 1
	browserType = Environment("browserType")
     Select Case UCase(browserType)
      Case "IE"
       exeBrowser = "iexplore.exe"
      Case "FIREFOX"
       exeBrowser = "firefox.exe"
      Case "CHROME"
       exeBrowser = "chrome.exe"
     End Select     
     
	SystemUtil.Run exeBrowser,Environment("ED1_URL"),"","","3"
	Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").Sync
	Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("AccountNumber").Set Data("AccountNumber")
	Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("SequenceNumber").Set Data("CardNumber")
	Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("Challenge").Set challenge
	Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebButton("GenerateResponse").Click
	ED1_Response = Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebElement("ED1_Response").GetROProperty("innertext")
	ED1_SignONResponse = Mid(ED1_Response,4,6)
	Browser("E.dentifier-1 simulator").Close
	If Data("Negative") = "Y" Then
		Browser("cbn Browser").Page("cbn Page").WebEdit("response_srv").Set("123")
		Browser("cbn Browser").Page("cbn Page").WebElement("OK").Click
		Call FNC_captureScreenShotComponent(TRUE,"GeoBlock Error message","Geoblock error message is displayed successfully")
	Else 
	    Browser("cbn Browser").Page("cbn Page").WebEdit("response_srv").Set ED1_SignONResponse
	    Browser("cbn Browser").Page("cbn Page").WebElement("OK").Click
	    Call FNC_captureScreenShotComponent(TRUE,"GeoBlocking Sign-in","Geoblocking Signing is done successfully")
	End If
End Function

Function digiincrement(digival)
	If len(digival)=2 Then
		digiincrement=digival
		Exit function
	else
	digiincrement="0"&digival
	Exit function
	End If	
End Function

Function FNC_NavigateStandbyServicesViaTools()
	If Browser("cbn Browser").Page("cbn Page").Link("Tools").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Tools").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Tools should be downloaded successfully","Tools is not downloaded successfully")
	End If
	If Browser("Tools").Page("Tools").Link("Stand_By_Service").Exist Then
		Browser("Tools").Page("Tools").Link("Stand_By_Service").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Stand_By_Service should be downloaded successfully","Stand_By_Service is not downloaded successfully")		
	End If
	
End Function

Function FNC_UpdatingProductdetailsInStandByservice()
	If Browser("cbn Browser").Page("cbn Page").WebElement("Wijzigen").Exist Then
		Browser("cbn Browser").Page("cbn Page").WebElement("Wijzigen").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Wijzigen should be downloaded successfully","Wijzigen is not downloaded successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").WebEdit("sbsproductname").Exist Then
		Browser("cbn Browser").Page("cbn Page").WebEdit("sbsproductname").Set Data("sbsproductnam")
	Else
		Call FNC_captureScreenShotComponent(false,"sbsproductname should be displayed successfully","sbsproductname is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Wijzigingen_opslaan").Exist Then
		Browser("cbn Browser").Page("cbn Page").WebElement("Wijzigingen_opslaan").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Wijzigingen_opslaan should be displayed successfully","Wijzigingen_opslaan is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").Image("sbsToevoegen").Exist Then
		Browser("cbn Browser").Page("cbn Page").Image("sbsToevoegen").Click
	Else
		Call FNC_captureScreenShotComponent(false,"sbsToevoegen should be displayed successfully","sbsToevoegen is not displayed successfully")
	End If
	wait 3
	If Browser("cbn Browser").Page("cbn Page").WebList("sbsname1").Exist Then
		Browser("cbn Browser").Page("cbn Page").WebList("sbsname1").Select Data("sbsproductnam1")
	Else
		Call FNC_captureScreenShotComponent(false,"sbsname1 should be displayed successfully","sbsname1 is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").WebEdit("sbsname2").Exist Then
		Browser("cbn Browser").Page("cbn Page").WebEdit("sbsname2").Set Data("sbsproductnam2")
	Else
		Call FNC_captureScreenShotComponent(false,"sbsname2 should be displayed successfully","sbsname2 is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").WebEdit("sbsname3").Exist Then
		Browser("cbn Browser").Page("cbn Page").WebEdit("sbsname3").Set Data("sbsproductnam3")
	Else
		Call FNC_captureScreenShotComponent(false,"sbsname3 should be displayed successfully","sbsname3 is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").WebEdit("sbsname4").Exist Then
		Browser("cbn Browser").Page("cbn Page").WebEdit("sbsname4").Set Data("sbsproductnam4")
	Else
		Call FNC_captureScreenShotComponent(false,"sbsname4 should be displayed successfully","sbsname4 is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Opslaan").Exist Then
		Browser("cbn Browser").Page("cbn Page").WebElement("Opslaan").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Opslaan should be displayed successfully","Opslaan is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").Link("Deze pagina printen").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Deze pagina printen").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Deze pagina printen should be displayed successfully","Deze pagina printen is not displayed successfully")
	End If
	If Window("Mozilla Firefox").Dialog("Print").WinButton("OK").Exist Then
	
		Window("Mozilla Firefox").Dialog("Print").WinButton("OK").Click
		Call FNC_captureScreenShotComponent(True,"products details should be displayed successfully","products details are  displayed successfully")
	Else
		Call FNC_captureScreenShotComponent(false," products details are displayed successfully","products details are not displayed successfully")
	End If
End Function


Function FNC_sbsonlinelinksearch()
	Set objTable = Browser("cbn Browser").Page("cbn Page").WebTable("CustomerViewAccountList")
	If Trim(Data("Rekeningnummer")) <> "" Then
	  rowCustViewAcctList  = FNC_WebTable_Event(objTable,1,"soort;Rekeningnummer",Data("Soort") & ";" & Data("Rekeningnummer"),"","","rekeningnummer;saldo/waarde", rowValues)
   Else 
	  rowCustViewAcctList  = FNC_WebTable_Event(objTable,1,"soort",Data("Soort"),"","","rekeningnummer;saldo/waarde", rowValues)
   End If
	If rowCustViewAcctList <> "" Then
		If UCase(Trim(Data("NavigationType"))) = "LINK" Then
			Set optiesTable = objTable.ChildItem(rowCustViewAcctList,6,"WebTable",0)
			Set optiesLink = optiesTable.ChildItem(2,2,"Link",0)
			optiesLink.click
		ElseIf UCase(Trim(Data("NavigationType"))) = "IMAGE" Then
			objTable.ChildItem(rowCustViewAcctList,6,"Image",0).click
		End If		
		If rowValues <> "" Then
			Environment("CustViewAcctNum") = Split(rowValues,";")(0)
			Environment("CustViewAmt") = Split(rowValues,";")(1)
		End If
		End if
End Function

Function FNC_ValidatinglinksInBeheer()
	If Browser("cbn Browser").Page("cbn Page").Link("Beheer").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Beheer should be displayed successfully","Beheer is not displayed successfully")
	End If
	If Browser("Beheer").Page("Beheer").Link("Al uw producten op een").Exist Then
		Browser("Beheer").Page("Beheer").Link("Al uw producten op een").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Al uw producten op een should be displayed successfully","Al uw producten op een is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Mijn overzicht").Exist Then
		Call FNC_captureScreenShotComponent(True,"Mijn overzicht should be displayed successfully","Mijn overzicht is displayed successfully")
	Else
		Call FNC_captureScreenShotComponent(false,"Mijn overzicht should be displayed successfully","Mijn overzicht is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").Link("Beheer").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
	ElseIf Browser("Beheer").Page("Beheer").Link("Beheer").Exist Then
	Browser("Beheer").Page("Beheer").Link("Beheer").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Mijn overzicht should be displayed successfully","Mijn overzicht is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").Link("Nieuw product aanvragen").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Nieuw product aanvragen").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Nieuw product aanvragen should be displayed successfully","Nieuw product aanvragen is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Producten aanvragen").Exist Then
		Call FNC_captureScreenShotComponent(True,"Producten aanvragen should be displayed successfully","Producten aanvragen is  displayed successfully")
	Else
		Call FNC_captureScreenShotComponent(false,"Producten aanvragen should be displayed successfully","Producten aanvragen is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").Link("Beheer").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
	ElseIf Browser("Beheer").Page("Beheer").Link("Beheer").Exist Then
	Browser("Beheer").Page("Beheer").Link("Beheer").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Beheer should be displayed successfully","Beheer is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").Link("Lopende aanvragen").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Lopende aanvragen").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Lopende aanvragen should be displayed successfully","Lopende aanvragen is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Status aanvraag").Exist Then
		Call FNC_captureScreenShotComponent(True,"Status aanvraag should be displayed successfully","Status aanvraag is  displayed successfully")
	Else
		Call FNC_captureScreenShotComponent(false,"Status aanvraag should be displayed successfully","Status aanvraag is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").Link("Beheer").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
	ElseIf Browser("Beheer").Page("Beheer").Link("Beheer").Exist Then
	Browser("Beheer").Page("Beheer").Link("Beheer").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Beheer should be displayed successfully","Beheer is not displayed successfully")
	End If

	If Browser("cbn Browser").Page("cbn Page").Link("Productaanvragen verzenden").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Productaanvragen verzenden").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Productaanvragen verzenden should be displayed successfully","Productaanvragen verzendens is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Overeenkomst verzenden").Exist Then
		Call FNC_captureScreenShotComponent(True,"Overeenkomst verzenden should be displayed successfully","Overeenkomst verzenden is  displayed successfully")
	Else
		Call FNC_captureScreenShotComponent(false,"Overeenkomst verzenden should be displayed successfully","Overeenkomst verzenden is not displayed successfully")
	End If

	If Browser("cbn Browser").Page("cbn Page").Link("Beheer").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
	ElseIf Browser("Beheer").Page("Beheer").Link("Beheer").Exist Then
	Browser("Beheer").Page("Beheer").Link("Beheer").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Beheer should be displayed successfully","Beheer is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Identificatiecode wijzigen").Exist Then
		Browser("cbn Browser").Page("cbn Page").WebElement("Identificatiecode wijzigen").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Identificatiecode wijzigen should be displayed successfully","Identificatiecode wijzigen is  displayed successfully")
	End If
	
	If Browser("Beheer").Page("Beheer").WebElement("Identificatiecode wijzigen").Exist Then
		Call FNC_captureScreenShotComponent(True,"Identificatiecode wijzigen should be displayed successfully","Identificatiecode wijzigen is  displayed successfully")
	Else
		Call FNC_captureScreenShotComponent(false,"Identificatiecode wijzigen should be displayed successfully","Identificatiecode wijzigen is not displayed successfully")
	End If
	If Browser("Beheer").Page("Beheer").Link("Beheer").Exist Then
		Browser("Beheer").Page("Beheer").Link("Beheer").Click
	ElseIf Browser("cbn Browser").Page("cbn Page").Link("Beheer").Exist Then
	Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Beheer should be displayed successfully","Beheer is not displayed successfully")
	End If
	
	If Browser("Beheer").Page("Beheer").WebElement("Daglimiet identificatiecode").Exist Then
		Browser("Beheer").Page("Beheer").WebElement("Daglimiet identificatiecode").Click
	ElseIf Browser("cbn Browser").Page("cbn Page").WebElement("Daglimiet identificatiecode").Exist Then
		Browser("cbn Browser").Page("cbn Page").WebElement("Daglimiet identificatiecode").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Daglimiet identificatiecode should be displayed successfully","Daglimiet identificatiecode is not displayed successfully")
	End If
	
	If Browser("Beheer").Page("Beheer").WebElement("Daglimiet wijzigen").Exist Then
		Call FNC_captureScreenShotComponent(True,"Daglimiet wijzigen should be displayed successfully","Daglimiet wijzigen is displayed successfully")
	Else
		Call FNC_captureScreenShotComponent(false,"Daglimiet wijzigen should be displayed successfully","Daglimiet wijzigen is not displayed successfully")
	End If
	If Browser("Beheer").Page("Beheer").Link("Beheer").Exist Then
		Browser("Beheer").Page("Beheer").Link("Beheer").Click
	ElseIf Browser("cbn Browser").Page("cbn Page").Link("Beheer").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Beheer should be displayed successfully","Beheer is not displayed successfully")
	End If
	
	If Browser("cbn Browser").Page("cbn Page").Link("Beheer").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
	ElseIf Browser("Beheer").Page("Beheer").Link("Beheer").Exist Then
	Browser("Beheer").Page("Beheer").Link("Beheer").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Beheer should be displayed successfully"," Beheer is not displayed successfully")
	End If

	If Browser("cbn Browser").Page("cbn Page").WebElement("Bevoegdheden_beheren").Exist Then
		Call FNC_captureScreenShotComponent(True,"Bevoegdheden_beheren should be displayed successfully","Bevoegdheden_beheren is  displayed successfully")
	Else
		Call FNC_captureScreenShotComponent(false,"Bevoegdheden_beheren should be displayed successfully","Bevoegdheden_beheren is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Bevoegdheden_identificatiecode").Exist Then
		Call FNC_captureScreenShotComponent(True,"Bevoegdheden_identificatiecode should be displayed successfully","Bevoegdheden_identificatiecode is  displayed successfully")
	Else
		Call FNC_captureScreenShotComponent(false,"Bevoegdheden_identificatiecode should be displayed successfully","Bevoegdheden_identificatiecode is not displayed successfully")
	End If

	If Browser("cbn Browser").Page("cbn Page").WebElement("Wijzigingen_verzenden").Exist Then
		Call FNC_captureScreenShotComponent(True,"Wijzigingen_verzenden should be displayed successfully","Wijzigingen_verzenden is  displayed successfully")
	Els
		Call FNC_captureScreenShotComponent(false,"Wijzigingen_verzenden should be displayed successfully","Wijzigingen_verzenden is not displayed successfully")
	End If
End Function

Function FNC_Navigatingbeheer()
	If Browser("cbn Browser").Page("cbn Page").Link("Beheer").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Beheer should be displayed successfully","Beheer is not displayed successfully")
	End If
	If Browser("Beheer").Page("Beheer").Link("Nieuw product aanvragen").Exist Then
		Browser("Beheer").Page("Beheer").Link("Nieuw product aanvragen").Click
	ElseIf Browser("cbn Browser").Page("cbn Page").Link("Nieuw product aanvragen").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Nieuw product aanvragen").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Nieuw product aanvragen should be displayed successfully","Nieuw product aanvragen is not displayed successfully")
	End If
	
End Function 

Function FNC_ValidatingLinksInPrive()
	Call FNC_Navigatingbeheer()
	If Browser("cbn Browser").Page("cbn Page").Link("Jongerengroeirekening").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Jongerengroeirekening").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Jongerengroeirekening should be displayed successfully","Jongerengroeirekening is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Open een Jongerengroeirekening").Exist Then
		Call FNC_captureScreenShotComponent(True,"Open een Jongerengroeirekening should be displayed successfully","Open een Jongerengroeirekening is  displayed successfully")
	Else
		Call FNC_captureScreenShotComponent(false,"Open een Jongerengroeirekening should be displayed successfully","Open een Jongerengroeirekening is not displayed successfully")
	End If
	Call FNC_Navigatingbeheer()
	
	If Browser("cbn Browser").Page("cbn Page").Link("Automatisch Sparen starten").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Automatisch Sparen starten").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Automatisch Sparen should be displayed successfully","Automatisch Sparen is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Overboeking").Exist Then
		Call FNC_captureScreenShotComponent(True,"Overboeking should be displayed successfully","Overboeking is  displayed successfully")
	Else
		Call FNC_captureScreenShotComponent(false,"Overboeking should be displayed successfully","Overboeking is not displayed successfully")
	End If
	Call FNC_Navigatingbeheer()
	
	If Browser("cbn Browser").Page("cbn Page").Link("Zelf Beleggen aanvragen").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Zelf Beleggen aanvragen").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Zelf Beleggen aanvragen should be displayed successfully","Zelf Beleggen aanvragen is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Zelf Beleggen aanvragen").Exist Then
		Call FNC_captureScreenShotComponent(True,"Zelf Beleggen aanvragen should be displayed successfully","Zelf Beleggen aanvragen is  displayed successfully")
	Else
		Call FNC_captureScreenShotComponent(false,"Zelf Beleggen aanvragen should be displayed successfully","Zelf Beleggen aanvragen is not displayed successfully")
	End If

	Call FNC_Navigatingbeheer()
	
	If Browser("cbn Browser").Page("cbn Page").Link("Kortlopende Reisverzekering").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Kortlopende Reisverzekering").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Kortlopende Reisverzekering should be displayed successfully","Kortlopende Reisverzekering is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Kortlopende Reisverzekering").Exist Then
		Call FNC_captureScreenShotComponent(True,"Kortlopende Reisverzekering should be displayed successfully","Kortlopende Reisverzekering is  displayed successfully")
	Else
		Call FNC_captureScreenShotComponent(false,"Kortlopende Reisverzekering should be displayed successfully","Kortlopende Reisverzekering is not displayed successfully")
	End If
	
	Call FNC_Navigatingbeheer()
	
	If Browser("cbn Browser").Page("cbn Page").Link("Flexibel Krediet aanvragen").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Flexibel Krediet aanvragen").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Flexibel Krediet aanvragen should be displayed successfully","Flexibel Krediet aanvragen is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Flexibel Krediet").Exist Then
		Call FNC_captureScreenShotComponent(True,"Flexibel Krediet should be displayed successfully","Flexibel Krediet is  displayed successfully")
	Else
		Call FNC_captureScreenShotComponent(false,"Flexibel Krediet should be displayed successfully","Flexibel Krediet is not displayed successfully")
	End If
	
	Call FNC_Navigatingbeheer()
	
	If Browser("cbn Browser").Page("cbn Page").Link("Persoonlijk hypotheekadvies").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Persoonlijk hypotheekadvies").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Persoonlijk hypotheekadvies should be displayed successfully","Persoonlijk hypotheekadvies is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Afspraak voor hypotheekadvies").Exist Then
		Call FNC_captureScreenShotComponent(True,"Afspraak voor hypotheekadvies should be displayed successfully","Afspraak voor hypotheekadvies is  displayed successfully")
	Else
		Call FNC_captureScreenShotComponent(false,"Afspraak voor hypotheekadvies should be displayed successfully","Afspraak voor hypotheekadvies is not displayed successfully")
	End If
	Call FNC_Navigatingbeheer()
	
	If Browser("cbn Browser").Page("cbn Page").Link("Pensioenaanvulling aanvragen").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Pensioenaanvulling aanvragen").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Pensioenaanvulling aanvragen should be displayed successfully","Pensioenaanvulling aanvragen is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Aanvragen").Exist Then
		Call FNC_captureScreenShotComponent(True,"Aanvragen should be displayed successfully","Aanvragen is  displayed successfully")
	Else
		Call FNC_captureScreenShotComponent(false,"Aanvragen should be displayed successfully","Aanvragen is not displayed successfully")
	End If
End Function

Function FNC_ValidatingLinksInZakelijk()
	Call FNC_Navigatingbeheer()
	If Browser("cbn Browser").Page("cbn Page").Image("Tabs_zakelijk").Exist Then
		Browser("cbn Browser").Page("cbn Page").Image("Tabs_zakelijk").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Tabs_zakelijk should be displayed successfully","Tabs_zakelijk is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").Link("Extra Startersrekening").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Extra Startersrekening").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Extra Startersrekening should be displayed successfully","Extra Startersrekening is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Ondernemersrekening starters").Exist Then
		Call FNC_captureScreenShotComponent(True,"Ondernemersrekening starters should be displayed successfully","Ondernemersrekening starters is  displayed successfully")
	Else
		Call FNC_captureScreenShotComponent(false,"Ondernemersrekening starters should be displayed successfully","Ondernemersrekening starters is not displayed successfully")
	End If
	
	Call FNC_Navigatingbeheer()
	If Browser("cbn Browser").Page("cbn Page").Link("Betaalautomaat").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Betaalautomaat").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Betaalautomaat should be displayed successfully","Betaalautomaat is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Betaalautomaat toevoegen").Exist Then
		Call FNC_captureScreenShotComponent(True,"Betaalautomaat toevoegen should be displayed successfully","Betaalautomaat toevoegen is  displayed successfully")
	Else
		Call FNC_captureScreenShotComponent(false,"Betaalautomaat toevoegen should be displayed successfully","Betaalautomaat toevoegen is not displayed successfully")
	End If
	Call FNC_Navigatingbeheer()
	
	If Browser("cbn Browser").Page("cbn Page").Link("cbn Lease").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("cbn Lease").Click
	Else
		Call FNC_captureScreenShotComponent(false,"cbn Lease should be displayed successfully","cbn Lease is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Lease aanvragen").Exist Then
		Call FNC_captureScreenShotComponent(True,"Lease aanvragen should be displayed successfully","Lease aanvragen is  displayed successfully")
	Else
		Call FNC_captureScreenShotComponent(false,"Lease aanvragen should be displayed successfully","Lease aanvragen is not displayed successfully")
	End If
	
	Call FNC_Navigatingbeheer()
	If Browser("cbn Browser").Page("cbn Page").Link("Zakelijk Flexibel Deposito").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Zakelijk Flexibel Deposito").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Zakelijk Flexibel Deposito should be displayed successfully","Zakelijk Flexibel Deposito is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Zakelijk Flexibel Deposito").Exist Then
		Call FNC_captureScreenShotComponent(True,"Zakelijk Flexibel Deposito should be displayed successfully","Zakelijk Flexibel Deposito is  displayed successfully")
	Else
		Call FNC_captureScreenShotComponent(false,"Zakelijk Flexibel Deposito should be displayed successfully","Zakelijk Flexibel Deposito is not displayed successfully")
	End If
	Call FNC_Navigatingbeheer()
	If Browser("cbn Browser").Page("cbn Page").Link("Zakelijk Flexibel Deposito").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Zakelijk Flexibel Deposito").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Zakelijk Flexibel Deposito should be displayed successfully","Zakelijk Flexibel Deposito is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Zakelijk Flexibel Deposito").Exist Then
		Call FNC_captureScreenShotComponent(True,"Zakelijk Flexibel Deposito should be displayed successfully","Zakelijk Flexibel Deposito is  displayed successfully")
	Else
		Call FNC_captureScreenShotComponent(false,"Zakelijk Flexibel Deposito should be displayed successfully","Zakelijk Flexibel Deposito is not displayed successfully")
	End If
	Call FNC_Navigatingbeheer()
	If Browser("cbn Browser").Page("cbn Page").Link("Boekhoudkoppeling").Exist Then
		Browser("cbn Browser").Page("cbn Page").Link("Boekhoudkoppeling").Click
	Else
		Call FNC_captureScreenShotComponent(false,"Boekhoudkoppeling should be displayed successfully","Boekhoudkoppeling is not displayed successfully")
	End If
	If Browser("cbn Browser").Page("cbn Page").WebElement("Boekhoudkoppeling aanvragen").Exist Then
		Call FNC_captureScreenShotComponent(True,"Boekhoudkoppeling aanvragen should be displayed successfully","Boekhoudkoppeling aanvragen is  displayed successfully")
	Else
		Call FNC_captureScreenShotComponent(false,"Boekhoudkoppeling aanvragen should be displayed successfully","Boekhoudkoppeling aanvragen is not displayed successfully")
	End If
End Function

Function FNC_CustomerOverview_ProductDetails_ClassicIb()
	If Browser("cbn Browser").Page("cbn Page").WebList("KiesEenRekeninghouder").Exist Then
		If Trim(Data("KiesEenRekeninghouder")) <> "" And InStr(1, UCase(Trim(Browser("cbn Browser").Page("cbn Page").WebList("KiesEenRekeninghouder").GetROProperty("default value"))),UCase(Trim(Data("KiesEenRekeninghouder")))) = 0 Then
			Browser("cbn Browser").Page("cbn Page").WebList("KiesEenRekeninghouder").Select Trim(Data("KiesEenRekeninghouder"))
		End If
	End If
	Set objTable = Browser("cbn Browser").Page("cbn Page").WebTable("CustomerViewAccountList")
	If Trim(Data("Rekeningnummer")) <> "" Then
		rowCustViewAcctList  = FNC_WebTable_Event(objTable,1,"soort;Rekeningnummer",Data("Soort") & ";" & Data("Rekeningnummer"),"","","rekeningnummer;saldo/waarde", rowValues)
	Else 
		rowCustViewAcctList  = FNC_WebTable_Event(objTable,1,"soort",Data("Soort"),"","","rekeningnummer;saldo/waarde", rowValues)
	End If
	If rowCustViewAcctList <> "" Then
		If UCase(Trim(Data("NavigationType"))) = "LINK" Then
			Set optiesTable = objTable.ChildItem(rowCustViewAcctList,6,"WebTable",0)
			Set optiesLink = optiesTable.ChildItem(1,2,"Link",0)
			optiesLink.click
		ElseIf UCase(Trim(Data("NavigationType"))) = "IMAGE" Then
			objTable.ChildItem(rowCustViewAcctList,6,"Image",0).click
		End If		
		If Browser("cbn Browser").Page("cbn Page").WebTable("CustViewProductDetails").Exist Then		
			call GEN_CreateScreenShot (micPass,"Productdetails Page is opened succussfully")
		Else
			call GEN_CreateScreenShot (micFail,"Productdetails Page is not opened succussfully")
		End If
	Else
		call GEN_CreateScreenShot (micFail,"Productdetails Page is not opened succussfully")
	End If
End Function

Function FNC_HavikLogin()
     Select Case UCase(Data("BrowserValue"))
      Case "IE"
       exeBrowser = "iexplore.exe"
      Case "FIREFOX"
       exeBrowser = "firefox.exe"
      Case "CHROME"
       exeBrowser = "chrome.exe"
     End Select     
     SystemUtil.Run exeBrowser,Data("Havik_URL"),"","","3"
     wait 2
     Select Case UCase(Data("BrowserValue"))
      Case "IE"
           If Dialog("Windows Security").Exist Then
            While Dialog("Windows Security").Exist
                Dialog("Windows Security").WinEdit("UserName").Set Trim(Data("Classic_IB_UserID"))
                Dialog("Windows Security").WinEdit("Password").SetSecure Trim(Data("Classic_IB_PWD"))
                Dialog("Windows Security").WinButton("OK").Click
                 wait 2
            Wend
           End If
      Case "FIREFOX"
		   If Dialog("Firefox").WinButton("Close the program").Exist Then
				While Dialog("Firefox").WinButton("Close the program").Exist
					Dialog("Firefox").WinButton("Close the program").Click
				Wend
		   End If
		   If Window("Mozilla Firefox").Dialog("Authentication Required").Exist Then
               While Window("Mozilla Firefox").Dialog("Authentication Required").Exist       
					If Window("Mozilla Firefox").Dialog("Authentication Required").Exist Then
						Set WshShell = CreateObject("WScript.Shell")  
						WshShell.SendKeys Environment("ClassicIB_UserName")
						WshShell.SendKeys "{TAB}"
						WshShell.SendKeys Environment("ClassicIB_Password")
						WshShell.SendKeys "{TAB}"
						WshShell.SendKeys "{ENTER}"
					End If
               Wend
           End If 
		   
      Case "CHROME"
           If Window("Google Chrome").InsightObject("InsightObject").Exist Then
                Set objShell = CreateObject("WScript.Shell")
                While Window("Google Chrome").InsightObject("InsightObject").Exist                
                   objShell.SendKeys Environment("ABN_IB_ClassicIB_FAT_UserID")
                   objShell.SendKeys "{TAB}"
                   objShell.SendKeys Environment("ABN_IB_ClassicIB_FAT_Password")
                   objShell.SendKeys "{TAB}"
                   objShell.SendKeys "{ENTER}"               
                Wend
                Set objShell = Nothing
           End If         
     End Select 
	
	If Browser("Maximale hypotheek berekenen").Page("Maximale hypotheek berekenen").WebElement("Gegevens").Exist Then
		Browser("Maximale hypotheek berekenen").Page("Maximale hypotheek berekenen").WebEdit("HouseAmount").Set Trim(Data("House_Amount"))
		Browser("Maximale hypotheek berekenen").Page("Maximale hypotheek berekenen").Link("volgendelatest").Click
		Call FNC_captureScreenShotComponent(True,"House_Amount event","House_Amount is entered successfully")
	Else
		Reporter.ReportEvent micFail,"There should not be any issue in Gegevens page","There is an issue in Gegevens page"
		Exit Function
	End If
	
	If Browser("Maximale hypotheek berekenen").Page("Maximale hypotheek berekenen").GetROProperty("url")=Trim(Data("SecondPage_URL")) Then
		Browser("Maximale hypotheek berekenen").Page("Maximale hypotheek berekenen").Link("volgendelatest").Click
		Call FNC_captureScreenShotComponent(True,"Pensioengegevens event","Pensioengegevens page is successfully displayed")
	Else
		Reporter.ReportEvent micFail,"There should not be any issue in SecondPage_URL and Pensioengegevens page","There is an issue in SecondPage_URL or Pensioengegevens page"
		Exit Function
	End If
	
	If Browser("Maximale hypotheek berekenen").Page("Maximale hypotheek berekenen").GetROProperty("url")=Trim(Data("ThirdPage_URL")) Then
		Browser("Maximale hypotheek berekenen").Page("Maximale hypotheek berekenen").Link("volgendelatest").Click
		Call FNC_captureScreenShotComponent(True,"Uw verplichtingen event","Uw verplichtingen page is successfully displayed")
	Else
		Reporter.ReportEvent micFail,"There should not be any issue in ThirdPage_URL and Uw verplichtingen page","There is an issue in SecondPage_URL or Uw verplichtingen page"
		Exit Function
	End If
	
	If Browser("Maximale hypotheek berekenen").Page("Maximale hypotheek berekenen").GetROProperty("url")=Trim(Data("FourthPage_URL"))  Then
		Browser("Maximale hypotheek berekenen").Page("Maximale hypotheek berekenen").Link("volgendelatest").Click
		Call FNC_captureScreenShotComponent(True,"Uw nieuwe woning event","Uw nieuwe woning page is successfully displayed")
	Else
		Reporter.ReportEvent micFail,"There should not be any issue in FourthPage_URL and Uw nieuwe woning page","There is an issue in FourthPage_URL or Uw nieuwe woning page"
		Exit Function
	End If
	
	If Browser("Maximale hypotheek berekenen").Page("Maximale hypotheek berekenen").GetROProperty("url")=Trim(Data("FifthPage_URL"))  Then
		Browser("Maximale hypotheek berekenen").Page("Maximale hypotheek berekenen").Link("volgendelatest").Click
		Call FNC_captureScreenShotComponent(True,"Huidige woning event","Huidige woning page is successfully displayed")
	Else
		Reporter.ReportEvent micFail,"There should not be any issue in FifthPage_URL and Huidige woning page","There is an issue in FifthPage_URL or Huidige woning page"
		Exit Function
	End If
	
	If Browser("Maximale hypotheek berekenen").Page("Maximale hypotheek berekenen").GetROProperty("url")=Trim(Data("SixthPage_URL")) Then
		Browser("Maximale hypotheek berekenen").Page("Maximale hypotheek berekenen").Link("volgendelatest").Click
		Call FNC_captureScreenShotComponent(True,"Welke situatie heeft uw voorkeur event","Welke situatie heeft uw voorkeur page is successfully displayed")
	Else
		Reporter.ReportEvent micFail,"There should not be any issue in SixthPage_URL and Welke situatie heeft uw page","There is an issue in SixthPage_URL or Welke situatie heeft uw page"
		Exit Function
	End If
	
	If Browser("Maximale hypotheek berekenen").Page("Maximale hypotheek berekenen").GetROProperty("url")=Trim(Data("SeventhPage_URL")) Then
		Browser("Maximale hypotheek berekenen").Page("Maximale hypotheek berekenen").Link("volgendelatest").Click
		Call FNC_captureScreenShotComponent(True,"Betaalrekening event","Betaalrekening page is successfully displayed")
	Else
		Reporter.ReportEvent micFail,"There should not be any issue in SeventhPage_URL and Betaalrekening page","There is an issue in SeventhPage_URL or Betaalrekening page"
		Exit Function
	End If
	
	If Browser("Maximale hypotheek berekenen").Page("Maximale hypotheek berekenen").GetROProperty("url")=Trim(Data("EighthPage_URL")) Then
		Browser("Maximale hypotheek berekenen").Page("Maximale hypotheek berekenen").WebEdit("amountlatest").Set Trim(Data("Amount2"))
		Browser("Maximale hypotheek berekenen").Page("Maximale hypotheek berekenen").Link("volgendelatest").Click
		Call FNC_captureScreenShotComponent(True,"Eigen geld event","Eigen geld page is successfully displayed")
	Else
		Reporter.ReportEvent micFail,"There should not be any issue in EighthPage_URL and Eigen geld page","There is an issue in EighthPage_URL or Eigen geld page"
		Exit Function
	End If
	
	If Browser("Maximale hypotheek berekenen").Page("Maximale hypotheek berekenen").GetROProperty("url")=Trim(Data("LastPage_URL"))  Then
		Call FNC_captureScreenShotComponent(True,"Uw berekening event","Uw berekening page is successfully displayed")
	Else
		Reporter.ReportEvent micFail,"There should not be any issue in LastPage_URL and Uw berekening page","There is an issue in LastPage_URL or Uw berekening page"
		Exit Function
	End If
	
	Select Case UCase(Data("BrowserValue"))
	  Case "IE"
	   exeBrowser = "iexplore.exe"
	  Case "FIREFOX"
	   exeBrowser = "firefox.exe"
	  Case "CHROME"
	   exeBrowser = "chrome.exe"
    End Select	 
    
    SystemUtil.CloseProcessByName(exeBrowser)
	
End Function

Function  FNC_createSofttokenFromBeheer()
Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
If Browser("Foutmelding").Page("cbn Identificatiecode").WebElement("Nieuwe identificatiecode").Exist Then
	Browser("Foutmelding").Page("cbn Identificatiecode").WebElement("Nieuwe identificatiecode").Click
	


If Browser("Foutmelding").Page("cbn Identificatiecode").WebElement("Identificatiecode aanmaken").Exist Then
	Call FNC_captureScreenShotComponent(TRUE,"correct page is displayed","correct page is displayed")
	Browser("Foutmelding").Page("cbn Identificatiecode").Link("volgende").Click
End If

If Browser("Foutmelding").Page("cbn Identificatiecode").WebEdit("identificationcode-0").Exist Then
	Call FNC_captureScreenShotComponent(TRUE,"correct page is displayed","correct page is displayed")
	Set objshell=CreateObject("Wscript.shell")
	Browser("Foutmelding").Page("cbn Identificatiecode").WebEdit("identificationcode-0").FireEvent "onclick"
	objshell.SendKeys "1"
	Browser("Foutmelding").Page("cbn Identificatiecode").WebEdit("identificationcode-1").FireEvent "onclick"
	objshell.SendKeys "2"
	Browser("Foutmelding").Page("cbn Identificatiecode").WebEdit("identificationcode-2").FireEvent "onclick"
	objshell.SendKeys "1"
	Browser("Foutmelding").Page("cbn Identificatiecode").WebEdit("identificationcode-3").FireEvent "onclick"
	objshell.SendKeys "2"
	Browser("Foutmelding").Page("cbn Identificatiecode").WebEdit("identificationcode-4").FireEvent "onclick"
	objshell.SendKeys "1"
	Browser("Foutmelding").Page("cbn Identificatiecode").WebEdit("identificationcodeConfirm-0").FireEvent "onclick"
	objshell.SendKeys "1"
	Browser("Foutmelding").Page("cbn Identificatiecode").WebEdit("identificationcodeConfirm-1").FireEvent "onclick"
	objshell.SendKeys "2"
	Browser("Foutmelding").Page("cbn Identificatiecode").WebEdit("identificationcodeConfirm-2").FireEvent "onclick"
	objshell.SendKeys "1"
	Browser("Foutmelding").Page("cbn Identificatiecode").WebEdit("identificationcodeConfirm-3").FireEvent "onclick"
	objshell.SendKeys "2"
	Browser("Foutmelding").Page("cbn Identificatiecode").WebEdit("identificationcodeConfirm-4").FireEvent "onclick"
	objshell.SendKeys "1"

	Browser("Foutmelding").Page("cbn Identificatiecode").Link("volgende").Click
If Browser("Foutmelding").Page("cbn Identificatiecode").WebList("selectDaylimit").Exist Then
	
	Browser("Foutmelding").Page("cbn Identificatiecode").WebList("selectDaylimit").Select 10
	Call FNC_captureScreenShotComponent(TRUE,"correct page is displayed","correct page is displayed")
	Browser("Foutmelding").Page("cbn Identificatiecode").Link("volgende").Click
	signcode_mal=Browser("Foutmelding").Page("cbn Identificatiecode").WebElement("challenge code").GetROProperty("innertext")
			 EdentifierType = Environment("EdentifierType")
    	 If Environment("EdentifierType") = "ED1" Then
	  	SystemUtil.Run "iexplore.exe",Environment("ED1_URL"),"","","3"
		Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").Sync
		Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("AccountNumber").Set Data("AccountNumber")
		Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("SequenceNumber").Set Data("CardNumber")
		Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebEdit("Challenge").Set signcode_mal
		Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebButton("GenerateResponse").Click
		ED1_Response = Browser("E.dentifier-1 simulator").Page("E.dentifier-1 simulator").WebElement("ED1_Response").GetROProperty("innertext")
		ED1_SignONResponse = Mid(ED1_Response,4,6)
		Browser("E.dentifier-1 simulator").Close
		Browser("Foutmelding").Page("cbn Identificatiecode").WebEdit("responseInput2").Set ED1_SignONResponse
		Browser("Foutmelding").Page("cbn Identificatiecode").WebButton("OK").Click

		wait 1

		ElseIf Environment("EdentifierType") = "ED2" Then
		SystemUtil.Run "iexplore.exe",Environment("ED2_URL"),"","","3"
		      Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebEdit("AccountNumber").Set Data("AccountNumber")
     		  Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebEdit("SequenceNumber").Set Data("CardNumber")
		      Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebRadioGroup("Unconnected").Select "UNC"
		      Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebEdit("Challenge").Set signcode_mal
		      Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebRadioGroup("Send").Select "SIGN"
		      Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebButton("GenerateResponse").Click
			Wait 0,500
			  ED_Response = Browser("E.dentifier-2 simulator").Page("E.dentifier-2 simulator").WebElement("ED2_Response").GetROProperty("innertext")
			  ED_Response = Trim(Mid(ED_Response,11,8))
			  Browser("E.dentifier-2 simulator").Close
			  	Browser("Foutmelding").Page("cbn Identificatiecode").WebEdit("responseInput2").Set ED_Response
  Browser("Foutmelding").Page("cbn Identificatiecode").Link("OK").Click
	End if

End If

	If Browser("Foutmelding").Page("cbn Identificatiecode").WebCheckBox("terms").Exist Then
		Call FNC_captureScreenShotComponent(TRUE,"correct page is displayed","correct page is displayed")
		Browser("Foutmelding").Page("cbn Identificatiecode").WebCheckBox("terms").Click
		Browser("Foutmelding").Page("cbn Identificatiecode").Link("volgende").Click
	End If

	If Browser("Foutmelding").Page("cbn Identificatiecode").WebElement("softtokenconfirmation").Exist then
		Call FNC_captureScreenShotComponent(TRUE,"correct page is displayed","correct page is displayed")
		Browser("Foutmelding").Page("cbn Identificatiecode").WebButton("OK").Click
	End if
End If

Else 
	Call FNC_captureScreenShotComponent(TRUE,"no need to create softtoken as softtoken already created","softtoken already created")
End If

End Function

Function  FNC_blockSofttokenFromBeheer()
'Browser("cbn Browser").Page("cbn Page").Link("Beheer").Click
If Browser("Foutmelding").Page("cbn Identificatiecode").Link("Identificatiecode blokkeren").Exist Then
	Call FNC_captureScreenShotComponent(TRUE,"can block the softtoken","The softtoken can be blocked")
	Browser("Foutmelding").Page("cbn Identificatiecode").Link("Identificatiecode blokkeren").Click
	If Browser("Foutmelding").Page("cbn Identificatiecode").Link("blokkeren").Exist Then
		Call FNC_captureScreenShotComponent(TRUE,"correct page is displayed","correct page is displayed")
		Browser("Foutmelding").Page("cbn Identificatiecode").Link("blokkeren").Click	
	Else

		Call FNC_captureScreenShotComponent(False,"wrong page is displayed","blokerren link doesnot exist on the page")
	End If
	If Browser("Foutmelding").Page("cbn Identificatiecode").WebElement("Identificatiecode blokkeren").Exist Then
		Call FNC_captureScreenShotComponent(TRUE,"correct page is displayed","correct page is displayed")
		
		Browser("Foutmelding").Page("cbn Identificatiecode").Link("OK").Click
		Call FNC_captureScreenShotComponent(TRUE,"verify the screen displayed","correct page is displayed")
	Else
	  	Call FNC_captureScreenShotComponent(False,"wrong page is displayed","incorrect screen is displayed")
	End If
	Browser("Foutmelding").close
End If
End Function


'***************************************************                   Mainframe     **********************************************************************
'1.Function name:mainFrameLogin
'Description=This function is used to create a mainframe session
'owner:Alokkumar Pandey
Function FNC_mainFrameLogin()
	Dim content
    Set clip = CreateObject("Mercury.Clipboard" )
	clip.Clear
	SystemUtil.CloseProcessByName "jp2launcher.exe" 'Kill the existing mainframe window process
	SystemUtil.CloseProcessByName "iexplore.exe" 'Kill the existing IE browser process
	SystemUtil.Run "iexplore.exe",Environment("HostOnDemand_URL"),"","","3"
	wait 2
	If Browser("Tools").Window("Security Information").Exist Then 'Handling Security Information Window
		Browser("Tools").Window("Security Information").Activate
		Browser("Tools").Window("Security Information").Type micReturn
		wait 5
	End If
	If Dialog("Host-On Demand Message from webpage").Exist Then 'Handling "Host-On Demand Message from webpage" pop up
			Dialog("Host-On Demand Message from webpage").WinButton("OK").Click
	End If
	Browser("Tools").Page("Host On-demand Client").Sync
	If Window("Mainframe").Exist Then 'Checking whether mainframe window is present or not
		Window("Mainframe").Activate
		wait 1
		Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp 'Coping mainframe window content
		wait 1
		'Entering copied content to a variable
		content=clip.GetText
		If instr(1,content,"Type your LOGON-COMMAND and press ENTER") <> 0 Then 'Logic for entering value in LOGON-COMMAND page
			Window("Mainframe").Type "m"
			wait 0,500
			Window("Mainframe").Type micReturn
		Else
			call GEN_CreateScreenShot (micFail,"LOGON-COMMAND page is not opened succussfully")
			Window("Mainframe").Close
		End If
		Set content=nothing
		clip.Clear
		wait 1
		Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp 'Coping mainframe window content
		wait 1
		content=clip.GetText
		If instr(1,content,"WELCOME TO CKS") <> 0 Then 'Logic for entering mainframe userid and password
			Window("Mainframe").Type Trim(Data("MF_UserId"))
			wait 0,500
			Window("Mainframe").Type micTab
			wait 0,500
			Window("Mainframe").Type Trim(Data("MF_Password"))
			wait 0,500
			Window("Mainframe").Type micReturn
			wait 2
		Else
			call GEN_CreateScreenShot (micFail,"WELCOME page is not opened succussfully")
			Window("Mainframe").Close
		End If
		Set content=nothing
		clip.Clear	
	Else
		DO While Browser("Tools").Page("Host On-demand Client").Exist 'Handling Host On-Demand Page for running mainframe machine
			Set wObjct=CreateObject("Wscript.Shell")
			wObjct.SendKeys "{TAB}"
			wObjct.SendKeys "{ENTER}"
			Set wObjct = Nothing
			wait 2
			If Window("Mainframe").Exist Then Exit Do 'Exiting Do While loop
		Loop
		wait 2
		If Window("Mainframe").Exist Then
			Window("Mainframe").Activate
			wait 1
			Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp 'Coping mainframe window content
			wait 1
			'Entering copied content to a variable
			content=clip.GetText
			If instr(1,content,"Type your LOGON-COMMAND and press ENTER") <> 0 Then 'Logic for entering value in LOGON-COMMAND page
				Window("Mainframe").Type "m"
				wait 0,500
				Window("Mainframe").Type micReturn
			Else
				call GEN_CreateScreenShot (micFail,"LOGON-COMMAND page is not opened succussfully")
				Window("Mainframe").Close
			End If
			Set content=nothing
			clip.Clear
			wait 1
			Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp 'Coping mainframe window content
			wait 1
			'Entering copied content to a variable
			content=clip.GetText
			If instr(1,content,"WELCOME TO CKS") <> 0 Then 'Logic for entering mainframe userid and password
				Window("Mainframe").Type Trim(Data("MF_UserId"))
				wait 0,500
				Window("Mainframe").Type micTab
				wait 0,500
				Window("Mainframe").Type Trim(Data("MF_Password"))
				wait 0,500
				Window("Mainframe").Type micReturn
				wait 2
			Else
				call GEN_CreateScreenShot (micFail,"WELCOME page is not opened succussfully")
				Window("Mainframe").Close
			End If
			Set content=nothing
			clip.Clear	
		Else
			call GEN_CreateScreenShot (micFail,"Mainframe window is not opened succussfully")
		End If
	End If
End Function

'2.Function name:mainframeQuery
'Description=This function is used for firing query in mainframe
'owner:Alokkumar Pandey

Function FNC_mainframeQuery()
	Dim content
	Set clip = CreateObject("Mercury.Clipboard" )
	clip.Clear
	If Window("Mainframe").Exist Then			
		Window("Mainframe").Activate
		wait 1
		Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp 'Coping mainframe window content
		wait 1
		content=clip.GetText 'Entering copied content to a variable
		If instr(1,content,"MULTIPLE LOGON") <> 0 Then 'Handling previous mainframe logins
			Window("Mainframe").Type "f"
			Window("Mainframe").Type micReturn
		End If
		Set content=nothing
		clip.Clear
		Window("Mainframe").Activate
		wait 1
		Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp	
		wait 1
		content=clip.GetText
		If instr(1,content,"APPLICATION SELECTION MENU") <> 0 Then 'Logic for selecting ET or ST environment
				tempTSOFFA=instr(1,content,"TSOFA")
				tempTSOFAID=tempTSOFFA-6
				FinalTSOFA=Mid(content,tempTSOFAID,1)
				Window("Mainframe").Type FinalTSOFA 
				Window("Mainframe").Type micReturn
		Else
			call GEN_CreateScreenShot (micFail,"APPLICATION SELECTION MENU page is not opened succussfully")
			Window("Mainframe").Close
		End If
		Set content=nothing
		clip.Clear
		Window("Mainframe").Activate
		wait 1
		Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp	
		wait 1
		content=clip.GetText
		If instr(1,content,"LOGON IN PROGRESS") <> 0 Then
			Window("Mainframe").Type micReturn
		End If
		Set content=nothing
		clip.Clear
		Window("Mainframe").Activate
		wait 15
		'Coping content of mainframe window
		Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp	
		wait 1
		content=clip.GetText
		'Waiting until "Enterprise Interface" page appears
		While NOT (instr(1,content,"Enterprise Interface") <> 0) 
			wait 5
			Set content=nothing
			clip.Clear
			Window("Mainframe").Activate
			wait 1
			'Coping content of mainframe window
			Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp	
			wait 1
			'Entering copied content into variable
			content=clip.GetText
		Wend
		'Entering a.adb dialog
			Window("Mainframe").Type "a.adb"
			Window("Mainframe").Type micReturn
		Set content=nothing
		clip.Clear
		Window("Mainframe").Activate
		wait 1
		'Coping content of mainframe window
		Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp	
		wait 1
		'Entering copied content into variable
		content=clip.GetText
		'Waiting until "Active DB2 Systems" page appears
		While NOT (instr(1,content,"Active DB2 Systems") <> 0) 
			wait 5
			Set content=nothing
			clip.Clear
			Window("Mainframe").Activate
			wait 1
			'Coping content of mainframe window
			Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp	
			wait 1
			'Entering copied content into variable
			content=clip.GetText
		Wend
		'Entering DB2 system name
			Window("Mainframe").Type "DBXC"
			Window("Mainframe").Type micTab
		'Entering Retain DB2 system name
			Window("Mainframe").Type "YES"
			Window("Mainframe").Type micTab
			Window("Mainframe").Type micTab
			Window("Mainframe").Type micTab
			Window("Mainframe").Type micTab
			Window("Mainframe").Type micTab
			Window("Mainframe").Type micTab
			Window("Mainframe").Type micTab
		'Entering Scroll identifier
			Window("Mainframe").Type "PAGE"
			Window("Mainframe").Type micReturn
		Set content=nothing
		clip.Clear
		Window("Mainframe").Activate
		wait 1
		'Coping content of mainframe window
		Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp
		wait 1
		'Entering copied content into variable
		content=clip.GetText
		'Waiting until "Verify CCSID" page appears
		While NOT (instr(1,content,"Verify CCSID") <> 0) 
			wait 5
			Set content=nothing
			clip.Clear
			Window("Mainframe").Activate
			wait 1
			'Coping content of mainframe window
			Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp	
			wait 1
			'Entering copied content into variable
			content=clip.GetText
		Wend
			Window("Mainframe").Type micReturn
		Set content=nothing
		clip.Clear
		Window("Mainframe").Activate
		wait 1
		'Coping content of mainframe window
		Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp	
		wait 1
		'Enterting copied content into variable
		content=clip.GetText
		'Waiting until "DB2 Administration Menu" page appears
		While NOT (instr(1,content,"DB2 Administration Menu") <> 0) 
			wait 2
			Set content=nothing
			clip.Clear
			Window("Mainframe").Activate
			wait 1
			'Coping content of mainframe window
			Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp	
			wait 1
			'Entering copied content into variable
			content=clip.GetText
		Wend
		' Selecting "Edit/Run SQL Statement" option
			Window("Mainframe").Type "2.1"
			Window("Mainframe").Type micReturn
		Set content=nothing
		clip.Clear
		Window("Mainframe").Activate
		wait 1
		'Coping content of mainframe window
		Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp	
		wait 1
		'Entering copied content into variable
		content=clip.GetText
		Dim IpString,SubString
		'Waiting until "Edit/Run SQL Statement" page appears
		While NOT (instr(1,content,"Edit/Run SQL Statement") <> 0) 
			wait 2
			Set content=nothing
			clip.Clear
			Window("Mainframe").Activate
			wait 1
			'Coping content of mainframe window
			Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp	
			wait 1
			'Entering copied content into variable
			content=clip.GetText
		Wend
			Window("Mainframe").Type micTab
			Window("Mainframe").Type micTab
			Window("Mainframe").Type micTab
			Window("Mainframe").Type micTab
			Window("Mainframe").Type micTab
			Window("Mainframe").Type micTab
			If instr(1,content,"AABOPT") <> 0 Then
				Window("Mainframe").Type micTab
			End If
			IpString=Trim(Data("ET Query")) 'Getting Query from datasheet
			arrQuery=split(IpString,"$") 'Splitting Query by "$" delimiters 
			For Iterator = 0 To Ubound(arrQuery) Step 1	'Entering splitted Query to mainframe		
				Window("Mainframe").Type arrQuery(Iterator)
				Window("Mainframe").Type micTab
				Window("Mainframe").Type micTab
			Next
			Window("Mainframe").Type micReturn
			Window("Mainframe").Type micReturn
			Window("Mainframe").Type micF3
		Set content=nothing
		clip.Clear
		wait 2
		Window("Mainframe").Activate
		wait 1
		'Coping content of mainframe window
		Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp	
		wait 1
		'Entering copied content into variable
		content=clip.GetText
		'Logic for capturing the o/p 
		If instr (1,content,"SQL cost") <> 0 OR instr(1,content,"Browse Result of SQL Select") <> 0 Then 
		'Waiting until "Browse Result of SQL Select" page appear
			While NOT (instr(1,content,"Browse Result of SQL Select") <> 0) 
				wait 10
				Set content=nothing
				clip.Clear
				Window("Mainframe").Activate
				wait 1
				'Coping content of mainframe window
				Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp	
				wait 1
				'Entering copied content into variable
				content=clip.GetText
			Wend
				Set objFso=createObject("Scripting.FileSystemObject")
				' Created a new result folder
				If Not objFso.FolderExists("X:\ATAF\Channels_Services\Test Data\Mainframe_Output") Then 
					objFso.CreateFolder("X:\ATAF\Channels_Services\Test Data\Mainframe_Output")
				End If
				' Created a output text file in created result folder
					Set File=objFso.CreateTextFile("X:\ATAF\Channels_Services\Test Data\Mainframe_Output\MainframeOutput_" & Data("Keyword")& ".txt")
				'Capturing output of first 3 pages into created text file
				For j = 1 To 3 Step 1
					Window("Mainframe").Activate
					wait 1
					'Coping content of mainframe window
					Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp
					wait 1
					Pagej=clip.GetText 'Coping output to variable
					Window("Mainframe").Type micF8
					Window("Mainframe").Type micF8
					clip.Clear
					File.Write Pagej 'Writing into text file
				Next
				Set objFso=nothing
		Else
		'Logic for handling invalid query
			If instr(1,content,"SQLCODE") <> 0 Then
				call GEN_CreateScreenShot (micFail,"Invalid " & Data("Keyword") & "and returned " & Mid(content,instr(1,content,"SQLCODE"),14))
			Else
				call GEN_CreateScreenShot (micFail,"Error page is not found")
			End If
		End If	
	Set content=nothing
	clip.Clear	
	End If
End Function

'3.Function name:mainframeNewQuery
'Description=This function is used for firing new query in mainframe
'owner:Alokkumar Pandey

Function FNC_mainframeNewQuery()
	If Window("Mainframe").Exist Then
		Dim content
		Set clip = CreateObject("Mercury.Clipboard" )
		clip.Clear
		Window("Mainframe").Activate
		Window("Mainframe").Type micF4
		Window("Mainframe").Activate
		'Coping content of mainframe window
		Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp	
		wait 1
		'Entering copied content to variable
		content=clip.GetText
		'Waiting until "Enterprise Interface" page appears
		While NOT (instr(1,content,"Enterprise Interface") <> 0) 
			wait 5
			Set content=nothing
			clip.Clear
			Window("Mainframe").Activate
			wait 1
			'Coping content of mainframe window
			Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp	
			wait 1
			'Entering copied content into variable
			content=clip.GetText
		Wend
		'Entering a.adb dialog
			Window("Mainframe").Type "a.adb"
			Window("Mainframe").Type micReturn
		Set content=nothing
		clip.Clear
		Window("Mainframe").Activate
		wait 1
		'Coping content of mainframe window
		Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp	
		wait 1
		'Entering copied content into variable
		content=clip.GetText
		'Waiting until "Active DB2 Systems" page appears
		While NOT (instr(1,content,"Active DB2 Systems") <> 0) 
			wait 5
			Set content=nothing
			clip.Clear
			Window("Mainframe").Activate
			wait 1
			'Coping content of mainframe window
			Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp	
			wait 1
			'Entering copied content into variable
			content=clip.GetText
		Wend
		'Entering DB2 system name
			Window("Mainframe").Type "DBXC"
			Window("Mainframe").Type micTab
		'Entering Retain DB2 system name
			Window("Mainframe").Type "YES"
			Window("Mainframe").Type micTab
			Window("Mainframe").Type micTab
			Window("Mainframe").Type micTab
			Window("Mainframe").Type micTab
			Window("Mainframe").Type micTab
			Window("Mainframe").Type micTab
			Window("Mainframe").Type micTab
		'Entering Scroll identifier
			Window("Mainframe").Type "PAGE"
			Window("Mainframe").Type micReturn
		Set content=nothing
		clip.Clear
		Window("Mainframe").Activate
		wait 1
		'Coping content of mainframe window
		Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp
		wait 1
		'Entering copied content into variable
		content=clip.GetText
		'Waiting until "Verify CCSID" page appears
		While NOT (instr(1,content,"Verify CCSID") <> 0) 
			wait 5
			Set content=nothing
			clip.Clear
			Window("Mainframe").Activate
			wait 1
			'Coping content of mainframe window
			Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp	
			wait 1
			'Entering copied content into variable
			content=clip.GetText
		Wend
			Window("Mainframe").Type micReturn
		Set content=nothing
		clip.Clear
		Window("Mainframe").Activate
		wait 1
		'Coping content of mainframe window
		Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp	
		wait 1
		'Enterting copied content into variable
		content=clip.GetText
		'Waiting until "DB2 Administration Menu" page appears
		While NOT (instr(1,content,"DB2 Administration Menu") <> 0) 
			wait 2
			Set content=nothing
			clip.Clear
			Window("Mainframe").Activate
			wait 1
			'Coping content of mainframe window
			Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp	
			wait 1
			'Entering copied content into variable
			content=clip.GetText
		Wend
		' Selecting "Edit/Run SQL Statement" option
			Window("Mainframe").Type "2.1"
			Window("Mainframe").Type micReturn
		Set content=nothing
		clip.Clear
		Window("Mainframe").Activate
		wait 1
		'Coping content of mainframe window
		Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp	
		wait 1
		'Entering copied content into variable
		content=clip.GetText
		Dim IpString,SubString
		'Waiting until "Edit/Run SQL Statement" page appears
		While NOT (instr(1,content,"Edit/Run SQL Statement") <> 0) 
			wait 2
			Set content=nothing
			clip.Clear
			Window("Mainframe").Activate
			wait 1
			'Coping content of mainframe window
			Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp	
			wait 1
			'Entering copied content into variable
			content=clip.GetText
		Wend
			Window("Mainframe").Type micTab
			Window("Mainframe").Type micTab
			Window("Mainframe").Type micTab
			Window("Mainframe").Type micTab
			Window("Mainframe").Type micTab
			Window("Mainframe").Type micTab
			If instr(1,content,"AABOPT") <> 0 Then
				Window("Mainframe").Type micTab
			End If
			IpString=Trim(Data("ET Query")) 'Getting Query from datasheet
			arrQuery=split(IpString,"$") 'Splitting Query by "$" delimiters 
			For Iterator = 0 To Ubound(arrQuery) Step 1	'Entering splitted Query to mainframe		
				Window("Mainframe").Type arrQuery(Iterator)
				Window("Mainframe").Type micTab
				Window("Mainframe").Type micTab
			Next
			Window("Mainframe").Type micReturn
			Window("Mainframe").Type micReturn
			Window("Mainframe").Type micF3
		Set content=nothing
		clip.Clear
		wait 2
		Window("Mainframe").Activate
		wait 1
		'Coping content of mainframe window
		Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp	
		wait 1
		'Entering copied content into variable
		content=clip.GetText
		'Logic for capturing the o/p 
		If instr (1,content,"SQL cost") <> 0 OR instr(1,content,"Browse Result of SQL Select") <> 0 Then 
		'Waiting until "Browse Result of SQL Select" page appear
			While NOT (instr(1,content,"Browse Result of SQL Select") <> 0) 
				wait 10
				Set content=nothing
				clip.Clear
				Window("Mainframe").Activate
				wait 1
				'Coping content of mainframe window
				Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp	
				wait 1
				'Entering copied content into variable
				content=clip.GetText
			Wend
				Set objFso=createObject("Scripting.FileSystemObject")
				' Created a new result folder
				If Not objFso.FolderExists("X:\ATAF\Channels_Services\Test Data\Mainframe_Output") Then 
					objFso.CreateFolder("X:\ATAF\Channels_Services\Test Data\Mainframe_Output")
				End If
				' Created a output text file in created result folder
					Set File=objFso.CreateTextFile("X:\ATAF\Channels_Services\Test Data\Mainframe_Output\MainframeOutput_" & Data("Keyword")& ".txt")
				'Capturing output of first 3 pages into created text file
				For j = 1 To 3 Step 1
					Window("Mainframe").Activate
					wait 1
					'Coping content of mainframe window
					Window("Mainframe").Type micAltDwn + "e" + "c" + micAltUp
					wait 1
					Pagej=clip.GetText 'Coping output to variable
					Window("Mainframe").Type micF8
					Window("Mainframe").Type micF8
					clip.Clear
					File.Write Pagej 'Writing into text file
				Next
				Set objFso=nothing
		Else
		'Logic for handling invalid query
			If instr(1,content,"SQLCODE") <> 0 Then
				call GEN_CreateScreenShot (micFail,"Invalid " & Data("Keyword") & "and returned " & Mid(content,instr(1,content,"SQLCODE"),14))
			Else
				call GEN_CreateScreenShot (micFail,"Error page is not found")
			End If
		End If	
	Set content=nothing
	clip.Clear	
	End If
End Function





'***************************************************             End    of    Mainframe     ***************************************************************





Function FNC_RCM_login()

	Set qtp = CreateObject( "QuickTest.Application" )
	qtp.WindowState = "Minimized"
	Set qtp = Nothing   
    url_value="https://ibmaabpr.service-now.com/navpage.do"   
    SystemUtil.Run "iexplore.exe",url_value,"","","3"
    
End Function

Function FNC_create_CR()  

	 If Browser("ServiceNowBrowser").Page("ServiceNowPage").Link("All applications").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Link("All applications").Click
     Else
      Reporter.ReportEvent micFail,"All applications link should be displayed successfully","All applications link is not displayed successfully"
    End If

    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Link("Create New").Exist Then
      Browser("ServiceNowBrowser").Page("ServiceNowPage").Link("Create New").Click 
     ElseIf Browser("My Self Service | ServiceNow").Page("My Self Service | ServiceNow").Link("Create New").Exist Then
	  Browser("My Self Service | ServiceNow").Page("My Self Service | ServiceNow").Link("Create New").Click
     Else
      Reporter.ReportEvent micFail,"Create New link should be displayed successfully","Create New link is not displayed successfully"
    End If
	

    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").Link("Regular change").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").Link("Regular change").Click    
     Else
       Reporter.ReportEvent micFail,"Regular change link should be displayed successfully","Regular change link is not displayed successfully"
    End If
   

    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_category").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_category").Select Data("Changecategory")
     Else
        Reporter.ReportEvent micFail,"change_category drop down should be displayed successfully","change_category drop down is not displayed successfully"
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("impact_category").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("impact_category").Select Data("Impactcategory")
     Else
       Reporter.ReportEvent micFail,"impact_category drop down should be displayed successfully","impact_category drop down is not displayed successfully"
    End If
	If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("environment_type").Exist Then
      Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("environment_type").Select Data("Environment")
     Else
       Reporter.ReportEvent micFail,"environment_type drop down should be displayed successfully","environment_type drop down is not displayed successfully"
    End If 
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("Change_reason").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("Change_reason").Select Data("Reason")  
     Else
       Reporter.ReportEvent micFail,"Change_reason drop down should be displayed successfully","Change_reason drop down is not displayed successfully"
    End If 
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("provider_service").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("provider_service").Set Data("Providerservice")  
       Else
        Reporter.ReportEvent micFail,"provider_service webedit should be displayed successfully","provider_service webedit is not displayed successfully"    
	End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("Assignment_group").Exist  Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("Assignment_group").Set Data("Assignmentgroup")  
     Else
        Reporter.ReportEvent micFail,"Assignmentgroup webedit should be displayed successfully","Assignmentgroup webedit is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("Assigned_person").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("Assigned_person").Set Data("Assignedtomailid")
       wait 1
       Set WshShell = CreateObject("WScript.Shell")
		wait 2
		WshShell.SendKeys "{TAB}"
		wait 2
     Else
      Reporter.ReportEvent micFail,"Assigned_person webedit should be displayed successfully","Assigned_person webedit is not displayed successfully"    
    End If
  wait 2
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_short_description").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_short_description").Set Data("Shortdescription")      
     Else
        Reporter.ReportEvent micFail,"change_request_short_description webedit should be displayed successfully","change_request_short_description webedit is not displayed successfully"    
    End If   
'Priority tab
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("PriorityRisk").Exist Then
      Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("PriorityRisk").Click
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_urgency").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_urgency").Select Data("Urgency")      
     Else
       Reporter.ReportEvent micFail,"change_request_urgency dropdown should be displayed successfully","change_request_urgency dropdown is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_importance").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_importance").Select Data("Importance")      
     Else
      Reporter.ReportEvent micFail,"change_request_importance dropdown should be displayed successfully","change_request_importance dropdown is not displayed successfully"    
    End If
'goal and impact
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("GoalImpact").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("GoalImpact").Click
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_technical_Details").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_technical_Details").Set Data("Pleaseprovidethegoal")      
     Else
       Reporter.ReportEvent micFail,"change_request_technical_Details webedit should be displayed successfully","change_request_technical_Details dropdown is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_risk_service").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_risk_service").Set Data("Expected_risk_of_serviceunavailability")      
     Else
       Reporter.ReportEvent micFail,"change_request_risk_service webedit should be displayed successfully","change_request_risk_service dropdown is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_risk_service_no").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_risk_service_no").Set Data("Expected_risk_of_service_unavailability_when_No_Go")      
     Else
       Reporter.ReportEvent micFail,"change_request_risk_service_no webedit should be displayed successfully","change_request_risk_service_no dropdown is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_performance_capacity").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_performance_capacity").Set Data("Any_impact_on_the_performance_and_capacity")      
     Else
      Reporter.ReportEvent micFail,"change_request_performance_capacity webedit should be displayed successfully","change_request_performance_capacity dropdown is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_need_monitoring").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_need_monitoring").Select  Data("Will_there_be_a_need_for_change_on_the_monitoring")
     Else
       Reporter.ReportEvent micFail,"change_request_u_goalimp_need_monitoring dropdown should be displayed successfully","change_request_u_goalimp_need_monitoring dropdown is not displayed successfully"    
    End If
     If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_use_redundant").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_use_redundant").Select Data("Is_the_infrastructure_redundant")      
     Else
        Reporter.ReportEvent micFail,"change_request_u_goalimp_use_redundant dropdown should be displayed successfully","change_request_u_goalimp_use_redundant dropdown is not displayed successfully"    
    End If
     If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_CMDB").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_CMDB").Select Data("Is_an_update_of_the_CMDB_in_ServiceNow_required")      
     Else
      Reporter.ReportEvent micFail,"change_request_u_goalimp_CMDB dropdown should be displayed successfully","change_request_u_goalimp_CMDB dropdown is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_inter_IDeal").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_inter_IDeal").Select Data("Any_impact_on_Internet_Banking")      
     Else
       Reporter.ReportEvent micFail,"change_request_u_goalimp_inter_IDeal dropdown should be displayed successfully","change_request_u_goalimp_inter_IDeal dropdown is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_goalimp_succe_PrePR").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_goalimp_succe_PrePR").Select Data("Successful_implemented_on_PrePR_like_environment")      
     Else
       Reporter.ReportEvent micFail,"change_request_goalimp_succe_PrePR dropdown should be displayed successfully","change_request_goalimp_succe_PrePR dropdown is not displayed successfully"    
    End If
     If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_succe_PR").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_succe_PR").Select Data("Change_been_implemented_successfully_before_on_PR")      
     Else
       Reporter.ReportEvent micFail,"change_request_u_goalimp_succe_PR dropdown should be displayed successfully","change_request_u_goalimp_succe_PR dropdown is not displayed successfully"    
    End If
     If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_goalimp_compl_fallback").Exist Then
      Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_goalimp_compl_fallback").Select Data("What_is_the_complexity_of_the_change")      
     Else
      Reporter.ReportEvent micFail,"change_request_goalimp_compl_fallback dropdown should be displayed successfully","change_request_goalimp_compl_fallback dropdown is not displayed successfully"    
    End If
     If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_goalimp_users_impacted").Exist Then
      Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_goalimp_users_impacted").Select Data("Any_end_users_impacted")      
   End If
    
     If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_count_countries").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_count_countries").Select Data("Number_of_countries_impacted")      
     Else
      Reporter.ReportEvent micFail,"change_request_u_goalimp_count_countries dropdown should be displayed successfully","change_request_u_goalimp_count_countries dropdown is not displayed successfully"    
    End If
    If Data("Disaster_Recovery_Plan_Testflag") = "Y" Then
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("sys_readonly_change_request").Exist Then
      Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("sys_readonly_change_request").Select Data("Disaster_Recovery_Plan_Test")      
     Else
      Reporter.ReportEvent micFail,"sys_readonly_change_request dropdown should be displayed successfully","sys_readonly_change_request dropdown is not displayed successfully"    
    End If	
    End If
    

    
'Detail tab
   If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("Detail").Exist Then
     Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("Detail").Click
     Else
       Reporter.ReportEvent micFail,"Detail webelement should be displayed successfully","Detail webelement is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_project_name").Exist Then
     Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_project_name").Select Data("Project_name")      
     Else
       Reporter.ReportEvent micFail,"change_request_u_project_name dropdown should be displayed successfully","change_request_u_project_name dropdown is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_project_ref").Exist Then
     Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_project_ref").Set Data("Project_ext_ref")      
     Else
       Reporter.ReportEvent micFail,"change_request_u_project_ref webedit should be displayed successfully","change_request_u_project_ref webedit is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_projectclaim_code").Exist Then
     Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_projectclaim_code").Set Data("Project_ATR")      
     Else
       Reporter.ReportEvent micFail,"change_request_u_projectclaim_code webedit should be displayed successfully","change_request_u_projectclaim_code webedit is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_accountable_person").Exist Then
     Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_accountable_person").Set Data("Project_accountable_person")      
     Else
    Reporter.ReportEvent micFail,"change_request_accountable_person webedit should be displayed successfully","change_request_accountable_person webedit is not displayed successfully"    
    End If
    
     If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_PAM").Exist Then
     Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_PAM").Select Data("PAM_followed")      
     Else
      Reporter.ReportEvent micFail,"change_request_u_goalimp_PAM dropdown should be displayed successfully","change_request_u_goalimp_PAM dropdown is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_SAD_relevant").Exist Then
     Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_SAD_relevant").Select Data("SADrelevant")      
     Else
       Reporter.ReportEvent micFail,"change_request_u_SAD_relevant dropdown should be displayed successfully","change_request_u_SAD_relevant dropdown is not displayed successfully"    
    End If
    If Data("sad_action_flag") = "Y" Then
	    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("sys_readonly_change_request_sad_action").Exist Then
	       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("sys_readonly_change_request_sad_action").Select Data("sad_action_value")      
	     Else
	        Reporter.ReportEvent micFail,"sys_readonly_change_request_sad_action dropdown should be displayed successfully","sys_readonly_change_request_sad_action dropdown is not displayed successfully"    
	    End If
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_coyec").Exist Then
    	 Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_coyec").Select Data("Include_in_COYEC")      
     Else
        Reporter.ReportEvent micFail,"change_request_u_coyec dropdown should be displayed successfully","change_request_u_coyec dropdown is not displayed successfully"    
    End If

    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_change_meeting").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_change_meeting").Select Data("Change_meeting")
     Else
      Reporter.ReportEvent micFail,"change_request_u_change_meeting dropdown should be displayed successfully","change_request_u_change_meeting dropdown is not displayed successfully"    
    End If
'notes tab
     If Data("Notes_flag") = "Y" Then
	    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("Notes").Exist Then
	       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("Notes").Click
	     Else
	        Reporter.ReportEvent micFail,"Notes webelement should be displayed successfully","sys_readonly_change_request_sad_action dropdown is not displayed successfully"    
	    End If
	    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_exception_just_value").Exist Then
	     Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_exception_just_value").Set Data("Exception_Justification")
	    Else
	        Reporter.ReportEvent micFail,"Notes webelement should be displayed successfully","sys_readonly_change_request_sad_action dropdown is not displayed successfully"    
	    End If
  End If



'Test Results 


   If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("TestResults").Exist Then
         Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("TestResults").Click
   End If
  If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_change_tested").Exist Then
        Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_change_tested").Select Data("Change_tested")
   Else
    Reporter.ReportEvent micFail,"change_request_u_change_tested dropdown should be displayed successfully","change_request_u_change_tested dropdown is not displayed successfully"    
  End If


  If Data("Test_conclusion_flag") = "Y" Then
	If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_test_conclusion").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_test_conclusion").Select Data("Test_conclusion")
   Else
     Reporter.ReportEvent micFail,"change_request_u_test_conclusion dropdown should be displayed successfully","change_request_u_test_conclusion dropdown is not displayed successfully"    
  End If
End If
  

  If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_test_motivatie_why").Exist Then
      Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_test_motivatie_why").Set Data("Motivate_why")
   Else
     Reporter.ReportEvent micFail,"change_request_u_test_motivatie_why webedit should be displayed successfully","change_request_u_test_motivatie_why webedit is not displayed successfully"    
  End If


  If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_goalimp_fat_r").Exist Then
        Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_goalimp_fat_r").Set Data("FAT")
   Else
     Reporter.ReportEvent micFail,"change_request_u_goalimp_fat_r webedit should be displayed successfully","change_request_u_goalimp_fat_r webedit is not displayed successfully"    
  End If

  If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_goalimp_pacc").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_goalimp_pacc").Set Data("PACC")
   Else
      Reporter.ReportEvent micFail,"change_request_u_goalimp_pacc webedit should be displayed successfully","change_request_u_goalimp_pacc webedit is not displayed successfully"    
  End If
  If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_goalimp_regressiontest").Exist Then
        Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_goalimp_regressiontest").Set Data("Regressiontest")
   Else
     Reporter.ReportEvent micFail,"change_request_u_goalimp_regressiontest webedit should be displayed successfully","change_request_u_goalimp_pacc webedit is not displayed successfully"    
  End If


  If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_goalimp_loadtest").Exist Then
        Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_goalimp_loadtest").Set Data("Load_test")
   Else
     Reporter.ReportEvent micFail,"change_request_u_goalimp_loadtest webedit should be displayed successfully","change_request_u_goalimp_loadtest webedit is not displayed successfully"    
  End If


'Fallback
  If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("Fallback").Exist Then
        Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("Fallback").Click
   Else
     Reporter.ReportEvent micFail,"Fallback webelement should be displayed successfully","Fallback webelement is not displayed successfully"    
  End If
  If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_fallback_possible").Exist Then
        Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_fallback_possible").Select Data("Fallback_possible")
   Else
     Reporter.ReportEvent micFail,"change_request_u_fallback_possible dropdown should be displayed successfully","change_request_u_fallback_possible dropdown is not displayed successfully"    
  End If


  If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_fallback_tested").Exist Then
        Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_fallback_tested").Select Data("Fallback_tested_successfully")
   Else
     Reporter.ReportEvent micFail,"change_request_u_fallback_tested dropdown should be displayed successfully","change_request_u_fallback_tested dropdown is not displayed successfully"    
  End If
  If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_fallback_time_day").Exist Then
        Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_fallback_time_day").Set Data("Fallback_time_day")
   Else
     Reporter.ReportEvent micFail,"change_request_u_fallback_tested dropdown should be displayed successfully","change_request_u_fallback_tested dropdown is not displayed successfully"    
  End If
  If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_fallback_time_hrs").Exist Then
        Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_fallback_time_hrs").Set Data("Fallback_time_hrs")
   Else
     Reporter.ReportEvent micFail,"change_request_u_fallback_time_hrs webedit should be displayed successfully","change_request_u_fallback_time_hrs webedit is not displayed successfully"    
  End If
   If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_fallback_time_mins").Exist Then
         Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_fallback_time_mins").Set Data("Fallback_time_mns")
   Else
     Reporter.ReportEvent micFail,"change_request_u_fallback_time_mins webedit should be displayed successfully","change_request_u_fallback_time_mins webedit is not displayed successfully"    
  End If
  If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_fallback_time_sec").Exist Then
         Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_fallback_time_sec").Set Data("Fallback_time_ss")
   Else
     Reporter.ReportEvent micFail,"change_request_u_fallback_time_sec webedit should be displayed successfully","change_request_u_fallback_time_sec webedit is not displayed successfully"    
  End If

 

   If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_fallback_intrn").Exist Then
         Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_fallback_intrn").Set Data("Fallback_instruction")
   Else
     Reporter.ReportEvent micFail,"change_request_fallback_intrn webedit should be displayed successfully","change_request_fallback_intrn webedit is not displayed successfully"    
  End If
  

	 If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("provider_service").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("provider_service").Set Data("Providerservice")  
       Else
        Reporter.ReportEvent micFail,"provider_service webedit should be displayed successfully","provider_service webedit is not displayed successfully"    
      End If
	 If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("Assignment_group").Exist  Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("Assignment_group").Set Data("Assignmentgroup")  
     Else
        Reporter.ReportEvent micFail,"Assignment_group webedit should be displayed successfully","Assignment_group webedit is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("Assignment_group").Exist  Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("Assignment_group").Set Data("Assignmentgroup")  
     Else
        Reporter.ReportEvent micFail,"Assignment_group webedit should be displayed successfully","Assignment_group webedit is not displayed successfully"    
    End If
  If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("Assigned_person").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("Assigned_person").Set Data("Assignedtomailid")
     Else
        Reporter.ReportEvent micFail,"Assigned_person webedit should be displayed successfully","Assigned_person webedit is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("Assigned_person").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("Assigned_person").Set Data("Assignedtomailid")
     Else
        Reporter.ReportEvent micFail,"Assigned_person webedit should be displayed successfully","Assigned_person webedit is not displayed successfully"    
    End If
  environment("chg_number")=Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("cr_number").GetROProperty("value")
  If environment("chg_number") <> "" Then
  set WshShell = CreateObject("WScript.Shell")
  WshShell.Popup "Cr Number is"&environment("chg_number"),3
  print environment("chg_number")
  Reporter.ReportEvent micPass,"Cr Number should be displayed successfully"&environment("chg_number"),"Cr Number is not displayed successfully"    
  End If
' Browser("ServiceNow").Page("ServiceNow").Frame("gsft_main").Image("view_menu_white").FireEvent "onmouseover"
 wait 2
' Browser("ServiceNow").Page("ServiceNow").Frame("gsft_main").WebElement("Save").FireEvent "onmouseover"
Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebButton("Additional actions").Click
Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("Save").Click
End Function

Function FNC_Search_cr()
	Browser("ServiceNow").Page("ServiceNow").Frame("gsft_nav").Link("Open").Click
	If Browser("ServiceNow").Dialog("Windows Internet Explorer").WinButton("OK").Exist Then
   		Browser("ServiceNow").Dialog("Windows Internet Explorer").WinButton("OK").Click
    End If
	Browser("ServiceNow").Page("ServiceNow").Frame("gsft_main").WebEdit("cr_number_edit").Set environment("chg_number")
	Browser("ServiceNow").Page("ServiceNow").Frame("gsft_main").Image("cr_number_goto").Click
	Browser("ServiceNow").Page("ServiceNow").Frame("gsft_main").Link("cr_number_link").Click
End Function


Function FNC_TaskCreation()
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("Create Change task").Exist Then
    	Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("Create Change task").Click
     Else
       Reporter.ReportEvent micFail,"Create Change task webelement should be displayed successfully","Create Change task webelement is not displayed successfully"    
    End If
     If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_task_u_category").Exist Then
   		 Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_task_u_category").Select Data("Category_task")
     Else
       Reporter.ReportEvent micFail,"change_task_u_category dropdown should be displayed successfully","change_task_u_category dropdown is not displayed successfully"    
    End If
     If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_task_approval").Exist Then
   		 Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_task_approval").Select Data("Approval_task")
     Else
       Reporter.ReportEvent micFail,"change_task_approval dropdown should be displayed successfully","change_task_approval dropdown  is not displayed successfully"    
    End If
     If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_task_u_start_date").Exist Then
   		 Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_task_u_start_date").Set Data("Planned_start_date_task")
     Else
       Reporter.ReportEvent micFail,"change_task_u_start_date webedit should be displayed successfully","change_task_u_start_date webedit  is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_task_u_end_date").Exist Then
   		  Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_task_u_end_date").Set Data("Planned_end_date_task")
     Else
       Reporter.ReportEvent micFail,"change_task_u_end_date webedit should be displayed successfully","change_task_u_end_date webedit  is not displayed successfully"    
    End If 
    

	If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_u_it_p").Exist Then
   		Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_u_it_p").Set Data("IT_Product")
   		 wait 3
     Else
       Reporter.ReportEvent micFail,"sys_display_change_task_u_it_p webedit should be displayed successfully","sys_display_change_task_u_it_p webedit  is not displayed successfully"    
    End If
    If trim(Data("Affected_CI_task_flag")) = "Y" Then
    	If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_cmdb_c_affected_ci").Exist Then
   		 Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_cmdb_c_affected_ci").Set Data("Affected_CI_task")
       Else
       Reporter.ReportEvent micFail,"sys_display_change_task_cmdb_c_affected_ci webedit should be displayed successfully","sys_display_change_task_cmdb_c_affected_ci webedit  is not displayed successfully"    
      End If
    End If
    If  Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_u_prov").Exist Then
   		 Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_u_prov").Set Data("Provider_service_task")
     Else
       Reporter.ReportEvent micFail,"sys_display_change_task_u_prov webedit should be displayed successfully","sys_display_change_task_u_prov webedit  is not displayed successfully"    
    End If
    

    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_assign").Exist Then
   		 Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_assign").Set Data("Assignment_group_TASK")
     Else
       Reporter.ReportEvent micFail,"sys_display_change_task_assign webedit should be displayed successfully","sys_display_change_task_assign webedit  is not displayed successfully"    
    End If
    

    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_task_short_description").Exist Then
   		 Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_task_short_description").Set Data("Short_description_task")
     Else
       Reporter.ReportEvent micFail,"change_task_short_description webedit should be displayed successfully","change_task_short_description webedit  is not displayed successfully"    
    End If
    

    If  Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_task_description").Exist Then
   		 Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_task_description").Set Data("Notes_task")
     Else
       Reporter.ReportEvent micFail,"change_task_description webedit should be displayed successfully","change_task_description webedit  is not displayed successfully"    
    End If 
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_u_it_p").Exist Then
   		 Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_u_it_p").Set Data("IT_Product")
   		 wait 3
     Else
       Reporter.ReportEvent micFail,"sys_display_change_task_u_it_p webedit should be displayed successfully","sys_display_change_task_u_it_p webedit  is not displayed successfully"    
    End If
    	If trim(Data("Affected_CI_task_flag")) = "Y" Then
    	If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_cmdb_c_affected_ci").Exist Then
   		Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_cmdb_c_affected_ci").Set Data("Affected_CI_task")
       Else
      Reporter.ReportEvent micFail,"sys_display_change_task_cmdb_c_affected_ci webedit should be displayed successfully","sys_display_change_task_cmdb_c_affected_ci webedit  is not displayed successfully"    
      End If
    End If
     If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_u_prov").Exist Then
   		 Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_u_prov").Set Data("Provider_service_task")
     Else
       Reporter.ReportEvent micFail,"sys_display_change_task_u_prov webedit should be displayed successfully","sys_display_change_task_u_prov webedit  is not displayed successfully"    
    End If
    If  Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_assign").Exist Then
   		 Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_assign").Set Data("Assignment_group_TASK")
     Else
       Reporter.ReportEvent micFail,"sys_display_change_task_assign webedit should be displayed successfully","sys_display_change_task_assign webedit  is not displayed successfully"    
    End If
' Browser("ServiceNow").Page("ServiceNow").Frame("gsft_main").Image("view_menu_white").FireEvent "onmouseover"
 wait 2
' Browser("ServiceNow").Page("ServiceNow").Frame("gsft_main").WebElement("Save").FireEvent "onmouseover"
Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebButton("Additional actions").Click
Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("Save").Click
	If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebButton("Back").Exist Then
   		 Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebButton("Back").Click
     Else
       Reporter.ReportEvent micFail,"green_back  button should be displayed successfully","green_back  button  is not displayed successfully"    
    End If    
    If Browser("ServiceNow").Dialog("Windows Internet Explorer").WinButton("OK").Exist Then
   		Browser("ServiceNow").Dialog("Windows Internet Explorer").WinButton("OK").Click
    End If

End Function


Function FNC_Save_cr()
'Browser("ServiceNow").Page("ServiceNow").Frame("gsft_main").Image("view_menu_white").FireEvent "onmouseover"
 wait 2
' Browser("ServiceNow").Page("ServiceNow").Frame("gsft_main").WebElement("Save").FireEvent "onmouseover"
 Browser("ServiceNow").Page("ServiceNow").Frame("gsft_main").WebElement("Save").Click

End Function
Function FNC_CreatingCR()
	Set qtp = CreateObject( "QuickTest.Application" )
	qtp.WindowState = "Minimized"
	Set qtp = Nothing   
    url_value="https://ibmaabpr.service-now.com/navpage.do"   
    SystemUtil.Run "iexplore.exe",url_value,"","","3"
	If Browser("ServiceNowBrowser").Page("ServiceNowPage").Link("All applications").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Link("All applications").Click
     Else
      Reporter.ReportEvent micFail,"All applications link should be displayed successfully","All applications link is not displayed successfully"
    End If

    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Link("Create New").Exist Then
      Browser("ServiceNowBrowser").Page("ServiceNowPage").Link("Create New").Click 
     ElseIf Browser("My Self Service | ServiceNow").Page("My Self Service | ServiceNow").Link("Create New").Exist Then
	  Browser("My Self Service | ServiceNow").Page("My Self Service | ServiceNow").Link("Create New").Click
     Else
      Reporter.ReportEvent micFail,"Create New link should be displayed successfully","Create New link is not displayed successfully"
    End If
	

    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").Link("Regular change").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").Link("Regular change").Click    
     Else
       Reporter.ReportEvent micFail,"Regular change link should be displayed successfully","Regular change link is not displayed successfully"
    End If
   

    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_category").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_category").Select Data("Changecategory")
     Else
        Reporter.ReportEvent micFail,"change_category drop down should be displayed successfully","change_category drop down is not displayed successfully"
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("impact_category").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("impact_category").Select Data("Impactcategory")
     Else
       Reporter.ReportEvent micFail,"impact_category drop down should be displayed successfully","impact_category drop down is not displayed successfully"
    End If
	If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("environment_type").Exist Then
      Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("environment_type").Select Data("Environment")
     Else
       Reporter.ReportEvent micFail,"environment_type drop down should be displayed successfully","environment_type drop down is not displayed successfully"
    End If 
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("Change_reason").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("Change_reason").Select Data("Reason")  
     Else
       Reporter.ReportEvent micFail,"Change_reason drop down should be displayed successfully","Change_reason drop down is not displayed successfully"
    End If 
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("provider_service").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("provider_service").Set Data("Providerservice")  
       Else
        Reporter.ReportEvent micFail,"provider_service webedit should be displayed successfully","provider_service webedit is not displayed successfully"    
	End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("Assignment_group").Exist  Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("Assignment_group").Set Data("Assignmentgroup")  
     Else
        Reporter.ReportEvent micFail,"Assignmentgroup webedit should be displayed successfully","Assignmentgroup webedit is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("Assigned_person").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("Assigned_person").Set Data("Assignedtomailid")
       wait 1
       Set WshShell = CreateObject("WScript.Shell")
		wait 2
		WshShell.SendKeys "{TAB}"
		wait 2
     Else
      Reporter.ReportEvent micFail,"Assigned_person webedit should be displayed successfully","Assigned_person webedit is not displayed successfully"    
    End If
  wait 2
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_short_description").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_short_description").Set Data("Shortdescription")      
     Else
        Reporter.ReportEvent micFail,"change_request_short_description webedit should be displayed successfully","change_request_short_description webedit is not displayed successfully"    
    End If   
'Priority tab
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("PriorityRisk").Exist Then
      Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("PriorityRisk").Click
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_urgency").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_urgency").Select Data("Urgency")      
     Else
       Reporter.ReportEvent micFail,"change_request_urgency dropdown should be displayed successfully","change_request_urgency dropdown is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_importance").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_importance").Select Data("Importance")      
     Else
      Reporter.ReportEvent micFail,"change_request_importance dropdown should be displayed successfully","change_request_importance dropdown is not displayed successfully"    
    End If
'goal and impact
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("GoalImpact").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("GoalImpact").Click
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_technical_Details").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_technical_Details").Set Data("Pleaseprovidethegoal")      
     Else
       Reporter.ReportEvent micFail,"change_request_technical_Details webedit should be displayed successfully","change_request_technical_Details dropdown is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_risk_service").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_risk_service").Set Data("Expected_risk_of_serviceunavailability")      
     Else
       Reporter.ReportEvent micFail,"change_request_risk_service webedit should be displayed successfully","change_request_risk_service dropdown is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_risk_service_no").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_risk_service_no").Set Data("Expected_risk_of_service_unavailability_when_No_Go")      
     Else
       Reporter.ReportEvent micFail,"change_request_risk_service_no webedit should be displayed successfully","change_request_risk_service_no dropdown is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_performance_capacity").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_performance_capacity").Set Data("Any_impact_on_the_performance_and_capacity")      
     Else
      Reporter.ReportEvent micFail,"change_request_performance_capacity webedit should be displayed successfully","change_request_performance_capacity dropdown is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_need_monitoring").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_need_monitoring").Select  Data("Will_there_be_a_need_for_change_on_the_monitoring")
     Else
       Reporter.ReportEvent micFail,"change_request_u_goalimp_need_monitoring dropdown should be displayed successfully","change_request_u_goalimp_need_monitoring dropdown is not displayed successfully"    
    End If
     If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_use_redundant").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_use_redundant").Select Data("Is_the_infrastructure_redundant")      
     Else
        Reporter.ReportEvent micFail,"change_request_u_goalimp_use_redundant dropdown should be displayed successfully","change_request_u_goalimp_use_redundant dropdown is not displayed successfully"    
    End If
     If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_CMDB").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_CMDB").Select Data("Is_an_update_of_the_CMDB_in_ServiceNow_required")      
     Else
      Reporter.ReportEvent micFail,"change_request_u_goalimp_CMDB dropdown should be displayed successfully","change_request_u_goalimp_CMDB dropdown is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_inter_IDeal").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_inter_IDeal").Select Data("Any_impact_on_Internet_Banking")      
     Else
       Reporter.ReportEvent micFail,"change_request_u_goalimp_inter_IDeal dropdown should be displayed successfully","change_request_u_goalimp_inter_IDeal dropdown is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_goalimp_succe_PrePR").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_goalimp_succe_PrePR").Select Data("Successful_implemented_on_PrePR_like_environment")      
     Else
       Reporter.ReportEvent micFail,"change_request_goalimp_succe_PrePR dropdown should be displayed successfully","change_request_goalimp_succe_PrePR dropdown is not displayed successfully"    
    End If
     If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_succe_PR").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_succe_PR").Select Data("Change_been_implemented_successfully_before_on_PR")      
     Else
       Reporter.ReportEvent micFail,"change_request_u_goalimp_succe_PR dropdown should be displayed successfully","change_request_u_goalimp_succe_PR dropdown is not displayed successfully"    
    End If
     If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_goalimp_compl_fallback").Exist Then
      Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_goalimp_compl_fallback").Select Data("What_is_the_complexity_of_the_change")      
     Else
      Reporter.ReportEvent micFail,"change_request_goalimp_compl_fallback dropdown should be displayed successfully","change_request_goalimp_compl_fallback dropdown is not displayed successfully"    
    End If
     If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_goalimp_users_impacted").Exist Then
      Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_goalimp_users_impacted").Select Data("Any_end_users_impacted")      
   End If
    
     If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_count_countries").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_count_countries").Select Data("Number_of_countries_impacted")      
     Else
      Reporter.ReportEvent micFail,"change_request_u_goalimp_count_countries dropdown should be displayed successfully","change_request_u_goalimp_count_countries dropdown is not displayed successfully"    
    End If
    If Data("Disaster_Recovery_Plan_Testflag") = "Y" Then
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("sys_readonly_change_request").Exist Then
      Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("sys_readonly_change_request").Select Data("Disaster_Recovery_Plan_Test")      
     Else
      Reporter.ReportEvent micFail,"sys_readonly_change_request dropdown should be displayed successfully","sys_readonly_change_request dropdown is not displayed successfully"    
    End If	
    End If
    

    
'Detail tab
   If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("Detail").Exist Then
     Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("Detail").Click
     Else
       Reporter.ReportEvent micFail,"Detail webelement should be displayed successfully","Detail webelement is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_project_name").Exist Then
     Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_project_name").Select Data("Project_name")      
     Else
       Reporter.ReportEvent micFail,"change_request_u_project_name dropdown should be displayed successfully","change_request_u_project_name dropdown is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_project_ref").Exist Then
     Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_project_ref").Set Data("Project_ext_ref")      
     Else
       Reporter.ReportEvent micFail,"change_request_u_project_ref webedit should be displayed successfully","change_request_u_project_ref webedit is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_projectclaim_code").Exist Then
     Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_projectclaim_code").Set Data("Project_ATR")      
     Else
       Reporter.ReportEvent micFail,"change_request_u_projectclaim_code webedit should be displayed successfully","change_request_u_projectclaim_code webedit is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_accountable_person").Exist Then
     Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_accountable_person").Set Data("Project_accountable_person")      
     Else
    Reporter.ReportEvent micFail,"change_request_accountable_person webedit should be displayed successfully","change_request_accountable_person webedit is not displayed successfully"    
    End If
    
     If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_PAM").Exist Then
     Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_goalimp_PAM").Select Data("PAM_followed")      
     Else
      Reporter.ReportEvent micFail,"change_request_u_goalimp_PAM dropdown should be displayed successfully","change_request_u_goalimp_PAM dropdown is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_SAD_relevant").Exist Then
     Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_SAD_relevant").Select Data("SADrelevant")      
     Else
       Reporter.ReportEvent micFail,"change_request_u_SAD_relevant dropdown should be displayed successfully","change_request_u_SAD_relevant dropdown is not displayed successfully"    
    End If
    If DataTable("sad_action_flag") = "Y" Then
	    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("sys_readonly_change_request_sad_action").Exist Then
	       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("sys_readonly_change_request_sad_action").Select Data("sad_action_value")      
	     Else
	        Reporter.ReportEvent micFail,"sys_readonly_change_request_sad_action dropdown should be displayed successfully","sys_readonly_change_request_sad_action dropdown is not displayed successfully"    
	    End If
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_coyec").Exist Then
    	 Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_coyec").Select Data("Include_in_COYEC")      
     Else
        Reporter.ReportEvent micFail,"change_request_u_coyec dropdown should be displayed successfully","change_request_u_coyec dropdown is not displayed successfully"    
    End If

    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_change_meeting").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_change_meeting").Select Data("Change_meeting")
     Else
      Reporter.ReportEvent micFail,"change_request_u_change_meeting dropdown should be displayed successfully","change_request_u_change_meeting dropdown is not displayed successfully"    
    End If
'notes tab
     If Data("Notes_flag") = "Y" Then
	    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("Notes").Exist Then
	       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("Notes").Click
	     Else
	        Reporter.ReportEvent micFail,"Notes webelement should be displayed successfully","sys_readonly_change_request_sad_action dropdown is not displayed successfully"    
	    End If
	    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_exception_just_value").Exist Then
	     Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_exception_just_value").Set Data("Exception_Justification")
	    Else
	        Reporter.ReportEvent micFail,"Notes webelement should be displayed successfully","sys_readonly_change_request_sad_action dropdown is not displayed successfully"    
	    End If
  End If



'Test Results 


   If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("TestResults").Exist Then
         Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("TestResults").Click
   End If
  If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_change_tested").Exist Then
        Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_change_tested").Select Data("Change_tested")
   Else
    Reporter.ReportEvent micFail,"change_request_u_change_tested dropdown should be displayed successfully","change_request_u_change_tested dropdown is not displayed successfully"    
  End If


  If Data("Test_conclusion_flag") = "Y" Then
	If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_test_conclusion").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_test_conclusion").Select Data("Test_conclusion")
   Else
     Reporter.ReportEvent micFail,"change_request_u_test_conclusion dropdown should be displayed successfully","change_request_u_test_conclusion dropdown is not displayed successfully"    
  End If
End If
  

  If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_test_motivatie_why").Exist Then
      Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_test_motivatie_why").Set Data("Motivate_why")
   Else
     Reporter.ReportEvent micFail,"change_request_u_test_motivatie_why webedit should be displayed successfully","change_request_u_test_motivatie_why webedit is not displayed successfully"    
  End If


  If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_goalimp_fat_r").Exist Then
        Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_goalimp_fat_r").Set Data("FAT")
   Else
     Reporter.ReportEvent micFail,"change_request_u_goalimp_fat_r webedit should be displayed successfully","change_request_u_goalimp_fat_r webedit is not displayed successfully"    
  End If

  If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_goalimp_pacc").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_goalimp_pacc").Set Data("PACC")
   Else
      Reporter.ReportEvent micFail,"change_request_u_goalimp_pacc webedit should be displayed successfully","change_request_u_goalimp_pacc webedit is not displayed successfully"    
  End If
  If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_goalimp_regressiontest").Exist Then
        Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_goalimp_regressiontest").Set Data("Regressiontest")
   Else
     Reporter.ReportEvent micFail,"change_request_u_goalimp_regressiontest webedit should be displayed successfully","change_request_u_goalimp_pacc webedit is not displayed successfully"    
  End If


  If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_goalimp_loadtest").Exist Then
        Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_goalimp_loadtest").Set Data("Load_test")
   Else
     Reporter.ReportEvent micFail,"change_request_u_goalimp_loadtest webedit should be displayed successfully","change_request_u_goalimp_loadtest webedit is not displayed successfully"    
  End If


'Fallback
  If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("Fallback").Exist Then
        Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("Fallback").Click
   Else
     Reporter.ReportEvent micFail,"Fallback webelement should be displayed successfully","Fallback webelement is not displayed successfully"    
  End If
  If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_fallback_possible").Exist Then
        Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_fallback_possible").Select Data("Fallback_possible")
   Else
     Reporter.ReportEvent micFail,"change_request_u_fallback_possible dropdown should be displayed successfully","change_request_u_fallback_possible dropdown is not displayed successfully"    
  End If


  If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_fallback_tested").Exist Then
        Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_request_u_fallback_tested").Select Data("Fallback_tested_successfully")
   Else
     Reporter.ReportEvent micFail,"change_request_u_fallback_tested dropdown should be displayed successfully","change_request_u_fallback_tested dropdown is not displayed successfully"    
  End If
  If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_fallback_time_day").Exist Then
        Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_fallback_time_day").Set Data("Fallback_time_day")
   Else
     Reporter.ReportEvent micFail,"change_request_u_fallback_tested dropdown should be displayed successfully","change_request_u_fallback_tested dropdown is not displayed successfully"    
  End If
  If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_fallback_time_hrs").Exist Then
        Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_fallback_time_hrs").Set Data("Fallback_time_hrs")
   Else
     Reporter.ReportEvent micFail,"change_request_u_fallback_time_hrs webedit should be displayed successfully","change_request_u_fallback_time_hrs webedit is not displayed successfully"    
  End If
   If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_fallback_time_mins").Exist Then
         Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_fallback_time_mins").Set Data("Fallback_time_mns")
   Else
     Reporter.ReportEvent micFail,"change_request_u_fallback_time_mins webedit should be displayed successfully","change_request_u_fallback_time_mins webedit is not displayed successfully"    
  End If
  If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_fallback_time_sec").Exist Then
         Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_u_fallback_time_sec").Set Data("Fallback_time_ss")
   Else
     Reporter.ReportEvent micFail,"change_request_u_fallback_time_sec webedit should be displayed successfully","change_request_u_fallback_time_sec webedit is not displayed successfully"    
  End If

 

   If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_fallback_intrn").Exist Then
         Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_request_fallback_intrn").Set Data("Fallback_instruction")
   Else
     Reporter.ReportEvent micFail,"change_request_fallback_intrn webedit should be displayed successfully","change_request_fallback_intrn webedit is not displayed successfully"    
  End If
  

	 If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("provider_service").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("provider_service").Set Data("Providerservice")  
       Else
        Reporter.ReportEvent micFail,"provider_service webedit should be displayed successfully","provider_service webedit is not displayed successfully"    
      End If
	 If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("Assignment_group").Exist  Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("Assignment_group").Set Data("Assignmentgroup")  
     Else
        Reporter.ReportEvent micFail,"Assignment_group webedit should be displayed successfully","Assignment_group webedit is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("Assignment_group").Exist  Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("Assignment_group").Set Data("Assignmentgroup")  
     Else
        Reporter.ReportEvent micFail,"Assignment_group webedit should be displayed successfully","Assignment_group webedit is not displayed successfully"    
    End If
  If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("Assigned_person").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("Assigned_person").Set Data("Assignedtomailid")
     Else
        Reporter.ReportEvent micFail,"Assigned_person webedit should be displayed successfully","Assigned_person webedit is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("Assigned_person").Exist Then
       Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("Assigned_person").Set Data("Assignedtomailid")
     Else
        Reporter.ReportEvent micFail,"Assigned_person webedit should be displayed successfully","Assigned_person webedit is not displayed successfully"    
    End If
  environment("chg_number")=Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("cr_number").GetROProperty("value")
  If environment("chg_number") <> "" Then
  set WshShell = CreateObject("WScript.Shell")
  WshShell.Popup "Cr Number is"&environment("chg_number"),3
  print environment("chg_number")
  Reporter.ReportEvent micPass,"Cr Number should be displayed successfully"&environment("chg_number"),"Cr Number is not displayed successfully"    
  End If
' Browser("ServiceNow").Page("ServiceNow").Frame("gsft_main").Image("view_menu_white").FireEvent "onmouseover"
 wait 2
' Browser("ServiceNow").Page("ServiceNow").Frame("gsft_main").WebElement("Save").FireEvent "onmouseover"
Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebButton("Additional actions").Click
Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("Save").Click
End Function

Function FNC_CreatingTask()
	 If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("Create Change task").Exist Then
    	Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("Create Change task").Click
     Else
       Reporter.ReportEvent micFail,"Create Change task webelement should be displayed successfully","Create Change task webelement is not displayed successfully"    
    End If
     If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_task_u_category").Exist Then
   		 Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_task_u_category").Select Data("Category_task")
     Else
       Reporter.ReportEvent micFail,"change_task_u_category dropdown should be displayed successfully","change_task_u_category dropdown is not displayed successfully"    
    End If
     If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_task_approval").Exist Then
   		 Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebList("change_task_approval").Select Data("Approval_task")
     Else
       Reporter.ReportEvent micFail,"change_task_approval dropdown should be displayed successfully","change_task_approval dropdown  is not displayed successfully"    
    End If
     If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_task_u_start_date").Exist Then
   		 Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_task_u_start_date").Set Data("Planned_start_date_task")
     Else
       Reporter.ReportEvent micFail,"change_task_u_start_date webedit should be displayed successfully","change_task_u_start_date webedit  is not displayed successfully"    
    End If
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_task_u_end_date").Exist Then
   		  Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_task_u_end_date").Set Data("Planned_end_date_task")
     Else
       Reporter.ReportEvent micFail,"change_task_u_end_date webedit should be displayed successfully","change_task_u_end_date webedit  is not displayed successfully"    
    End If 
    

	If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_u_it_p").Exist Then
   		Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_u_it_p").Set Data("IT_Product")
   		 wait 3
     Else
       Reporter.ReportEvent micFail,"sys_display_change_task_u_it_p webedit should be displayed successfully","sys_display_change_task_u_it_p webedit  is not displayed successfully"    
    End If
    If trim(Data("Affected_CI_task_flag")) = "Y" Then
    	If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_cmdb_c_affected_ci").Exist Then
   		 Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_cmdb_c_affected_ci").Set Data("Affected_CI_task")
       Else
       Reporter.ReportEvent micFail,"sys_display_change_task_cmdb_c_affected_ci webedit should be displayed successfully","sys_display_change_task_cmdb_c_affected_ci webedit  is not displayed successfully"    
      End If
    End If
    If  Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_u_prov").Exist Then
   		 Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_u_prov").Set Data("Provider_service_task")
     Else
       Reporter.ReportEvent micFail,"sys_display_change_task_u_prov webedit should be displayed successfully","sys_display_change_task_u_prov webedit  is not displayed successfully"    
    End If
    

    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_assign").Exist Then
   		 Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_assign").Set Data("Assignment_group_TASK")
     Else
       Reporter.ReportEvent micFail,"sys_display_change_task_assign webedit should be displayed successfully","sys_display_change_task_assign webedit  is not displayed successfully"    
    End If
    

    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_task_short_description").Exist Then
   		 Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_task_short_description").Set Data("Short_description_task")
     Else
       Reporter.ReportEvent micFail,"change_task_short_description webedit should be displayed successfully","change_task_short_description webedit  is not displayed successfully"    
    End If
    

    If  Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_task_description").Exist Then
   		 Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("change_task_description").Set Data("Notes_task")
     Else
       Reporter.ReportEvent micFail,"change_task_description webedit should be displayed successfully","change_task_description webedit  is not displayed successfully"    
    End If 
    If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_u_it_p").Exist Then
   		 Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_u_it_p").Set Data("IT_Product")
   		 wait 3
     Else
       Reporter.ReportEvent micFail,"sys_display_change_task_u_it_p webedit should be displayed successfully","sys_display_change_task_u_it_p webedit  is not displayed successfully"    
    End If
    	If trim(Data("Affected_CI_task_flag")) = "Y" Then
    	If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_cmdb_c_affected_ci").Exist Then
   		Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_cmdb_c_affected_ci").Set Data("Affected_CI_task")
       Else
      Reporter.ReportEvent micFail,"sys_display_change_task_cmdb_c_affected_ci webedit should be displayed successfully","sys_display_change_task_cmdb_c_affected_ci webedit  is not displayed successfully"    
      End If
    End If
     If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_u_prov").Exist Then
   		 Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_u_prov").Set Data("Provider_service_task")
     Else
       Reporter.ReportEvent micFail,"sys_display_change_task_u_prov webedit should be displayed successfully","sys_display_change_task_u_prov webedit  is not displayed successfully"    
    End If
    If  Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_assign").Exist Then
   		 Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebEdit("sys_display_change_task_assign").Set Data("Assignment_group_TASK")
     Else
       Reporter.ReportEvent micFail,"sys_display_change_task_assign webedit should be displayed successfully","sys_display_change_task_assign webedit  is not displayed successfully"    
    End If
' Browser("ServiceNow").Page("ServiceNow").Frame("gsft_main").Image("view_menu_white").FireEvent "onmouseover"
 wait 2
' Browser("ServiceNow").Page("ServiceNow").Frame("gsft_main").WebElement("Save").FireEvent "onmouseover"
Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebButton("Additional actions").Click
Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebElement("Save").Click
	If Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebButton("Back").Exist Then
   		 Browser("ServiceNowBrowser").Page("ServiceNowPage").Frame("gsft_main").WebButton("Back").Click
     Else
       Reporter.ReportEvent micFail,"green_back  button should be displayed successfully","green_back  button  is not displayed successfully"    
    End If    
    If Browser("ServiceNow").Dialog("Windows Internet Explorer").WinButton("OK").Exist Then
   		Browser("ServiceNow").Dialog("Windows Internet Explorer").WinButton("OK").Click
    End If
End Function

Function FNC_Sepa_Direct_MandateID(API_Response,pageSize) 

	Flag=true
	count=0
	mainstrlen=len(API_Response)
	substrlen=len("mandateId")
	While(Flag)
		PositionofMandateId = (InStr(1,API_Response,"mandateId"))
		If PositionofMandateId > 0 Then
			count=count+1
			API_Response=right(API_Response,mainstrlen-substrlen)
			Flag=true
	       End If
		If Strcomp(count,pageSize)=0 Then
		Environment("mandate_status") = true
			Flag=false
		End If 
	Wend 
	
End Function


