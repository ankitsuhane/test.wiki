## config file
<Environment>
	<Variable>
		<Name>Test_DataFileName</Name>
		<Value>X:\ATAF\Ankit\Test Data.xlsx</Value>
	</Variable>
	<Variable>
		<Name>browserType</Name>
		<Value>Chrome</Value>
	</Variable>
	<Variable>
		<Name>URL</Name>
		<Value>https://www.onlinesbi.com</Value>
	</Variable>
	<Variable>
		<Name>Sheet</Name>
		<Value>Data</Value>
	</Variable>
</Environment>


## Driver script

Set QTP_Object = CreateObject("QuickTest.Application")
QTP_Object.Launch 'Start QuickTest 
QTP_Object.Visible = True ' Make it visible 

QTP_Object.Open "X:\ATAF\Ankit\Register_New_User", TRUE

QTP_Object.test.Run 
QTP_Object.Test.Close
QTP_Object.quit
Set QTP_Object = Nothing

## Flight application

Set Page1=Browser("micclass:=Browser").Page("micclass:=Page")

Public Function Text_Click_Validation(TextObj,Text_Other_Obj,TextVal)

	disabled_boolean =Page1.WebEdit("Xpath:="&Text_Other_Obj).GetRoProperty("disabled")
	
	If Page1.WebEdit("Xpath:="&Text_Other_Obj).Exist and disabled_boolean = 0 Then
		Page1.WebEdit("Xpath:="&Text_Other_Obj).Set TextVal
		ScreenShot_Capture "Pass", TextObj, TextObj&" is available"
		
	else
		ScreenShot_Capture "Fail", TextObj , TextObj&" is not available"
	End If	
End Function

Public Function Image_Click_Validation(ImageObj,Image_Other_Obj)

	Visible_boolean =Page1.Image("Xpath:="&Image_Other_Obj).GetRoProperty("visible")
	
	If Page1.Image("Xpath:="&Image_Other_Obj).Exist and Visible_boolean = TRUE Then
		Page1.Image("Xpath:="&Image_Other_Obj).click
		ScreenShot_Capture "Pass", ImageObj, ImageObj&" is available"
		
	else
		ScreenShot_Capture "Fail", ImageObj , ImageObj&" is not available"
	End If	
End Function


Public Function Image_Validation(ImageObj,Image_Other_Obj)

	Visible_boolean =Page1.Image("Xpath:="&Image_Other_Obj).GetRoProperty("visible")
	
	If Page1.Image("Xpath:="&Image_Other_Obj).Exist and Visible_boolean = TRUE Then
		ScreenShot_Capture "Pass", ImageObj, ImageObj&" is available"
		
	else
		ScreenShot_Capture "Fail", ImageObj , ImageObj&" is not available"
	End If	
End Function


Public Function Link_Click_Validation(Link_value,Link_Other_Param)
	
'	Page1.highlight
'	Page1.Sync 
	
'	Disable_boolean= Page1.Link("Xpath:="&Link_Other_param).GetROProperty("disabled")
	Disable_boolean= Browser("micclass:=Browser").Page("micclass:=Page").Link("Xpath:="&Link_Other_param).GetROProperty("disabled")
'	msgbox disable_boolean
	
	
	If Page1.Link("xpath:="&Link_Other_param).Exist(3) and Disabled_boolean = 0 Then
		Page1.Link("xpath:="&Link_Other_param).Click
		ScreenShot_Capture "Pass", Link_value, Link_value&" is available"
	else
		ScreenShot_Capture "Fail", Link_value , Link_value&" is not available"
 	End If
End Function

Public Function Web_Element ( Web_Element_Name)

'	Page1.highlight
'	Page1.Sync 

	inner_text= Page1.webelement("innertext:=" &Web_Element_Name).GetRoProperty("innertext")
'	Disable_boolean=Browser("State Bank of India").Page("State Bank of India").WebElement("00000031108602197").GetRoProperty("disabled")

	If Page1.webelement("innertext:=" &Web_Element_Name).exist and (inner_text = Web_Element_Name)  Then
'	If Browser("State Bank of India").Page("State Bank of India").WebElement("00000031108602197").exist and (Disable_boolean <> True)  Then
		Page1.webelement("innertext:=" &Web_Element_Name).Click 
		ScreenShot_Capture "Pass", Web_Element_Name, Web_Element_Name&" is available"
	else
		ScreenShot_Capture "Fail", Web_Element_Name , Web_Element_Name&" is not available"
 	End If
End Function

Public Function Radio_Button_Select_validtion (Radio_button_text,Radio_button_Name,index)

	Disable_boolean= Page1.WebRadioGroup("xpath:="&Radio_button_Name).GetRoProperty("disabled")

	If Page1.WebRadioGroup("xpath:="&Radio_button_Name).exist and (Disable_boolean <> True)  Then
		Page1.WebRadioGroup("xpath:="&Radio_button_Name).Select "#"&index
		ScreenShot_Capture "Pass", Radio_button_text, Radio_button_text&" is Selected"
	else
		ScreenShot_Capture "Fail", Radio_button_text , Radio_button_text&" is not Selected"
 	End If
End Function

Public Function Radio_Button_validtion ( Radio_button_text,Radio_button_Name)

	If Page1.WebRadioGroup("xpath:="&Radio_button_Name).GetRoProperty("checked") = 1 Then
		ScreenShot_Capture "Pass", Radio_button_text, Radio_button_text&" is Selected"
	else
		ScreenShot_Capture "Fail", Radio_button_text , Radio_button_text&" is not Selected"
 	End If
End Function

Public Function Button1 ( button_value)

'	Page1.highlight
'	Page1.Sync 

	Disable_boolean= Page1.webbutton(button_value).GetRoProperty("disabled")

	If Page1.webbutton(button_value).exist and (Disable_boolean <> True)  Then
'	If Page1.webbutton(button_value).exist Then
		Page1.webbutton(button_value).Click 
		ScreenShot_Capture "Pass", button_value, button_value&" is available"
	else
		ScreenShot_Capture "Fail", button_value , button_value&" is not available"
 	End If
End Function

Public Function Web_List_Select_Validation( List_value, List_xpath, Select_Value)

'	Page1.highlight
'	Page1.Sync 
	
	If Page1.WebList("Xpath:="&List_xpath).exist and (Page1.WebList("Xpath:="&List_xpath).getroproperty("Select Type")="ComboBox Select")  Then
		Page1.WebList("Xpath:="&List_xpath).select Select_Value
			If Select_Value= Page1.WebList("Xpath:="&List_xpath).getroproperty("Selection")  Then
				ScreenShot_Capture "Pass", List_value, List_value&" is available"
			else
				ScreenShot_Capture "Fail", List_value , List_value&" is not available"
			End If
	End If
End Function


Public Function ScreenShot_Capture (Res_Status, Summary, Test_details)
	
	On error resume next
	wait 1
	Filename= Summary&"_"&Right("0" & Day(Date), 2) &"_"& Right("0" & Month(Date), 2) & "_" & Right(Year(Date), 2) &"_"&Right("0" & hour(time), 2) & "_" & Right("0" & minute(time), 2) & "_" & Right(second(time), 2)
	Desktop.CaptureBitmap ("X:\ATAF\Ankit\Results\"&"_"&Filename&".png")
	If Res_Status="Pass" Then
		Reporter.ReportEvent micPass, Summary,Test_details, "X:\ATAF\Ankit\Results\"&"_"&Filename&".png"
	ElseIf Res_Status="Fail" Then
		Reporter.ReportEvent micFail, Summary,Test_details, "X:\ATAF\Ankit\Results\"&"_"&Filename&".png"
	End If
End Function


Public Function Excel_Sheet
	
	Dim Test_data_File
	Dim I
	
	I=2
	
	Test_data_File= "X:\ATAF\Ankit\Test Data.xlsx"
	Set Exl_object =  CreateObject ("Excel.Application")
	Set Workbook_Open = Exl_object.Workbooks.open (Test_data_File)
	Set Data_Worksheet = Exl_object.sheets ("Data")
	Set Object_Worksheet = Exl_object.sheets ("Object")
	
	Username= Data_Worksheet.cells(2,1)
	Password = Data_Worksheet.cells(2,2)

	SystemUtil.CloseProcessByName("CHROME.EXE")
	SystemUtil.CloseProcessByName("iexplore.exe")
	SystemUtil.CloseProcessByName("Firefox.EXE")
	
	''I want to keep Browser into Env variable 
	If  UCASE(Object_Worksheet.Cells(I,2)) = "CHROME" Then
			SystemUtil.Run "Chrome.exe", Object_Worksheet.Cells(2,10),,,3 'Now its time to learn about how to get the data and what if there is a change in exxcel sheet by the team
		ElseIf  UCASE(Object_Worksheet.Cells(I,1)) = "IE"  Then
			SystemUtil.Run "iexplore.exe", "https://www.onlinesbi.com/",,,3
		Else 
			
			SystemUtil.Run "Firefox.exe", "https://www.onlinesbi.com/",,,3
		End If
	
	Msgbox Object_Worksheet.Cells(I,5)
	call Link_Click_Validation(Object_Worksheet.Cells(I,5))
	call Link2(Object_Worksheet.Cells(I,5))
	
	'While Object_Worksheet.Cells(I,1) = "Y"
	'		If Browser(Object_Worksheet.Cells(I, 3)).Page(Object_Worksheet.Cells(I, 4)).Link(Object_Worksheet.Cells(I, 5)).exist then
	'			Browser(Object_Worksheet.Cells(I, 3)).Page(Object_Worksheet.Cells(I, 4)).Link(Object_Worksheet.Cells(I, 5)).Click
	'		End If

		Call Text_Click_Validation("userName","ankit123suhane")
		Call Text_Click_Validation("password","Redhat121@")
	
'	If Browser("State Bank of India").Page("State Bank of India").Link("HP_LOGIN_Pers").exist Then
'		Browser("State Bank of India").Page("State Bank of India").Link("HP_LOGIN_Pers").Click
'		
'	End If
	
'	If  Browser("State Bank of India").Page("State Bank of India -Retail").Link("CONTINUE TO LOGIN").exist Then
'		Browser("State Bank of India").Page("State Bank of India -Retail").Link("CONTINUE TO LOGIN").Click
'	End If
'	
'	Browser("State Bank of India").Page("State Bank of India -Retail").Sync
	
'	If  Browser("State Bank of India").Page("State Bank of India -Retail").WebEdit ("userName").exist Then
'		Browser("State Bank of India").Page("State Bank of India -Retail").WebEdit ("userName").Set Username
'		Browser("State Bank of India").Page("State Bank of India -Retail").WebEdit ("password").Set Password
'		Browser("State Bank of India").Page("State Bank of India -Retail").WebButton("Login_Button").Click	
		If Browser("State Bank of India").Page("State Bank of India -Retail").WebElement("Invalid cred").Exist Then
			Msgbox "failed"
		Else
			Call FNF_Check_accounts

		End If
	
	SystemUtil.CloseProcessByName("CHROME.EXE")
	
	Set Exl_object =  Nothing
	Set Workbook_Open = Nothing
	Set Data_Worksheet = Nothing

		I= I+1
'	Wend
			
	
End Function

## Online SBI

Set Page1=Browser("title:=State Bank of India").Page("title:=State Bank of India")

Function Text1(W1,TextObj,TextVal)
	If W1.WebEdit(TextObj).Exist Then
		W1.WebEdit(TextObj).Set TextVal	
		ScreenShot_Capture "Pass", TextObj, TextObj&"is available"
		
	else
		ScreenShot_Capture "Fail", TextObj , TextObj&"is not available"
End If	
End Function

'Function Link1(W2,Link_value,Link_Other_param_value)
Function Link1(W2,Link_value,Link_Other_param)

	Disable_boolean= W2.Link("name:="&Link_value,"xpath:="&Link_Other_param).GetROProperty("disabled")

	If W2.Link("name:="&Link_value,"xpath:="&Link_Other_param).Exist and Disabled_boolean <> TRUE Then
		W2.Link("name:="&Link_value,"xpath:="&Link_Other_param).Click
		ScreenShot_Capture "Pass", Link_value, Link_value&" is available"
	else
		ScreenShot_Capture "Fail", Link_value , Link_value&" is not available"
 	End If
End Function

Function Web_Element (w2, Web_Element_Name)

	inner_text= W2.webelement("innertext:=" &Web_Element_Name).GetRoProperty("innertext")
'	Disable_boolean=Browser("State Bank of India").Page("State Bank of India").WebElement("00000031108602197").GetRoProperty("disabled")

	If W2.webelement("innertext:=" &Web_Element_Name).exist and (inner_text = Web_Element_Name)  Then
'	If Browser("State Bank of India").Page("State Bank of India").WebElement("00000031108602197").exist and (Disable_boolean <> True)  Then
		W2.webelement("innertext:=" &Web_Element_Name).Click 
		ScreenShot_Capture "Pass", Web_Element_Name, Web_Element_Name&" is available"
	else
		ScreenShot_Capture "Fail", Web_Element_Name , Web_Element_Name&" is not available"
 	End If
End Function


Function Radio_Button (w2, Radio_button_Name, index)

	Disable_boolean= W2.WebRadioGroup("name:="&Radio_button_Name).GetRoProperty("disabled")

	If W2.WebRadioGroup("name:="&Radio_button_Name).exist and (Disable_boolean <> True)  Then
'	If W2.webbutton(button_value).exist Then
		W2.WebRadioGroup("name:="&Radio_button_Name).Select "#"&index
		ScreenShot_Capture "Pass", Radio_button_Name, Radio_button_Name&" is available"
	else
		ScreenShot_Capture "Fail", Radio_button_Name , Radio_button_Name&" is not available"
 	End If
End Function


Function Button1 (w2, button_value)

	Disable_boolean= W2.webbutton(button_value).GetRoProperty("disabled")

	If W2.webbutton(button_value).exist and (Disable_boolean <> True)  Then
'	If W2.webbutton(button_value).exist Then
		W2.webbutton(button_value).Click 
		ScreenShot_Capture "Pass", button_value, button_value&" is available"
	else
		ScreenShot_Capture "Fail", button_value , button_value&" is not available"
 	End If
End Function

Function Web_List(W2, List_value, Select_Value)

	Value_Selected= Select_Value
	
	If W2.WebList("name:="&List_value).exist and (W2.WebList("name:="&List_value).getroproperty("Select Type")="ComboBox Select")  Then
'		W2.WebList(List_value).setroproperty "html tag",value_selected
'		Browser("State Bank of India").Page("State Bank of India").weblist("HP_Wlist").setroproperty "html tag","Saral"
		
'		Browser("State Bank of India").Page("State Bank of India").weblist("HP_Wlist").select "Saral"
'		list = W2.weblist(List_value).getroproperty ("all items")
'		msgbox list
'		x= instr (1, list, value_selected , 1)
'		msgbox x
		W2.WebList("name:="&List_value).select Value_Selected
		
		ScreenShot_Capture "Pass", List_value, Link_value&"is available"
	else
		ScreenShot_Capture "Fail", Link_value , Link_value&"is not available"
	End If
End Function


Function ScreenShot_Capture (Res_Status, Summary, Test_details)
	
	Filename= Summary&"_"&Right("0" & Day(Date), 2) &"_"& Right("0" & Month(Date), 2) & "_" & Right(Year(Date), 2) &"_"&Right("0" & hour(time), 2) & "_" & Right("0" & minute(time), 2) & "_" & Right(second(time), 2)
	Desktop.CaptureBitmap ("X:\ATAF\Ankit\Results\"&"_"&Filename&".png")
	If Res_Status="Pass" Then
		Reporter.ReportEvent micPass, Summary,Test_details, "X:\ATAF\Ankit\Results\"&"_"&Filename&".png"
	ElseIf Res_Status="Fail" Then
		Reporter.ReportEvent micFail, Summary,Test_details, "X:\ATAF\Ankit\Results\"&"_"&Filename&".png"
	End If
End Function


Function Excel_Sheet
	
	Dim Test_data_File
	Dim I
	
	I=2
	
	Test_data_File= "X:\ATAF\Ankit\Test Data.xlsx"
	Set Exl_object =  CreateObject ("Excel.Application")
	Set Workbook_Open = Exl_object.Workbooks.open (Test_data_File)
	Set Data_Worksheet = Exl_object.sheets ("Data")
	Set Object_Worksheet = Exl_object.sheets ("Object")
	
	Username= Data_Worksheet.cells(2,1)
	Password = Data_Worksheet.cells(2,2)

	SystemUtil.CloseProcessByName("CHROME.EXE")
	SystemUtil.CloseProcessByName("iexplore.exe")
	SystemUtil.CloseProcessByName("Firefox.EXE")
	
	''I want to keep Browser into Env variable 
	If  UCASE(Object_Worksheet.Cells(I,2)) = "CHROME" Then
			SystemUtil.Run "Chrome.exe", Object_Worksheet.Cells(2,10),,,3 'Now its time to learn about how to get the data and what if there is a change in exxcel sheet by the team
		ElseIf  UCASE(Object_Worksheet.Cells(I,1)) = "IE"  Then
			SystemUtil.Run "iexplore.exe", "https://www.onlinesbi.com/",,,3
		Else 
			
			SystemUtil.Run "Firefox.exe", "https://www.onlinesbi.com/",,,3
		End If
	
	Msgbox Object_Worksheet.Cells(I,5)
	call Link1(Object_Worksheet.Cells(I,5))
	call Link2(Object_Worksheet.Cells(I,5))
	
	'While Object_Worksheet.Cells(I,1) = "Y"
	'		If Browser(Object_Worksheet.Cells(I, 3)).Page(Object_Worksheet.Cells(I, 4)).Link(Object_Worksheet.Cells(I, 5)).exist then
	'			Browser(Object_Worksheet.Cells(I, 3)).Page(Object_Worksheet.Cells(I, 4)).Link(Object_Worksheet.Cells(I, 5)).Click
	'		End If

		Call Text1("userName","ankit123suhane")
		Call Text1("password","Redhat121@")
	
'	If Browser("State Bank of India").Page("State Bank of India").Link("HP_LOGIN_Pers").exist Then
'		Browser("State Bank of India").Page("State Bank of India").Link("HP_LOGIN_Pers").Click
'		
'	End If
	
'	If  Browser("State Bank of India").Page("State Bank of India -Retail").Link("CONTINUE TO LOGIN").exist Then
'		Browser("State Bank of India").Page("State Bank of India -Retail").Link("CONTINUE TO LOGIN").Click
'	End If
'	
'	Browser("State Bank of India").Page("State Bank of India -Retail").Sync
	
'	If  Browser("State Bank of India").Page("State Bank of India -Retail").WebEdit ("userName").exist Then
'		Browser("State Bank of India").Page("State Bank of India -Retail").WebEdit ("userName").Set Username
'		Browser("State Bank of India").Page("State Bank of India -Retail").WebEdit ("password").Set Password
'		Browser("State Bank of India").Page("State Bank of India -Retail").WebButton("Login_Button").Click	
		If Browser("State Bank of India").Page("State Bank of India -Retail").WebElement("Invalid cred").Exist Then
			Msgbox "failed"
		Else
			Call FNF_Check_accounts

		End If
	
	SystemUtil.CloseProcessByName("CHROME.EXE")
	
	Set Exl_object =  Nothing
	Set Workbook_Open = Nothing
	Set Data_Worksheet = Nothing

		I= I+1
'	Wend
			
	
End Function

## Data excel
Page Name	Object Name	Other Parameter	Value	Combined
Page1	"LOGIN"	"//a[@href='https://retail.onlinesbi.com/retail/login.htm']"		Page1,"LOGIN","//a[@href='https://retail.onlinesbi.com/retail/login.htm']"

## Object excel

Execution	Mode	Browser	Page	Link	WebButton	WebText	WebEdit	WebElement	URL
Y	Chrome	State Bank of India	State Bank of India	HP_LOGIN_Pers					https://www.onlinesbi.com/