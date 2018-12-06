srinidhi

Dim UserID1
Dim FilePath
Dim Report_Path
Dim User_ID
Dim SS_Number
Dim Folder_Path
Dim szTempFile
Dim Str1
Dim Str2
Dim ScenarioName

SS_Number=0

Str1=Environment("TestDir")
Str2=Left(Str1,InstrRev(Left(Str1,InstrRev(Left(Str1,InstrRev(Str1,"\")-1),"\")-1),"\")-1)
ScenarioName=Environment("TestName")
Dt1=now
Dt2=Replace(Dt1,"/","")
Dt3=Replace(Dt2,":","")
Dt4=Replace(Dt3," ","_")


'**********************************************************************************************
'Function Name: Delay
'Parameters:    Wait Time
'Description:   To set the time between 2 transactions or steps
'Created By:    Srinidhi
'***********************************************************************************************
Function Delay1(time1)
	Wait(time1)
End Function
'**********************************************************************************************

'**********************************************************************************************
'Function Name: Function to capture Screenshot
'**********************************************************************************************

Function SShot(DummyValue)
	Set FSO=CreateObject("Scripting.Filesystemobject")

SS_Path=Folder_Path&"\Screenshot"
If not FSO.FolderExists(SS_Path) Then
    FSO.CreateFolder(SS_Path)
End If

Wait(1)
	SS_Number = SS_Number+1
	szTempFile=SS_Path&"\"&SS_Number&".png"
	Desktop.CaptureBitmap szTempFile, True
End function

'**********************************************************************************************


'**********************************************************************************************
'Function Name: Global Function for Writing the data to report
'Parameters:    Message, Result(Pass/Fail)
'Description:   This function writes test results to the logs/Test Report
'Created By:    Srinidhi
'**********************************************************************************************


Function WriteResult(Msg,Status)
Set FSO=CreateObject("Scripting.Filesystemobject")

Folder_Path=Str2&"\Result\"&ScenarioName&"_"&Dt4
If not FSO.FolderExists(Folder_Path) Then
    FSO.CreateFolder(Folder_Path)
End If


Set f=FSO.OpenTextFile(Folder_Path&"\"&Dt4&".csv",8,True)

if Status="Fail" then

   	Reporter.ReportEvent micFail,"WriteResult",Msg
	Call SShot(1)
       
	f.writeline Msg&","&Status&","&TimeValue(Now) &","&szTempFile 
	Exittest
else
	f.writeline Msg&","&Status&","&TimeValue(Now) 

End if
f.close
End function


'＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃?
'Web application Functions
'＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃?

'**********************************************************************************************
'Function Name: WE_Validation
'Parameters:    Web element name, web element text
'Created By:    Srinidhi
'**********************************************************************************************
Function WE_Validation(W1,WE_Obj_Name,WE_Text)
	Exp1="True"
	Var1=cstr(W1.WebElement("innertext:="&WE_Obj_Name).exist(30))
            If Var1=Exp1 Then
		  If W1.WebElement("innertext:="&WE_Obj_Name).GetROProperty("innertext")=WE_Text Then
			WriteResult "Working on Test Environment "&WE_Text,"Pass"
	          else
			WriteResult "Working on other than Test Environment "&WE_Text,"Fail"
                        
                  End if
	    else
		  WriteResult WE_Obj_Name &" Web element not found","Fail"
	    End If
End Function
'**********************************************************************************************

'**********************************************************************************************
'Function Name: Close_Browers
'Description:    Close all broswers
'Created By:    Srinidhi
'**********************************************************************************************
Function CloseBrowsers()
	Set a=GetObject("winmgmts:")
    Set b=a.execquery("select * from win32_process where name='iexplore.EXE'")
    For each c in b
       c.terminate
    next
End Function


'**********************************************************************************************
'Function Name: Button Click
'Parameters:    Path name, Button Object Name
'Description:   To click on any web button
'Validation:    Button Existance, Button Enable status
'Created By:    Srinidhi
'**********************************************************************************************
Public Function Button1(ByVal W1,ByVal Button_Name)
	On Error Resume Next
        Exp1="True"
	Var1=cstr(W1.Webbutton("name:="&Button_Name).exist(30))
            If Var1=Exp1 Then
		  If W1.Webbutton("name:="&Button_Name).GetROProperty("disabled") Then
			WriteResult Button_Name &" Button not enabled","Fail"
	          else
			 
                        W1.Webbutton("name:="&Button_Name).Click
		 	If Err then
				WriteResult Button_Name &" Button not clicked","Fail"	
			else
				WriteResult Button_Name &" Clicked","Pass"
			End if
                  End if
	    else
		  WriteResult Button_Name &" Button not found","Fail"
	    End If
End Function
'**********************************************************************************************

'**********************************************************************************************
'Function Name: Web Radio group
'Parameters:    Path name, Radio group Object Name, Value
'Description:   To set any Radiogroup
'Validation:    Radio group existance, Radio group enable status
'Created By:    Srinidhi
'**********************************************************************************************
Public Function Radio_Group1(W2,RG_Name,RG_Val)
	On Error Resume Next
        Exp1="True"
		Var1=cstr(W2.WebRadioGroup("name:="&RG_Name).exist(30) )
        If Var1=Exp1 Then
        	 	If W2.WebRadioGroup("name:="&RG_Name).GetROProperty("disabled") Then
			WriteResult RG_Name &" Radio group is disabled","Fail"
	       	else						
                       	W2.WebRadioGroup("name:="&RG_Name).Select RG_Val
			If Err then
				WriteResult RG_Name &" not set","Fail"	
			else
			 	WriteResult RG_Name &" selected","Pass"
			End if
                End if
	else
	 	WriteResult RG_Name &" Radio group doesn't exist","Fail"
	End If
End Function

'**********************************************************************************************

'**********************************************************************************************
'Function Name: Text Box
'Parameters:    Page name,Text Box object name,Value to be passed to the Text box
'Description:   To provide input or enter value to the textbox.
'Validation:    Textbox existance, Textbox enable status
'Created By:    Srinidhi
'**********************************************************************************************
Public Function Text1(ByVal W6,Byval Textname1,Byval Textvalue)
	On Error Resume Next
        Exp1="True"
	Var1=cstr(W6.WebEdit("name:="&Textname1).exist(30))
	If Var1=Exp1 Then
		If W6.WebEdit("name:="&Textname1).GetROProperty("disabled") Then
			WriteResult Textname1 &" is disabled","Fail"
		else
			 
			W6.WebEdit("name:="&Textname1).set Textvalue
			If Err then
				WriteResult Textvalue&" - not entered","Fail"	
			else
				WriteResult Textname1&" - "&Textvalue,"Pass"
			End if
        	End if
        else
		WriteResult Textname1 &" not exists","Fail"
        End If
End Function
'**********************************************************************************************
'**********************************************************************************************
'Function Name: List value selection
'Parameters:    Path name, List Object Name, List value to be selected(ex: 1,2,3,4...)
'Description:   To select the list contents
'Validation:    List existance, List enable status
'Created By:    Srinidhi
'**********************************************************************************************
Public Function List1(W3,Listname,ListValue)
	On Error Resume Next
	Exp1="True"
	Var1=cstr(W3.WebList("name:="&Listname).exist(30))
	If Var1=Exp1 Then
		If W3.WebList("name:="&Listname).GetROProperty("disabled") Then
			WriteResult Listname &" is disabled","Fail"
		else
			 
                       W3.WebList("name:="&Listname).select ListValue
			If Err then
				WriteResult Listname  &" not selected","Fail"	
			else
				WriteResult Listname  &" Selected from the list" ,"Pass"
			End if
                End if
	
        else
		WriteResult ListValue &"  option doesn't exist in the list","Fail"
		End If
End Function
'**********************************************************************************************
'**********************************************************************************************
'Function Name: Checkbox set ON/OFF
'Parameters:    Path name, Checkbox object name
'Description:   To set ON/OFF the particular checkbox.
'Validation:    Checkbox existance, Checkbox enable status
'Created By:    Srinidhi
'**********************************************************************************************
Public Function CheckBox1(W8,CheckBox_Name,CheckBox_Value)
	On Error Resume Next
	Exp1="True"
	Var1=cstr(W8.WebCheckBox("name:="&CheckBox_Name).exist(30) )
	If Var1=Exp1 Then
		If W8.WebCheckBox("name:="&CheckBox_Name).GetROProperty("disabled") Then
			WriteResult CheckBox_Name &" is disabled","Fail"
		else
		 
			W8.WebCheckBox("name:="&CheckBox_Name).Set CheckBox_Value
			If Err then
				WriteResult CheckBox_Name &" checkbox not selected","Fail"	
			else
				WriteResult CheckBox_Name &" selected","Pass"
	End If
	End If
                else
		WriteResult CheckBox_Name &" checkbox not exists","Fail"
       End If
End Function



'＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃?
'Java application Functions
'＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃?

'**********************************************************************************************
'Function Name: Java Button Click
'Parameters:    Path name, Button Object Name
'Description:   To click on any Java button
'Validation:    Button Existance, Button Enable status
'Created By:    Srinidhi
'**********************************************************************************************
Public Function JavaButton1(ByVal W100,ByVal Button_Name)
	On Error Resume Next
        Exp1="True"
		Var1=cstr(W100.JavaButton("attached text:="&Button_Name).exist(30))
		  If Var1=Exp1 Then
		  If W100.JavaButton("attached text:="&Button_Name).GetROProperty("disabled") Then
			WriteResult Button_Name &" Button not enabled","Fail"
	          else
			 
                        W100.JavaButton("attached text:="&Button_Name).Click
		 	If Err then
				WriteResult Button_Name &" Button not clicked","Fail"	
			else
				WriteResult Button_Name &" Clicked","Pass"
			End if
                  End if
	    else
		  WriteResult Button_Name &" Button not found","Fail"
	    End If
End Function
'**********************************************************************************************

'**********************************************************************************************
'Function Name: Java Text Box
'Parameters:    Page name,Text Box object name,Value to be passed to the Text box
'Description:   To provide input or enter value to the textbox.
'Validation:    Textbox existance, Textbox enable status
'Created By:    Srinidhi
'**********************************************************************************************
Public Function JavaText1(ByVal W60,Byval Textname1,Byval Textvalue)
	On Error Resume Next
        Exp1="True"
   	Var1=cstr(W60.JavaEdit("attached text:="&Textname1).exist(30))
	If Var1=Exp1 Then
		If W60.JavaEdit("attached text:="&Textname1).GetROProperty("disabled") Then
			WriteResult Textname1 &" is disabled","Fail"
		else
			 
			W60.JavaEdit("attached text:="&Textname1).set Textvalue
			If Err then
				WriteResult Textvalue&" - not entered","Fail"	
			else
				WriteResult Textname1&" - "&Textvalue,"Pass"
			End if
        	End if
        else
		WriteResult Textname1 &" not exists","Fail"
        End If
End Function
'**********************************************************************************************

'**********************************************************************************************
'Function Name: Java List Box
'Parameters:    Page name,List Box object name,Value to be selected from the List box
'Validation:    Listbox existance, Listbox enable status
'Created By:    Srinidhi
'**********************************************************************************************
Public Function JavaList1(ByVal W63,Byval Listname1,Byval Listvalue)
	On Error Resume Next
        Exp1="True"
   	Var1=cstr(W63.JavaList("attached text:="&Listname1).exist(30))
	If Var1=Exp1 Then
		If W63.JavaList("attached text:="&Listname1).GetROProperty("disabled") Then
			WriteResult Listname1 &" is disabled","Fail"
		else
			 
			W63.JavaList("attached text:="&Listname1).select Listvalue
			If Err then
				WriteResult Listvalue&" - not Selected","Fail"	
			else
				WriteResult Listname1&" - "&Listvalue,"Pass"
			End if
        	End if
        else
		WriteResult Listname1 &" not exists","Fail"
        End If
End Function
'**********************************************************************************************

'＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃?
'Oracle Forms Functions
'＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃＃?

'**********************************************************************************************
'Function Name: Oracle Find
'Validation:    Textbox existance, Textbox enable status
'Created By:    Srinidhi
'**********************************************************************************************

Public Function Oracle_Find(Windowname1,SrchValue)
	Var1=cstr(OracleListOfValues("title:="&Windowname1).exist(30))
	If Var1 Then
		If OracleListOfValues("title:="&Windowname1).GetROProperty("enabled") Then
			OracleListOfValues("title:="&Windowname1).Find SrchValue
			If Err then
				WriteResult SrchValue  &" not found in window "&Windowname1,"Fail"	
			else
				WriteResult SrchValue  &" found and entered in window "&Windowname1 ,"Pass"
			End if
        else
		
			WriteResult SrchValue &" is disabled","Fail"
		End if
	else
		WriteResult SrchValue &"  doesn't exist","Fail"
	End If
End Function

'**********************************************************************************************
'Function Name: Oracle List box
'Description: Selecting a list but not passing the page name
'Validation:    Listbox existance, Listbox enable status
'Created By:    Srinidhi
'**********************************************************************************************
Public Function Oracle_List_NoPagename(Windowname2,ListValue)
	Var1=cstr(OracleListOfValues("title:="&Windowname2).exist(30))
	If Var1 Then
		If OracleListOfValues("title:="&Windowname2).GetROProperty("enabled") Then
			OracleListOfValues("title:="&Windowname2).select ListValue
			If Err then
				WriteResult ListValue  &" not selected in window "&Windowname2,"Fail"	
			else
				WriteResult ListValue  &" Selected from the list "&Windowname2 ,"Pass"
			End if
        else
		
			WriteResult ListValue &" is disabled","Fail"
		End if
	else
		WriteResult ListValue &"  option doesn't exist in the list","Fail"
	End If
End Function
'**********************************************************************************************



'**********************************************************************************************
'Function Name: Oracle menu selection
'Validation:    menu existance, menu enable status
'Created By:    Srinidhi
'**********************************************************************************************
Public Function Oracle_Menu(Windowname,MenuValue)

	Var1=cstr(OracleFormWindow("title:="&Windowname).exist(30))
	If Var1 Then
		If OracleFormWindow("title:="&Windowname).GetROProperty("enabled") Then
		OracleFormWindow("title:="&Windowname).SelectMenu MenuValue
			If Err then
				WriteResult MenuValue  &" not selected in the window "&Windowname,"Fail"	
			else
				WriteResult MenuValue  &" Selected from the menu "&Windowname ,"Pass"
			End if
        else
			WriteResult MenuValue &" is disabled","Fail"
		End if
	else
		WriteResult MenuValue &"  option doesn't exist in the menu","Fail"
	End If
	
End Function
'**********************************************************************************************


'**********************************************************************************************
'Function Name: Oracle List box
'Validation:    Listbox existance, Listbox enable status
'Created By:    Srinidhi
'**********************************************************************************************
Public Function Oracle_List1(W64,OListname,OListValue)
	Var1=cstr(W64.OracleList("title:="&OListname).exist(30))
	If Var1 Then
		If W64.OracleList("title:="&OListname).GetROProperty("enabled") Then
			W64.OracleList("title:="&OListname).select OListValue
			If Err then
				WriteResult OListValue  &" not selected from list "&OListname,"Fail"	
			else
				WriteResult OListValue  &" selected from the list "&OListname ,"Pass"
			End if
        else
		
			WriteResult OListValue &" is disabled","Fail"
		End if
	else
		WriteResult OListValue &"  option doesn't exist in the list","Fail"
	End If
End Function
'**********************************************************************************************

'**********************************************************************************************
'Function Name: Oracle Button
'Validation:    OButton existance, OButton enable status
'Created By:    Srinidhi
'**********************************************************************************************
Public Function Oracle_Button1(W65,OButtonname)
	Var1=cstr(W65.OracleButton("title:="&OButtonname).exist(30))
	If Var1 Then
		If W65.OracleButton("title:="&OButtonname).GetROProperty("enabled") Then
			W65.OracleButton("title:="&OButtonname).Click
			If Err then
				WriteResult OButtonname  &" not Clicked","Fail"	
			else
				WriteResult OButtonname  &" Clicked" ,"Pass"
			End if
        else
		
			WriteResult OButtonname &" is disabled","Fail"
		End if
	else
		WriteResult OButtonname &"  doesn't exist","Fail"
	End If
End Function
'**********************************************************************************************
'**********************************************************************************************
'Function Name: Oracle Text box
'Validation:    Listbox existance, Listbox enable status
'Created By:    Srinidhi
'**********************************************************************************************
Public Function Oracle_Text1(W66,OTextname,OTextValue)
	Var1=cstr(W66.OracleText("title:="&OTextname).exist(30))
	If Var1 Then
		If W66.OracleText("title:="&OTextname).GetROProperty("enabled") Then
			W66.OracleText("title:="&OTextname).Set OTextValue
			If Err then
				WriteResult OTextValue  &" not entered in text field "&OTextname,"Fail"	
			else
				WriteResult OTextValue  &" entered in the text field "&OTextname ,"Pass"
			End if
        else
		
			WriteResult OTextValue &" is disabled","Fail"
		End if
	else
		WriteResult OTextValue &"  option doesn't exist","Fail"
	End If
End Function
'**********************************************************************************************


























































'**********************************************************************************************
'Function Name: Win Button Click
'Parameters:    Path name, Button Object Name
'Description:   To click on any windows button
'Validation:    Button Existance, Button Enable status
'Created By:    Srinidhi
'**********************************************************************************************
Public Function WinButton1(ByVal W1,ByVal Button_Name)
	On Error Resume Next
        Exp1="True"
	Var1=cstr(W1.Winbutton(Button_Name).exist)
            If Var1=Exp1 Then
		  If W1.Winbutton(Button_Name).GetROProperty("disabled") Then
			WriteResult Button_Name &" Button not enabled","Fail"
	          else
			 
                        W1.Winbutton(Button_Name).Click
		 	If Err then
				WriteResult Button_Name &" Button not clicked","Fail"	
			else
				WriteResult Button_Name &" Clicked","Pass"
			End if
                  End if
	    else
		  WriteResult Button_Name &" Button not found","Fail"
	    End If
End Function
'**********************************************************************************************
'Function Name: Object Click
'Parameters:    Path name, Object Name
'Description:   To click on any swfobject
'Validation:    Object existance, object enable status
'Created By:    Srinidhi
'**********************************************************************************************
Public Function Object1(ByVal W100,ByVal Object_Name)
	On Error Resume Next
        Exp1="True"
	Var1=cstr(W100.swfobject(Object_Name).exist )
        If Var1=Exp1 Then
	 	If W100.swfobject(Object_Name).GetROProperty("disabled") Then
			WriteResult Object_Name &" object not enabled","Fail"
	       	else
               	W100.swfobject(Object_Name).Click
			If Err then
				WriteResult Object_Name &" object not clicked","Fail"	
			else
			 	WriteResult Object_Name &" Clicked","Pass"
			End if
                End if
	else
	 	WriteResult Object_Name &" Object not Clicked","Fail"
	End If
End Function
				

'**********************************************************************************************
'Function Name: Toolbar menu selection
'Parameters:    Path name, short cut key(Ex: micAltDwn + "u" + "u" + micAltUp)
'Description:   To select the the tool bar menu items
'Created By:    Srinidhi
'**********************************************************************************************
Public Function Toolbar_Menu1(ByVal W4,Byval Menu1)
             W4.Type Menu1
End Function
'**********************************************************************************************
'Function Name: Combo box selection
'Parameters:    Path name, Combo box Object Name, Combo content to be selected
'Description:   To select the combo box content
'Validation:    Combobox existance, Combobox enable status
'Created By:    Srinidhi
'**********************************************************************************************
Public Function Combo_Box1(ByVal W5,Byval Combo,Byval Combovalue)
	On Error Resume Next
        Exp1="True"
	Var1=cstr(W5.SwfComboBox(Combo).exist)
	If Var1=Exp1 Then
		If W5.SwfComboBox(Combo).GetROProperty("disabled") Then
			WriteResult Combo &" is disabled","Fail"
		else
			 
                        W5.SwfComboBox(Combo).select ComboValue
			If Err then
				WriteResult Combo&" - Not selected","Fail"	
			else
				WriteResult Combo&" - "&Combovalue,"Pass"
		End if
        End if
	else
		WriteResult Combovalue &" does not exist","Fail"
	End If
End Function             
'**********************************************************************************************
'Function Name: Text Box
'Parameters:    Path name, Text Box object name,Value to be passed to the Text box
'Description:   To provide input or enter value to the textbox.
'Validation:    Textbox existance, Textbox enable status
'Created By:    Srinidhi
'**********************************************************************************************
Public Function Text_Box1(ByVal W6,Byval Text,Byval Textvalue)
	On Error Resume Next
        Exp1="True"
	Var1=cstr(W6.SwfEdit(Text).exist)
	If Var1=Exp1 Then
		If W6.SwfEdit(Text).GetROProperty("disabled") Then
			WriteResult Text &" is disabled","Fail"
		else
			 
			W6.SwfEdit(Text).set Textvalue
			If Err then
				WriteResult Textvalue&" - not entered","Fail"	
			else
				WriteResult Text&" - "&Textvalue,"Pass"
			End if
        	End if
        else
		WriteResult Text &" not exists","Fail"
        End If
End Function
'**********************************************************************************************
'**********************************************************************************************
'Function Name: Win edit
'Parameters:    Path name, Text Box object name,Value to be passed to the Text box
'Description:   To provide input or enter value to the textbox.
'Validation:    Textbox existance, Textbox enable status
'Created By:    Srinidhi
'**********************************************************************************************
Public Function WinEdit1(ByVal W6,Byval Text1,Byval Textvalue1)
	On Error Resume Next
        Exp1="True"
	Var1=cstr(W6.WinEdit(Text1).exist)
	If Var1=Exp1 Then
		If W6.WinEdit(Text1).GetROProperty("disabled") Then
			WriteResult Text1 &" is disabled","Fail"
		else
			 
			W6.WinEdit(Text1).set Textvalue1
			If Err then
				WriteResult Textvalue1&" - not entered","Fail"	
			else
				WriteResult Text1&" - "&Textvalue1,"Pass"
			End if
        	End if
        else
		WriteResult Textvalue1 &" value not entered","Fail"
        End If
End Function
'**********************************************************************************************
'Function Name: Tab Selection
'Parameters:    Path name, Tab object name, Tab numbe to be selected
'Description:   Tab to be selected
'Validation:    Tab existance, Tab enable status
'Created By:    Srinidhi
'**********************************************************************************************
Public Function Tab1(ByVal W7,Byval Tab,Byval Tabvalue)
	On Error Resume Next
        Exp1="True"
	Var1=cstr(W7.SwfTab(Tab).exist)
	If Var1=Exp1 Then
		If W7.SwfTab(Tab).GetROProperty("disabled") Then
			WriteResult Tab &" is disabled","Fail"
		else
			 
			W7.SwfTab(Tab).select(Tabvalue)
			If Err then
				WriteResult Tab&" - not selected","Fail"	
			else
				WriteResult Tab&" - "&Tabvalue&" - "&"Selected","Pass"
			End if
        	End if
        else
		WriteResult Tabvalue &" tab not exists","Fail"
        End If
End Function

'Function Name: Checkbox set OFF
'Parameters:    Path name, Checkbox object name
'Description:   To uncheck the particular checkbox.
'Validation:    Checkbox existance, Checkbox enable status
'Created By:    Srinidhi
'**********************************************************************************************
Public Function Check_Box1_Off(ByVal W8,ByVal CheckBox_Name)
	On Error Resume Next
	Exp1="True"
	Var1=cstr(W8.SwfCheckBox(CheckBox_Name).exist )
	If Var1=Exp1 Then
		If W8.SwfCheckBox(CheckBox_Name).GetROProperty("disabled") Then
			WriteResult CheckBox_Name &" is disabled","Fail"
		else
			 
			W8.SwfCheckBox(CheckBox_Name).Set "OFF"
			If Err then
				WriteResult CheckBox_Name &" checkbox not unchecked","Fail"	
			else
				WriteResult CheckBox_Name &" unchecked","Pass"
		 End If
		End If
                else
		WriteResult CheckBox_Name &" checkbox not exists","Fail"
       End If
End Function
'**********************************************************************************************
'Function Name: Editor Box
'Parameters:    Path name, Editor Box object name, Value to be passed to the Editor box
'Description:   To provide input or enter value to the Editorbox.
'Validation:    Editorbox existance, Editorbox enable status
'Created By:    Srinidhi
'**********************************************************************************************
Public Function Editor_Box1(ByVal W9,Byval Editor,Byval Editorvalue)
	On Error Resume Next
	Exp1="True"
	Var1=cstr(W9.SwfEditor(Editor).exist )
	If Var1=Exp1 Then
		If W9.SwfEditor(Editor).GetROProperty("disabled") Then
			WriteResult Editor &" is disabled","Fail"
		else
			 
			W9.SwfEditor(Editor).Type Editorvalue
			If Err then
				WriteResult Editorvalue &" entered in Editor box","Fail"	
			else
				WriteResult Editor&" - "&Editorvalue,"Pass"
				 End If
				  End If
                else
		WriteResult Editor &" doesn't exist","Fail"
       End If
End Function
'***********************************************************************************************
'Function Name: Label Validation
'Parameters:    Path name, Label object name, Label description to be validated
'Description:   Validation for Labels/Non edit fields ex:Window Name.
'Validation:    Label existance
'Created By:    Srinidhi
'***********************************************************************************************
Public Function Status1_Exist_Label(ByVal W10,Byval Label,Byval Labelvalue)
			Expected=Labelvalue
           		 Actual=W10.Swflabel(Label).getroproperty("text")
             		If  Expected=Actual Then
				WriteResult Label&" - "&Labelvalue,"Pass"
                	else
				WriteResult Labelvalue &" not displayed in the status","Fail"
			End If
End Function


'**********************************************************************************************
'Function Name: Entering *************** in excel after completion of scenario
'Parameters:    Scenario Name, Scenario Description
'Description:   This functions enters **** in test report once the scenario is completed. 
'Created By:    Srinidhi
'**********************************************************************************************
Public Function Scenario_Start(ByVal Scenario_Name,ByVal Scenario_Description)
			WriteResult "******"&Scenario_Name&"********","******"&Scenario_Description&"********"
End Function

'**********************************************************************************************
'Function Name: Fetching & Putting data to the notepad
'Description:   This will fetch data from UI & write it in Notepad stored in MISC folder. 
               'Again it fetches data from notepad & put it to whereever required.
'Created By:    Srinidhi
'**********************************************************************************************
Function WriteData(info)
Set fso=CreateObject("scripting.filesystemobject")
set f=fso.opentextfile(FilePath,2,TRUE)
f.write Info
f.close
End function


Function ReadData()
Set fso=CreateObject("scripting.filesystemobject")
set f=fso.opentextfile(FilePath,1,TRUE)
ReadData=f.readAll
f.close
End function
'**********************************************************************************************
'Function Name: Calendar set date
'Parameters:    Path name, Calendar object name, Calendar Date to be set
'Description:   To set a date from calendar
'Created By:    Srinidhi
'**********************************************************************************************
Public Function Calendar_SetDate(ByVal W99,Byval Calendar1,Byval CalendarDate)
On Error Resume Next
	Exp1="True"
	Var1=cstr(W99.SwfCalendar(Calendar1).exist )
	If Var1=Exp1 Then
		If W99.SwfCalendar(Calendar1).GetROProperty("disabled") Then
			WriteResult Calendar1 &" is disabled","Fail"
		else
			 
			W99.SwfCalendar(Calendar1).SetDate(CalendarDate)
			If Err then
				WriteResult Calendar1&"- not set","Fail"	
			else
				WriteResult Calendar1&"-"&CalendarDate,"Pass"
			End If
		End If
                else
		WriteResult Calendar1&"- not exist","Fail"
       End If
End Function
'***********************************************************************************************



----------------------------Driver SCript------------------------


'***************************************************************************
'Fetching Working directory
'***************************************************************************
Set w=CreateObject("wscript.shell")
Script_Working_Directory=w.CurrentDirectory

'***************************************************************************
'Fetching HTML data
'***************************************************************************
set xlapp1=createobject("Excel.application")
set wbook1=xlapp1.workbooks.open(Script_Working_Directory&"\Automation_Framework\sample.csv")
set wsheet1=xlapp1.worksheets(1)

Project_Name=wsheet1.cells(1,1)
Brand=wsheet1.cells(1,2)
Module=wsheet1.cells(1,3)
Environment=wsheet1.cells(1,4)

wbook1.close
xlapp1.quit
set wbook1=nothing
set wsheet1=nothing
set xlapp1=nothing


'***************************************************************************
'Fetching the data of Brand name to open corresponding execution file
'***************************************************************************

Select Case Brand
		Case "YBS"
		Sheetnumber="1"
		Case "CBS"
		Sheetnumber="2"
		Case "BBS"
		Sheetnumber="3"
		Case "ACCORD"
		Sheetnumber="4"
End Select

'***************************************************************************
'Launching QTP Application
'***************************************************************************
set app=createobject("quicktest.application")
app.launch
app.visible=True

'***************************************************************************

'***************************************************************************
'Opening Execution File
'*************************************************************************** 
set xlapp2=createobject("Excel.application")
set wbook2=xlapp2.workbooks.open(Script_Working_Directory&"\Automation_Framework\Execution_Files\"&Module&".xlsx")
set wsheet2=xlapp2.worksheets(Cint(Sheetnumber))

'***************************************************************************
'Getting Row count from Execution File & Fetching data from Execution file
'***************************************************************************
r=wsheet2.usedrange.rows.count
for i=2 to r
	Scenario_Name=wsheet2.cells(i,2)
	Exestatus=wsheet2.cells(i,3)
	if Exestatus="Y" then
		app.open Script_Working_Directory&"\Automation_Framework\Script\"&Scenario_Name
		app.Test.save
		app.Test.run
		app.test.close
		wbook2.save
	end if
next
wbook2.close
xlapp2.quit
'app.quit
set app=nothing
set wbook2=nothing
set wsheet2=nothing
set xlapp2=nothing



msgbox "Execution Completed" 