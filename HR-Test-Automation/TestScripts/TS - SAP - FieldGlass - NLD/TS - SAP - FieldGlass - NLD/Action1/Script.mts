 '**********************************************************************************************************

'# Created on                :   
'# Created on                :   
'# Description                :   
'# Scenarios                :                                                              
'# Name:              Date:                     Change:                            
'# ----------------   --------   -------------------------------------------- 
'**********************************************************************************************************
Option Explicit
Dim m_sDataTable_SheetName,sExpectedKeywords,iRowNo,iRowEmptyCellNo,regionCount,proxyName,region
Dim jobCode,JobReq,ReqId,proxyName1 ,templateValue,glempID
 gDatasetFileName = "TS_Hire a Contingent Worker_Transport_NLD.xls"  
  m_sDataTable_SheetName = "Main_Sheet"
  sExpectedKeywords = "TS_Hire a Contingent Worker_Transport_NLD"
Call Main_Sub(m_sDataTable_SheetName,sExpectedKeywords)
   iRowNo = DataTable_GetRowNumberForRowValue("Main_Sheet","REGION",Environment.Value("Region")) 
If Environment.Value("Region")="GLOBAL" Then
             iRowEmptyCellNo = DataTable_GetRowNumberTillLastEmptyRowValue("Main_Sheet",1,iRowNo,"EXIT")
Else
             iRowEmptyCellNo = iRowNo
End If
For regionCount = iRowNo To iRowEmptyCellNo         
            DataTable.GetSheet("Main_Sheet").SetCurrentRow regionCount
           region = DataTable_GetCellValue("REGION", "Main_Sheet")
          
               
         Call LoginFGApplication(regionCount)
         Call AdminButton()
         'Call AddNewUser()
         Call AddContingentWorker()
Next


'**********************************************************************************************************
'# Created on                :   
'# Created on                :   
'# Description                :   
'# Scenarios                :                                                              
'# Name:              Date:                     Change:                            
'# ----------------   --------   -------------------------------------------- 
'**********************************************************************************************************
'Option Explicit

'On Error resume next
'Dim m_sDataTable_SheetName,sExpectedKeywords,iRowNo,iRowEmptyCellNo,regionCount,proxyName,region, appName
'Dim  rowCount, errorLogMsg, i,j
'Dim personalNo, firstName, lastName, initials, mailId, phoneNo
'Dim  accountNo,glempId, gender,bankName, contingentWorkerUserName,primaryDept_Xpath,defaultSite_Xpath,primarySupervisor_Xpath
'
' gDatasetFileName = "TS_Hire a Contingent Worker_Transport_NLD.xls"  
'
' m_sDataTable_SheetName = "Main_Sheet"
'
' sExpectedKeywords = "TS_Hire a Contingent Worker_Transport_NLD"
'Call Main_Sub(m_sDataTable_SheetName,sExpectedKeywords)
'
'  iRowNo = DataTable_GetRowNumberForRowValue("Main_Sheet","REGION",Environment.Value("Region")) 
'If Environment.Value("Region")="GLOBAL" Then
'
'          iRowEmptyCellNo = DataTable_GetRowNumberTillLastEmptyRowValue("Main_Sheet",1,iRowNo,"EXIT")
'Else
'
'             iRowEmptyCellNo = iRowNo
'End If
'For regionCount = iRowNo To iRowEmptyCellNo         
'
'       DataTable.GetSheet("Main_Sheet").SetCurrentRow regionCount
'
'        region = DataTable_GetCellValue("REGION", "Main_Sheet")
'
'        appName = DataTable_GetCellValue("APP_NAME", "Main_Sheet")
'Call LoginFGApplication(regionCount)
'Call AdminButton()
'Call AddContingentWorker()
'Next   
'       
'
'
'Public Function LoginFGApplication(dataRowNo)
'Dim ObjBrowser,ObjWebButton,appUrl,strUserName,strPassword,strClient,appName,browserName,objWebEdit
'Call GetLoginDetails(dataRowNo,appName,appUrl,strUserName,strPassword,strClient,browserName)
''msgbox strUserName
''Call ClearChromeCache()
'wait 2
'Call LaunchWebApplicationChrome(appUrl)
'wait 3    
'Set ObjBrowser = Browser("FieldGlass").Page("SAP Fieldglass Sign In")
'
'    Browser("FieldGlass").Navigate appUrl
'If strUserName <> "" OR strPassword <> "" Then
'If ObjBrowser.Exist(2) Then
'Set objWebEdit = ObjBrowser.WebEdit("type:=text","name:=username")
'If objWebEdit.Exist(3) Then
'
'                   objWebEdit.Highlight
'
'                objWebEdit.set strUserName
'
'                reportLog micPass, "Set the field User Name", "User Name field  set with '"&strUserName&"' successfully."
'Else
'
'                reportLog micFail, "Set the field User Name", "User Name field not found in the screen."
'End If            
'Set objWebEdit = ObjBrowser.WebEdit("type:=password","name:=password")
'If objWebEdit.Exist(3) Then
'
'                objWebEdit.Highlight
'
'                objWebEdit.SetSecure strPassword
'
'                reportLog micPass, "Set the field Password", "Password field  set with '"&strPassword&"' successfully."
'Else
'
'                reportLog micFail, "Set the field Password", "Password field not found in the screen."
'End If
'Set ObjWebButton = ObjBrowser.WebButton("type:=submit","name:=Sign In")
'If ObjWebButton.Exist(3) Then
'
'                ObjWebButton.Highlight
'
'                ObjWebButton.Click
'
'                reportLog micPass, "Click the WebButton Submit" , "Submit Button clicked successfully."
'Else
'
'                reportLog micFail, "Click the WebButton Submit", "Submit Button not found in the screen."
'End If
'wait 10
'Else
'
'            reportLog micFail, "Set the WebEdit Field ", "No Browser is existed."
'End If
'Else
'
'        reportLog micWarning, "The Function Parameter not passed properly."  , "Check WebButton Function Parameter."
'End If 
'Set objWebEdit = Nothing
'Set ObjBrowser = Nothing
'Set ObjWebButton = Nothing
'End Function
'Public Function AdminButton()
'Call ClickWebElement("FieldGlass","Home - Fieldglass","Admin")
'wait 2
'Call ClickWebElement("FieldGlass","Admin Configuration -","User")
'wait 2
'Call ClickWebButton("FieldGlass","Users - Fieldglass","New")
'wait 2
'End Function
'
'Function GenerateContingentWorkerUsername()
'Randomize
'Dim suffix
'
'    suffix = Int((99999 - 10000 + 1) * Rnd + 10000) ' Generates a 5-digit number
'
'    GenerateContingentWorkerUsername = "AHDE_7002" & suffix
'End Function
'
'
' 
'
'
'
