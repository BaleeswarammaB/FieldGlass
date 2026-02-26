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
 gDatasetFileName = "TS - FGCW - Launch_ECOMMDEL- NLD.xls"  
  m_sDataTable_SheetName = "Main_Sheet"
  sExpectedKeywords = "TS - FGCW - Launch_ECOMMDEL- NLD"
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
          
           'proxyName = GetProxyName(region,DataTable_GetCellValue("PROXY_ROLE2", "Main_Sheet"))
		'Msgbox proxyName        
         Call LoginFGApplication(regionCount)
         
	  Call performProxy(proxyName) 'To proxy user   
	  proxyName1 = GetProxyName(region,DataTable_GetCellValue("PROXY_ROLE1", "Main_Sheet"))
	  templateValue = DataTable_GetCellValue("TEMPLATE_VALUE", "Main_Sheet")
	  
	   glempID= DataTable_GetCellValue("GLEMP_ID", "Main_Sheet")
	   Call LaunchPMForm(proxyName, glempID, templateValue)	  
Next

'Call ClickWebElement("SuccessFactors: Home","SuccessFactors: Home","Profile")
'Wait 1
'Call ClickWebElement("SuccessFactors: Home","SuccessFactors: Admin","Log Out")
'Wait 1


