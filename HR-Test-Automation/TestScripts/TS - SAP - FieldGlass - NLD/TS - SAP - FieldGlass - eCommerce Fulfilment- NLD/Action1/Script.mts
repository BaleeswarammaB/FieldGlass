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
 gDatasetFileName = "TS_Hire a Contingent Worker_EcommerceFulfilment_NLD.xls"  
  m_sDataTable_SheetName = "Main_Sheet"
  sExpectedKeywords = "TS_Hire a Contingent Worker_EcommerceFulfilment_NLD"
Call Main_Sub(m_sDataTable_SheetName,sExpectedKeywords)
   iRowNo = DataTable_GetRowNumberForRowValue("Main_Sheet","REGION",Environment.Value("Region")) 
If Environment.Value("Region")="GLOBAL" Then
             iRowEmptyCellNo = DataTable_GetRowNumberTillLastEmptyRowValue("Main_Sheet",1,iRowNo,"EXIT")
Else
             iRowEmptyCellNo = iRowNo
End If
For regionCount = iRowNo To iRowEmptyCellNo         
          DataTable.GetSheet("Main_Sheet").SetCurrentRow regionCount
         Call LoginFGApplication(regionCount)
         Call AdminButton()
         Call AddContingentWorker()
Next



