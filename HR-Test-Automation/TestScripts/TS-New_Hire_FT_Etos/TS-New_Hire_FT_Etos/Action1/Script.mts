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
Dim jobCode,JobReq,ReqId
 gDatasetFileName = "TS - HRBP - Launch_PM- CZ.xls"  
  m_sDataTable_SheetName = "Main_Sheet"
  sExpectedKeywords = "TS - HRBP - Launch_PM- CZ"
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
            Environment("Store")= DataTable_GetCellValue("STORE", "Main_Sheet")
	   '  ReqID="451352"
            proxyName = GetProxyName(region,DataTable_GetCellValue("PROXY_ROLE2", "Main_Sheet"))             
         Call LoginSFApplication(regionCount)
	  Call performProxy(proxyName) 'To proxy user        
	ReqID = Create_Extended_Job_Requisition_EBS(regionCount) 'To create Job Requisiton
	Call FillJobRequisiton_GG(ReqID) 'To fill Requisiton form
	Call Requisition_Approval_EBS(sExpectedKeywords,regionCount)
	Call Create_Job_Posting_EBS(sExpectedKeywords,regionCount)
	Call Create_Candidate_In_Get_Noticed(sExpectedKeywords,regionCount)                
	Call Apply_Job_Vacancy_EBS(sExpectedKeywords,regionCount)        
	Call LoginSFApplication(regionCount)
	 proxyName = GetProxyName(region,DataTable_GetCellValue("PROXY_ROLE3", "Main_Sheet")) 
	Call performProxy(proxyName) 'To proxy user
	Call OfferApproval(sExpectedKeywords,regionCount)        
	Call InitiateOnboarding(sExpectedKeywords,regionCount)    
	Call EmailValidationAndProfileCreation(sExpectedKeywords,regionCount)
	Call LoginSFApplication(regionCount)
	        proxyName = GetProxyName(region,DataTable_GetCellValue("PROXY_ROLE3", "Main_Sheet")) 
	Call performProxy(proxyName) 'To proxy use
	Call VerifyOnboarding(sExpectedKeywords,regionCount)
	Call Manage_Pending_Hires(sExpectedKeywords,regionCount)
Next
