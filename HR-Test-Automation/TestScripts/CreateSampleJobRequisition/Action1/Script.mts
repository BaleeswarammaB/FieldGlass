	Option Explicit
	Dim m_sDataTable_SheetName,sExpectedKeywords,iRowNo,iRowEmptyCellNo,regionCount,proxyName,region
	Dim creationFlag,JobReq,ReqID,jobReqElem,obj1,obj2,InternalStatus, ExternalStatus,internalURL
	 gDatasetFileName = "TS-Sample-SimplifiedProcess-ChangeJobAdvertising.xls"  
	  m_sDataTable_SheetName = "Main_Sheet"
	  sExpectedKeywords = "Change_Job_Advertising"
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
	            proxyName = GetProxyName(region,DataTable_GetCellValue("PROXY_ROLE1", "Main_Sheet")) 
			'msgbox proxyName
	      'Call LoginSFApplication(regionCount)
	   	'Call performProxy(proxyName) 'To proxy user
	   	wait 2
	   	'Call onBehalfOf(proxyName) 'To proxy user
	          'ReqID= Create_Extended_Job_Requisition_EBS(regionCount)
	           
	           
		'Call FillChangeJobRequest_Extendend_CZE("451275") 
			Call CancelJob("451276")
	
	'             Call  CloseAllBrowsers()
	Next
	
	Function   FillChangeJobRequest_Internal(ReqId)    
	Dim objPage,webElem
	Call ClickWebElement("SuccessFactors: Home","SuccessFactors: Home","Home")
	Call ClickWebElement("SuccessFactors: Home","Org Chart - SuccessFactors","Home Page")
	If WebButtonExists("SuccessFactors: Manage Pending Hires","SuccessFactors: Home","View All JR") Then
	Call ClickWebButton("SuccessFactors: Manage Pending Hires","SuccessFactors: Home","View All JR")
	Wait 1           
	Call ClickByAttribute("WebElement", "title", ReqID,0)
	Else
	Call ClickWebElement("SuccessFactors: Home","SuccessFactors: Home_2","Click Job Req")
	End If
	
	'Job Req Status
	If WebElementExistsWithoutWait("SuccessFactors: Home","SuccessFactors: Requisition","Job Req Status Dropdown") Then           
	Call ClickWebElement("SuccessFactors: Home","SuccessFactors: Requisition","Job Req Status Dropdown")
	Call ClickWebElementByInnerText("SuccessFactors: Home","SuccessFactors: Requisition",DataTable.Value("JOB_REQUISITION_STATUS", "Main_Sheet"),"A")
	End If
	
	'Function
	If WebButtonExists("SuccessFactors: Home","SuccessFactors: Requisition","Function") Then
	Call ClickWebButton("SuccessFactors: Home","SuccessFactors: Requisition","Function")
	Call ClickWebElementByInnerText("SuccessFactors: Home","SuccessFactors: Requisition",DataTable.Value("FUNCTION", "Main_Sheet"),"LI")
	End If
	'Minimum Age
	If WebButtonExists("SuccessFactors: Home","SuccessFactors: Requisition","Minimum Age") Then
	Call ClickWebButton("SuccessFactors: Home","SuccessFactors: Requisition","Minimum Age")
	Call ClickWebElementByInnerText("SuccessFactors: Home","SuccessFactors: Requisition",DataTable.Value("MINIMUM_AGE", "Main_Sheet"),"A")
	End If
	'Min hours
	If WebButtonExists("SuccessFactors: Home","SuccessFactors: Requisition","Min hours") Then
	Call ClickWebButton("SuccessFactors: Home","SuccessFactors: Requisition","Min hours")
	Call ClickWebElementByInnerText("SuccessFactors: Home","SuccessFactors: Requisition",DataTable.Value("MINIMUM_HOURS", "Main_Sheet"),"A")
	End If
	'Max hours
	If WebButtonExists("SuccessFactors: Home","SuccessFactors: Requisition","Max hours") Then
	Call ClickWebButton("SuccessFactors: Home","SuccessFactors: Requisition","Max hours")
	Call ClickWebElementByInnerText("SuccessFactors: Home","SuccessFactors: Requisition",DataTable.Value("MAXIMUM_HOURS", "Main_Sheet"),"A")
	End If
	
	'Company Unit
	If WebButtonExists("SuccessFactors: Home","SuccessFactors: Requisition","Company Unit") Then
	Call ClickWebButton("SuccessFactors: Home","SuccessFactors: Requisition","Company Unit")
	Call ClickWebElementByInnerText("SuccessFactors: Home","SuccessFactors: Requisition",DataTable.Value("COMPANY_UNIT", "Main_Sheet"),"A")
	End If
	'Target Group
	If WebButtonExists("SuccessFactors: Home","SuccessFactors: Requisition","Target Group") Then
	Call ClickWebButton("SuccessFactors: Home","SuccessFactors: Requisition","Target Group")
	Call ClickWebElementByInnerText("SuccessFactors: Home","SuccessFactors: Requisition",DataTable.Value("TARGET_GROUP", "Main_Sheet"),"A")
	End If
	
	Call ClickWebButton("SuccessFactors: Manage Pending Hires","SuccessFactors: Requisition","TakeJobRequiestionOffer")
	Call ClickWebButton("SuccessFactors: Manage Pending Hires","SuccessFactors: Requisition","Send For Review Confirm")    
	Call SelectWebList("SuccessFactors: Home","Job Requisitions - SuccessFactors","Filter Job Requisitions","Open Job Requisitions")
	Call ClickWebButton("SuccessFactors: Home","Job Requisitions - SuccessFactors","Filter Options")
	Call EnterTextWebNew("SuccessFactors: Home","Job Requisitions - SuccessFactors","Job Requisition ID Text Box",ReqId)
	Call ClickWebButton("SuccessFactors: Home","Job Requisitions - SuccessFactors","Update Screen")
	Wait 3
	Call ClickWebButton("SuccessFactors: Home","Job Requisitions - SuccessFactors","View Menu Options")
	Call ClickWebLink("SuccessFactors: Home","Job Requisitions - SuccessFactors","Manage Job Postings")
	Call EnterTextWebNew("SuccessFactors: Manage Pending Hires","SuccessFactors: Requisition","Internal Posting Posting Start Date",GetFutureDate(0))                     
	Call ClickWebElement("SuccessFactors: Manage Pending Hires","SuccessFactors: Requisition","Internal Posting  Add Post")          
	End  Function
	
	Function   FillChangeJobRequest_Extendend_CZE(ReqID)    
	Dim objPage,webElem,proxyName,proxyName1,firstName,lastName
	
	
	              Call ClickWebElement("SuccessFactors: Home","SuccessFactors: Home","Home")
	        Call ClickWebElement("SuccessFactors: Home","Org Chart - SuccessFactors","Home Page")
	    
	            If WebButtonExists("SuccessFactors: Manage Pending Hires","SuccessFactors: Home","View All JR") Then
	           Call ClickWebButton("SuccessFactors: Manage Pending Hires","SuccessFactors: Home","View All JR")
	        Wait 1           
	           Call ClickByAttribute("WebElement", "title", ReqID,0)
	         Else
	          Call ClickWebElement("SuccessFactors: Home","SuccessFactors: Home_2","Click Job Req")
	        End If
	   
		If WebElementExistsWithoutWait("SuccessFactors: Home","SuccessFactors: Requisition","Job Req Status Dropdown") Then           
			Call ClickWebElement("SuccessFactors: Home","SuccessFactors: Requisition","Job Req Status Dropdown")
			Call ClickWebElementByInnerText("SuccessFactors: Home","SuccessFactors: Requisition",DataTable.Value("JOB_REQUISITION_STATUS", "Main_Sheet"),"A")
		End If
	
	
	If WebButtonExists("SuccessFactors: Home","SuccessFactors: Requisition","Employment TypeNew") Then           
			Call ClickWebButton("SuccessFactors: Home","SuccessFactors: Requisition","Employment TypeNew")
			Call ClickWebElementByInnerText("SuccessFactors: Home","SuccessFactors: Requisition",DataTable.Value("EMPLOYMENT_TYPE", "Main_Sheet"),"A")
		End If
		
		If WebButtonExists("SuccessFactors: Home","SuccessFactors: Requisition","Type of contract") Then           
			Call ClickWebButton("SuccessFactors: Home","SuccessFactors: Requisition","Type of contract")
			Call ClickWebElementByInnerText("SuccessFactors: Home","SuccessFactors: Requisition",DataTable.Value("TYPE_OF_CONTRACT", "Main_Sheet"),"A")
		End If
		
		Call ClickWebButton("SuccessFactors: HomePage_RBS","Approve Requisition","Internal Posting Desc")
		Call EnterTextSAPEditInsideFrame("SuccessFactors: HomePage_RBS","Approve Requisition","Frame","Internal Job Posting Description Editor TextField","internal")
		Call ClickWebButton("SuccessFactors: Manage Pending Hires","SuccessFactors: Requisition","External Posting DescriptionSameasInternal")    
		
		wait 2
		Call ClickWebButton("SuccessFactors: Home","SuccessFactors: Requisition","Complete Requisition")
		Call ClickWebButton("SuccessFactors: Home","SuccessFactors: Requisition","Complete requisition Confirm")
		Call ClickWebButton("SuccessFactors: Home","Associate Exp","Save")
		wait 1
'		
		'Call ClickWebButton("SuccessFactors: Manage Pending Hires","SuccessFactors: Requisition","Save and Close Form")  
		
		
		
	'Browser("SuccessFactors: Home").Page("SuccessFactors: Requisition").WebButton("External Posting Description").Click
	
	
		'Call ClickWebButton("SuccessFactors: Home","SuccessFactors: Requisition","External Posting Post")
	wait 2
	'Call ClickWebButton("SuccessFactors: HomePage_RBS" ,"Approve Requisition","Approve Job Requisition Confirm")
	Call SelectWebList("SuccessFactors: Home","Job Requisitions - SuccessFactors","Filter Job Requisitions","Open Job Requisitions")
	Call ClickWebButton("SuccessFactors: Home","Job Requisitions - SuccessFactors","Filter Options")
	Call EnterTextWebNew("SuccessFactors: Home","Job Requisitions - SuccessFactors","Job Requisition ID Text Box",ReqId)
	Call ClickWebButton("SuccessFactors: Home","Job Requisitions - SuccessFactors","Update Screen")
	Wait 3
	Call ClickWebButton("SuccessFactors: Home","Job Requisitions - SuccessFactors","View Menu Options")
	Call ClickWebLink("SuccessFactors: Home","Job Requisitions - SuccessFactors","Manage Job Postings")
	
	'Call ClickWebButton("SuccessFactors: Manage Pending Hires","SuccessFactors: Requisition","Internal Posting Post")
	'Browser("SuccessFactors: Manage Pending Hires").Page("SuccessFactors: Requisition").WebElement("ExternalJobPost").Click
	
	Call EnterTextWebNew("SuccessFactors: Manage Pending Hires","SuccessFactors: Requisition","External Posting Posting Start Date",GetFutureDate(0))                     
	Call ClickWebButton("SuccessFactors: Manage Pending Hires","SuccessFactors: Requisition","External Posting Post")
	'"Internal Posting  Add Post")       
	
	
	
	Call ClickWebElement("SuccessFactors: Manage Pending Hires","SuccessFactors: Requisition","jobReqDetailTitle")
	'Browser("SuccessFactors: Manage Pending Hires").Page("SuccessFactors: Requisition").Link("RequisitionDetailsLink").Click
	'Call ClickWebElementByInnerText("SuccessFactors: Home","SuccessFactors: Requisition","Cancelled")
	If WebElementExistsWithoutWait("SuccessFactors: Home","SuccessFactors: Requisition","Job Req Status Dropdown") Then           
			Call ClickWebElement("SuccessFactors: Home","SuccessFactors: Requisition","Job Req Status Dropdown")
			'Call ClickWebElementByInnerText("SuccessFactors: Home","SuccessFactors: Requisition",DataTable.Value("JOB_REQUISITION_STATUS", "Main_Sheet"),"A")
			Call ClickWebElement("SuccessFactors: Home","SuccessFactors: Requisition","Cancelled")
		End If
	Call ClickWebButton("SuccessFactors: Home","Associate Exp","Save")
	Set objPage  = Nothing
	Set webElem = Nothing
	End  Function
	 
	
	 Public Function onBehalfOf(ByVal proxyName)
		Call ClickWebElement("SuccessFactors: Home","SuccessFactors: Home","Profile")
		Call ClickWebElement("SuccessFactors: Home","SuccessFactors: Home","Acting on behalf of")
		Call EnterTextWebNew("SuccessFactors: Manage Pending Hires","SuccessFactors: Home","Enter Proxy Name",proxyName)
		
		Call SelectWebList("SuccessFactors: Home","Job Requisitions - SuccessFactors","Filter Job Requisitions","Open Job Requisitions")
	Call ClickWebButton("SuccessFactors: Home","Job Requisitions - SuccessFactors","Filter Options")
	Call EnterTextWebNew("SuccessFactors: Home","Job Requisitions - SuccessFactors","Job Requisition ID Text Box",ReqId)
		
		Wait 2
		Call ClickWebEdit("SuccessFactors: Manage Pending Hires","SuccessFactors: Home","Enter Proxy Name")
		Wait 2
		Call ClickWebElement("SuccessFactors: Manage Pending Hires","SuccessFactors: Home","Proxy User")  
		Call ClickWebElement("SuccessFactors: Manage Pending Hires","SuccessFactors: Home","Select Target User OK Button")  
	End Function
	
	
	
	Public Function CancelJob(ReqID)
	
	'Call ClickWebButton("SuccessFactors: Manage Pending Hires","SuccessFactors: Requisition","Save and Close Form")  
		
		
		
	'Browser("SuccessFactors: Home").Page("SuccessFactors: Requisition").WebButton("External Posting Description").Click
	
	
		'Call ClickWebButton("SuccessFactors: Home","SuccessFactors: Requisition","External Posting Post")
	wait 2
	'Call ClickWebButton("SuccessFactors: HomePage_RBS" ,"Approve Requisition","Approve Job Requisition Confirm")
	Call SelectWebList("SuccessFactors: Home","Job Requisitions - SuccessFactors","Filter Job Requisitions","All job requisitions")
	Call ClickWebButton("SuccessFactors: Home","Job Requisitions - SuccessFactors","Filter Options")
	Call EnterTextWebNew("SuccessFactors: Home","Job Requisitions - SuccessFactors","Job Requisition ID Text Box",ReqID)
	'Call ClickWebButton("SuccessFactors: Home","Job Requisitions - SuccessFactors","Update Screen")
	'Browser("Personal Details").Page("SuccessFactors: Home").WebElement("Save").Click

	Wait 3
	Call ClickWebButton("SuccessFactors: Home","Job Requisitions - SuccessFactors","View Menu Options")
	Wait 2
	'Call ClickWebLink("SuccessFactors: Home","Job Requisitions - SuccessFactors","Manage Job Postings")
	Call ClickWebLink("SuccessFactors: Manage Pending Hires","Job Requisitions - SuccessFactors","Manage")
	

	'Call ClickWebButton("SuccessFactors: Manage Pending Hires","SuccessFactors: Requisition","Internal Posting Post")
	'Browser("SuccessFactors: Manage Pending Hires").Page("SuccessFactors: Requisition").WebElement("ExternalJobPost").Click
	
	'Call EnterTextWebNew("SuccessFactors: Manage Pending Hires","SuccessFactors: Requisition","External Posting Posting Start Date",GetFutureDate(0))                     
	'Call ClickWebButton("SuccessFactors: Manage Pending Hires","SuccessFactors: Requisition","External Posting Post")
	'"Internal Posting  Add Post")       
	
	
	
	'Call ClickWebElement("SuccessFactors: Manage Pending Hires","SuccessFactors: Requisition","jobReqDetailTitle")
	'Browser("SuccessFactors: Manage Pending Hires").Page("SuccessFactors: Requisition").Link("RequisitionDetailsLink").Click
	'Call ClickWebElementByInnerText("SuccessFactors: Home","SuccessFactors: Requisition","Cancelled")
	If WebElementExistsWithoutWait("SuccessFactors: Home","SuccessFactors: Requisition","Job Req Status Dropdown") Then           
			Call ClickWebElement("SuccessFactors: Home","SuccessFactors: Requisition","Job Req Status Dropdown")
			Call ClickWebElementByInnerText("SuccessFactors: Home","SuccessFactors: Requisition",DataTable.Value("JOB_REQUISITION_STATUS_CHANGE", "Main_Sheet"),"A")
			
		End If
	Call ClickWebButton("SuccessFactors: Home","Associate Exp","Save")
	Set objPage  = Nothing
	Set webElem = Nothing
	End Function
	
	'Call ClickWebLink("SuccessFactors: Manage Pending Hires","Job Requisitions - SuccessFactors","Manage")
	'Browser("SuccessFactors: Manage Pending Hires").Page("Job Requisitions - SuccessFactors").Link("Manage").Click

