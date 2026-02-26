If WebButtonExists("SuccessFactors: Home","SuccessFactors: Requisition","Employment TypeNew") Then           
		Call ClickWebButton("SuccessFactors: Home","SuccessFactors: Requisition","Employment TypeNew")
		Call ClickWebElementByInnerText("SuccessFactors: Home","SuccessFactors: Requisition","Work contract","A")
	End If
	
	If WebButtonExists("SuccessFactors: Home","SuccessFactors: Requisition","Type of contract") Then           
		Call ClickWebButton("SuccessFactors: Home","SuccessFactors: Requisition","Type of contract")
		Call ClickWebElementByInnerText("SuccessFactors: Home","SuccessFactors: Requisition","Work contract","A")
	End If
	
	Call SelectWebList("SuccessFactors: Home","Job Requisitions - SuccessFactors","Filter Job Requisitions","Open Job Requisitions")
Call ClickWebButton("SuccessFactors: Home","Job Requisitions - SuccessFactors","Filter Options")
Call EnterTextWebNew("SuccessFactors: Home","Job Requisitions - SuccessFactors","Job Requisition ID Text Box","451263")
Call ClickWebButton("SuccessFactors: Home","Associate Exp","Save")
      
Call ClickWebButton("SuccessFactors: Manage Pending Hires","SuccessFactors: Requisition","Edit External Posting_2")     
	Call EnterTextSAPEditInsideFrame("SuccessFactors: HomePage_RBS","Approve Requisition","Frame","External Job Posting Description Editor TextField","External")
	Browser("SuccessFactors: Manage Pending Hires").Page("SuccessFactors: Requisition").Frame("Frame_2").SAPEdit("tinymce").Set
Call EnterTextSAPEditInsideFrame("SuccessFactors: Manage Pending Hires","SuccessFactors: Requisition","Frame_2","tinymce","External")

Call  ClickWebButton("SuccessFactors: Home","SuccessFactors: Requisition","External Posting Description")     
Call ClickWebButton("SuccessFactors: Manage Pending Hires","SuccessFactors: Requisition","External Posting DescriptionSameasInternal")     
Browser("SuccessFactors: Manage Pending Hires").Page("SuccessFactors: Requisition").WebButton("External Posting DescriptionSameasInternal").Click
Call EnterTextSAPEditInsideFrame("SuccessFactors: Manage Pending Hires","SuccessFactors: Requisition","Frame_2","tinymce","External")
Call ClickWebButton("SuccessFactors: Manage Pending Hires","SuccessFactors: Requisition","External Posting DescriptionSameasInternal")     

Call ClickWebButton("SuccessFactors: Manage Pending Hires","SuccessFactors: Requisition","External Posting Post")
Call EnterTextWebNew("SuccessFactors: Manage Pending Hires","SuccessFactors: Requisition","External Posting Posting Start Date",GetFutureDate(0))                     

Browser("SuccessFactors: Manage Pending Hires").Page("SuccessFactors: Requisition").WebButton("External Posting Post").Click


Call ClickWebButton("SuccessFactors: Home","Job Requisitions - SuccessFactors","View Menu Options")
Call ClickWebLink("SuccessFactors: Home","Job Requisitions - SuccessFactors","Manage Job Postings")

'Call ClickWebButton("SuccessFactors: Manage Pending Hires","SuccessFactors: Requisition","Internal Posting Post")
'Browser("SuccessFactors: Manage Pending Hires").Page("SuccessFactors: Requisition").WebElement("ExternalJobPost").Click

Call EnterTextWebNew("SuccessFactors: Manage Pending Hires","SuccessFactors: Requisition","External Posting Posting Start Date",GetFutureDate(0))                     
Call ClickWebButton("SuccessFactors: Manage Pending Hires","SuccessFactors: Requisition","External Posting Post")
'"Internal Posting  Add Post")          
Call ClickWebElement("SuccessFactors: Manage Pending Hires","SuccessFactors: Requisition","fbJobReqTitle")
Call ClickWebElementByInnerText("SuccessFactors: Home","SuccessFactors: Requisition","Cancelled")
If WebElementExistsWithoutWait("SuccessFactors: Home","SuccessFactors: Requisition","Job Req Status Dropdown") Then           
		Call ClickWebElement("SuccessFactors: Home","SuccessFactors: Requisition","Job Req Status Dropdown")
		'Call ClickWebElementByInnerText("SuccessFactors: Home","SuccessFactors: Requisition",DataTable.Value("JOB_REQUISITION_STATUS", "Main_Sheet"),"A")
		Call ClickWebElement("SuccessFactors: Home","SuccessFactors: Requisition","Cancelled")
	End If
Call ClickWebButton("SuccessFactors: Home","Associate Exp","Save")
Browser("SuccessFactors: Manage Pending Hires").Page("SuccessFactors: Requisition").Link("RequisitionDetailsLink").Click
Browser("SuccessFactors: Manage Pending Hires").Page("SuccessFactors: Requisition").WebButton("Save and Close Form").Click
