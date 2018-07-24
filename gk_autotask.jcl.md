number vnFound, vnRef
string vsMailRef
Memo vmMess
handle hnd, hnd2, vhWF
logical vlsend
date vdCLIMinTermEnd, vdTemp
string vsCRLF
string vsWF[20]
number vnCounter[10]
logical vlHeader
string vcTemp[10]

|Added - GK - 10-11-2012 - Task Ref: 12182...
logical vlSendEmail
string vcSendEmail, vcGrp


|*----------------------------------------------------------
	05-11-2010-AR-TaskRef:11565
	Variables for retrieving credit card details
----------------------------------------------------------*|
String vsCardNumber, vsCardStart, vsCardExpiry, vsCardIssue
Number vnCardUnique

|Added - GK - 31-07-2012...
FileCloseAll

vsCRLF = Chr(13) & Chr(10)

|Check for Tasks

ppAllcomsOnly

|*
|CCW - 02-03-2010 - Task:12182 - Add workflow management to comments and tasks
|Clear down the completed workflow data
FileOpen "c:\bill\workflow\wf" & StrDate(Today, "%YEAR%0M%0D") & ".csv", streamappend, vhWF
if SysError then
	PopupTitle "Error"
	Alert "Error opening file!", "c:\bill\workflow\wf" & StrDate(Today, "%YEAR%0M%0D") & ".csv"
	exit method
end if
if FilePosition(vhWF) < 10 then
	fileprint vhwf, "WFUniqueSys", "WFAccountNo", "WFCode", "WFDate", "WFActionDate", "WFTaskedTo", "WFOwner", \
	"WFRequestedBy", "WFPriority", "WF3rdPartyRef", "WFQueryReason", "WFOwnerInitial", "WFRequesterNew"
end if
*|

|Check if today's file already exists...
FileOpen "c:\bill\workflow\wf" & StrDate(Today, "%YEAR%0M%0D") & ".csv", streamreadonly, vhWF
if SysError then
	vlHeader = true
else
	vlHeader = false
end if
FileClose vhWf
|Now open today's file for appending...
FileOpen "c:\bill\workflow\wf" & StrDate(Today, "%YEAR%0M%0D") & ".csv", streamappend, vhWF
if vlHeader = true then
	fileprint vhwf, "WFUniqueSys", "WFAccountNo", "WFCode", "WFDate", "WFActionDate", "WFTaskedTo", "WFOwner", \
	"WFRequestedBy", "WFPriority", "WF3rdPartyRef", "WFQueryReason", "WFOwnerInitial", "WFRequesterNew", \
	"Completed_By", "Completed_Date", "Completed_Time", "ComStatus", "Task_Transfers"
end if

subtable WorkFlow
	SetIndex xgWFAccountNo
	FirstRecord
	while SysError = 0
		vswf[1] = WFAccountNo
		vswf[2] = WFUniqueSys
		vdTemp = ''
		|Modified - GK - 26-10-2012 - Task Ref: 12182...
		vcTemp = ""
		subtable Customer
			SetIndex xgCustAccountNo
			FindRecord eq, vsWF[1]
			if SysError = 0 then
				subtable Comms
					SetIndex xcComUniqueSys
					FindRecord eq, vsWF[2]
					if SysError = 0 then
						vswf[3] = ComStatus
						vdTemp = ComActionDate
						vcTemp[1] = ComCompleteBy
						vcTemp[2] = ComCompleteDate
						vcTemp[3] = ComCompleteTime
						vcTemp[4] = ComArchCounter
					end if
				end subtable
			end if
		end subtable
		|Added - GK - 14-06-2011 - Task Ref: 12182...
		if WFActionDate <> vdTemp then
			WFActionDate = vdTemp
			ReplaceRecord
		end if
		if vsWF[3] = 1, 7, 8 then					
			fileprint vhwf, WFUniqueSys, WFAccountNo, WFCode, WFDate, WFActionDate, WFTaskedTo, WFOwner, \
			WFRequestedBy, WFPriority, WF3rdPartyRef, WFQueryReason, WFOwnerInitial, WFRequesterNew, \
			vcTemp[1], vcTemp[2], vcTemp[3], vsWF[3], vcTemp[4]
			DeleteRecord
		end if
		vnFound+=1
		if vnFound mod 100 = 0 then ppmessage "Cleansing workflow " & vnFound, 5
		NextRecord
	end while
end subtable

|Added - GK - 31-07-2012...
FileClose vhwf

vnFound=0
	
subtable Comms

	BlankIndex qgCommsToDo
	SetIndex xgComStatus
	FindRecord ge, 4
	
	While (ComStatus = 4 to 6) and SysError = 0
		vnCounter[1] +=1
		
		|Added action date check - GK - 21-05-2010 - Task Ref: 12662...
		if ComActionDate = '' then
			ComActionDate = Today
			ReplaceRecord
		end if
		if ComActionTime = '' then
			ComActionTime = Now
			ReplaceRecord
		end if
		| Logic changed 20/10/2010 IBM - task ref: 13530
		|if (ComActionDate <= Today and ComActionTime < Now) then
		if ComActionDate < Today or (ComActionDate = Today and ComActionTime <= Now) then	| time "=" added task ref: 14179
			MarkIndex qgCommsToDo	
			vnFound+=1
		end if
		if vnCounter[1] mod 100 = 0 then
			ppMessage "Checking for Tasks ... " & \
			"\nTotal Processed: " & vnCounter[1] & \
			"\nTotal Selected: " & vnFound, 5
		end if
		NextRecord
	End While

	SetIndex qgCommsToDo	
	FirstRecord
	While Not SysError
		vlsend = 1
		vnCardUnique = 0
		|Retrieve the details from the CredCard table, if a unique sys number exists
		If ComAddUniqueID > 0 Then
			vnCardUnique = ComAddUniqueID
			SubTable CredCard
				SetIndex xgCdUniqueSys
				FindRecord EQ, vnCardUnique
				If SysError = 0 Then
					vsCardNumber = CardNumber
					vsCardStart = CardStartDate
					vsCardExpiry = CardExpiryDate
					vsCardIssue = CardIssueNumber
				End If
			End SubTable
		End If
		
		if vnFound mod 100 = 0 then ppMessage "Sending Tasks ... " &vnFound, 5

		|Modified - GK - 31-07-2012...
		|if vlSend = 1 then
		if vlSend = 1 and ComDate  <> '' and ComProbCode <> "" then

			|CCW - 02-03-2010 - Task:12182 - Add workflow management to comments and tasks
			if ComUniqueSys = 0 then
				ppUniqueSys ComUniqueSys
				ReplaceRecord
			end if
			vsWF = ComUniqueSys, Lookup(CustAccountNo), ComProbCode, ComDate, ComActionDate, \
					ComTaskTo, ComPriority, ComEnteredBy, "", ""
					
			|Added - GK - 20-01-2013 - set up virtual inboxes here - Task Ref: 12182...
			switch ComProbCode
				|Added - GK - 13-06-2013 - Task Ref: 17431...
				case "PW0710", "GS0710"
					switch UpperCase(ComAdditional1)
						case "DECOM-RECOM"
							vsWF[6] = "Decom-Recom"
						case "DISCONNECTION"
							vsWF[6] = "Disconx"
						case "EARTHING"
							vsWF[6] = "Earthing"
						case "ENGINEER FAILED APPOINTMENT"
							vsWF[6] = "Eng Failed App"
						case "ENQUIRY CHASE UP"
							vsWF[6] = "Enquiry Chase Up"
						case "FEED IN TARIFF ISSUE"
							vsWF[6] = "FIT Issue"
						case "ISOLATION SWITCH"
							vsWF[6] = "Isolation Switch"
						case "METER ACCURACY TEST"
							vsWF[6] = "Accuracy Test"
						case "METER FAULT"
							vsWF[6] = "Fault"
						case "METER RELOCATION"
							vsWF[6] = "Relocation"
						case "METER REMOVAL"
							vsWF[6] = "Removal"
						case "NEW CONNECTIONS INSTALL"
							vsWF[6] = "New Install"
						case "READ REQUEST"
							vsWF[6] = "Read Request"
						case "REVENUE PROTECTION"
							vsWF[6] = "RP"
						case "SITE VISIT REQUEST"
							vsWF[6] = "Site Visit"
						case "STOLEN METERING"
							vsWF[6] = "Stolen Meter"
					end switch
				case "PW0720"
					switch UpperCase(ComAdditional1)
						case "ERRONEOUS READS", "TRANSPOSED READS"
							vsWF[6] = "Consumption"
						case "DISPUTE PAST RF", "DISPUTE FOLLOW UP", "PRIORITY AGREED D0086 CHASE"
							vsWF[6] = "ElecDisputes"
						case "CHANGE OF TOP LINE", "DISCONNECTION FLOWS", "ECOS METERING AMENDMENTS", "METERING QUERY", "METERING QUERY FOLLOW UP"
							vsWF[6] = "Metering"
						case "D0086 & METER DETAILS CHANSE (ON COS)", "ESS DATA ADJUSTMENT", "READING SCHEDULE AMANDMENT (PSR)"
							vsWF[6] = "Settlement"
						case "FEED IN TARIFF ENQUIRY"
							vsWF[6] = "FIT"
						|Added - GK - 13-06-2013 - Task Ref: 17431...
						case "TRANSPOSED READS"
							vsWF[6] = "Transposed Reads"
						case "DISPUTE PAST RF"
							vsWF[6] = "Dispute Past RF"
						case "PRIORITY AGREED D0086 CHASE"
							vsWF[6] = "Agreed D0086 Chase"
						case "CHANGE OF TOP LINE"
							vsWF[6] = "Change of Top Line"
						case "DISCONNECTION FLOWS FOLLOW UP"
							vsWF[6] = "Disconn Follow Up"
						case "ECOES METERING AMENDMENT"
							vsWF[6] = "Ecoes Metering"
						case "METERING QUERY FOLLOW UP"
							vsWF[6] = "MQ Follow Up"
						case "ESS DATA ADJUSTMENT"
							vsWF[6] = "ESS Data Adjustment"
						case "READING SCHEDULE AMENDMENT (PSR)"
							vsWF[6] = "Elec Read Schedule"
					end switch
				case "PW0005"
					vsWF[6] = "ElecDisputes"
				case "PW0056"
					vsWF[6] = "ElecDisputes"
				case "PW0700"
					switch UpperCase(ComAdditional1)
						case "ET (SITE LEAVING)", "ET (SITE RETURNING)", "OBJECTIONS"
							vsWF[6] = "Erroneous Transfers"
						case "REFUND"
							vsWF[6] = "Refunds"
					end switch
				case "GS0700"
					switch UpperCase(ComAdditional1)
						case "ET (SITE LEAVING)", "ET (SITE RETURNING)", "OBJECTIONS"
							vsWF[6] = "Erroneous Transfers"
						case "REFUND"
							vsWF[6] = "Refunds"
					end switch
				case "FN0022"
					|Modified - GK - 22-01-2013 - as per request from Donna Levy...
					if vsWF[6] <> "Finance" then
						vsWF[6] = "Refunds"
					end if
				case "PW0730"
					switch UpperCase(ComAdditional1)
						case "BUDGET PLAN BALANCE PROBLEM"
							vsWF[6] = "Budget Plan"
						|Added - GK - 13-06-2013 - Task Ref: 17431...
						case "BILLING-TARIFF AMEND", "CHANGE OF PROFILE"
							vsWF[6] = "Tariff Changes"
						case "AMEND OMR-CMR"
							vsWF[6] = "OMR&CMR"
						case "AMEND EAC", "REVIEW EAC"
							vsWF[6] = "EAC&AQ"
						case "AMEND START-END DATE"
							vsWF[6] = "START&END"
						case "INCORRECT METER", "INCORRECT METER TYPE"
							vsWF[6] = "Incorrect Meter"
						case "READINGS"
							vsWF[6] = "Readings"
						case "VAT PROBLEM"
							vsWF[6] = "VAT"
					end switch
				case "GS0730"
					switch UpperCase(ComAdditional1)
						case "BUDGET PLAN BALANCE PROBLEM"
							vsWF[6] = "Budget Plan"
						|Added - GK - 13-06-2013 - Task Ref: 17431...
						case "BILLING-TARIFF AMEND"
							vsWF[6] = "Tariff Changes"
						case "AMEND OMR-CMR"
							vsWF[6] = "OMR&CMR"
						case "AMEND AQ", "REVIEW AQ"
							vsWF[6] = "EAC&AQ"
						case "AMEND START-END DATE"
							vsWF[6] = "START&END"
						case "INCORRECT METER", "INCORRECT METER TYPE"
							vsWF[6] = "Incorrect Meter"
						case "READINGS"
							vsWF[6] = "Readings"
						case "VAT PROBLEM"
							vsWF[6] = "VAT"
							
					end switch
				case "GS0000"
					switch UpperCase(ComAdditional1)
						case "TARIFF"
							vsWF[6] = "Tariff Changes"
						case "OPENING METER READ", "CLOSING METER READ"
							vsWF[6] = "OMR&CMR"
						case "BISCUIT"
							vsWF[6] = "Biscuit"
						|Added - GK - 11-02-2013 - as per request from Donna Levy...
						case "BILLING"
							vsWF[6] = "Problem-COU"
					end switch
				case "PW0000"
					switch UpperCase(ComAdditional1)
						case "TARIFF"
							vsWF[6] = "Tariff Changes"
						case "OPENING METER READ", "CLOSING METER READ"
							vsWF[6] = "OMR&CMR"
						|Added - GK - 11-02-2013 - as per request from Donna Levy...
						case "BILLING"
							vsWF[6] = "Problem-COU"
					end switch
				case "GS0005"
					vsWF[6] = "GasDisputes"
				case "GS0056"
						vsWF[6] = "GasDisputes"
				case "GS0720"
					switch UpperCase(ComAdditional1)
						case "DISPUTES FOLLOW UP"
							vsWF[6] = "GasDisputes"
						case "IGT QUERY"
							vsWF[6] = "IGT Queries"
						|Added - GK - 13-06-2013 - Task Ref: 17431...
						case "DEEMED READ CHASE"
							vsWF[6] = "Deemed Read Chase"
						case "DISCONNECTION"
							vsWF[6] = "Disconnection"
						case "METERING UPDATE"
							vsWF[6] = "Metering Update"
						case "METER DETAILS CHASE"
							vsWF[6] = "Meter Details Chase"
						case "WITHDRAWAL"
							vsWF[6] = "Withdrawal"
						case "READING SCHEDULE AMEDMENT (PSR)"
							vsWF[6] = "Gas Read Schedule"
						case "ERRONEOUS READS"
							vsWF[6] = "Erroneous Reads"
						case "REVIEW AQ"
							vsWF[6] = "AQ Review"
					end switch
			end switch
					
			subtable WorkFlow
				SetIndex xgWFUniqueSys
				FindRecord eq, vsWF[1]
				if SysError then
					BlankRecord
					WF3rdPartyRef = vsWF[6]
					WFOwnerInitial = ""
					InsertRecord
				end if
				WFUniqueSys = vsWF[1]
				WFAccountNo = vsWF[2]
				WFCode = vsWF[3]
				WFDate = vsWF[4]
				WFActionDate = vsWF[5]
				WFTaskedTo = vsWF[6]
				|Modified - GK - 03-08-2012 - Task Ref: 12182...
				WFTaskedTo = vsWF[6]
				if WFPriority = 0 then
					switch UpperCase(vsWF[7])
						case "NONE"
							WFPriority = 0
						case "HIGH"
							WFPriority = 1
						case "MEDIUM"
							WFPriority = 2
						case "LOW"
							WFPriority = 3
					end switch
				end if
				WFRequestedBy = vsWF[8]
				|Added - GK - 10-08-2012 - Diary Note - Task Ref: 12182...
				if vsWF[3] = "GN0999" and WFOwner = "" then
					WFOwner = vsWF[8]
				end if
				|Added - GK - 13-08-2012...
				if WFOwner <> "" and WFOwner <> vsWF[8] then
					WF3rdPartyNote = 1
				end if
				
				ReplaceRecord
			end subtable

			
			vnFound -= 1
			vmMess="Task Request" & vsCRLF
			vmMess &= "From : " & ComEnteredBy & vsCRLF
			vmMess &= "Account : " & CustAccountNo & vsCRLF
			vmMess &= "Date : " & ComDate & " " &ComTime & vsCRLF
			vmMess &= "Action Date : " & ComActionDate & " " & ComActionTime & vsCRLF
			vmMess &= "Code : " & ComProbCode & " " &ProbDescrip & vsCRLF
			vmMess &= "CLI or Service : " & ComCLIService & vsCRLF
			
			vmMess &= "Field 1 : " & Lookup(ProbAdd1,ComProbCode,xgProbCode) & " : " & ComAdditional1 & vsCRLF
			If ComProbCode = "MP0133" Then
				vmMess &= "Field 2 : " &Lookup(ProbAdd2,ComProbCode,xgProbCode) & " : " & Lookup(PromoDescrip, ComAdditional2, xgPromocode) & " "&ComAdditional2 & vsCRLF
			Else
				vmMess &= "Field 2 : " &Lookup(ProbAdd2,ComProbCode,xgProbCode) & " : " & ComAdditional2 & vsCRLF
			End If
			vmMess &= "Field 3 : " & Lookup(ProbAdd3,ComProbCode,xgProbCode) & " : " & ComAdditional3 & vsCRLF
			vmMess &= "Field 4 : " & Lookup(ProbAdd4,ComProbCode,xgProbCode) & " : " & ComAdditional4 & vsCRLF
			vmMess &= "Field 5 : " & Lookup(ProbAdd5,ComProbCode,xgProbCode) & " : " & ComAdditional5 & vsCRLF
			vmMess &= "Field 6 : " & Lookup(ProbAdd6,ComProbCode,xgProbCode) & " : " & ComAdditional6 & vsCRLF
			vmMess &= "Field 7 : " & Lookup(ProbAdd7,ComProbCode,xgProbCode) & " : " & ComAdditional7 & vsCRLF
			vmMess &= "Field 8 : " & Lookup(ProbAdd8,ComProbCode,xgProbCode) & " : " & ComAdditional8 & vsCRLF
			vmMess &= "Field 9 : " & Lookup(ProbAdd9,ComProbCode,xgProbCode) & " : " & ComAdditional9 & vsCRLF
			vmMess &= "Field 10: " & Lookup(ProbAdd10,ComProbCode,xgProbCode) & " : " & ComAdditional10 & vsCRLF
			
			If vnCardUnique <> 0 Then
				vmMess &= "Card Details: " & vsCRLF
				vmMess &= "CARD NUMBER : " & vsCardNumber & vsCRLF
				vmMess &= "START DATE : " & vsCardStart & vsCRLF
				vmMess &= "EXPIRY DATE : " & vsCardExpiry & vsCRLF
				vmMess &= "ISSUE NUMBER : " & vsCardIssue & vsCRLF
			End If
			
			vmMess &= "Details : " & ComDetails

			|Modified - GK - 02-08-2012 - as per Lee Pettit...
			switch Lookup(CustBillingGroup)
				case 1
					vcGrp = "TP"
				case 2
					vcGrp = "TML"
				case 3
					vcGrp = "UWDC"
				case 4
					vcGrp = "C4B"
				default
					vcGrp = "Unknown"
			end switch

			|*
			|Added - GK - 10-11-2012 - Task Ref: 12182...
			vlSendEmail = false
			vcSendEmail = ""
			vlSendEmail = Lookup(TaskDest_NoEmail, ComTaskTo, xgTaskDest_Name)
			vcSendEmail = Lookup(TaskDest_Email, ComTaskTo, xgTaskDest_Name)

			if vlSendEmail = true and vcSendEmail <> "" then
				ppSendEQMail "bill", vcSendEmail & "@telecomplus.co.uk","","", "Task Request : " &ComProbCode & " " &ProbDescrip & \
				" (" & CustAccountNo & ": " & ComCLIService & " - " & vcGrp & ")", vmMess, "",""
			end if
			*|


			|ppSendInternalEmail ComTaskTo, ComEnteredBy, "Task Request : " &ComProbCode & " " &ProbDescrip, vmMess, ""
			|*
			ppSendEQMail "bill", ComTaskTo & "@telecomplus.co.uk","","", "Task Request : " &ComProbCode & " " &ProbDescrip & \
			" (" & CustAccountNo & ": " & ComCLIService & ")", vmMess, "",""
			*|
			
			|*
				Added - GK - 30-04-2010 - Task Ref: 12533...
				Temporary code to send e-mails to Donna Levy to monitor new handsets launched at Express Day 2010...
			*|
			|*
			|Removed as per instruction from Donna - 17-01-2011...
			if ComProbCode = "MP0131", "MP0123" then
				ppSendEQMail "bill", "dlevy@telecomplus.co.uk","","", "Task Request : " &ComProbCode & " " &ProbDescrip & \
				" (" & CustAccountNo & ": " & ComCLIService & ")", vmMess, "",""
			end if
			*|
			
			
			|*
			|Invoke this section if Exchange Server if off-line ....... 
			|----------------------------------------------------------
			Execute System "md \\cypher\billdata\tasks\" &ComTaskTo
			lpNextMailRef
			FileOpen "\\cypher\billdata\tasks\" &ComTaskTo & "\" &vsMailRef & ".txt",streamcreate,hnd
			FileDelimiters hnd, , -1
			FilePrint hnd, "Requested By : " &ComEnteredBy
			FilePrint hnd, ComProbCode & " " &ProbDescrip
			FilePrint hnd, ""
			FilePrint Hnd, vmMess
			FileClose hnd
			|----------------------------------------------------------
			*|

			|Added - GK - 19-06-2013 - to force "5" - i.e. "Task - Open Internal"...
			if ComStatus = 4 then
				ComStatus = 5
				ReplaceRecord
			end if			
		
			ComDetails &= vsCRLF & "Task sent to " & ComTaskTo & " " & Today & " " & Now
			
			ComCompleteDate = Today
			|Added - GK - 23-03-2010 - Task Ref: 12161 - added comment complete time...
			ComCompleteTime = Now
			ComCompleteBy = "SYSTEM"
			ComStatus	= Max(1, ComStatus - 3)
			|Added - GK - 19-06-2013...
			ComTaskTo = vsWF[6]
			ReplaceRecord
		End If
		NextRecord
	End While
end subtable

FileCloseAll

Procedure lpNextMailRef
	repeat
		FileOpen "\\cypher\billdata\tasks\mailref.num", randomreadwrite + denyreadwrite, hnd2
	until SysError = 0
	vsMailRef = "                        x"
	FileReadBinary hnd2, vsMailRef, 7
	vnRef = vsMailRef
	vnRef+=1
	vsMailRef = Str(vnRef,7,0,2)
	FileMovePosition hnd2, 1
	FileWriteBinary hnd2, vsMailRef& "                    ", 7
	FileClose hnd2
End PRocedure
