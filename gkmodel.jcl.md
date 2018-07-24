|========================================================================================================================
|========================================================================================================================
|========================================================================================================================
|========================================================================================================================
|========================================================================================================================
|========================================================================================================================
|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	07-07-2018
Date modified:	07-07-2018
Request ID:		EQN-1514
Requested by:	Kerri Kean
Notes:			Method to correct the MasterCard CashBack card (V1) 
				entries that were ended with the wrong CLIEndDate 
				and need their monthly subscription fee removed 
				for 01-06-2018...

***********************************************************************|

number a, b, c, d, e, f, g, h
handle hnd[2]
string vcTemp[100], vcSysFileName

logical vlLocated[10], vlUpdate
date vdCLIEndDate

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0


vlUpdate = false

|*****************************************************************|

|Define output file...
vcSysFilename = LOC & "CBC_V1-Corrections-Errors.txt"
FileOpen vcSysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", vcSysFilename
	exit method
end if

|*****************************************************************|

|Define input file...
SysFilename = "\\It-nas001\share\Billdata\GK\Logs\CBC_V1-Corrections-20180707.csv"
FileOpen SysFilename, streamreadonly, hnd[2]
if SysError  then
	Alert "Failed to open file", SysFilename
	exit method
end if

|*****************************************************************|
|Load & Print Header 1...

fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7]

fileprint hnd[1], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], "CLIEndDate"

fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7]

|*****************************************************************|


while SysError <> 4
	a+=1
	
	vdCLIEndDate = ''
	
	if vcTemp[7] <> "DUPE" then
		subtable Customer
			SetIndex xgCustAccountNo
			FindRecord eq, vcTemp[1]
			if SysError = 0 then
				b+=1
				
				subtable CLI
					SetIndex xcCLINumber
					FindRecord eq, "P" & vcTemp[3]
					if SysError = 0 then
						c+=1
						vdCLIEndDate = CLIEndDate
						
						CLIEndDate = vcTemp[5]
						if vlUpdate = true then
							ReplaceRecord
						end if
						subtable PROSPERO
							SetIndex xgProsAccNumber
							FindRecord eq, "P" & vcTemp[3]
							if SysError = 0 then
								d+=1
								vlLocated[1] = false
								subtable ProsTran
									SetIndex xcPTDate
									FindRecord ge, '01-06-2018'
									while SysError = 0 and PTDate = '01-06-2018'
										if PTDate = '01-06-2018' and PTTransType = "SUB" then
											e+=1
											vlLocated[1] = true
											if vlUpdate = true then
												DeleteRecord
											end if
										end if
										NextRecord
									end while
								end subtable
							end if
						end subtable
					end if
				end subtable
			end if
		end subtable
	else
		f+=1
	end if
	
	if vlLocated = false then
		fileprint hnd[1], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vdCLIEndDate
	end if
	
	if a mod 10 = 0 then
		ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e & " ... " & f, 0
	end if

	fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7]

end while

FileClose hnd[1]
FileClose hnd[2]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e & " ... " & f

ppMessage "", 0

*|

|========================================================================================================================

|*

|========================================================================================================================

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	13-06-2018
Date Modified:	11-07-2018
Request ID:		BIM-919
Requested by:	Gary Kaufman / Nick Schoenfeld
Notes:			KPI Numbers Generation Report...

***********************************************************************|

number a, b, c, d, e
logical vlPPM, vlCredit
handle hnd[2]
string vcSysFilename
string vcAcorn_1, vcAcorn_2, vcAcorn_3, vcAcorn_4
string vcProperty, vcPot, vcPureSale, vcCustomerType, vcDebt


number vnAllCusts, vnAllCustsPending
string vcKPI_Description[100][100], vcSalesType
number vnQty[100]
int i
string vsCustAccountNo
number vnServices[20][5]
date vdToday, vdCustEndDate
number vnGrp
logical vlDebug, vlFixFile

number vnHomeInsuranceCusts

string vcCnxInitServices, vcCnxConnQueries

number vnHP[2], vnMP[2], vnGP[2], vnBC[2], vnGas[2], vnElec[2], vnCBCard[2]
number vnAccounts, vnCounter[2], vnTotalServices[2], vnInitServices[7][2], vnInitCustomer[10][2], vnGoldCusts[2], vnGoldCustsBase[4], vnInfoCustsBase[10]
logical vlCancelled, vlQuery
number vnCancelled

number vnOrderPot, vnCoreServices[2]

logical vlHP, vlMP, vlGP, vlBC, vlGas, vlElec, vlCBCard

number vnNRG[2], vnPPM[2]

logical vlNRG, vlTelephony



DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

DEFINE CR Chr(13) & Chr(10)


ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

subtable Customer
	SetIndex xgCustEndDate
	FindRecord ge, '01-05-2018'
	while SysError = 0 and CustEndDate <= '31-05-2018'
		a+=1
		if CustBillingGroup = 3, 4 then
			b+=1
		end if
		NextRecord
	end while
end subtable

Alert a, b

exit method

|*
lwRepStartDate = '01-05-2018'
lwRepEndDate = '31-05-2018'
*|

lwRepStartDate = '01-03-2018'
lwRepEndDate = '31-03-2018'

|Get the start and end periods for the report from the user...
repeat
	PopupTitle "Status Report Date Range"
	PopupSize ,,20,
	lwRepStartDate = Input("Please enter start date")
	
	PopupTitle "Status Report Date Range"	
	PopupSize ,,20,
	lwRepEndDate = Input("Please enter end date")
until lwRepStartDate > (vdToday-3650) and lwRepStartDate <= lwRepEndDate


vdToday = DmyAdd(lwRepEndDate, 1)

vlDebug = false

vlFixFile = true


|******************************************************************************|

SysFilename = LOC & "KPI_Numbers_" & FILEDATE & "-" & MonthName(lwRepEndDate) & Year(lwRepEndDate) & ".txt"
FileOpen SysFilename, streamcreate, hnd[1]
if SysError = 0 then
	fileprint hnd[1], "Date", "ID", "Description", "Qty", "Format Category", "KPI Category"
else
	PopupTitle "Error"
	Alert "Unable to open file", SysFilename
	FileCloseAll
	exit method
end if

if vlFixFile = true then
	vcSysFilename = LOC & "Fix-KPI_Numbers_" & FILEDATE & "-" & MonthName(lwRepEndDate) & Year(lwRepEndDate) & ".csv"
	FileOpen vcSysFilename, streamcreate, hnd[2]
	if SysError = 0 then
		fileprint hnd[2], "Date", "ID", "Description", "Qty", "Format Category", "KPI Category"
	else
		PopupTitle "Error"
		Alert "Unable to open file", vcSysFilename
		FileCloseAll
		exit method
	end if
end if

|******************************************************************************|

print "Start: " & Now

vcKPI_Description[1] = "Total Customers (inc. pending and excluding cancelled)", \
"New customer applications received in month from Partners (excluding cancelled)", \
"New Customers with a live service in month (incl. New Occupiers, excl. pending)", \
"Customers leaving in month (incl. Home Movers)", \
"Net Increase / (Decrease) in Customers in month (excl. pending)", \
"New Services live in month", \
"Disconnected Services in month (Churn)", \
"Net Increase / (Decrease) in Services in month", \
"Total Services (inc. pending services)", \
"Electric as initial service (excl. C4B)", \
"Gas as initial service (excl. C4B)", \
"Broadcall as initial service (excl. C4B)", \
"Internet as initial service (excl. C4B)", \
"Mobile as initial service (excl. C4B)", \
"Landline as initial service (excl. C4B)", \
"CashBack Card as initial service (excl. C4B)", \
"% of Residential customer base with 4+ services (excl. C4B)", \
"% of New Residential Customers taking 4+ services (excl. C4B)", \
"Gold Status Customers with 4 services (excl. C4B)", \
"Gold Status Customers with 5 services (excl. C4B)", \
"% of Residential customers without telephony (excl. C4B)", \
"% of Residential customers without energy (excl. C4B)", \
"% of Residential Customers that are Homeowners (excl. C4B)", \
"% of Residential Customers that are Tenants (excl. C4B)", \
"% of Residential Customers that are currently unknown (excl. C4B)", \
"% of Residential Customers paying by Direct Debit (excl. C4B)", \
"New customer applications from sales team and OOWhich [website]", \
"New customer applications from New Occupiers", \
"New customer applications - other", \
"Customers leaving in month through cancellation", \
"Customers leaving in month through other means [eg better deal / moving] [could be aged into periods eventually]", \
"New core service applications received in month from Partners (including cancellations)", \
"New core service applications from sales team and OOWhich [website]", \
"New core service applications from Partners cancelled", \
"Cashback V2 card (number of live including pending)", \
"Electricity (number of live including pending)", \
"Gas (number of live including pending)", \
"Fixed Telephony (calls) (number of live including pending)", \
"Fixed Telephony (line rentals) (number of live including pending)", \
"Broadband (number of live including pending)", \
"Mobile (number of live including pending)", \
"Cashback V1 card (number of live including pending)", \
"Home Insurance (number of live excluding pending)", \
"Total  Group (number of live including pending)", \
"Electricity (number of live)(excl. pending)", \
"Gas (number of live)(excl. pending)", \
"Fixed Telephony (calls) (number of live)(excl. pending)", \
"Fixed Telephony (line rentals) (number of live)(excl. pending)", \
"Broadband (number of live)(excl. pending)", \
"Mobile (number of live)(excl. pending)", \
"Cashback V1 card (number of live)(excl. pending)", \
"Total Services (excluding pending services and insurance)", \
"Total Customers (excluding pending)", \
"Total new applications received in month (UWDC + C4B)", \
"Total existing Customers moving home in month (UWDC + C4B)", \
"Total size of residential base at end of month (UWDC)", \
"Total size of business base at end of month (C4B)", \
"Total new applications from Partners (inc. queries and cancellations)", \
"Total new applications with queries", \
"Total new applications with cancellations"

|******************************************************************************|

vcKPI_Description[2] = "Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Percentage", \
"Percentage", \
"Percentage", \
"Percentage", \
"Percentage", \
"Percentage", \
"Percentage", \
"Percentage", \
"Percentage", \
"Value", \
"Value", \
"Percentage", \
"Percentage", \
"Percentage", \
"Percentage", \
"Percentage", \
"Percentage", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value", \
"Value"

|******************************************************************************|

vcKPI_Description[3] = "Customer", \
"Customer", \
"Customer", \
"Customer", \
"Customer", \
"Services", \
"Services", \
"Services", \
"Services", \
"Customer Initial Services", \
"Customer Initial Services", \
"Customer Initial Services", \
"Customer Initial Services", \
"Customer Initial Services", \
"Customer Initial Services", \
"Customer Initial Services", \
"Customer Quality", \
"Customer Quality", \
"Customer Quality", \
"Customer Quality", \
"Customer Quality", \
"Customer Quality", \
"Customer Quality", \
"Customer Quality", \
"Customer Quality", \
"Customer Quality", \
"Customer Split", \
"Customer Split", \
"Customer Split", \
"Customer Split", \
"Customer Split", \
"Services Split", \
"Services Split", \
"Services Split", \
"Services Split", \
"Services", \
"Services", \
"Services", \
"Services", \
"Services", \
"Services", \
"Services", \
"Services", \
"Services", \
"Services", \
"Services", \
"Services", \
"Services", \
"Services", \
"Services", \
"Services", \
"Services", \
"Customer", \
"Customer", \
"Customer", \
"Customer", \
"Customer", \
"Customer", \
"Customer", \
"Customer"

|******************************************************************************|

vnQty = 0

|******************************************************************************|

|print "Account" &","& "CLINumber" &","& "CLILiveDate" &","& "CLIEndDate" &","& "CLIWLRDate" &","& "CLIServiceLvl" &","& "CLIServiceType" &","& "CustBillingGrp"

subtable Customer
	SetIndex xgCustBilGrpAccN
	FindRecord eq, 3
	while SysError = 0 and CustBillingGroup = 3, 4
		a+=1

		|Set flags...
		vlNRG = false
		vlTelephony = false
		
		|Gather counters for date entered...
		if CustDateEntered <> '' and CustDateEntered <= lwRepEndDate then
			b+=1
			vnOrderPot = 3
			if UpperCase(CustEnteredBy) = "HOMEMOVE" or UpperCase(CustIsCOU) = "GN0230" or UpperCase(CustIsCOU) = "HOMEMOVE" Then
				vcSalesType = "HomeMove"
			elseif (LowerCase(CustName) contains "new occupier") > 0 Then 
				vcSalesType = "New Occupier"
			elseif Lookup(CnxExpress, CustAccountNo, xgCnxAccountNo) = true or Left(CustExecID, 4) = "SALE" then
				vcSalesType = "Sales Team"
				vnOrderPot = 2
			|elseif Left(CustExecID, 3) = "00W" and (CustServiceLvl contains ".IDP") = 0 then
			elseif (Left(CustExecID, 3) = "00W" or Left(CustOriginalExec, 3) = "00W") and (CustServiceLvl contains ".IDP") = 0 then
				vcSalesType = "00Which"
				vnOrderPot = 2
			elseif (CustRefReward = "03", "04", "06") and CustReferral <> "" then
				vcSalesType = "Cust Referral"
			elseif (CustServiceLvl contains ".IDP") > 0 then
				vcSalesType = "ID Pure Sale"
				vnOrderPot = 1
			elseif Lookup(ExTypeIRorID, CustExecID, xgExID) <> "ID" then
				vcSalesType = "Non ID Sale (IR/CFR)"
			elseif CustExecID = "" then
				vcSalesType = "No Partner Details"
			elseif UpperCase(CustEnteredBy) = "SYSTEM" then
				vcSalesType = "HomeMove"
			elseif Left(CustExecID, 3) = "TEL" then
				vcSalesType = "House Accounts"
			else
				vcSalesType = "Other"
			end if
			
			|*
			if (CustName contains "*") > 0 or UpperCase(Left(CustName, 4)) = "CANC" or (CustLiveDate <> '' and CustLiveDate = CustEndDate) then
				vlCancelled = true
			else
				vlCancelled = false
			end if
			*|
			
			|PUBLISH:BIM-919 04-07-2018 GK - modified for KPI reporting project...
			if CustLiveDate <> '' and CustEndDate <> '' and CustLiveDate = CustEndDate then
				vlCancelled = true
				vnCancelled +=1
			elseif (UpperCase(Left(CustName, 5)) = "CANC " or (CustName contains "*") > 0) and CustLiveDate = '' then
				vlCancelled = true
				vnCancelled +=1
			else
				vlCancelled = false
			end if
			
			if Lookup(CnxConnQueries, CustAccountNo, xgCnxAccountNo) = "Q" and CustLiveDate = '' then
				vlQuery = true
			else
				vlQuery = false
			end if
			

			|Capture property type...
			if (CustServiceLvl contains ".LRO") > 0 then
				vcProperty = "Owner"
			elseif (CustServiceLvl contains ".LRT", ".LRE", ".LRP") > 0 then
				vcProperty = "Tenant"
			elseif (CustServiceLvl contains ".LRU") > 0 then
				vcProperty = "Unknown"
			else
				c+=1
				vcProperty = "Not flagged"
				|Error!
				|print CustServiceLvl
			end if

			|vcCnxConnQueries = Lookup(CnxConnQueries, CustAccountNo, xgCnxAccountNo)
		
			if CustLiveDate <> '' and (CustRepServices	<> "00000000000000000000", "") and (CustEndDate = '' or CustEndDate >= lwRepEndDate) and vlCancelled = false then
				vnAllCusts+=1
				vnAllCustsPending+=1
				vnQty[1] +=1
			|Modified - GK - 04-10-2013 - allowed CnxConnQueries entries unless set to "Q"...
			elseif (CustLiveDate <> '' and CustLiveDate <= lwRepEndDate) and (CustEndDate = '' or CustEndDate >= lwRepEndDate) and vlCancelled = false then
				vnAllCusts+=1
				vnAllCustsPending+=1
				vnQty[1] +=1
			elseif CustDateEntered >= DmyAdd(lwRepEndDate, -60) and (CustEndDate = '' or CustEndDate >= lwRepEndDate) and (vlQuery = false) and vlCancelled = false then
				vnAllCustsPending+=1
				vnQty[1] +=1
			end if
			
			|Get live base size at end of period...
			if (CustLiveDate <> '' and CustLiveDate <= lwRepEndDate) and (CustEndDate = '' or CustEndDate >= lwRepEndDate) then
				if CustBillingGroup = 3 then
					vnQty[56] +=1
				else
					vnQty[57] +=1
				end if
			end if

			|************************************************************************************************|
			vcCnxInitServices = Lookup(CnxInitServices, CustAccountNo, xgCnxAccountNo)
			|Capture the initial services for this account...
			if (CustDateEntered = lwRepStartDate to lwRepEndDate) then

				vlHP = 0
				vlMP = 0
				vlGP = 0
				vlBC = 0
				vlGas = 0
				vlElec = 0
				vlCBCard = 0

				if Mid(vcCnxInitServices, 5, 1) <> "0", "" then
					|BroadCall...
					vlBC = 1
				else
					|Non-BroadCall...
					if Mid(vcCnxInitServices, 1, 1) <> "0", "" then
						vlHP = 1
					end if
					if Mid(vcCnxInitServices, 4, 1) <> "0", "" then
						vlGP = 1
					end if
				end if
				|Other services: Mobile, Gas, Electric...
				if Mid(vcCnxInitServices, 3, 1) <> "0", "" then
					vlMP = 1
				end if
				if Mid(vcCnxInitServices, 10, 1) <> "0", "" then
					vlGas = 1
				end if
				if Mid(vcCnxInitServices, 11, 1) <> "0", "" then
					vlElec = 1
				end if
				if Mid(vcCnxInitServices, 15, 1) <> "0", "" then
					vlCBCard = 1
				end if
			end if
			|************************************************************************************************|

			if vcSalesType = "ID Pure Sale" and (CustDateEntered = lwRepStartDate to lwRepEndDate) then
			
				if vlCancelled = false then
					vnQty[2] +=1
				end if
				
				|******************************************************************************|
				|Check for non-cancelled ID PureSale Customers signed up in month...
				|if vlCancelled = false and CustBillingGroup = 3 then
				if CustBillingGroup = 3 then

					|vcCnxInitServices = Lookup(CnxInitServices, CustAccountNo, xgCnxAccountNo)
						
					vnHP = 0
					vnMP = 0
					vnGP = 0
					vnBC = 0
					vnGas = 0
					vnElec = 0
					vnCBCard = 0
					
					vnAccounts +=1
					
					vnInitCustomer[1][vlCancelled + 1] +=1
					
					if Mid(vcCnxInitServices, 5, 1) <> "0", "" then
						|BroadCall...
						vnCounter[vlCancelled + 1] +=3
						vnBC[vlCancelled + 1] = 2
						vnInitCustomer[4][vlCancelled + 1] +=1
					else
						|Non-BroadCall...
						if Mid(vcCnxInitServices, 1, 1) <> "0", "" then
							vnCounter[vlCancelled + 1] +=2
							vnHP[vlCancelled + 1] = 1
							vnInitCustomer[2][vlCancelled + 1] +=1
						end if
						if Mid(vcCnxInitServices, 4, 1) <> "0", "" then
							vnCounter[vlCancelled + 1] +=1
							vnGP[vlCancelled + 1] = 1
							vnInitCustomer[3][vlCancelled + 1] +=1
						end if
					end if

					|Other services: Mobile, Gas, Electric...
					if Mid(vcCnxInitServices, 3, 1) <> "0", "" then
						vnCounter[vlCancelled + 1] +=1
						vnMP[vlCancelled + 1] = 1
						vnInitCustomer[5][vlCancelled + 1] +=1
					end if
					if Mid(vcCnxInitServices, 10, 1) <> "0", "" then
						vnCounter[vlCancelled + 1] +=1
						vnGas[vlCancelled + 1] = 1
						vnInitCustomer[6][vlCancelled + 1] +=1
					end if
					if Mid(vcCnxInitServices, 11, 1) <> "0", "" then
						vnCounter[vlCancelled + 1] +=1
						vnElec[vlCancelled + 1] = 1
						vnInitCustomer[7][vlCancelled + 1] +=1
					end if
					if Mid(vcCnxInitServices, 15, 1) <> "0", "" then
						vnCounter[vlCancelled + 1] +=1
						vnCBCard[vlCancelled + 1] = 1
						vnInitCustomer[8][vlCancelled + 1] +=1
					end if

					vnTotalServices[1] = (vnHP[1] + vnMP[1] + vnGP[1] + vnBC[1] + vnGas[1] + vnElec[1])
					
					|Get number of non-query Customers with 4+ services as %
					if vlCancelled = false then
						if vlQuery = false then
							vnGoldCusts[1] +=1
							if vnTotalServices[1] >= 4 then
								vnGoldCusts[2] +=1
							end if
						end if
					end if
					
					switch vnTotalServices[1]
						case 1
							vnInitServices[1][vlCancelled + 1] +=1
						case 2
							vnInitServices[2][vlCancelled + 1] +=1
						case 3
							vnInitServices[3][vlCancelled + 1] +=1
						case 4
							vnInitServices[4][vlCancelled + 1] +=1
						case 5
							vnInitServices[5][vlCancelled + 1] +=1
						default
							if Left(vcCnxInitServices, 15) = "000000000000000" then
								vnInitServices[6][vlCancelled + 1] +=1
							else
								vnInitServices[7][vlCancelled + 1] +=1
							end if
					end switch
					
				end if
				|******************************************************************************|
				
			end if

			|******************************************************************************|
			|Get the Sales Team and 00Which sign-up numbers for period...
			if (vcSalesType = "Sales Team", "00Which") and (CustDateEntered = lwRepStartDate to lwRepEndDate) then	|and vlCancelled = false then
				vnQty[27] +=1
				|Count core services taken...
				|vnQty[33]+= (vlHP + vlMP + vlGP + (vlBC * 2) + vlGas + vlElec)
				vnQty[33]+= ((vlHP * 2) + vlMP + vlGP + (vlBC * 3) + vlGas + vlElec)
			|Get the New Occupier sign-up numbers for period...
			elseif (vcSalesType = "New Occupier", "HomeMove") and (CustDateEntered = lwRepStartDate to lwRepEndDate) then	|and vlCancelled = false then
				vnQty[28] +=1
				|Count core services taken...
				|vnQty[29]+= (vlHP + vlMP + vlGP + (vlBC * 2) + vlGas + vlElec)
				|vnQty[29]+= ((vlHP * 2) + vlMP + vlGP + (vlBC * 3) + vlGas + vlElec + vlCBCard)
			|Get Partner Pure sales...
			elseif (vcSalesType = "ID Pure Sale") and (CustDateEntered = lwRepStartDate to lwRepEndDate) then	|and vlCancelled = false then
				vnQty[58]+=1
				|Count core services taken...
				|vnQty[32]+= (vlHP + vlMP + vlGP + (vlBC * 2) + vlGas + vlElec)
				vnQty[32]+= ((vlHP * 2) + vlMP + vlGP + (vlBC * 3) + vlGas + vlElec)
				|Count cancelled core services...
				if vlCancelled = true then
					vnQty[34]+= ((vlHP * 2) + vlMP + vlGP + (vlBC * 3) + vlGas + vlElec)
				end if
			|Other sales...
			elseif (CustDateEntered = lwRepStartDate to lwRepEndDate) then
				vnQty[29] +=1
			end if
			
			|Get the total number of Customer account applications for the given period...
			if (CustDateEntered = lwRepStartDate to lwRepEndDate) then
				vnQty[54] +=1
				|Count queries in period...
				if vlQuery = true then
					vnQty[59]+=1
				end if
				|Count cancellations in period...
				if vlCancelled = true then
					vnQty[60]+=1
				end if
			end if
			
			|******************************************************************************|
			
			|Count Customers live in period...
			if CustLiveDate = lwRepStartDate to lwRepEndDate then
				vnQty[3] +=1
			end if
			
			|Count Customers lapsed in period...
			|if CustEndDate = DmyAdd(lwRepStartDate, -1) to DmyAdd(lwRepEndDate, -1) then
			if CustEndDate = lwRepStartDate to lwRepEndDate then
				vnQty[4] +=1
				
				|Cancelled account in cooling off / change of mind...
				|if ((CustName contains "*") > 0 or UpperCase(Left(CustName, 4)) = "CANC" and CustLiveDate = '') or CustLiveDate = CustEndDate then
				if vlCancelled = true then
					vnQty[30] +=1
				|"Standard" lapsed account...
				else
					vnQty[31] +=1
				end if
				
			end if
			
			vnQty[5] = 0	|set later on...
			
			|Capture Customer account number...
			vsCustAccountNo = CustAccountNo
			vnGrp = CustBillingGroup
			vdCustEndDate = CustEndDate

			vlHP = 0
			vlMP = 0
			vlGP = 0
			vlBC = 0
			vlGas = 0
			vlElec = 0
			vlCBCard = 0
			
			subtable CLI
				SetIndex xcCLIServiceType
				FirstRecord
				while SysError = 0
					d+=1
					|New WLR landline records...
					if CLILiveDate <> '' and CLILiveDate <= lwRepEndDate and (CLIWLRDate = lwRepStartDate to lwRepEndDate) and CLIServiceType = "01" and (CLIServiceLvl contains ".IP") = 0 then
						vnServices[7][1] +=1
						vnQty[6] +=1
						|print vsCustAccountNo &","& CLINumber &","& CLILiveDate &","& CLIEndDate &","& CLIWLRDate &","& CLIServiceLvl &","& CLIServiceType &","& vnGrp
					end if
					
					|New records...
					if (CLILiveDate = lwRepStartDate to lwRepEndDate) and CLILiveDate <> '' and CLILiveDate <> CLIEndDate then
						if (CLIServiceLvl contains ".IP") = 0 then
							vnServices[CLIServiceType][1] +=1
							vnQty[6] +=1
						end if
						switch CLIServiceType
							case "01"
								if (CLIServiceLvl contains ".IP") > 0 then
									|Skip...
									if (CLIServiceLvl contains ".IP2") > 0 then
										vnServices[6][1] +=2
										vnQty[6] +=2
									else
										vnServices[6][1] +=1
										vnQty[6] +=1
									end if
								end if
							case "05"
								|vnQty[6] +=3
								if (CLIServiceLvl contains ".IP") > 0 then
									|Skip...
									if (CLIServiceLvl contains ".IP2") > 0 then
										vnServices[6][1] +=2
										vnQty[6] +=2
									else
										vnServices[6][1] +=1
										vnQty[6] +=1
									end if
								end if
							case "15"
								if (CLIServiceLvl contains ".YP") > 0 then
									vnServices[15][1] +=1
									vnQty[6] +=1
								end if
								|vnQty[6] +=1
							default
								|vnQty[6] +=1
						end switch
					end if

					|Lapsed records...
					|if (CLIEndDate = DmyAdd(lwRepStartDate, -1) to DmyAdd(lwRepEndDate,-1)) and CLILiveDate <> '' and CLILiveDate <> CLIEndDate then
					if (CLIEndDate = lwRepStartDate to lwRepEndDate) and CLILiveDate <> '' and CLILiveDate <> CLIEndDate then
						if (CLIServiceLvl contains ".IP") = 0 then
							vnServices[CLIServiceType][2] +=1
							if vlCancelled = true then
								vnServices[CLIServiceType][5] +=1
							end if
							vnQty[7] +=1
						end if
						switch CLIServiceType
							case "01"
								if (CLIServiceLvl contains ".IP") > 0 then
									|Skip...
									if (CLIServiceLvl contains ".IP2") > 0 then
										vnServices[6][2] +=2
										if vlCancelled = true then
											vnServices[6][5] +=1
										end if
										vnQty[7] +=2
									else
										vnServices[6][2] +=1
										if vlCancelled = true then
											vnServices[6][5] +=1
										end if
										vnQty[7] +=1
									end if
								else
									if CLIWLRDate <> '' and CLIWLRDate <= lwRepEndDate and (CLIServiceLvl contains ".IP") = 0 then
										|vnQty[7] +=2
										vnServices[7][2] +=1
										if vlCancelled = true then
											vnServices[7][5] +=1
										end if
										vnQty[7] +=1
									else
										|vnQty[7] +=1
									end if
								end if
							case "05"
								|vnQty[7] +=3
								if (CLIServiceLvl contains ".IP") > 0 then
									|Skip...
									if (CLIServiceLvl contains ".IP2") > 0 then
										vnServices[6][2] +=2
										if vlCancelled = true then
											vnServices[6][5] +=1
										end if
										vnQty[7] +=2
									else
										vnServices[6][2] +=1
										if vlCancelled = true then
											vnServices[6][5] +=1
										end if
										vnQty[7] +=1
									end if
								end if
							case "15"
								if (CLIServiceLvl contains ".YP") > 0 then
									vnServices[15][2] +=1
									if vlCancelled = true then
										vnServices[15][5] +=1
									end if
									vnQty[7] +=1
								end if
								|vnQty[7] +=3
								
							default
								|vnQty[7] +=1
						end switch
					end if
					

					|Base size...
					|if (CLIEndDate = '' or CLIEndDate > lwRepEndDate) and (CLILiveDate <= lwRepEndDate and CLILiveDate <> '') then
					if (CLIEndDate = '' or CLIEndDate >= lwRepEndDate) and (CLILiveDate <= lwRepEndDate and CLILiveDate <> '') and CLILiveDate <> CLIEndDate then
						if (CLIServiceLvl contains ".IP") = 0 then
							vnServices[CLIServiceType][3] +=1
							vnQty[9] +=1
						end if
						switch CLIServiceType
							case "01"
								vlHP = true
								if (CLIServiceLvl contains ".IP") > 0 then
									if (CLIServiceLvl contains ".IP2") > 0 then
										vnServices[6][3] +=2
										vnQty[9] +=2
									else
										vnServices[6][3] +=1
										vnQty[9] +=1
									end if
								else
									if CLIWLRDate <> '' and CLIWLRDate <= lwRepEndDate and (CLIServiceLvl contains ".IP") = 0 then
										vnServices[7][3] +=1
										vnQty[9] +=1
									end if
								end if
								vlTelephony = true
							case "02"
								vlTelephony = true
							case "03"
								vlMP = true
								vlTelephony = true
							case "04"
								vlGP = true
								vlTelephony = true
							case "05"
								if (CLIServiceLvl contains ".IP") > 0 then
									if (CLIServiceLvl contains ".IP2") > 0 then
										vnServices[6][3] +=2
										vnQty[9] +=2
									else
										vnServices[6][3] +=1
										vnQty[9] +=1
									end if
									vlHP = true
								else
									vlHP = true
									vlGP = true
								end if
								vlTelephony = true
							case "10"
								vnNRG[1] +=1
								|Report on PPM...
								if (CLIServiceLvl contains ".MP.") > 0 then
									vnPPM[1] +=1
								end if
								vlGas = true
								vlNRG = true
							case "11"
								vnNRG[2] +=1
								|Report on PPM...
								if (CLIServiceLvl contains ".MP.") > 0 then
									vnPPM[2] +=1
								end if
								vlElec = true
								vlNRG = true
							case "15"
								if (CLIServiceLvl contains ".YP") > 0 then
									vnServices[CLIServiceType][3] +=1
									vnQty[9] +=1
								end if
								vlCBCard = true
							default
							
						end switch
					end if

					|Get pending services...
					|if CLILiveDate > lwRepEndDate and CLILiveDate <> '' and CLIEndDate = '' and vdCustEndDate = '' and CLILiveDate <> CLIEndDate then
					if CLILiveDate > lwRepEndDate and CLILiveDate <> '' and CLILiveDate <> CLIEndDate then
					
						switch CLIServiceType
							case "01"
								if (CLIServiceLvl contains ".IP") > 0 then
									vnServices[6][4] +=1
									vnQty[9] +=1
									if (CLIServiceLvl contains ".IP2") > 0 then
										vnServices[6][4] +=1
										vnQty[9] +=1
									end if
								else
									vnServices[1][4] +=1
									vnQty[9] +=1
									
									if vlDebug = true then
										print "SP" &","& vsCustAccountNo &","& vnGrp &","& vdCustEndDate &","& \
										CLINumber &","& CLILiveDate &","& CLIEndDate &","& CLIWLRDate &","& CLIServiceLvl &","& CLIServiceType
									end if
									
									if (CLIServiceLvl contains ".W") > 0 and CLIWLRDate <> '' then
										vnServices[7][4] +=1
										vnQty[9] +=1
										
										if vlDebug = true then
											print "WLR" &","& vsCustAccountNo &","& vnGrp &","& vdCustEndDate &","& \
											CLINumber &","& CLILiveDate &","& CLIEndDate &","& CLIWLRDate &","& CLIServiceLvl &","& CLIServiceType
										end if
										
									end if
								end if
							case "02"
								vnServices[2][4] +=1
								vnQty[9] +=1
							case "03"
								vnServices[3][4] +=1
								vnQty[9] +=1
							case "04"
								vnServices[4][4] +=1
								vnQty[9] +=1
							case "05"
								if (CLIServiceLvl contains ".IP") > 0 then
									vnServices[6][4] +=1
									vnQty[9] +=1
									if (CLIServiceLvl contains ".IP2") > 0 then
										vnServices[6][4] +=1
										vnQty[9] +=1
									end if
								else
									vnServices[5][4] +=1
									vnQty[9] +=1
									
									if vlDebug = true then
										print "BC" &","& vsCustAccountNo &","& vnGrp &","& vdCustEndDate &","& \
										CLINumber &","& CLILiveDate &","& CLIEndDate &","& CLIWLRDate &","& CLIServiceLvl &","& CLIServiceType
									end if
									
								end if
							case "10"
								vnServices[10][4] +=1
								vnQty[9] +=1
							case "11"
								vnServices[11][4] +=1
								vnQty[9] +=1
							case "15"
								if (CLIServiceLvl contains ".YP") > 0 then
									vnServices[15][4] +=2
									vnQty[9] +=2

									if vlDebug = true then
										print "CBC x 2" &","& vsCustAccountNo &","& vnGrp &","& vdCustEndDate &","& \
										CLINumber &","& CLILiveDate &","& CLIEndDate &","& CLIWLRDate &","& CLIServiceLvl &","& CLIServiceType
									end if
								else
									vnServices[15][4] +=1
									vnQty[9] +=1
									
									if vlDebug = true then
										print "CBC x 1" &","& vsCustAccountNo &","& vnGrp &","& vdCustEndDate &","& \
										CLINumber &","& CLILiveDate &","& CLIEndDate &","& CLIWLRDate &","& CLIServiceLvl &","& CLIServiceType
									end if
									
								end if
							default
							
						end switch
					end if

					NextRecord
				end while
			end subtable

					
			vnQty[8] = 0	|set later on...
			
			|Look for pending services...
			|if vdCustEndDate = '' then
			|if CustEndDate = '' and (vcCnxConnQueries <> "Q") then
			|if (CustEndDate = '' and CustLiveDate <> '') or (CustEndDate = '' and CustLiveDate = '' and vcCnxConnQueries <> "Q") then
			if (CustEndDate = '' and CustLiveDate <> '') or (CustEndDate = '' and vlQuery = false) and vlCancelled = false then
			
				subtable Connect
					SetIndex xgCnxAccountNo
					FindRecord eq, vsCustAccountNo
					if SysError = 0 then
						subtable CnxSP
							SetIndex xcCnxSPCLI
							FirstRecord
							while SysError = 0
								if CnxSPDateEntered >= lwRepStartDate and CnxSPDateToBill = '' then
									|vnNewAppSP +=1
									vnServices[1][4] +=1
									vnQty[9] +=1
									
									if vlDebug = true then
										print "SP" &","& vsCustAccountNo &","& vnGrp &","& vdCustEndDate &","& \
										CnxSPCLI &","& CnxSPDateEntered &","& CnxSPDateToBill &","& CnxSPWLRType &","& "" &","& "CnxSP"
									end if
									
									if UpperCase(Left(CnxSPWLRType, 1)) = "W" then
										|vnNewAppWLR +=1
										vnServices[7][4] +=1
										vnQty[9] +=1
										
										if vlDebug = true then
											print "WLR" &","& vsCustAccountNo &","& vnGrp &","& vdCustEndDate &","& \
											CnxSPCLI &","& CnxSPDateEntered &","& CnxSPDateToBill &","& CnxSPWLRType &","& "" &","& "CnxSP"
										end if
										
									end if
								end if
								NextRecord
							end while
						end subtable
					
						subtable CnxMy8
							SetIndex xcCnxMy8CLI
							FirstRecord
							while SysError = 0
								if CnxMy8DateEntere >= lwRepStartDate and CnxMy8DateToBill = '' then
									|vnNewAppMy8 +=1
									vnServices[2][4] +=1
									vnQty[9] +=1
								end if
								NextRecord
							end while
						end subtable
					
						subtable CnxMobil
							SetIndex xcCnxMobCLI
							FirstRecord
							while SysError = 0
								if CnxMobDateEntrd >= lwRepStartDate and (UpperCase(Left(CnxMobPackageNo, 1)) <> "C", "X") and CnxMobDateToBill = '' then
									|vnNewAppMob +=1
									vnServices[3][4] +=1
									vnQty[9] +=1
								end if
								NextRecord
							end while
						end subtable

						subtable CnxGP
							SetIndex xcCnxGPCLI
							FirstRecord
							while SysError = 0
								if CnxGPDateEntered >= lwRepStartDate and CnxGPDateToBill = '' then
									|vnNewAppGP +=1
									vnServices[4][4] +=1
									vnQty[9] +=1
								end if
								NextRecord
							end while
						end subtable
					
						subtable CnxIP
							SetIndex xcCnxIPCLI
							FirstRecord
							while SysError = 0
								if CnxIPDateEntered >= lwRepStartDate and CnxIPDateToBill = '' then
									|vnNewAppIP +=1
									vnServices[6][4] +=1
									vnQty[9] +=1
									if CnxIPSecondLine = true then
										|vnNewAppIP +=1
										vnServices[6][4] +=1
										vnQty[9] +=1
									end if
								end if
								NextRecord
							end while
						end subtable
						
						subtable CnxBC
							SetIndex xcCnxBCCLI
							FirstRecord
							while SysError = 0
								if CnxBCDateEntered >= lwRepStartDate and CnxBCDateToBill = '' and (CnxBCEnteredBy <> "BC0000", "BC0501") then
									|Added - GK - 04-05-2017 - this checks if the record is NOT entered by an "01" to "05" migration...
									if (CnxBCEnteredBy <> "GN0356", "GN0357", "GN0353") then
										|vnNewAppBC +=1
										vnServices[5][4] +=1
										vnQty[9] +=1
										
										if vlDebug = true then
											print "BC" &","& vsCustAccountNo &","& vnGrp &","& vdCustEndDate &","& \
											CnxBCCLI &","& CnxBCDateEntered &","& CnxBCDateToBill &","& CnxBCEnteredBy &","& "" &","& "CnxBC"
										end if
										
									else
										|Just increment the Broadband service...
										|vnNewAppGP +=1
										vnServices[4][4] +=1
										vnQty[9] +=1
									end if
								end if
								NextRecord
							end while
						end subtable

						subtable CnxCard
							SetIndex xcCnxCAccNo
							FirstRecord
							while SysError = 0
								if CnxCDateEntered >= lwRepStartDate and CnxCDateToBill = '' then
									|vnNewAppCard +=1
									if CnxCNameOnCard2 <> "" then
										|vnNewAppCard +=1
										vnServices[15][4] +=2
										vnQty[9] +=2

										if vlDebug = true then
											print "CBC x 2" &","& vsCustAccountNo &","& vnGrp &","& vdCustEndDate &","& \
											CnxCAccNo &","& CnxCDateEntered&","& CnxCDateToBill&","& CnxCNameOnCard2 &","& "" &","& "CnxCard"
										end if
										
									else
										vnServices[15][4] +=1
										vnQty[9] +=1
										
										if vlDebug = true then
											print "CBC x 1" &","& vsCustAccountNo &","& vnGrp &","& vdCustEndDate &","& \
											CnxCAccNo &","& CnxCDateEntered&","& CnxCDateToBill&","& CnxCNameOnCard2 &","& "" &","& "CnxCard"
										end if
									
									end if
								end if
								NextRecord
							end while
						end subtable
						

						|Added - GK - 04-10-2013...
						subtable CnxBCV
							SetIndex xcCnxBCVDateEnt
							FirstRecord
							while SysError = 0
								if CnxBCVDateEntere >= lwRepStartDate and CnxBCVDateToBill = '' and CnxBCVEnteredBy <> "GN0355" then
									|vnNewAppSP +=1
									vnServices[1][4] +=1
									|vnNewAppWLR +=1
									vnServices[7][4] +=1
									vnQty[9] +=2
									
									if vlDebug = true then
										print "SP+WLR" &","& vsCustAccountNo &","& vnGrp &","& vdCustEndDate &","& \
										CnxBCVCLI &","& CnxBCVDateEntere &","& CnxBCVDateToBill &","& CnxBCVWLRType &","& "" &","& "CnxBCV"
									end if
									
								end if
								NextRecord
							end while
						end subtable

						subtable CnxWLR
							SetIndex xcCnxWLRCLINumbe
							FirstRecord
							while SysError = 0
								if CnxWLDateEntered >= lwRepStartDate and CnxWLLiveDate = '' then
									if (CnxWLServiceReq contains "&BB") > 0 then
										|vnNewAppBC +=1
										vnServices[5][4] +=1
										vnQty[9] +=1
										
										if vlDebug = true then
											print "BC" &","& vsCustAccountNo &","& vnGrp &","& vdCustEndDate &","& \
											CnxWLCLINumber &","& CnxWLDateEntered &","& CnxWLEnteredBy &","& CnxWLServiceReq &","& "" &","& "CnxWLR"
										end if
										
									else
										|vnNewAppSP +=1
										vnServices[1][4] +=1
										|vnNewAppWLR +=1
										vnServices[7][4] +=1
										vnQty[9] +=2
										
										if vlDebug = true then
											print "SP+WLR" &","& vsCustAccountNo &","& vnGrp &","& vdCustEndDate &","& \
											CnxWLCLINumber &","& CnxWLDateEntered &","& CnxWLLiveDate &","& CnxWLWLRType &","& "" &","& "CnxWLR"
										end if
										
									end if
								end if
								NextRecord
							end while
						end subtable
						
					end if
				end subtable
			
			end if


			|Added - GK - 29-01-2009 - New code to check on pending energy services...
			|Check open GN0220 comments...
			Subtable Comms
				SetIndex xcComProbCode
				FindRecord ge, "GN0220", DmyAdd(lwRepEndDate, -60)
				While SysError = 0 and ComProbCode = "GN0220"
					|Modified - GK - 08-10-2013 - to consider / skip the "QUERY" and "REFERRED TO SALES" options...
					if ComStatus = 2 and (UpperCase(Left(ComAdditional1,5)) <> "CANCE", "QUERY", "REFER") then
						If ComAdditional3 <> "" then
							|Gas...
							|vnNewAppGas +=1
							vnServices[10][4] +=1
							vnQty[9] +=1
						end if
						If ComAdditional8 <> "" then
							|Electricity...
							|vnNewAppElec +=1
							vnServices[11][4] +=1
							vnQty[9] +=1
						end if
					end if
					NextRecord
				End While
				
				|Look for Customers that moved home in the date range period...
				if vcSalesType <> ("HomeMove", "New Occupier") then
					SetIndex xcComProbCode
					FindRecord ge, "HM0000", lwRepStartDate
					while SysError = 0 and ComProbCode = "HM0000" and ComDate <= lwRepEndDate
						if ComStatus <> 7 then
							vnQty[55] +=1
						end if
						NextRecord
					end while
				end if
			End Subtable
			
			|Now check Gas table...
			subtable Gas
				SetIndex xgGCustAccountNo
				FindRecord eq, vsCustAccountNo
				while SysError = 0 and GCustAccountNo = vsCustAccountNo
					if (UpperCase(GStatus) = "TO BE UPLOADED", "IN PROGRESS", "TO OPUS") and (GDateEntered >= DmyAdd(lwRepEndDate, -60)) then
						if UpperCase(GStatus) = "IN PROGRESS" then
							if UpperCase(Left(GReference, 1)) = "G" then
								if Lookup(CustAccountNo, GReference, xgCLINumber) = vsCustAccountNo then
									|Do not count...
								else
									|Gas...
									|vnNewAppGas +=1
									vnServices[10][4] +=1
									vnQty[9] +=1
								end if
							elseif UpperCase(Left(GReference, 1)) = "E" then
								if Lookup(CustAccountNo, GReference, xgCLINumber) = vsCustAccountNo then
									|Do not count...
								else
									|Electricity...
									|vnNewAppElec +=1
									vnServices[11][4] +=1
									vnQty[9] +=1
								end if
							end if
						else
							if UpperCase(Left(GReference, 1)) = "G" then
								|Gas...
								|vnNewAppGas +=1
								vnServices[10][4] +=1
								vnQty[9] +=1
							elseif UpperCase(Left(GReference, 1)) = "E" then
								|Electricity...
								|vnNewAppElec +=1
								vnServices[11][4] +=1
								vnQty[9] +=1
							end if
						end if
					end if
					NextRecord
				end while
			end subtable
			
			|Is account in debt?...	
			if CustOutstanding > 10 then
				vcDebt = "Yes"
			else
				vcDebt = "No"
			end if

|*
			|Added -GK - 02-02-2007 - to bring into line with Customer Analysis criteria...
			if CustEndDate = '' and CustLiveDate <> '' then
			
				|PUBLISH:BIM-919 28-06-2018 GK - changed as part of KPI project...
				if (CustLiveDate <> '' and CustLiveDate <= lwRepEndDate) and (CustEndDate = '' or CustEndDate > lwRepEndDate) then

*|

			|Get 4+ Core Service UWDC Customer stats...
			if CustBillingGroup = 3 then
				|if CustLiveDate <> '' and CustEndDate = '' then
				if (CustLiveDate <> '' and CustLiveDate <= lwRepEndDate) and (CustEndDate = '' or CustEndDate >= lwRepEndDate) and CustLiveDate <> CustEndDate then
					vnGoldCustsBase[1] +=1
					|if CustEligibleSvs >= 4 then
					if Max((vlHP + vlGP + vlMP + vlGas + vlElec), CustEligibleSvs) >= 4 then
						vnGoldCustsBase[2] +=1
						|if CustEligibleSvs = 4 then
						if Max((vlHP + vlGP + vlMP + vlGas + vlElec), CustEligibleSvs) = 4 then
							vnGoldCustsBase[3] +=1
						else
							vnGoldCustsBase[4] +=1
						end if
					end if
					
					|Get base info stats for UWDC live Customers...
					|if (CustLiveDate <> '' and CustLiveDate <= lwRepEndDate) and (CustEndDate = '' or CustEndDate > lwRepEndDate) then
					|if (CustLiveDate <> '' and CustLiveDate <= lwRepEndDate) and (CustEndDate = '') then	|and vcCnxConnQueries <> "Q" then
					|if (CustLiveDate <> '' and CustLiveDate <= lwRepEndDate) and vcCnxConnQueries <> "Q" then
						vnInfoCustsBase[1] +=1
						if vcProperty = "Owner" then
							vnInfoCustsBase[2] +=1
						elseif vcProperty = "Tenant" then
							vnInfoCustsBase[3] +=1
						else
							vnInfoCustsBase[4] +=1
						end if
					|end if

					|if Mid(CustConnServices, 10, 2) = "", "00" then
					if vlNRG = false then
						vnInfoCustsBase[5] +=1
					end if
					|if Mid(CustConnServices, 1, 5) = "", "00000" then
					if vlTelephony = false then
						vnInfoCustsBase[6] +=1
					end if

					|Check if DD Customer...
					if CustPayMethod <> "D", "F", "1", "DS", "FS", "1S" then
						vnInfoCustsBase[8] +=1
					else
						vnInfoCustsBase[7] +=1
					end if

				end if
			end if
			
			|*	
			lpGetPropertyAcorn CustAccountNo, vcAcorn_1, vcAcorn_2, vcAcorn_3, vcAcorn_4
			
			subtable CLI
				SetIndex xcCLIServiceType
				FindRecord ge, "10"
				while SysError = 0 and CLIServiceType = "10", "11"
					if CLILiveDate <> '' and CLIEndDate = '' then
						if (CLIServiceLvl contains ".UPP") > 0 then
							vlPPM = true
						else
							vlCredit = true
						end if
					end if
					NextRecord
				end while
			end subtable
			
			if vlPPM = true and vlCredit = false then
				c+=1
				fileprint hnd[1], "PPM Only", CustAccountNo, vcProperty, vcPot, vcPureSale, vcCustomerType, \
				vcAcorn_1, vcAcorn_2, vcAcorn_3, vcAcorn_4, CustDateEntered, CustLiveDate, CustServiceLvl, CustOutstanding, \
				CustExecID, Lookup(ExName, CustExecID, xgExID), vcDebt
				
			elseif vlPPM = true and vlCredit = true then
				d+=1
				fileprint hnd[1], "PPM + Credit", CustAccountNo, vcProperty, vcPot, vcPureSale, vcCustomerType, \
				vcAcorn_1, vcAcorn_2, vcAcorn_3, vcAcorn_4, CustDateEntered, CustLiveDate, CustServiceLvl, CustOutstanding, \
				CustExecID, Lookup(ExName, CustExecID, xgExID), vcDebt
				
			end if
			*|
			
		end if

		if a mod 10000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e &  \
			"\nRunning KPI Report for period " & lwRepStartDate & " to " & lwRepEndDate, 0
		end if
		
		NextRecord
	end while
end subtable


|****************************************************************************|
|PUBLISH:BIM-718 03-10-2017 GK changes made as per request from Andrew Lindsay...
subtable Insuranc
	SetIndex xgInsCustAccNo
	FirstRecord
	while SysError = 0
		if UpperCase(InsPolStatus) = "TAKENUP" then
			vnHomeInsuranceCusts +=1
		end if
		ppMessage "Please wait while Home Insurance Customers are counted... " & vnHomeInsuranceCusts, 0
		NextRecord
	end while
end subtable
|****************************************************************************|

vnQty[5] = vnQty[3] - vnQty[4]

|Live in month...
vnQty[6] = vnServices[10][1] + \							|Gas
			vnServices[11][1] + \							|Electric
			vnServices[3][1] + \							|Mobile
			vnServices[15][1] + \							|CashBack Card
			vnServices[4][1] + vnServices[5][1] + \			|Broadband
			vnServices[1][1] + vnServices[6][1] + vnServices[2][1] + vnServices[5][1] + \	|Fixed Telephone (Calls & NGN)
			vnServices[7][1] + vnServices[5][1]				|Fixed Telephony (Line Rental)

|Left in month...
vnQty[7] = vnServices[10][2] + \							|Gas
			vnServices[11][2] + \							|Electric
			vnServices[3][2] + \							|Mobile
			vnServices[15][2] + \							|CashBack Card
			vnServices[4][2] + vnServices[5][2] + \			|Broadband
			vnServices[1][2] + vnServices[6][2] + vnServices[2][2] + vnServices[5][2] + \	|Fixed Telephone (Calls & NGN)
			vnServices[7][2] + vnServices[5][2]				|Fixed Telephony (Line Rental)

|Delta...
vnQty[8] = vnQty[6] - vnQty[7]

vnQty[9] = vnServices[10][3] + vnServices[10][4] + \				|Gas
			vnServices[11][3] + vnServices[11][4] + \				|Electric
			vnServices[3][3] + vnServices[3][4] + \					|Mobile
			vnServices[15][3] + vnServices[15][4] + \				|CashBack Card
			vnServices[4][3] + vnServices[4][4] + vnServices[5][3] + vnServices[5][4] + \			|Broadband
			vnServices[1][3] + vnServices[1][4] + vnServices[6][3] + vnServices[6][4] + vnServices[2][3] + vnServices[2][4] + vnServices[5][3] + vnServices[5][4] + \	|Fixed Telephone (Calls & NGN)
			vnServices[7][3] + vnServices[7][4] + vnServices[5][3] + vnServices[5][4]				|Fixed Telephony (Line Rental)


vnQty[10] = Str(((vnInitCustomer[7][1] / vnInitCustomer[1][1]) * 100),,2,1) & "%"		|Electric as %
vnQty[11] = Str(((vnInitCustomer[6][1] / vnInitCustomer[1][1]) * 100),,2,1) & "%"		|Gas as %
vnQty[12] = Str(((vnInitCustomer[4][1] / vnInitCustomer[1][1]) * 100),,2,1) & "%"		|BroadCall as %
vnQty[13] = Str(((vnInitCustomer[3][1] / vnInitCustomer[1][1]) * 100),,2,1) & "%"		|Internet as %
vnQty[14] = Str(((vnInitCustomer[5][1] / vnInitCustomer[1][1]) * 100),,2,1) & "%"		|Mobile as %
vnQty[15] = Str(((vnInitCustomer[2][1] / vnInitCustomer[1][1]) * 100),,2,1) & "%"		|Landline as %
vnQty[16] = Str(((vnInitCustomer[8][1] / vnInitCustomer[1][1]) * 100),,2,1) & "%"		|CashBack as %

vnQty[17] = Str(((vnGoldCustsBase[2] / vnGoldCustsBase[1]) * 100),,2,1) & "%"			|% of UWDC base with 4+ core services

vnQty[18] = Str(((vnGoldCusts[2] / vnGoldCusts[1]) * 100),,2,1) & "&"				|% of 4+ Customers (non-query ID PureSales)

vnQty[19] = vnGoldCustsBase[3]		|# of UWDC base with 4 core services
vnQty[20] = vnGoldCustsBase[4]		|# of UWDC base with 5 core services

vnQty[21] = Str(((vnInfoCustsBase[6] / vnGoldCustsBase[1]) * 100),,2,1) & "%"		|% of UWDC base without telephony
vnQty[22] = Str(((vnInfoCustsBase[5] / vnGoldCustsBase[1]) * 100),,2,1) & "%"		|% of UWDC base without energy

vnQty[23] = Str(((vnInfoCustsBase[2] / vnInfoCustsBase[1]) * 100),,2,1) & "%"		|% of UWDC base that are home owners
vnQty[24] = Str(((vnInfoCustsBase[3] / vnInfoCustsBase[1]) * 100),,2,1) & "%"		|% of UWDC base that are tenants
|vnQty[25] = Str(((vnInfoCustsBase[4] / vnInfoCustsBase[1]) * 100),,2,1) & "%"		|% of UWDC base that are unknown
vnQty[25] = Str((100 - vnQty[23] - vnQty[24]),,2,1) & "%"							|% of UWDC base that are unknown

vnQty[26] = Str(((vnInfoCustsBase[7] / vnGoldCustsBase[1]) * 100),,2,1) & "%"		|% of UWDC base that are DD payers

|*
vnQty[32] = vnCounter[1]
vnQty[34] = vnCounter[2]
*|

|*
|Left in month in "cooling off"...
vnQty[34] = vnServices[10][5] + \							|Gas
			vnServices[11][5] + \							|Electric
			vnServices[3][5] + \							|Mobile
			vnServices[15][5] + \							|CashBack Card
			vnServices[4][5] + vnServices[5][5] + \			|Broadband
			vnServices[1][5] + vnServices[6][5] + vnServices[2][5] + vnServices[5][5] + \	|Fixed Telephone (Calls & NGN)
			vnServices[7][5] + vnServices[5][5]				|Fixed Telephony (Line Rental)
*|

|Left in month "other"...
|vnQty[35] = vnQty[7] - vnQty[34]

|Live and pending base at period end by service...
vnQty[36] = vnServices[11][3] + vnServices[11][4]			|Electric
vnQty[37] = vnServices[10][3] + vnServices[10][4]			|Gas
vnQty[38] = vnServices[1][3] + vnServices[1][4] + vnServices[6][3] + vnServices[6][4] + vnServices[2][3] + vnServices[2][4] + vnServices[5][3] + vnServices[5][4]	|Fixed Telephone (Calls & NGN)
vnQty[39] = vnServices[7][3] + vnServices[7][4] + vnServices[5][3] + vnServices[5][4]				|Fixed Telephony (Line Rental)
vnQty[40] = vnServices[4][3] + vnServices[4][4] + vnServices[5][3] + vnServices[5][4]				|Broadband
vnQty[41] = vnServices[3][3] + vnServices[3][4]				|Mobile
vnQty[42] = vnServices[15][3] + vnServices[15][4]			|CashBack Card
vnQty[43] = vnHomeInsuranceCusts							|Home insurance
vnQty[44] = vnQty[9] + vnQty[43]							|Total Services (including pending)

|Live base at period end by service...
vnQty[45] = vnServices[11][3]																|Electric
vnQty[46] = vnServices[10][3]																|Gas
vnQty[47] = vnServices[1][3] + vnServices[6][3] + vnServices[2][3] + vnServices[5][3]		|Fixed Telephone (Calls & NGN)
vnQty[48] = vnServices[7][3] + vnServices[5][3]												|Fixed Telephony (Line Rental)
vnQty[49] = vnServices[4][3] + vnServices[5][3]												|Broadband
vnQty[50] = vnServices[3][3]																|Mobile
vnQty[51] = vnServices[15][3]																|CashBack card

vnQty[52] = vnServices[10][3] + \							|Gas
			vnServices[11][3] + \							|Electric
			vnServices[3][3] + \							|Mobile
			vnServices[15][3] + \							|CashBack Card
			vnServices[4][3] + vnServices[5][3] + \			|Broadband
			vnServices[1][3] + vnServices[6][3] + vnServices[2][3] + vnServices[5][3] + \	|Fixed Telephone (Calls & NGN)
			vnServices[7][3] + vnServices[5][3]				|Fixed Telephony (Line Rental)

vnQty[53] = vnQty[56] + vnQty[57]

for i = 1 to 60
	e+=1
	fileprint hnd[1], lwRepEndDate, "A_" & Right("0" & i, 2), vcKPI_Description[1][i], vnQty[i], vcKPI_Description[2][i], vcKPI_Description[3][i]
	
	if vlFixFile = true then
		switch i
			case 27 to 34
				fileprint hnd[2], lwRepEndDate, "A_" & Right("0" & i, 2), vcKPI_Description[1][i], vnQty[i], vcKPI_Description[2][i], vcKPI_Description[3][i]
			case 53 to 60
				fileprint hnd[2], lwRepEndDate, "A_" & Right("0" & i, 2), vcKPI_Description[1][i], vnQty[i], vcKPI_Description[2][i], vcKPI_Description[3][i]
			default
			
		end switch
	end if
next i

|*
fileprint hnd[1], ""
fileprint hnd[1], ""
fileprint hnd[1], ""
fileprint hnd[1], "For period: " & lwRepStartDate & " to " & lwRepEndDate
fileprint hnd[1], "Status" &","& "Landline" &","& "WLR" &","& "NGN" &","& "Mobile" &","& "Internet" &","& "Broadcall" &","& "Internet Phone" &","& "Gas" &","& "Electric" &","& "Cashback Card"
fileprint hnd[1], "Live" &","& vnServices[1][1] &","& vnServices[7][1] &","& vnServices[2][1] &","& vnServices[3][1] &","& vnServices[4][1] &","& vnServices[5][1] &","& vnServices[6][1] &","& vnServices[10][1] &","& vnServices[11][1] &","& vnServices[15][1]
fileprint hnd[1], "Dead" &","& vnServices[1][2] &","& vnServices[7][2] &","& vnServices[2][2] &","& vnServices[3][2] &","& vnServices[4][2] &","& vnServices[5][2] &","& vnServices[6][2] &","& vnServices[10][2] &","& vnServices[11][2] &","& vnServices[15][2]
fileprint hnd[1], "Total" &","& vnServices[1][3] &","& vnServices[7][3] &","& vnServices[2][3] &","& vnServices[3][3] &","& vnServices[4][3] &","& vnServices[5][3] &","& vnServices[6][3] &","& vnServices[10][3] &","& vnServices[11][3] &","& vnServices[15][3]
fileprint hnd[1], "Pending" &","& vnServices[1][4] &","& vnServices[7][4] &","& vnServices[2][4] &","& vnServices[3][4] &","& vnServices[4][4] &","& vnServices[5][4] &","& vnServices[6][4] &","& vnServices[10][4] &","& vnServices[11][4] &","& vnServices[15][4]
*|

FileClose hnd[1]
FileClose hnd[2]
FileCloseAll

print "Finish: " & Now
print "Total UWDC at " & lwRepEndDate & ": " & vnInfoCustsBase[1]

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

|*********************************************************************************************|

procedure lpGetPropertyAcorn string sAccount, string sAcorn_1, string sAcorn_2, string sAcorn_3, string sAcorn_4

	sAcorn_1 = ""
	sAcorn_2 = ""
	sAcorn_3 = ""
	sAcorn_4 = ""
	
	subtable Customer
		SetIndex xgCustAccountNo
		FindRecord eq, sAccount
		if SysError = 0 then
			|Get Acorn Reference...			
			ppCLIServiceLvlGet CustServiceLvl, ".AR", sAcorn_1
			sAcorn_1 = Right(sAcorn_1, 2)
			sAcorn_2 = Lookup(PVDescription, MakeKey(84, sAcorn_1), xgPVPropertyID)
			sAcorn_3 = Lookup(PVValue, MakeKey(84, sAcorn_1), xgPVPropertyID)
			sAcorn_4 = Lookup(PVAdditional, MakeKey(84, sAcorn_1), xgPVPropertyID)
		end if
	end subtable

end procedure

|*********************************************************************************************|

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	07-06-2018
Date modified:	07-06-2018
Request ID:		BIM-1122
Requested by:	Michael Fazel / Owen Hillebrand
Notes:			Method to take a list of Partners that are Daffodil fitters 
				and append extra address details as per request from KPMG...

***********************************************************************|

number a, b, c, d, e
handle hnd[2]
string vcAccount, vcExID
number vnCounter[10]
string vcTemp[100], vcSysFileName
string vcStatus[20]
number vnChange
string vcGrp, vcJoined

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*****************************************************************|

|Define output file...
vcSysFilename = LOC & "Daffi-Fitters_KPMG-20180607-out.csv"
FileOpen vcSysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", vcSysFilename
	exit method
end if

|*****************************************************************|

|Define input file...
SysFilename = "\\It-nas001\share\Billdata\GK\Logs\Daffi-Fitters_KPMG-20180607.csv"
FileOpen SysFilename, streamreadonly, hnd[2]
if SysError  then
	Alert "Failed to open file", SysFilename
	exit method
end if

|*****************************************************************|
|Load & Print Header 1...

fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8]

fileprint hnd[1], vcTemp[1], vcTemp[2], vcTemp[3], "ExAddress1", "ExAddress2", "ExAddress3", "ExAddress4", "ExAddress5", "ExPostcode"

fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8]

|*****************************************************************|


while SysError <> 4
	a+=1
	if Len(vcTemp[3]) < 6 then
		
		if Len(vcTemp[3]) < 4 then
			vcTemp[3] = "000" & vcTemp[3]
		elseif Len(vcTemp[3]) < 5 then
			vcTemp[3] = "00" & vcTemp[3]
		else
			vcTemp[3] = "0" & vcTemp[3]
		end if
	end if
	subtable Execs
		SetIndex xgExID
		FindRecord eq, vcTemp[3]
		if SysError = 0 then
			b+=1
			
			fileprint hnd[1], vcTemp[1], vcTemp[2], vcTemp[3], \
			ExAddress1, ExAddress2, ExAddress3, ExAddress4, ExAddress5, ExPostcode
		
		else
			d+=1
			print "Unable to locate Partner: " & vcTemp[1] & "," & vcTemp[2] & "," & vcTemp[3]
		end if
	end subtable
	
	if a mod 10 = 0 then
		ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
	end if

	fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8]

end while

FileClose hnd[1]
FileClose hnd[2]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	18-05-2018
Date Modified:	18-05-2018
Request ID:		BIM-1087
Requested by:	Gary Kaufman
Notes:			Acorn profile our PPM Customers...

***********************************************************************|

number a, b, c, d, e
logical vlPPM, vlCredit
handle hnd[1]
string vcAcorn_1, vcAcorn_2, vcAcorn_3, vcAcorn_4
string vcProperty, vcPot, vcPureSale, vcCustomerType, vcDebt


DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

DEFINE CR Chr(13) & Chr(10)


ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|******************************************************************************|

SysFilename = LOC & "PPM_Customer_Profiles_" & FILEDATE & ".txt"
FileOpen SysFilename, streamcreate, hnd[1]
if SysError = 0 then
	fileprint hnd[1], "Category", "CustAccountNo", "Property", "Sign-up Pot", "PureSale", "CustomerType", \
	"Acorn_1", "Acorn_2", "Acorn_3", "Acorn_4", "CustDateEntered", "CustLiveDate", "CustServiceLvl", "CustOutStanding", \
	"CustExecID", "ExName", "Debt?"
else
	PopupTitle "Error"
	Alert "Unable to open file", SysFilename
	FileCloseAll
	exit method
end if

|******************************************************************************|


subtable Customer
	SetIndex xgCustBilGrpAccN
	FindRecord eq, 3
	while SysError = 0 and CustBillingGroup = 3
		a+=1
		if CustLiveDate <> '' and CustEndDate = '' and Mid(CustConnServices, 10, 2) <> "00" then
			b+=1
			vlPPM = false
			vlCredit = false
			
			if (CustServiceLvl contains ".LRO") > 0 then
				vcProperty = "Owner"
			elseif (CustServiceLvl contains ".LRT", ".LRE", ".LRP") > 0 then
				vcProperty = "Tenant"
			elseif (CustServiceLvl contains ".LRU") > 0 then
				vcProperty = "Unknown"
			else
				c+=1
				|Error!
				print CustServiceLvl
			end if
			
			if (CustServiceLvl contains ".SUV") > 0 then
				vcPot = "Value"
			elseif (CustServiceLvl contains ".SUG") > 0 then
				vcPot = "Gold"
			elseif (CustServiceLvl contains ".SUD") > 0 then
				vcPot = "Double Gold"
			elseif (CustServiceLvl contains ".SUT") > 0 then
				vcPot = "GoldTalk"
			else
				d+=1
				|Error!
				print CustServiceLvl
			end if
			
			if (CustServiceLvl contains ".IDP") > 0 then
				vcPureSale = "Yes"
			else
				vcPureSale = "No"
			end if
			
			if (CustServiceLvl contains ".GC2") > 0 then
				vcCustomerType = "Double Gold"
			elseif (CustServiceLvl contains ".GC1") > 0 then
				vcCustomerType = "Gold"
			else
				vcCustomerType = "Value"
			end if
			
			if CustOutstanding > 10 then
				vcDebt = "Yes"
			else
				vcDebt = "No"
			end if

			
			lpGetPropertyAcorn CustAccountNo, vcAcorn_1, vcAcorn_2, vcAcorn_3, vcAcorn_4
			
			subtable CLI
				SetIndex xcCLIServiceType
				FindRecord ge, "10"
				while SysError = 0 and CLIServiceType = "10", "11"
					if CLILiveDate <> '' and CLIEndDate = '' then
						if (CLIServiceLvl contains ".UPP") > 0 then
							vlPPM = true
						else
							vlCredit = true
						end if
					end if
					NextRecord
				end while
			end subtable
			
			if vlPPM = true and vlCredit = false then
				c+=1
				fileprint hnd[1], "PPM Only", CustAccountNo, vcProperty, vcPot, vcPureSale, vcCustomerType, \
				vcAcorn_1, vcAcorn_2, vcAcorn_3, vcAcorn_4, CustDateEntered, CustLiveDate, CustServiceLvl, CustOutstanding, \
				CustExecID, Lookup(ExName, CustExecID, xgExID), vcDebt
				
			elseif vlPPM = true and vlCredit = true then
				d+=1
				fileprint hnd[1], "PPM + Credit", CustAccountNo, vcProperty, vcPot, vcPureSale, vcCustomerType, \
				vcAcorn_1, vcAcorn_2, vcAcorn_3, vcAcorn_4, CustDateEntered, CustLiveDate, CustServiceLvl, CustOutstanding, \
				CustExecID, Lookup(ExName, CustExecID, xgExID), vcDebt
				
			end if
			
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

|*********************************************************************************************|

procedure lpGetPropertyAcorn string sAccount, string sAcorn_1, string sAcorn_2, string sAcorn_3, string sAcorn_4

	sAcorn_1 = ""
	sAcorn_2 = ""
	sAcorn_3 = ""
	sAcorn_4 = ""
	
	subtable Customer
		SetIndex xgCustAccountNo
		FindRecord eq, sAccount
		if SysError = 0 then
			|Get Acorn Reference...			
			ppCLIServiceLvlGet CustServiceLvl, ".AR", sAcorn_1
			sAcorn_1 = Right(sAcorn_1, 2)
			sAcorn_2 = Lookup(PVDescription, MakeKey(84, sAcorn_1), xgPVPropertyID)
			sAcorn_3 = Lookup(PVValue, MakeKey(84, sAcorn_1), xgPVPropertyID)
			sAcorn_4 = Lookup(PVAdditional, MakeKey(84, sAcorn_1), xgPVPropertyID)
		end if
	end subtable

end procedure

|*********************************************************************************************|

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	18-05-2018
Date Modified:	18-05-2018
Request ID:		BIM-1084
Requested by:	Ayelet Stone
Notes:			Bug discovered where if the Customer account has 
				NO pending points (i.e. ".IPP0.") then the 
				ppcustDeadOrAlive overnight procedure is NOT working 
				correctly in respect of allowing for the initial services 
				to be adjusted up until the 10th of the following month. 
				
				ppCustDeadOrAlive is now fixed and this piece of code 
				is to identify the affected accounts so they can be 
				corrected in Bill...

***********************************************************************|

number a, b, c, d, e
logical vlUpdate
string vcCnxInitServices
date vdInitServsCustOff
string vcPending, vcConfirmed
number vnPending, vnConfirmed, vnBonus
logical vlPPGas, vlPPElec

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

vlUpdate = false

print "CustAccountNo" &","& "Pending" &"," & "Grp" &","& "CustServiceLvl" &","& "ExecID"

subtable Customer
	SetIndex xgCustDateEntrd
	FindRecord ge, '01-03-2018'
	while SysError = 0 and CustDateEntered < '01-05-2018'
		a+=1
		
		if CustBillingGroup = 3, 4 and ((CustName contains "*") = 0 and Left(UpperCase(CustName), 4) <> "CANC") and (CustServiceLvl contains ".IDP") > 0 then
			b+=1
		
			|Gather counters for date entered...
			if CustDateEntered <> '' and CustEndDate = '' and CustLiveDate <> '' then
				if (CustServiceLvl contains ".IPP0") > 0 then
					c+=1
					|vcCnxInitServices = Lookup(CnxInitServices, CustAccountNo, xgCnxAccountNo)
					
					
					|*************************************************************************************************|

					|PUBLISH:EQN-941 27-02-2018 GK - New Partner Activity Points for Express Day 2018...
					|Reference date for allowing additional services to be added to the initial services (upto 10th of following month)...
					vdInitServsCustOff = DmyAdd(Dmy(10, CustDateEntered, CustDateEntered),,2)
					
					|Only do this for ID Pure Sales (IDP)...
					ppCLIServiceLvlGet CustServiceLvl, ".IPP", vcPending
					ppCLIServiceLvlGet CustServiceLvl, ".IPC", vcConfirmed
					
					Remove vcPending, "1234567890", 12
					Remove vcConfirmed, "1234567890", 12
					vnPending = vcPending
					vnConfirmed = vcConfirmed
					
					if vnPending = vnConfirmed and (vcPending <> "", "0") then
						|Ignore as reached maximum...
					else
						vnPending = 0
						vnConfirmed = 0

						|Deal with pending points (allow until the 10th of the following month for initial service changes)...
						if (CustServiceLvl contains ".IPP") = 0 or (Today <= vdInitServsCustOff) then
							vcCnxInitServices = Lookup(CnxInitServices, CustAccountNo, xgCnxAccountNo)
							if Mid(vcCnxInitServices, 3, 1) <> "0" and Mid(vcCnxInitServices, 1, 1) = "0" and \
							Mid(vcCnxInitServices, 4, 1) = "0" and Mid(vcCnxInitServices, 5, 1) = "0" and \
							Mid(vcCnxInitServices, 10, 1) = "0" and Mid(vcCnxInitServices, 11, 1) = "0" then
								|Mobile Only (i.e. no other CORE services)...
								d+=1
							else
								if Mid(vcCnxInitServices, 3, 1) <> "0" then
									|Mobile PENDING point...
									vnPending +=1
								end if
								if Mid(vcCnxInitServices, 4, 1) <> "0" or Mid(vcCnxInitServices, 5, 1) <> "0" then
									|Broadband PENDING point...
									vnPending +=1
								end if
								
								|Check for Energy Pre-Payment meters...
								lpCheckPPM vlPPGas, vlPPElec
								
								if (Mid(vcCnxInitServices, 10, 1) <> "0" and vlPPGas = false) or \
								(Mid(vcCnxInitServices, 11, 1) <> "0" and vlPPElec = false) then
									|Energy PENDING point...
									vnPending +=1
								end if
								if (CustServiceLvl contains ".LE") > 0 and (CustServiceLvl contains ".SUD", ".SUG") > 0 then
									|Daffodil BONUS point...
									vnBonus = 1
								end if
								
								if vnPending > 0 then
									e+=1
									|Print log of accounts...
									print CustAccountNo &","& vnPending &"," & CustBillingGroup &","& CustServiceLvl &","& CustExecID
								end if
								
							end if
							|Update the CustServiceLvl field...
							ppCLIServiceLvlReplace CustServiceLvl, ".IPP", ".IPP" & vnPending
							if vnBonus > 0 then
								if vlUpdate = true then
									ppCLIServiceLvlReplace CustServiceLvl, ".IPB", ".IPB" & vnBonus
									replacerecord
								end if
							end if
						end if
						|Deal with confirmed points...
						if (CustServiceLvl contains ".IPP") > 0 and (CustServiceLvl contains ".IPP0") = 0 then
							if Mid(CustWentLiveSrvs, 3, 1) <> "0" then
								|Mobile CONFIRMED point...
								vnConfirmed +=1
							end if
							if Mid(CustWentLiveSrvs, 4, 1) <> "0" or Mid(CustWentLiveSrvs, 5, 1) <> "0" then
								|Broadband CONFIRMED point...
								vnConfirmed +=1
							end if
							if (Mid(CustWentLiveSrvs, 10, 1) <> "0" and ((Mid(CustWentLiveSrvs, 10, 1) and 4) <> 4)) or \
							(Mid(CustWentLiveSrvs, 11, 1) <> "0" and ((Mid(CustWentLiveSrvs, 11, 1) and 4) <> 4)) then
								|Energy CONFIRMED point...
								vnConfirmed +=1
							end if
							|Update the CustServiceLvl field...
							if vlUpdate = true then
								ppCLIServiceLvlReplace CustServiceLvl, ".IPC", ".IPC" & vnConfirmed
								replacerecord
							end if
							
							if vnPending = 0 then
								vnPending = vcPending
							end if
							if vnPending < vnConfirmed then
								|Update the CustServiceLvl field...
								if vlUpdate = true then
									ppCLIServiceLvlReplace CustServiceLvl, ".IPP", ".IPP" & vnConfirmed
									replacerecord
								end if
							end if
							
						end if
					end if

					|************************************************************************************************|
					
				end if
			end if
		end if

		if a mod 10000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

|*****************************************************|
|PUBLISH:EQN-941 27-02-2018 GK - new Partner Activity Points...
procedure lpCheckPPM logical lPPGas, logical lPPElec
	lPPGas = false
	lPPElec = false
	SubTable Comms
		SetIndex xcComProbCode
		FindRecord EQ, "GN0220"
		While SysError = 0 And ComProbCode = "GN0220"
			|Check if gas is prepayment meter
			If UpperCase(ComAdditional3) Contains "PRE" Then
				lPPGas = True
			ElseIf Len(ComAdditional3) > 0 Then
				lPPGas = false
			End If
			|Check if electricity is prepayment meter
			If UpperCase(ComAdditional8) Contains "PRE" Then
				lPPElec = True
			ElseIf Len(ComAdditional8) > 0 Then
				lPPElec = false
			End If
			NextRecord
		End While
	End SubTable
end procedure
|*****************************************************|

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	18-05-2018
Date Modified:	18-05-2018
Request ID:		BIM-1086
Requested by:	Carol Smith / Wayne Coupland
Notes:			Partner warm list report for creating list to give 
				to Sales Team to reach out to Partners for leads / 
				sales assistance...

***********************************************************************|


number a, b, c, d, e
handle hnd[1]

logical vlReport
string vcType
date vdStartDate, vdEndDate

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

DEFINE CR Chr(13) & Chr(10)


ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|******************************************************************************|

SysFilename = LOC & "Partner_Warm_Lists_" & FILEDATE & ".txt"
FileOpen SysFilename, streamcreate, hnd[1]
if SysError = 0 then
	fileprint hnd[1], "List Type", "Partner ID", "Partner Name", "Recruiter ID", "Recruiter Name", \
	"Promotion Date to QD", "Start Date", "PostCode", "Mobile Contact Number", "Email Address", \
	"Personal Customers", "Date Last Customer Gathered", "Partner Customer Account No"
else
	PopupTitle "Error"
	Alert "Unable to open file", SysFilename
	FileCloseAll
	exit method
end if

|******************************************************************************|

vdStartDate = '01-01-2018'
vdEndDate = '31-03-2018'

subtable Execs
	SetIndex xgExNetworkExID
	FindRecord ge, 1
	while SysError = 0 and ExNetwork = 1
		a+=1
		vlReport = false
		vcType = ""
		if ExTypeIRorID = "ID" and ExStartDate <> '' and ExEndDate <> '' then
			b+=1
			if ExAStatus = 2 then
				c+=1
				|if ExPromotionDate <= DmyAdd(Today, ,-3) and ExLastCust <= ExPromotionDate then
				if ExPromotionDate >= vdStartDate and ExPromotionDate <= vdEndDate and ExLastCust <= ExPromotionDate then
					d+=1
					vlReport = true
					|vcType = "Reached QD in last 3 months and no more Customers"
					vcType = "Reached QD between January and March 2018 and no more Customers"
				end if
			end if
			if ExStartDate >= DmyAdd(Today,,-3) and \
			((ExCustAccount <> "" and ExNoPCustomers < 2) or (ExCustAccount = "" and ExNoPCustomers < 1)) then
				e+=1
				vlReport = true
				vcType = "Signed up in last 3 months and no Customers"
			end if
			
			if vlReport = true then
				|Send to file...
				fileprint hnd[1], vcType, ExID, ExName, ExRecruitedByID, Lookup(ExName, ExRecruitedByID, xgExID), \
				ExPromotionDate, ExStartDate, ExPostcode, ExMobile, ExEMail, \
				ExNoPCustomers, ExLastCust, ExCustAccount
				
			end if
			
		end if

		if a mod 10000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	14-05-2018
Date Modified:	14-05-2018
Request ID:		BIM-1072
Requested by:	David Lovett
Notes:			Check for Customer's with a Gourmet Card that is due to 
				/ has expired...

***********************************************************************|

number a, b, c, d, e


ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0


subtable Customer
	SetIndex xgCustDateEntrd
	FindRecord ge, '19-03-2017'
	while SysError = 0
		a+=1
		
		if CustBillingGroup = 3 and ((CustName contains "*") = 0 and Left(UpperCase(CustName), 4) <> "CANC") then
			b+=1
		
			|Gather counters for date entered...
			if CustDateEntered <> '' and CustEndDate = '' and CustLiveDate <> '' then
				|c+=1
				if (CustServiceLvl contains ".SUG", ".SUD", ".SUT") > 0 and (Mid(CustServices, 15, 1) <> "0", "") and (CustServiceLvl contains ".CGC") > 0 then
					d+=1
					if (CustServiceLvl contains ".GC2", ".GT2") > 0 then
						e+=1
						|print CustAccountNo &","& CustServiceLvl &","& CustGSExpDate
						if CustGSExpDate <= Today and CustGSExpDate <> '' then
							c+=1
						end if
					end if
				end if
			end if
		end if

		if a mod 10000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	11-05-2018
Date Modified:	29-05-2018
Request ID:		BIM-1071
Requested by:	Charles Wigoder
Notes:			Owner vs Tenant Analysis...

***********************************************************************|

|Code for checking UWDC base status...

number a, b, c, d, e
string vcProperty, vcPot, vcStatus, vcDebt
number vnMonths, vnDebtRef, vnBillTotal, vnBills
string vcAcorn_1, vcAcorn_2, vcAcorn_3, vcAcorn_4
handle hnd[1]
number vnPeriod[100]
int i

date vdStartDate, vdEndDate
logical vlPureSale

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

DEFINE CR Chr(13) & Chr(10)


ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|******************************************************************************|

vdStartDate = '01-04-2015'
vdEndDate = '30-04-2015'

|SysFilename = LOC & "Owners-vs-Tenants-Apr2015-Sales_" & FILEDATE & ".txt"

SysFilename = LOC & "Owners-vs-Tenants-" & Left(MonthName(vdStartDate), 3) & Year(vdStartDate) & "-Sales_" & FILEDATE & ".txt"
FileOpen SysFilename, streamcreate, hnd[1]
if SysError = 0 then
	fileprint hnd[1], "CustAccountNo", "CustName", "CustDateEntered", "CustLiveDate", "CustEndDate", "CustOutStanding", \
	"CustCashBack", "CustServiceLvl", "CustExecID", "ExName", \
	"vcProperty", "vcPot", "vcStatus", "vnMonths", "vcDebt", "vnBillTotal", "vnBills", \
	"vcAcorn_1", "vcAcorn_2", "vcAcorn_3", "vcAcorn_4", \
	"M01", "M02", "M03", "M04", "M05", "M06", "M07", "M08", "M09", "M10", \
	"M11", "M12", "M13", "M14", "M15", "M16", "M17", "M18", "M19", "M20", \
	"M21", "M22", "M23", "M24", "M25", "M26", "M27", "M28", "M29", "M30", \
	"M31", "M32", "M33", "M34", "M35", "M36", "M37"
else
	PopupTitle "Error"
	Alert "Unable to open file", SysFilename
	FileCloseAll
	exit method
end if

|******************************************************************************|

vnDebtRef = 10

subtable Customer
	SetIndex xgCustDateEntrd
	FindRecord ge, vdStartDate
	while SysError = 0 and CustDateEntered <= vdEndDate
		a+=1
		
		vcProperty = ""
		vcPot = ""
		vcStatus = ""
		vnMonths = 0
		vnBillTotal = 0
		vnBills = 0
		vnPeriod = 0
		
		|*
		ppPureSale CustAccountNo, vlPureSale
		
		if CustBillingGroup = 3 and ((CustName contains "*") = 0 and Left(UpperCase(CustName), 4) <> "CANC") and \
		((CustServiceLvl contains ".IDP") > 0 or vlPureSale = true) and CustLiveDate <> '' and CustLiveDate <> CustEndDate then
		*|

		if CustBillingGroup = 3 and ((CustName contains "*") = 0 and Left(UpperCase(CustName), 4) <> "CANC") and \
		(CustServiceLvl contains ".IDP") > 0 and CustLiveDate <> '' and CustLiveDate <> CustEndDate then

			b+=1
			if (CustServiceLvl contains ".LRO") > 0 then
				vcProperty = "Owner"
			elseif (CustServiceLvl contains ".LRT", ".LRE", ".LRP") > 0 then
				vcProperty = "Tenant"
			elseif (CustServiceLvl contains ".LRU") > 0 then
				vcProperty = "Unknown"
			else
				c+=1
				|Error!
				print CustServiceLvl
			end if
			
			if (CustServiceLvl contains ".SUV") > 0 then
				vcPot = "Value"
			elseif (CustServiceLvl contains ".SUG") > 0 then
				vcPot = "Gold"
			elseif (CustServiceLvl contains ".SUD") > 0 then
				vcPot = "Double Gold"
			elseif (CustServiceLvl contains ".SUT") > 0 then
				vcPot = "GoldTalk"
			else
				d+=1
				|Error!
				print CustServiceLvl
			end if
			
			if CustEndDate <> '' and CustEndDate <= DmyAdd(vdEndDate,,,3) then
				vcStatus = "Lapsed"
				vnMonths = Months(CustDateEntered, CustEndDate)
			else
				vcStatus = "Live"
				vnMonths = 36
			end if
			
			|Record every period where account was with us...
			for i = 1 to (vnMonths + 1)
				vnPeriod[i] +=1
			next i
		
			if CustOutstanding > vnDebtRef then
				vcDebt = "Yes"
			else
				vcDebt = "No"
			end if
			
			subtable Bills
				SetIndex xcBillPeriod
				FirstRecord
				|while SysError = 0
				while SysError = 0 and vnBills < 37
					if BillComplete <> "" then
						vnBillTotal += BillTotal
						vnBills +=1
					end if
					NextRecord
				end while
			end subtable
			
			lpGetPropertyAcorn CustAccountNo, vcAcorn_1, vcAcorn_2, vcAcorn_3, vcAcorn_4
			
			|Send to file...
			fileprint hnd[1], CustAccountNo, CustName, CustDateEntered, CustLiveDate, CustEndDate, CustOutstanding, \
			CustCashBack, CustServiceLvl, CustExecID, Lookup(ExName, CustExecID, xgExID), \
			vcProperty, vcPot, vcStatus, vnMonths, vcDebt, vnBillTotal, vnBills, \
			vcAcorn_1, vcAcorn_2, vcAcorn_3, vcAcorn_4, \
			vnPeriod[1], vnPeriod[2], vnPeriod[3], vnPeriod[4], vnPeriod[5], vnPeriod[6], vnPeriod[7], vnPeriod[8], vnPeriod[9], vnPeriod[10], \
			vnPeriod[11], vnPeriod[12], vnPeriod[13], vnPeriod[14], vnPeriod[15], vnPeriod[16], vnPeriod[17], vnPeriod[18], vnPeriod[19], vnPeriod[20], \
			vnPeriod[21], vnPeriod[22], vnPeriod[23], vnPeriod[24], vnPeriod[25], vnPeriod[26], vnPeriod[27], vnPeriod[28], vnPeriod[29], vnPeriod[30], \
			vnPeriod[31], vnPeriod[32], vnPeriod[33], vnPeriod[34], vnPeriod[35], vnPeriod[36], vnPeriod[37]

		end if

		if a mod 100 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable


FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

|*********************************************************************************************|

procedure lpGetPropertyAcorn string sAccount, string sAcorn_1, string sAcorn_2, string sAcorn_3, string sAcorn_4

	sAcorn_1 = ""
	sAcorn_2 = ""
	sAcorn_3 = ""
	sAcorn_4 = ""
	
	subtable Customer
		SetIndex xgCustAccountNo
		FindRecord eq, sAccount
		if SysError = 0 then
			|Get Acorn Reference...			
			ppCLIServiceLvlGet CustServiceLvl, ".AR", sAcorn_1
			sAcorn_1 = Right(sAcorn_1, 2)
			sAcorn_2 = Lookup(PVDescription, MakeKey(84, sAcorn_1), xgPVPropertyID)
			sAcorn_3 = Lookup(PVValue, MakeKey(84, sAcorn_1), xgPVPropertyID)
			sAcorn_4 = Lookup(PVAdditional, MakeKey(84, sAcorn_1), xgPVPropertyID)
		end if
	end subtable

end procedure

|*********************************************************************************************|

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	11-05-2018
Date Modified:	30-05-2018
Request ID:		BIM-919
Requested by:	Nick Schoenfeld
Notes:			Testing Code:
				As part of the new KPI project we need to benchmark 
				Customer numbers in BILL vs new Qlik dashboards...

***********************************************************************|

|Code for checking UWDC base status...

number a, b, c, d, e, f
number vnCounter[10][10]
date vdDate
number vnPending
handle hnd[1]
string vcKey
string vcProperty
date vdTempDate[10]

string aValue[1][200]
number nValue, ind
string vcSalesType

int i


DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

DEFINE CR Chr(13) & Chr(10)



ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0


|******************************************************************************|

SysFilename = LOC & "Customer_Status_" & FILEDATE & ".txt"
FileOpen SysFilename, streamcreate, hnd[1]
if SysError = 0 then
	fileprint hnd[1], "Property", "Period", "Sales Type", "Entered", "Live", "Lapsed", "Pending", \
	"Movement", "Cancelled", "Query"
else
	PopupTitle "Error"
	Alert "Unable to open file", SysFilename
	FileCloseAll
	exit method
end if

|******************************************************************************|

|*

Case --When custbillinggroup = 4 Then 'Business Club'
	 --When upper(Left(CustName, 4)) = 'CANC' or (CustName like '%*%') Then 'Cancelled'
     When upper(custenteredby) = 'HOMEMOVE' or custiscou = 'GN0230' or custiscou = 'HomeMove' Then 'HomeMove'
     When lower(CustName) like '%new occupier%' Then 'New Occupier'
     When con.cnxexpress is true or cust_gathered_by_exec like 'SALE%' Then 'Sales Team'
     When upper(trim(cust_gathered_by_exec)) like '00W%' and not(custservicelvl like '%.IDP.%') Then '00Which'
     When CustRefReward in ( '03','04','06') and length(trim(CustReferral)) <> 0 Then 'Cust Referral'
	 When custservicelvl like '%.IDP.%' Then 'ID Pure Sale'
     When length(trim(cust_gathered_by_exec)) <> 0 and extypeirorid <> 'ID' Then 'Non ID Sale (IR/CFR)'
     When length(trim(cust_gathered_by_exec)) = 0 Then 'No Partner Details'
     When upper(custenteredby) = 'SYSTEM' Then 'HomeMove'
     When upper(left(cust_gathered_by_exec,3)) = 'TEL' Then 'House Accounts'
     Else 'Other' End as sale_type

*|


vdDate = '30-04-2018'

subtable Customer
	SetIndex xgCustDateEntrd
	FirstRecord
	while SysError = 0 |and CustDateEntered <= '30-04-2018'
		a+=1
		
		if (CustBillingGroup = 3, 4) then	|and ((CustName contains "*") = 0 and Left(UpperCase(CustName), 4) <> "CANC") then
			b+=1
		
			|Gather counters for date entered...
			if CustDateEntered <> '' then
				c+=1
				
				if UpperCase(CustEnteredBy) = "HOMEMOVE" or UpperCase(CustIsCOU) = "GN0230" or UpperCase(CustIsCOU) = "HOMEMOVE" Then
					vcSalesType = "HomeMove"
				elseif (LowerCase(CustName) contains "new occupier") > 0 Then 
					vcSalesType = "New Occupier"
				elseif Lookup(CnxExpress, CustAccountNo, xgCnxAccountNo) = true or Left(CustExecID, 4) = "SALE" then
					vcSalesType = "Sales Team"
				elseif Left(CustExecID, 3) = "00W" and (CustServiceLvl contains ".IDP") = 0 then
					vcSalesType = "00Which"
				elseif (CustRefReward = "03", "04", "06") and CustReferral <> "" then
					vcSalesType = "Cust Referral"
				elseif (CustServiceLvl contains ".IDP") > 0 then
					vcSalesType = "ID Pure Sale"
				elseif Lookup(ExTypeIRorID, CustExecID, xgExID) <> "ID" then
					vcSalesType = "Non ID Sale (IR/CFR)"
				elseif CustExecID = "" then
					vcSalesType = "No Partner Details"
				elseif UpperCase(CustEnteredBy) = "SYSTEM" then
					vcSalesType = "HomeMove"
				elseif Left(CustExecID, 3) = "TEL" then
					vcSalesType = "House Accounts"
				else
					vcSalesType = "Other"
				end if
				
				|*
				subtable Comms
					setindex xcComProbCode
					findrecord eq, "GN0300"
					while syserror = 0 and ComProbCode = "GN0300"
						if ComCompleteDate = "" then
							
						end if
						nextrecord
					end while
				end subtable
				*|
				
				vdTempDate = ''
				vcProperty = ""

				|Get property status...
				if (CustServiceLvl contains ".LRO") > 0 then
					vcProperty = "O"
				elseif (CustServiceLvl contains ".LRT", ".LRE", ".LRP") > 0 then
					vcProperty = "T"
				else
					vcProperty = "U"
				end if


				|Post date entered in array [Field 2]...
				vcKey = vcProperty & Year(CustDateEntered) & "-" & Right("0" & Month(CustDateEntered), 2) & vcSalesType
				ppAddArrayEntry vcKey, aValue, nValue, ind
				aValue[ind][2] += 1
				
				|Post live date in array [Field 3]...
				if CustLiveDate <> '' and CustEndDate <> CustLiveDate then		| '' or CustEndDate > dmy(31, CustDateEntered, CustDateEntered) then
					vcKey = vcProperty & Year(CustLiveDate) & "-" & Right("0" & Month(CustLiveDate), 2) & vcSalesType
					ppAddArrayEntry vcKey, aValue, nValue, ind
					aValue[ind][3] += 1
				end if
				
				|Post end date in array [Field 4]...
				if CustLiveDate <> '' and CustEndDate <> '' then
					vcKey = vcProperty & Year(CustEndDate) & "-" & Right("0" & Month(CustEndDate), 2) & vcSalesType
					ppAddArrayEntry vcKey, aValue, nValue, ind
					aValue[ind][4] += 1
				end if
				
				|Pending account [Field 5]...
				if CustLiveDate = '' or CustLiveDate > Dmy(31, CustDateEntered, CustDateEntered) then
					vdTempDate[1] = DmyAdd(CustDateEntered, 30)
					vdTempDate[2] = DmyAdd(CustDateEntered, 60)

					|So... it is pending for this month...
					vcKey = vcProperty & Year(CustDateEntered) & "-" & Right("0" & Month(CustDateEntered), 2) & vcSalesType
					ppAddArrayEntry vcKey, aValue, nValue, ind
					aValue[ind][5] += 1
					
					|And check if pending for next 1 x month...
					if CustLiveDate > Dmy(31, vdTempDate[1], vdTempDate[1]) then
						vcKey = vcProperty & Year(vdTempDate[1]) & "-" & Right("0" & Month(vdTempDate[1]), 2) & vcSalesType
						ppAddArrayEntry vcKey, aValue, nValue, ind
						aValue[ind][5] += 1
					end if

					|And check if pending for next 2 x months...
					if CustLiveDate > Dmy(31, vdTempDate[2], vdTempDate[2]) then
						vcKey = vcProperty & Year(vdTempDate[2]) & "-" & Right("0" & Month(vdTempDate[2]), 2) & vcSalesType
						ppAddArrayEntry vcKey, aValue, nValue, ind
						aValue[ind][5] += 1
					end if
					
				end if
				
				|Post cancellation in array [Field 6]...
				if (CustLiveDate <> '' and CustLiveDate = CustEndDate) or (Left(UpperCase(CustName), 4) = "CANC" or (CustName contains "*") > 0) then
					vcKey = vcProperty & Year(CustDateEntered) & "-" & Right("0" & Month(CustDateEntered), 2) & vcSalesType
					ppAddArrayEntry vcKey, aValue, nValue, ind
					aValue[ind][6] += 1
				|Post query in array [Field 7]...
				elseif Lookup(CnxConnQueries, CustAccountNo, xgCnxAccountNo) = "Q" then
					vcKey = vcProperty & Year(CustDateEntered) & "-" & Right("0" & Month(CustDateEntered), 2) & vcSalesType
					ppAddArrayEntry vcKey, aValue, nValue, ind
					aValue[ind][7] += 1
				end if

				if CustDateEntered < '01-01-2018' then
					vnCounter[1][1] +=1
				end if
				if CustDateEntered < '01-02-2018' then
					vnCounter[1][2] +=1
				end if
				if CustDateEntered < '01-03-2018' then
					vnCounter[1][3] +=1
				end if
				if CustDateEntered < '01-04-2018' then
					vnCounter[1][4] +=1
					
					if CustEndDate = '' or CustEndDate > '31-03-2018' then
						if CustLiveDate <> ''  and CustLiveDate <> CustEndDate then
							vnCounter[1][6] +=1
						end if
						|if CustLiveDate = '' and CustEndDate = '' and CustDateEntered >= DmyAdd('31-03-2018', -60) then
						if CustLiveDate = '' and CustEndDate = '' and CustDateEntered >= DmyAdd('31-03-2018', -90) then
							vnCounter[1][7] +=1
						end if
					end if
					
					
				end if
				if CustDateEntered < '01-05-2018' then
					vnCounter[1][5] +=1
				end if
			end if
			
			|Gather counters for date live...
			if CustLiveDate <> '' then
				d+=1
				if CustLiveDate < '01-01-2018' then
					vnCounter[2][1] +=1
				end if
				if CustLiveDate < '01-02-2018' then
					vnCounter[2][2] +=1
				end if
				if CustLiveDate < '01-03-2018' then
					vnCounter[2][3] +=1
				end if
				if CustLiveDate < '01-04-2018' then
					vnCounter[2][4] +=1
				end if
				if CustLiveDate < '01-05-2018' then
					vnCounter[2][5] +=1
				end if
			end if
			
			
			|Gather counters for date lapsed...
			if CustEndDate <> '' then
				e+=1
				if CustEndDate < '01-01-2018' then
					vnCounter[3][1] +=1
				end if
				if CustEndDate < '01-02-2018' then
					vnCounter[3][2] +=1
				end if
				if CustEndDate < '01-03-2018' then
					vnCounter[3][3] +=1
				end if
				if CustEndDate < '01-04-2018' then
					vnCounter[3][4] +=1
				end if
				if CustEndDate < '01-05-2018' then
					vnCounter[3][5] +=1
				end if
			end if
			
			|Get accounts entered within each period...
			if CustDateEntered >= '01-12-2017' and CustDateEntered <= '31-12-2017' then
				vnCounter[4][1] +=1
			end if
			if CustDateEntered >= '01-01-2018' and CustDateEntered <= '31-01-2018' then
				vnCounter[4][2] +=1
			end if
			if CustDateEntered >= '01-02-2018' and CustDateEntered <= '28-02-2018' then
				vnCounter[4][3] +=1
			end if
			if CustDateEntered >= '01-03-2018' and CustDateEntered <= '31-03-2018' then
				vnCounter[4][4] +=1
			end if
			if CustDateEntered >= '01-04-2018' and CustDateEntered <= '30-04-2018' then
				vnCounter[4][5] +=1
			end if
			
			|Get pending accounts numbers...
			if CustLiveDate = '' and CustEndDate = '' and CustDateEntered >= DmyAdd(vdDate, -60) then
				vnPending +=1
			end if
		
		end if



		if a mod 10000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

For i = 1 To nValue
	f+=1
	|Report to file (summary)...
	fileprint hnd[1],  Mid(aValue[i][1], 1, 1), Mid(aValue[i][1], 2, 7), Mid(aValue[i][1], 9, 99), aValue[i][2],  aValue[i][3], aValue[i][4], aValue[i][5], \
	(aValue[i][3] + aValue[i][5] - aValue[i][4]), aValue[i][6], aValue[i][7]
next i


print "Period (UWDC Only), Total Entered, Live Date Populated, Lapsed Date Populated, Entered (in period)"
print "@ 31-12-2017" &","& vnCounter[1][1] &","& vnCounter[2][1] &","& vnCounter[3][1] &","& vnCounter[4][1]
print "@ 31-01-2018" &","& vnCounter[1][2] &","& vnCounter[2][2] &","& vnCounter[3][2] &","& vnCounter[4][2]
print "@ 28-02-2018" &","& vnCounter[1][3] &","& vnCounter[2][3] &","& vnCounter[3][3] &","& vnCounter[4][3]
print "@ 31-03-2018" &","& vnCounter[1][4] &","& vnCounter[2][4] &","& vnCounter[3][4] &","& vnCounter[4][4]
print "@ 30-04-2018" &","& vnCounter[1][5] &","& vnCounter[2][5] &","& vnCounter[3][5] &","& vnCounter[4][5]
print "@ 30-04-2018 (pending)" &","& vnPending

print ""
print "Position at 31-03-2018" &","& vnCounter[1][6]
print "Position at 31-03-2018 with pending" &","& (vnCounter[1][6] + vnCounter[1][7])

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	09-05-2018
Date Modified:	09-05-2018
Request ID:		BIM-919
Requested by:	David Baxter
Notes:			Testing Code:
				As part of the new KPI project we need to benchmark 
				Customer numbers in BILL vs new Qlik dashboards...

***********************************************************************|


number a, b, c, d, e
number vnCounter[10]
date vdToday

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

vdToday = '01-05-2018'

subtable Customer
	SetIndex xgCustBilGrpAccN
	FirstRecord
	while SysError = 0
		a+=1
		subtable CLI
			SetIndex xcCLIServiceType
			FindRecord ge, "03"
			while SysError = 0 and CLIServiceType = "03"
				b+=1

				if CLILiveDate <> '' and (CLIEndDate = '' or CLIEndDate > vdToday) then
					if (CLIServiceLvl contains ".NT.") > 0 then
						e+=1
						if CLITariff = "030E", "030J", "030K", "030L", "030M", "030N", "030R", "030S", "030T" then
							if CLIMinTermEnd <> '' and CLIMinTermEnd >= '01-04-2018' then
								c+=1
							end if
						end if
					end if
				end if
				
				|*
				if CLIMinTermEnd >= '01-04-2018' and CLIMinTermEnd <= '30-04-2018' and (CLIEndDate = '' or CLIEndDate > Dmy(1, DmyAdd(CLIMinTermEnd, , 1), DmyAdd(CLIMinTermEnd, , 1))) then
					b+=1
				elseif CLIMinTermEnd >= '01-03-2018' and CLIMinTermEnd <= '31-03-2018' and (CLIEndDate = '' or CLIEndDate > Dmy(1, DmyAdd(CLIMinTermEnd, , 1), DmyAdd(CLIMinTermEnd, , 1))) then
					c+=1
				elseif CLIMinTermEnd >= '01-02-2018' and CLIMinTermEnd <= '28-02-2018' and (CLIEndDate = '' or CLIEndDate > Dmy(1, DmyAdd(CLIMinTermEnd, , 1), DmyAdd(CLIMinTermEnd, , 1))) then
					d+=1
				elseif CLIMinTermEnd >= '01-01-2018' and CLIMinTermEnd <= '31-01-2018' and (CLIEndDate = '' or CLIEndDate > Dmy(1, DmyAdd(CLIMinTermEnd, , 1), DmyAdd(CLIMinTermEnd, , 1))) then
					e+=1
				end if
				*|
				NextRecord
			end while
		end subtable

		if a mod 1000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	04-05-2018
Date Modified:	04-05-2018
Request ID:		BIM-1056
Requested by:	Charles Wigoder
Notes:			Report over all Partners with 100 or more personal 
				Customers to see what the effect is of the rule 
				changes we made to Quip at MAD 2017, in terms of 
				Customer gathering activty...

***********************************************************************|

handle hnd[2]
number a, b, c, d, e
string vcGrp, vcDebt, vcPartnerAccount, vcStatus[20], vcKlaxon
number vnAge, vnCusts, vnVCusts, vnPartners
date vdStartDate, vdEndDate
logical vlUpdate

number vnCustsQ[10][10]


DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

DEFINE CR Chr(13) & Chr(10)


ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

vlUpdate = false

vdStartDate = '01-01-2017'
vdEndDate = '31-03-2018'

SysFilename = LOC & "PartnerQuipEffect-" & FILEDATE & ".txt"
FileOpen SysFilename, streamcreate, hnd[1]
if SysError = 0 then
		fileprint hnd[1], "ExID", "ExName", "ExStartDate", "ExEndDate", "Age", \
		"ExTitle", "ExInits", "ExFornames", "ExSurname", \
		"Personal_Customers", "Group_Customers", "Partner_CustAccount", "Partner_Status", "Partner_Title", "ExRecruitedByID", "ExTypeIRorID", \
		"vnCustsQ[1][1]", "vnCustsQ[1][2]", "vnCustsQ[2][1]", "vnCustsQ[2][2]", "vnCustsQ[3][1]", "vnCustsQ[3][2]", "vnCustsQ[4][1]", "vnCustsQ[4][2]", "vnCustsQ[5][1]", "vnCustsQ[5][2]", \
		"vnCustsQ[1][3]", "vnCustsQ[2][3]", "vnCustsQ[3][3]", "vnCustsQ[4][3]", "vnCustsQ[5][3]"
		
		|*
		fileprint hnd[1], "ExID", "ExName", "ExStartDate", "ExEndDate", "Age", \
		"ExTitle", "ExInits", "ExFornames", "ExSurname", \
		"ExAddress1", "ExAddress2", "ExAddress3", "ExAddress4", "ExAddress5", "ExPostcode", \
		"ExPhone", "ExMobile", "ExEMail", "ExServiceLvl",  \
		"Personal_Customers", "Group_Customers", "Partner_CustAccount", "Partner_Status", "Partner_Title", "ExRecruitedByID", "ExTypeIRorID", \
		"Customers_since_ED2017", "Virtual_Customers_since_ED2017", "Partners_since_ED2017", "Klaxon?"
		*|
else
	PopupTitle "Error"
	Alert "Unable to open file", SysFilename
	FileCloseAll
	exit method
end if

|For referencing the Partner Title...
vcStatus = "D", "QD", "TL", "STL", "GL", "SGL", "NGL", "NNL", "NNL1", "NNL2", "NNL3", "NNL4", "NNL5"

subtable Execs
	SetIndex xgExNetworkExID
	FindRecord eq, 1
	while SysError = 0 and ExNetwork = 1
		a+=1

		if ExRecruitedByID <> "TEL0002" and (ExID <> "SALE00", "SALE01", "SALE99", "TEL0000", "TEL0001", "TEL0002", "TEL0003", "Z12345") and ExStartDate <> '' and ExEndDate = '' and ExTypeIRorID = "ID" and ExNoPCustomers >= 100 then
			b+=1
			if ExDOB <> '' then
				vnAge = Years(ExDOB, Today)
			elseif ExDOB2 <> '' then
				vnAge = Years(ExDOB2, Today)
			else
				vnAge = 0
			end if
			
			vnCusts = 0
			vnVCusts = 0
			vnPartners = 0
			
			vnCustsQ = 0
			
			|Count customer gathering activity...
			lpCountCustomers ExID, vdStartDate, vdEndDate, vnCusts, vnVCusts
			|Count partner recruitment activity...
			lpCountPartners ExID, vdStartDate, vdEndDate, vnPartners
			
			|Eligible for Klaxon draw?...
			vcKlaxon = "No"
			if vnPartners >= 1 or vnCusts >= 1 or vnVCusts >= 1 then
				c+=1
				if ExAStatus <= 5 then
					d+=1
					vcKlaxon = "Yes"
				end if
			end if

			fileprint hnd[1], ExID, ExName, ExStartDate, ExEndDate, vnAge, \
			ExTitle, ExInits, ExFornames, ExSurname, \
			ExNoPCustomers, ExGroupVol, ExCustAccount, ExCStatus, vcStatus[ExAStatus], ExRecruitedByID, ExTypeIRorID, \
			vnCustsQ[1][1], vnCustsQ[1][2], vnCustsQ[2][1], vnCustsQ[2][2], vnCustsQ[3][1], vnCustsQ[3][2], vnCustsQ[4][1], vnCustsQ[4][2], vnCustsQ[5][1], vnCustsQ[5][2], \
			vnCustsQ[1][3], vnCustsQ[2][3], vnCustsQ[3][3], vnCustsQ[4][3], vnCustsQ[5][3]
			|*
			fileprint hnd[1], ExID, ExName, ExStartDate, ExEndDate, vnAge, \
			ExTitle, ExInits, ExFornames, ExSurname, \
			ExAddress1, ExAddress2, ExAddress3, ExAddress4, ExAddress5, ExPostcode, \
			ExPhone, ExMobile, ExEMail, ExServiceLvl, \
			ExNoPCustomers, ExGroupVol, ExCustAccount, ExCStatus, vcStatus[ExAStatus], ExRecruitedByID, ExTypeIRorID, \
			vnCusts, vnVCusts, vnPartners, vcKlaxon
			*|
		end if
		
		if a mod 1000 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert a, b, c, d

ppMessage "", 0

|*****************************************************************************************|

procedure lpCountCustomers string sExID, date dStartDate, date dEndDate, number nCusts, number nVCusts

	|Count Pure Sales...
	subtable Customer
		SetIndex xgCustExecID
		FindRecord ge, sExID, dStartDate
		while SysError = 0 and CustExecID = sExID and CustDateEntered <= dEndDate
			if (CustServiceLvl contains ".IDP") > 0 and Left(UpperCase(CustName), 4) <> "CANC" and (CustName contains "*") = 0 then
			
			|*
			if (CustServiceLvl contains ".IDP") > 0 and \
			((CustLiveDate <> '' and CustLiveDate <> CustEndDate) or (CustLiveDate = '' and CustDateEntered >= DmyAdd(dEndDate,,-2))) and Left(UpperCase(CustName), 5) <> "CANC" then
			*|
				switch CustDateEntered
					case '01-01-2017' to '31-03-2017'
						vnCustsQ[1][1] +=1
						if (CustServiceLvl contains ".SUD") > 0 and (CustServiceLvl contains ".LE") > 0 then
							vnCustsQ[1][2] +=1
						end if
					case '01-04-2017' to '30-06-2017'
						vnCustsQ[2][1] +=1
						if (CustServiceLvl contains ".SUD") > 0 and (CustServiceLvl contains ".LE") > 0 then
							vnCustsQ[2][2] +=1
						end if
					
					case '01-07-2017' to '30-09-2017'
						vnCustsQ[3][1] +=1
						if (CustServiceLvl contains ".SUD") > 0 and (CustServiceLvl contains ".LE") > 0 then
							vnCustsQ[3][2] +=1
						end if
					
					case '01-10-2017' to '31-12-2017'
						vnCustsQ[4][1] +=1
						if (CustServiceLvl contains ".SUD") > 0 and (CustServiceLvl contains ".LE") > 0 then
							vnCustsQ[4][2] +=1
						end if
					
					case '01-01-2018' to '31-03-2018'
						vnCustsQ[5][1] +=1
						if (CustServiceLvl contains ".SUD") > 0 and (CustServiceLvl contains ".LE") > 0 then
							vnCustsQ[5][2] +=1
						end if
					
					default
					
				end switch
				
				nCusts +=1
			end if
			NextRecord
		end while
	end subtable

	|Also count virtual Customers...
	subtable Customer
		SetIndex xgCustOriginalEx
		FindRecord ge, sExID, dStartDate
		while SysError = 0 and CustOriginalExec = sExID and CustDateEntered <= dEndDate
			if (CustServiceLvl contains ".IDP") > 0 and Left(UpperCase(CustName), 4) <> "CANC" and (CustName contains "*") = 0 then
			|*
			if (CustServiceLvl contains ".IDP") > 0 and \
			((CustLiveDate <> '' and CustLiveDate <> CustEndDate) or (CustLiveDate = '' and CustDateEntered >= DmyAdd(dEndDate,,-2))) and Left(UpperCase(CustName), 5) <> "CANC" then
			*|
				if CustOriginalExec <> CustExecID, "" then

					switch CustDateEntered
						case '01-01-2017' to '31-03-2017'
							vnCustsQ[1][1] +=1
							if (CustServiceLvl contains ".SUD") > 0 and (CustServiceLvl contains ".LE") > 0 then
								vnCustsQ[1][2] +=1
							end if
						case '01-04-2017' to '30-06-2017'
							vnCustsQ[2][1] +=1
							if (CustServiceLvl contains ".SUD") > 0 and (CustServiceLvl contains ".LE") > 0 then
								vnCustsQ[2][2] +=1
							end if
						
						case '01-07-2017' to '30-09-2017'
							vnCustsQ[3][1] +=1
							if (CustServiceLvl contains ".SUD") > 0 and (CustServiceLvl contains ".LE") > 0 then
								vnCustsQ[3][2] +=1
							end if
						
						case '01-10-2017' to '31-12-2017'
							vnCustsQ[4][1] +=1
							if (CustServiceLvl contains ".SUD") > 0 and (CustServiceLvl contains ".LE") > 0 then
								vnCustsQ[4][2] +=1
							end if
						
						case '01-01-2018' to '31-03-2018'
							vnCustsQ[5][1] +=1
							if (CustServiceLvl contains ".SUD") > 0 and (CustServiceLvl contains ".LE") > 0 then
								vnCustsQ[5][2] +=1
							end if
						
						default
						
					end switch
				
					nVCusts +=1
				end if
			end if
			NextRecord
		end while
	end subtable

end procedure

|*****************************************************************************************|

procedure lpCountPartners string sExID, date dStartDate, date dEndDate, number nPartners

	SubTable Execs, Unlinked
		|Pass 1...
		SetIndex xgExSponsorID
		FindRecord Eq, sExID
		While SysError = 0 and sExID = ExSponsorID
			if ExTypeIRorID = "ID" and ExRecruitedByID = "", sExID then
				If ExStartDate >= dStartDate and ExStartDate <= dEndDate then

					switch ExStartDate
						case '01-01-2017' to '31-03-2017'
							vnCustsQ[1][3] +=1
						case '01-04-2017' to '30-06-2017'
							vnCustsQ[2][3] +=1
						case '01-07-2017' to '30-09-2017'
							vnCustsQ[3][3] +=1
						case '01-10-2017' to '31-12-2017'
							vnCustsQ[4][3] +=1
						case '01-01-2018' to '31-03-2018'
							vnCustsQ[5][3] +=1
						default
						
					end switch
				
					nPartners +=1
				end if
			end if
			NextRecord
		End While
	
		|Pass 2...
		SetIndex xgExRecuiter2
		FindRecord ge, sExID, dStartDate
		While SysError = 0 and sExID = ExRecruitedByID
			If ExTypeIRorID = "ID" and ExRecruitedByID <> ExSponsorID Then
				If ExStartDate >= dStartDate and ExStartDate <= dEndDate then

					switch ExStartDate
						case '01-01-2017' to '31-03-2017'
							vnCustsQ[1][3] +=1
						case '01-04-2017' to '30-06-2017'
							vnCustsQ[2][3] +=1
						case '01-07-2017' to '30-09-2017'
							vnCustsQ[3][3] +=1
						case '01-10-2017' to '31-12-2017'
							vnCustsQ[4][3] +=1
						case '01-01-2018' to '31-03-2018'
							vnCustsQ[5][3] +=1
						default
						
					end switch
				
					nPartners +=1
				end if
			end if
			NextRecord
		End While
		
	End SubTable

end procedure

|*****************************************************************************************|

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	25-04-2018
Date modified:	27-04-2018
Request ID:		BIM-1013
Requested by:	Charles Wigoder
Notes:			Method to analyse our entry level mobile SIM services,
				before and after Express Day 2018, to see if more are 
				now being activated...

***********************************************************************|

|****************************
Express Day Dates:
	2010 - 17th & 18th April 
	2011 - 2nd - 3rd April 
	2012 - 24th & 25th March
	2013 - 16th & 17th March 
	2014 - 22nd & 23rd March 
	2015 - 21st & 22nd March
	2016 - 19th & 20th March
	2017 - 18th & 19th March
	2018 - 17th & 18th March
****************************|

number a, b, c, d, e
int i

date vdPeriodStart[10], vdPeriodEnd[10]
number vnOrdersBefore[10][10], vnOrdersAfter[10][10]
number vnRecruitedBefore[10][10], vnRecruitedAfter[10][10]
string vcPeriod[10]

handle hnd[1]
string vcAccount
logical vlActivate

date vdCustDateEntered, vdCustLiveDate, vdCustEndDate
string vcCustServiceLvl, vcCnxMobIEMI, vcGrp, vcCustStatus
string vcCnxInitServices, vcInitType
logical vlHP, vlBB, vlMob, vlGas, vlElec
string vcType, vcCustEnteredBy

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

DEFINE HowManyDays	14

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*******************************|
|Define all Express Day weekends...

vcPeriod[1] = "ED_2018"
vdPeriodStart[1] = '17-03-2018'
vdPeriodEnd[1] = '18-03-2018'
|*******************************|


SysFilename = LOC & "Mobile_Activation_Analysis.txt"
FileOpen SysFilename, streamcreate, hnd[1]
if SysError = 0 then
	fileprint hnd[1], "Details", "Account", "Grp", "CustStatus", "CustDateEntered", "CustLiveDate", "CustEndDate", \
	"CustServiceLvl", "CnxMobCLI", "Activated?", "CnxMobPromoCd", "Mobile Tariff", "CnxMobDateIVRReg", "CnxMobIEMI", "InitType", "CnxInitServices", \
	"Type", "CustEnteredBy", "Staff Name"
else
	PopupTitle "Error"
	Alert "Unable to open file", SysFilename
	FileCloseAll
	exit method
end if


subtable Customer
	SetIndex xgCustDateEntrd
	FindRecord ge, '01-01-2018'
	while SysError = 0
		a+=1
		if ((CustServiceLvl contains ".IDP") > 0 or Lookup(CnxExpress, CustAccountNo, xgCnxAccountNo) = true) and Left(UpperCase(CustName), 5) <> "CANC" and (CustName contains "*") = 0 and CustLiveDate <> CustEndDate then
			b+=1
			vcAccount = CustAccountNo

			vdCustDateEntered = CustDateEntered
			vdCustLiveDate = CustLiveDate
			vdCustEndDate = CustEndDate
			vcCustServiceLvl = CustServiceLvl
			vcCustStatus = CustStatus
			vcCustEnteredBy = CustEnteredBy
			
			if Lookup(CnxExpress, CustAccountNo, xgCnxAccountNo) = true then
				vcType = "SalesTeam"
			else
				vcType = "ID"
			end if

			vlHP = false
			vlBB = false
			vlMob = false
			vlGas = false
			vlElec = false
			vcCnxInitServices = Lookup(CnxInitServices, CustAccountNo, xgCnxAccountNo)

			if Mid(vcCnxInitServices, 3, 1) <> "0", "" then
				vlMob = true
			end if
			if Mid(vcCnxInitServices, 5, 1) <> "0", "" then
				vlHP = true
				vlBB = true
			else
				if Mid(vcCnxInitServices, 1, 1) <> "0", "" then
					vlHP = true
				end if
				if Mid(vcCnxInitServices, 4, 1) <> "0", "" then
					vlBB = true
				end if
			end if
			if Mid(vcCnxInitServices, 10, 1) <> "0", "" then
				vlGas = true
			end if
			if Mid(vcCnxInitServices, 11, 1) <> "0", "" then
				vlElec = true
			end if
			
			|*********************************************|
			|Get type via Cnx Initial Services...
			if vlHP = true and vlBB = true then
				if vlGas = true or vlElec = true then
					if vlMob = true then
						vcInitType = "SUD"
					else
						vcInitType = "SUG"
					end if
				else
					if vlMob = true then
						vcInitType = "SUT"
					else
						vcInitType = "Other"
					end if
				end if
			elseif vlGas = true or vlElec = true then
				vcInitType = "SUV"
			else
				vcInitType = "Other"
			end if
			|*********************************************|

			switch CustBillingGroup
				case 2
					vcGrp = "TML"
				case 3
					vcGrp = "UWDC"
				case 4
					vcGrp = "C4B"
				default
					vcGrp = "ERROR"
			end switch
			
			for i = 1 to 1
				switch CustDateEntered
					|Activity before Express Day...
					case DmyAdd(vdPeriodStart[i], - (HowManyDays + 1)) to DmyAdd(vdPeriodStart[i], -1)
						c+=1
						
						subtable Connect
							SetIndex xgCnxAccountNo
							FindRecord eq, vcAccount
							if SysError = 0 then
								subtable CnxMobil
									SetIndex xcCnxMobCLI
									FirstRecord
									while SysError = 0
										vlActivate = false
										|if (CnxMobPromoCd = "MP093", "MP098") and CnxMobDateToBill <> '' then
										if (CnxMobPromoCd = "MP093", "MP094", "MP095", "MP096", "MP097", \
										"MP098", "MP099", "MP100", "MP101", "MP102") and CnxMobDateToBill <> '' then
											if CnxMobDateIVRReg <> '' then
												vlActivate = true
											else
												vlActivate = false
											end if
											if Left(CnxMobIEMI, 3) = "SIM" then
												vcCnxMobIEMI = "SIM"
											else
												vcCnxMobIEMI = "Handset"
											end if
											fileprint hnd[1], "Before ED2018", vcAccount, vcGrp, vcCustStatus, vdCustDateEntered, vdCustLiveDate, vdCustEndDate, \
											vcCustServiceLvl, CnxMobCLI, vlActivate, CnxMobPromoCd, lookup(PromoDescrip, CnxMobPromoCd, xgPromocode), CnxMobDateIVRReg, vcCnxMobIEMI, vcInitType, vcCnxInitServices, \
											vcType, vcCustEnteredBy, Lookup(StaffName, vcCustEnteredBy, xgStaffLogin)
										end if
										NextRecord
									end while
								end subtable
							end if
						end subtable
						
					|Activity after Express Day...	
					case DmyAdd(vdPeriodEnd[i], 1) to DmyAdd(vdPeriodEnd[i], (HowManyDays + 1))
						d+=1

						subtable Connect
							SetIndex xgCnxAccountNo
							FindRecord eq, vcAccount
							if SysError = 0 then
								subtable CnxMobil
									SetIndex xcCnxMobCLI
									FirstRecord
									while SysError = 0
										vlActivate = false
										|if (CnxMobPromoCd = "MP103", "MP108") and CnxMobDateToBill <> '' then
										if (CnxMobPromoCd = "MP103", "MP104", "MP105", "MP106", "MP107", \
										"MP108", "MP109", "MP110", "MP111", "MP112") and CnxMobDateToBill <> '' then
											if CnxMobDateIVRReg <> '' then
												vlActivate = true
											else
												vlActivate = false
											end if
											if Left(CnxMobIEMI, 3) = "SIM" then
												vcCnxMobIEMI = "SIM"
											else
												vcCnxMobIEMI = "Handset"
											end if
											fileprint hnd[1], "After ED2018", vcAccount, vcGrp, vcCustStatus, vdCustDateEntered, vdCustLiveDate, vdCustEndDate, \
											vcCustServiceLvl, CnxMobCLI, vlActivate, CnxMobPromoCd, lookup(PromoDescrip, CnxMobPromoCd, xgPromocode), CnxMobDateIVRReg, vcCnxMobIEMI, vcInitType, vcCnxInitServices, \
											vcType, vcCustEnteredBy, Lookup(StaffName, vcCustEnteredBy, xgStaffLogin)
										end if
										NextRecord
									end while
								end subtable
							end if
						end subtable

					default
						|All other orders...
						|e+=1
				end switch
			next i
		end if
		
		if a mod 100 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	25-04-2018
Date modified:	25-04-2018
Request ID:		BIM-981
Requested by:	Richard Seddon
Notes:			Method to analyse all TML live landlines for the 
				purposes of reconciling tariffs and subtariffs with 
				the goal of reducing / consolidating out many CLI 
				tariffs...

***********************************************************************|

handle hnd1

define PATHNAME "\\it-nas001\share\billdata\gk\logs\"
string vcCustAccountNo, vcCustExecID, vcBillingPeriod, vcBillPeriod, vcBillsInvoice, vcCommisPeriod, vcTemp1
number a, b, vnCalls
number vnCallActualRetail, vnCallWholesale
number vnTypeDuration[4], vnTypeRetail[4], vnTypeWholesale[4]
string vcCLIServiceType, vcMinCallCharge

number vnOptionAmount[10], vnCallDuration

ppMethodInit

EnableInput 1,1,0
ppMessage "", 0
FileCloseAll
PrintDevice ""


SysFilename = PATHNAME & "TML-CLIs-March_2018_Calls.TXT"

FileOpen SysFilename, streamcreate, hnd1

if SysError then
	PopupTitle "Error"
	Alert "Unable to open file", SysFilename
	exit method
end if

fileprint hnd1, "CustAccountNo", "CustName", "CustExecID", "CustStatus", \
"CLINumber", "CLILiveDate", "CLIEndDate", "CLITariff", "CLISubtariff", "CLIWLRDate", "CLICPSDate", "CLIServiceLvl", "MinCallCharge", \
"CallActualRetail", "CallWholesale", "CallDuration", \
"Local_Duration", "Local_Retail", "Local_Wholesale", "National_Duration", "National_Retail", "National_Wholesale", \
"Mobile_Duration", "Mobile_Retail", "Mobile_Wholesale", "Other_Duration", "Other_Retail", "Other_Wholesale", \
"LR £", "Call Bundles £", "Care Packages £", "Select Services £", "Internet LR Charges £", "Other Charges £"


subtable Customer
	SetIndex xgCustBilGrpAccN
	FindRecord ge, "2"
	while SysError = 0 and CustBillingGroup = 2
		a+=1
		vcCustAccountNo = CustAccountNo
		vcCustExecID = CustExecID
		
		subtable Bills
			SetIndex xcBillPeriod
			FindRecord eq, vcBillPeriod
			if SysError = 0 then
				vcBillsInvoice = BillNumber
			end if
		end subtable
		
		subtable CLI
			SetIndex xcCLIServiceType
			FirstRecord
			while SysError = 0
				if (CLIServiceType = "01", "05") and (CLIEndDate = '' or CLIEndDate > Today) then
					b+=1

					vnCallActualRetail = 0
					vnCallWholesale = 0
					
					vnTypeDuration = 0
					vnTypeRetail = 0
					vnTypeWholesale = 0
					
					vnOptionAmount = 0
					
					vcCLIServiceType = CLIServiceType
					
					if CLICallChrgOpt = "0032" then
						vcMinCallCharge = "N"
					else
						vcMinCallCharge = "Y"
					end if
					
					subtable CLIOpts
						SetIndex xcCLIRMOptId
						FirstRecord
						while SysError = 0
							if (CLIRMEndDate = '' or CLIRMEndDate >= Today) then
								|Put monthly options into pots...
								switch Mid(CLIRMOptID, 3, 1)
									case "0"
										vnOptionAmount[1] += Lookup(RMMonthly, CLIRMOptID, xgRMOptID)
									case "A", "B", "F", "S", "T"
										vnOptionAmount[2] += Lookup(RMMonthly, CLIRMOptID, xgRMOptID)
									case "C"
										vnOptionAmount[3] += Lookup(RMMonthly, CLIRMOptID, xgRMOptID)
									case "X"
										vnOptionAmount[4] += Lookup(RMMonthly, CLIRMOptID, xgRMOptID)
									case "I"
										vnOptionAmount[5] += Lookup(RMMonthly, CLIRMOptID, xgRMOptID)
									default
										vnOptionAmount[6] += Lookup(RMMonthly, CLIRMOptID, xgRMOptID)
								end switch
							
							end if
							NextRecord
						end while
					end subtable
				
					vnCalls = 0
					subtable Calls
						SetIndex xcCallCombo
						FirstRecord
						while SysError = 0
							vnCalls +=1
							If CallDuplicate <> "D" Then
								vnCallActualRetail+=CallActRetail
								vnCallWholesale+=CallWholesale
								vnCallDuration += CallDuration
								
								|Added - GK - 23-06-2010...
								switch Left(CallDestType, 1)
									case 0				|Local Calls...
										vnTypeDuration[1]	+= CallDuration
										vnTypeRetail[1]		+= CallActRetail
										vnTypeWholesale[1]	+= CallWholesale
									case 1				|National Calls...
										vnTypeDuration[2]	+= CallDuration
										vnTypeRetail[2]		+= CallActRetail
										vnTypeWholesale[2]	+= CallWholesale
									case 2				|Mobile Calls...
										vnTypeDuration[3]	+= CallDuration
										vnTypeRetail[3]		+= CallActRetail
										vnTypeWholesale[3]	+= CallWholesale
									default				|Other Calls...
										vnTypeDuration[4]	+= CallDuration
										vnTypeRetail[4]		+= CallActRetail
										vnTypeWholesale[4]	+= CallWholesale
								end switch
								
							end if

							if vnCalls mod 100 = 0 then
								ppMessage "Processing Account No: " & vcCustAccountNo & " ..... CLI Number: " & CLINumber & \
								"\nPlease wait while call data is processed for TML Dealer: " & vcCustExecID & \
								"\nTotal Customers Processed: " & a & " ..... Calls: " & vnCalls, 0
							end if

							NextRecord
						end while
					end subtable
			
					|********************************************************************|

					if vnCallActualRetail = 0 and vnCallWholesale = 0 and vnOptionAmount = 0 then
						|Do nothing...
					else

						vnCallActualRetail	= vnCallActualRetail / 1000
						vnCallWholesale		= vnCallWholesale / 1000
						vnCallDuration = vnCallDuration / 60
						
						vnTypeDuration[1]	= vnTypeDuration[1] / 60
						vnTypeRetail[1]		= vnTypeRetail[1] /1000
						vnTypeWholesale[1]	= vnTypeWholesale[1] / 1000
						vnTypeDuration[2]	= vnTypeDuration[2] / 60
						vnTypeRetail[2]		= vnTypeRetail[2] /1000
						vnTypeWholesale[2]	= vnTypeWholesale[2] / 1000
						vnTypeDuration[3]	= vnTypeDuration[3] / 60
						vnTypeRetail[3]		= vnTypeRetail[3] /1000
						vnTypeWholesale[3]	= vnTypeWholesale[3] / 1000
						vnTypeDuration[4]	= vnTypeDuration[4] / 60
						vnTypeRetail[4]		= vnTypeRetail[4] /1000
						vnTypeWholesale[4]	= vnTypeWholesale[4] / 1000

						fileprint hnd1, Lookup(CustAccountNo), Lookup(CustName), Lookup(CustExecID), Lookup(CustStatus), \
						CLINumber, CLILiveDate, CLIEndDate, CLITariff, CLISubTariff, CLIWLRDate, CLICPSDate, CLIServiceLvl, vcMinCallCharge, \
						vnCallActualRetail, vnCallWholesale, vnCallDuration, \
						vnTypeDuration[1], vnTypeRetail[1], vnTypeWholesale[1], vnTypeDuration[2], vnTypeRetail[2], vnTypeWholesale[2], \
						vnTypeDuration[3], vnTypeRetail[3], vnTypeWholesale[3], vnTypeDuration[4], vnTypeRetail[4], vnTypeWholesale[4], \
						vnOptionAmount[1], vnOptionAmount[2], vnOptionAmount[3], vnOptionAmount[4], vnOptionAmount[5], vnOptionAmount[6]

					end if
					|********************************************************************|
					
				end if
				
				NextRecord
			end while
		end subtable
		
		if a mod 100 = 0 then
			ppMessage "Please wait while the TML Profit Analysis Report for" & \
			"\nProcessing Account No: " & vcCustAccountNo & "     ...  " & a & \
			"\nTotal CLIs processed: " & b, 5
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd1
FileCloseAll

PopupTitle "Finished: TML Profit Analysis"
Alert "All files are now created.....", SysFilename

ppMessage "", 0

*|

|========================================================================================================================

|*

	|Code for BillExchange.jcl to set the ".SUV", ".SUG", ".SUD" and ".SUT" CnxServiceLvl and CustServiceLvl flags - create a task

				|PUBLISH:EQN-1113 23-04-2018 GK - deal with the flagging of the sign-up type...
				if bPickBC = true or (bPickHP = true and bPickBB = true) then
					if bPickGas = true or bPickElec = true then
						if bPickMobPM = true or bPickMobBB = true then
							|Double Gold...
							sCustAccountStatus = "double gold"
						else
							|Gold...
							sCustAccountStatus = "gold energy"
						end if
					else
						if bPickMobPM = true or bPickMobBB = true then
							|GoldTalk...
							sCustAccountStatus = "gold talk"
						else
							|Other...
							sCustAccountStatus = "standard"
						end if
					end if
				else
					|Value...
					sCustAccountStatus = "standard"
				end if
				
		|Code for ppCustDeadOrAlive

			|Set the flag for the initial services that Customer signed up to...
			if sResult <> "" then
				ppCLIServiceLvlReplace CnxServiceLvl, ".SU", sResult
				
				|PUBLISH:EQN-1113 23-04-2018 GK - deal with updating the CnxInitServices bit flags where an additional service was added before the 10th of the month following sign-up...
				dDay10NextMonth = Dmy(11, DmyAdd(CustDateEntered, , 1), DmyAdd(CustDateEntered, , 1))
				if Today <= dDay10NextMonth Then
					for j = 1 to 15
						if (mid(CnxInitServices, j, 1) = "0", "") and vlServ[j] = true then
							mid(CnxInitServices, j, 1) = "1"
						end if
					next j
				end if

			end if
	

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	19-04-2018
Date modified:	20-04-2018
Request ID:		BIM-xxx
Requested by:	Gary Kaufman
Notes:			Method to report on discrepencies between the type of 
				services signed up (CnxInitServices) for and the flags 
				(CustServiceLvl) applied...

***********************************************************************|


number a, b, c, d, e
string vcCnxInitServices, vcInitType
logical vlHP, vlBB, vlMob, vlGas, vlElec
handle hnd[1]

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

DEFINE CR Chr(13) & Chr(10)


ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

SysFilename = LOC & "CustServiceLvl_Issues.txt"
FileOpen SysFilename, streamcreate, hnd[1]
if SysError = 0 then
	fileprint hnd[1], "CustAccountNo", "CustName", "Flagged as", "Should by", "CustDateEntered", "CustLiveDate", "CustEndDate", "CustEnteredBy", "CustServiceLvl", "CnxInitServices", "CustBillingGroup"
else
	PopupTitle "Error"
	Alert "Unable to open file", SysFilename
	FileCloseAll
	exit method
end if


subtable Customer
	SetIndex xgCustDateEntrd
	FirstRecord
	while SysError = 0
		a+=1
		if (CustServiceLvl contains ".IDP") > 0 and CustBillingGroup = 3 then	|and CustEnteredBy = "AUTOWEB" then

			vlHP = false
			vlBB = false
			vlMob = false
			vlGas = false
			vlElec = false
			vcCnxInitServices = Lookup(CnxInitServices, CustAccountNo, xgCnxAccountNo)

			if Mid(vcCnxInitServices, 3, 1) <> "0", "" then
				vlMob = true
			end if
			if Mid(vcCnxInitServices, 5, 1) <> "0", "" then
				vlHP = true
				vlBB = true
			else
				if Mid(vcCnxInitServices, 1, 1) <> "0", "" then
					vlHP = true
				end if
				if Mid(vcCnxInitServices, 4, 1) <> "0", "" then
					vlBB = true
				end if
			end if
			if Mid(vcCnxInitServices, 10, 1) <> "0", "" then
				vlGas = true
			end if
			if Mid(vcCnxInitServices, 11, 1) <> "0", "" then
				vlElec = true
			end if
			
			|*********************************************|
			|Get type via Cnx Initial Services...
			if vlHP = true and vlBB = true then
				if vlGas = true or vlElec = true then
					if vlMob = true then
						vcInitType = "SUD"
					else
						vcInitType = "SUG"
					end if
				else
					if vlMob = true then
						vcInitType = "SUT"
					else
						vcInitType = "Other"
					end if
				end if
			elseif vlGas = true or vlElec = true then
				vcInitType = "SUV"
			else
				vcInitType = "Other"
			end if
			|*********************************************|
			
			if (CustServiceLvl contains ".SUD") > 0 and vcInitType <> "SUD" then
				b+=1
				fileprint hnd[1], CustAccountNo, CustName, "SUD", vcInitType, CustDateEntered, CustLiveDate, CustEndDate, CustEnteredBy, CustServiceLvl, vcCnxInitServices, CustBillingGroup
			elseif (CustServiceLvl contains ".SUG") > 0 and vcInitType <> "SUG" then
				c+=1
				fileprint hnd[1], CustAccountNo, CustName, "SUG", vcInitType, CustDateEntered, CustLiveDate, CustEndDate, CustEnteredBy, CustServiceLvl, vcCnxInitServices, CustBillingGroup
			elseif (CustServiceLvl contains ".SUT") > 0 and vcInitType <> "SUT" then
				d+=1
				fileprint hnd[1], CustAccountNo, CustName, "SUT", vcInitType, CustDateEntered, CustLiveDate, CustEndDate, CustEnteredBy, CustServiceLvl, vcCnxInitServices, CustBillingGroup
			elseif (CustServiceLvl contains ".SUV") > 0 and (vcInitType <> "SUV", "Other") then
				e+=1
				fileprint hnd[1], CustAccountNo, CustName, "SUV", vcInitType, CustDateEntered, CustLiveDate, CustEndDate, CustEnteredBy, CustServiceLvl, vcCnxInitServices, CustBillingGroup
			end if

		end if	

		if a mod 1000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if

		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

print "Total Processed: " & a
print "Double Gold sign-up Errors: " & b
print "Gold sign-up Errors: " & c
print "GoldTalk sign-up Errors: " & d
print "Value sign-up Errors: " & e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	19-04-2018
Date modified:	19-04-2018
Request ID:		BIM-xxx
Requested by:	Chris Thompson
Notes:			Method to report on accounts that have been lapsed 
				for more than 3 years or more than 7 years for 
				GDPR project...

***********************************************************************|

number a, b, c, d, e

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

subtable Customer
	SetIndex xgCustAccountNo
	FirstRecord
	while SysError = 0
		a+=1
		if CustEndDate <> '' then
			if CustEndDate <= DmyAdd(Today,,,-3) then
				b+=1
				if CustOutstanding <> 0 then
					c+=1
				end if
			end if
			if CustEndDate <= DmyAdd(Today,,,-7) then
				d+=1
				if CustOutstanding <> 0 then
					e+=1
				end if
			end if
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

print "Total Processed: " & a
print "Dead > 3 years: " & b
print "Dead > 3 years with something on ledger: " & c
print "Dead > 7 years: " & d
print "Dead > 7 years with something on ledger: " & e


ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	18-04-2018
Date modified:	20-04-2018
Request ID:		BIM-984
Requested by:	Charles Wigoder
Notes:			Method to analyse the activity of our partners in 
				the weeks leading up to and the weeks following 
				Express Day...

***********************************************************************|

|****************************
Express Day Dates:
	2010 - 17th & 18th April 
	2011 - 2nd - 3rd April 
	2012 - 24th & 25th March
	2013 - 16th & 17th March 
	2014 - 22nd & 23rd March 
	2015 - 21st & 22nd March
	2016 - 19th & 20th March
	2017 - 18th & 19th March
	2018 - 17th & 18th March
****************************|

number a, b, c, d, e
int i

date vdPeriodStart[10], vdPeriodEnd[10]
number vnOrdersBefore[10][10], vnOrdersAfter[10][10]
number vnRecruitedBefore[10][10], vnRecruitedAfter[10][10]
string vcPeriod[10]
string vcType, vcCnxInitServices, vcInitType

logical vlHP, vlBB, vlMob, vlGas, vlElec

DEFINE HowManyDays	28

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*******************************|
|Define all Express Day weekends...
vcPeriod[1] = "ED_2010"
vdPeriodStart[1] = '17-04-2010'
vdPeriodEnd[1] = '18-04-2010'

vcPeriod[2] = "ED_2011"
vdPeriodStart[2] = '02-04-2011'
vdPeriodEnd[2] = '03-04-2011'

vcPeriod[3] = "ED_2012"
vdPeriodStart[3] = '24-03-2012'
vdPeriodEnd[3] = '25-03-2012'

vcPeriod[4] = "ED_2013"
vdPeriodStart[4] = '16-03-2013'
vdPeriodEnd[4] = '17-03-2013'

vcPeriod[5] = "ED_2014"
vdPeriodStart[5] = '22-03-2014'
vdPeriodEnd[5] = '23-03-2014'

vcPeriod[6] = "ED_2015"
vdPeriodStart[6] = '21-03-2015'
vdPeriodEnd[6] = '22-03-2015'

vcPeriod[7] = "ED_2016"
vdPeriodStart[7] = '19-03-2016'
vdPeriodEnd[7] = '20-03-2016'

vcPeriod[8] = "ED_2017"
vdPeriodStart[8] = '18-03-2017'
vdPeriodEnd[8] = '19-03-2017'

vcPeriod[9] = "ED_2018"
vdPeriodStart[9] = '17-03-2018'
vdPeriodEnd[9] = '18-03-2018'
|*******************************|

|print "Event" & "," & "CustAccountNo" & "," & "CustName" & "," & "CustServiceLvl" & "," & "CnxInitServices" & "," & "CustDateEntered" & "," & "CustEnteredBy" & "," & "CustEligibleSvs" & "," & "Type" & "," & "InitType"

subtable Customer
	SetIndex xgCustDateEntrd
	FindRecord ge, '01-01-2010'
	while SysError = 0
		a+=1
		if (CustServiceLvl contains ".IDP") > 0 and CustBillingGroup = 3 then	|and CustEnteredBy = "AUTOWEB" then
			b+=1
			for i = 1 to 9
				vcType = ""
				vlHP = false
				vlBB = false
				vlMob = false
				vlGas = false
				vlElec = false
				vcInitType = ""
				vcCnxInitServices = Lookup(CnxInitServices, CustAccountNo, xgCnxAccountNo)

				if Mid(vcCnxInitServices, 3, 1) <> "0", "" then
					vlMob = true
				end if
				if Mid(vcCnxInitServices, 5, 1) <> "0", "" then
					vlHP = true
					vlBB = true
				else
					if Mid(vcCnxInitServices, 1, 1) <> "0", "" then
						vlHP = true
					end if
					if Mid(vcCnxInitServices, 4, 1) <> "0", "" then
						vlBB = true
					end if
				end if
				if Mid(vcCnxInitServices, 10, 1) <> "0", "" then
					vlGas = true
				end if
				if Mid(vcCnxInitServices, 11, 1) <> "0", "" then
					vlElec = true
				end if
				
				|*********************************************|
				|Get type via Cnx Initial Services...
				if vlHP = true and vlBB = true then
					if vlGas = true or vlElec = true then
						if vlMob = true then
							vcInitType = "DoubleGold"
						else
							vcInitType = "Gold"
						end if
					else
						if vlMob = true then
							vcInitType = "GoldTalk"
						else
							vcInitType = "Other"
						end if
					end if
				elseif vlGas = true or vlElec = true then
					vcInitType = "Value"
				else
					vcInitType = "Other"
				end if
				|*********************************************|
				
				switch CustDateEntered
					|Activity before Express Day...
					case DmyAdd(vdPeriodStart[i], - (HowManyDays + 1)) to DmyAdd(vdPeriodStart[i], -1)
						c+=1
						vnOrdersBefore[i][1] += 1
						
						switch vcInitType
							case "DoubleGold"
								vnOrdersBefore[i][2] += 1
							case "Gold"
								vnOrdersBefore[i][3] += 1
							case "Value"
								vnOrdersBefore[i][4] += 1
							case "GoldTalk"
								vnOrdersBefore[i][5] += 1
							default
								vnOrdersBefore[i][6] += 1
						end switch
						
						|*
						if (CustServiceLvl contains ".SUD") > 0 then
							vnOrdersBefore[i][2] += 1
							vcType = "SUD"
						elseif (CustServiceLvl contains ".SUG") > 0 then
							vnOrdersBefore[i][3] += 1
							vcType = "SUG"
						elseif (CustServiceLvl contains ".SUV") > 0 then
							vnOrdersBefore[i][4] += 1
							vcType = "SUV"
						elseif (CustServiceLvl contains ".SUT") > 0 then
							vnOrdersBefore[i][5] += 1
							vcType = "SUT"
						end if
						*|
						
						if (CustServiceLvl contains ".LRO") > 0 then
							vnOrdersBefore[i][7] += 1
						end if
						if i = 9 then
							|print "Before" & "," & CustAccountNo & "," & CustName & "," & CustServiceLvl & "," & vcCnxInitServices & "," & CustDateEntered & "," & CustEnteredBy & "," & CustEligibleSvs & "," & vcType & "," & vcInitType
						end if
						
					|Activity after Express Day...	
					case DmyAdd(vdPeriodEnd[i], 1) to DmyAdd(vdPeriodEnd[i], (HowManyDays + 1))
						d+=1
						vnOrdersAfter[i][1] += 1

						switch vcInitType
							case "DoubleGold"
								vnOrdersAfter[i][2] += 1
							case "Gold"
								vnOrdersAfter[i][3] += 1
							case "Value"
								vnOrdersAfter[i][4] += 1
							case "GoldTalk"
								vnOrdersAfter[i][5] += 1
							default
								vnOrdersAfter[i][6] += 1
						end switch
						
						|*
						if (CustServiceLvl contains ".SUD") > 0 then
							vnOrdersAfter[i][2] += 1
							vcType = "SUD"
						elseif (CustServiceLvl contains ".SUG") > 0 then
							vnOrdersAfter[i][3] += 1
							vcType = "SUG"
						elseif (CustServiceLvl contains ".SUV") > 0 then
							vnOrdersAfter[i][4] += 1
							vcType = "SUV"
						elseif (CustServiceLvl contains ".SUT") > 0 then
							vnOrdersAfter[i][5] += 1
							vcType = "SUT"
						end if
						*|
						if (CustServiceLvl contains ".LRO") > 0 then
							vnOrdersAfter[i][7] += 1
						end if
						if i = 9 then
							|print "After" & "," & CustAccountNo & "," & CustName & "," & CustServiceLvl & "," & vcCnxInitServices & "," & CustDateEntered & "," & CustEnteredBy & "," & CustEligibleSvs & "," & vcType & "," & vcInitType
						end if
					default
						|All other orders...
						|e+=1
				end switch
			next i
		end if
		
		if a mod 1000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

subtable Execs
	SetIndex xgExStartDate
	FindRecord ge, '01-01-2010'
	while SysError = 0
		if ExNetwork = 1 and ExTypeIRorID = "ID" then
			e+=1
			for i = 1 to 9
				switch ExStartDate
					|Activity before Express Day...
					case DmyAdd(vdPeriodStart[i], - (HowManyDays + 1)) to DmyAdd(vdPeriodStart[i], -1)
						|c+=1
						vnRecruitedBefore[i][1] += 1
					|Activity after Express Day...	
					case DmyAdd(vdPeriodEnd[i], 1) to DmyAdd(vdPeriodEnd[i], (HowManyDays + 1))
						|d+=1
						vnRecruitedAfter[i][1] += 1
					default
						|All other orders...
						|e+=1
				end switch
			next i
		end if

		if e mod 1000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable


|print "Period, Orders 28 days before, # of Orders Before, # of DG Before, # of Gold Before, # of Value Before, # Home Owners Before, Orders 28 days after, # of Orders After, # of DG After, # of Gold After, # of Value After, # Home Owners After"
|print "Period, Orders 28 days before, # of Orders Before, % of DG Before, % of Gold Before, % of Value Before, % Home Owners Before, Orders 28 days after, # of Orders After, % of DG After, % of Gold After, % of Value After, % Home Owners After"
print "Period, Period (when), Order date ref (" & HowManyDays & " days), # IDs Recruited, # of Orders, % of DG, % of Gold, % of Value, % of GoldTalk, % of Other, % Home Owners"
for i = 1 to 9
	|*
	print vcPeriod[i] &","& vdPeriodStart[i] &","& vnOrdersBefore[i][1] &","& vnOrdersBefore[i][2] &","& vnOrdersBefore[i][3] &","& vnOrdersBefore[i][4] &","& vnOrdersBefore[i][5] \
	 &","& vdPeriodEnd[i] &","& vnOrdersAfter[i][1] &","& vnOrdersAfter[i][2] &","& vnOrdersAfter[i][3] &","& vnOrdersAfter[i][4] &","& vnOrdersAfter[i][5]
	*|
	|*
	print vcPeriod[i] &","& vdPeriodStart[i] &","& vnOrdersBefore[i][1] &","& vnOrdersBefore[i][2] / vnOrdersBefore[i][1] &","& vnOrdersBefore[i][3] / vnOrdersBefore[i][1] &","& vnOrdersBefore[i][4] / vnOrdersBefore[i][1] &","& vnOrdersBefore[i][5] / vnOrdersBefore[i][1] \
	&","& vdPeriodEnd[i] &","& vnOrdersAfter[i][1] &","& vnOrdersAfter[i][2] / vnOrdersBefore[i][1] &","& vnOrdersAfter[i][3] / vnOrdersBefore[i][1] &","& vnOrdersAfter[i][4] / vnOrdersBefore[i][1] &","& vnOrdersAfter[i][5] / vnOrdersBefore[i][1]
	*|
	print vcPeriod[i] & "," & vcPeriod[i] & "_Before" &","& vdPeriodStart[i] &","& vnRecruitedBefore[i][1] &","& vnOrdersBefore[i][1] &","& vnOrdersBefore[i][2] / vnOrdersBefore[i][1] &","& vnOrdersBefore[i][3] / vnOrdersBefore[i][1] &","& vnOrdersBefore[i][4] / vnOrdersBefore[i][1] &","& vnOrdersBefore[i][5] / vnOrdersBefore[i][1] &","& vnOrdersBefore[i][6] / vnOrdersBefore[i][1]  &","& vnOrdersBefore[i][7] / vnOrdersBefore[i][1]
	print vcPeriod[i] & "," & vcPeriod[i] & "_After" &","& vdPeriodEnd[i] &","& vnRecruitedAfter[i][1] &","& vnOrdersAfter[i][1] &","& vnOrdersAfter[i][2] / vnOrdersAfter[i][1] &","& vnOrdersAfter[i][3] / vnOrdersAfter[i][1] &","& vnOrdersAfter[i][4] / vnOrdersAfter[i][1] &","& vnOrdersAfter[i][5] / vnOrdersAfter[i][1] &","& vnOrdersAfter[i][6] / vnOrdersAfter[i][1] &","& vnOrdersAfter[i][7] / vnOrdersAfter[i][1]
next i

FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	17-04-2018
Date modified:	18-04-2018
Request ID:		BIM-xxx
Requested by:	Sri Kara / Gary Kaufman
Notes:			Method to "potentially" flag Customer accounts 
				(as Pure Sales) that are currently being skipped 
				in overnight process as they are more than 560 
				days "lapsed"...

***********************************************************************|

number a, b, c, d, e
handle hnd[2]
string vcAccount, vcExID
number vnCounter[10]
string vcTemp[100], vcSysFileName
logical vlUpdate

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*****************************************************************|

|Define input file...
|SysFilename = "\\It-nas001\share\Billdata\GK\Logs\PureSales_Cleanup-20180417.txt"
SysFilename = "\\It-nas001\share\Billdata\GK\Logs\PureSales_Cleanup-20180418.txt"
FileOpen SysFilename, streamreadonly, hnd[2]
if SysError  then
	Alert "Failed to open file", SysFilename
	exit method
end if

|*****************************************************************|

fileinputline hnd[2], vcTemp[1]

|*****************************************************************|

vlUpdate = false

while SysError <> 4
	a+=1
	subtable Customer
		SetIndex xgCustAccountNo
		FindRecord eq, vcTemp[1]
		if SysError = 0 then
			b+=1
			ppCustDeadOrAlive
			if vlUpdate = true then
				c+=1
				ReplaceRecord
			end if
		else
			d+=1
			print "Account not found: " & vcTemp[1]
		end if
	end subtable
	
	if a mod 100 = 0 then
		ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
	end if

	fileinputline hnd[2], vcTemp[1]

end while

FileClose hnd[1]
FileClose hnd[2]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	10-04-2018
Date Modified:	10-04-2018
Request ID:		BIM-973
Requested by:	Gary Kaufman
Notes:			Method to identify accounts where there us NO 
				CustExecID and report these accounts to file
				for further investigation and clean-up...

***********************************************************************|

handle hnd[1]
number a, b, c, d, e
string vcGrp, vcDebt, vcPartnerAccount, vcStatus[20], vcKlaxon
number vnAge, vnCusts, vnVCusts, vnPartners
date vdStartDate, vdEndDate
logical vlUpdate


DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

DEFINE CR Chr(13) & Chr(10)


ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

vlUpdate = false

SysFilename = LOC & "Missing_Partner_Accounts.txt"
FileOpen SysFilename, streamcreate, hnd[1]
if SysError = 0 then
	fileprint hnd[1], "CustAccountNo", "CustName", "CustDateEntered", "CustLiveDate", "CustEndDate", "CustBillingGroup", "CustStatus", "CustEnteredBy"
else
	PopupTitle "Error"
	Alert "Unable to open file", SysFilename
	FileCloseAll
	exit method
end if


subtable Customer
	SetIndex xgCustBilGrpAccN
	FirstRecord
	while SysError = 0
		a+=1

		if CustExecID = "" then
			b+=1
			fileprint hnd[1], CustAccountNo, CustName, CustDateEntered, CustLiveDate, CustEndDate, CustBillingGroup, CustStatus, CustEnteredBy
		end if
		
		if a mod 1000 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert a, b, c, d

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	13-03-2018
Date modified:	13-03-2018
Request ID:		BIM-927
Requested by:	Alex Haitoglou / Charles Wigoder / Lucy Bonney
Notes:			Method to take a list of Partners and append extra 
				details based on criteria supplied (GL & SGL in Title) 
				that will have an increase in their residual income 
				so we can contact them following our Compensation Plan 
				changes...

***********************************************************************|

number a, b, c, d, e
handle hnd[2]
string vcAccount, vcExID
number vnCounter[10]
string vcTemp[100], vcSysFileName
string vcStatus[20]
number vnChange
string vcGrp, vcJoined

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*****************************************************************|

|Define output file...
vcSysFilename = LOC & "GRI_OutputFile-" & FILEDATE & ".txt"
FileOpen vcSysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", vcSysFilename
	exit method
end if

|*****************************************************************|

|Define input file...
SysFilename = "\\It-nas001\share\Billdata\GK\Logs\GRI_InputFile-20180313am.csv"
FileOpen SysFilename, streamreadonly, hnd[2]
if SysError  then
	Alert "Failed to open file", SysFilename
	exit method
end if

|*****************************************************************|
|Load & Print Header 1...

fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9]

fileprint hnd[1], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], \
"ExName", "ExStartDate", \
"ExTitle", "ExInits", "ExFornames", "ExSurname", \
"ExAddress1", "ExAddress2", "ExAddress3", "ExAddress4", "ExAddress5", "ExPostcode", \
"ExMobile", "ExEMail", "Partner_Status", "Partner_Title", \
"Group", "Joined"

fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9]

|*****************************************************************|

|For referencing the Partner Title...
vcStatus = "D", "QD", "TL", "STL", "GL", "SGL", "NGL", "NNL", "NNL1", "NNL2", "NNL3", "NNL4", "NNL5"


while SysError <> 4
	a+=1
	if Len(vcTemp[1]) < 6 then
		
		if Len(vcTemp[1]) < 4 then
			vcTemp[1] = "000" & vcTemp[1]
		elseif Len(vcTemp[1]) < 5 then
			vcTemp[1] = "00" & vcTemp[1]
		else
			vcTemp[1] = "0" & vcTemp[1]
		end if
	end if
	subtable Execs
		SetIndex xgExID
		FindRecord eq, vcTemp[1]
		if SysError = 0 then
			b+=1
		
			|Print to file..
			if vcStatus[ExAStatus] = "GL", "SGL" then
				c+=1
				
				vnChange = vcTemp[9]
				vcGrp  = ""
				switch vnChange
					case 0 to 1.5
						vcGrp = "0-1%"
					case <= 2.5
						vcGrp = "1-2%"
					case <= 4.5
						vcGrp = "2-4%"
					case <= 7
						vcGrp = "4-6%"
					case <= 10
						vcGrp = "7-9%"
					default
						vcGrp = "more than 10%"
				end switch
				
				if ExStartDate < '28-02-1998' then
					vcJoined = "PRE CHARLES"
				else
					vcJoined = "POST"
				end if
				
				fileprint hnd[1], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], \
				ExName, ExStartDate, \
				ExTitle, ExInits, ExFornames, ExSurname, \
				ExAddress1, ExAddress2, ExAddress3, ExAddress4, ExAddress5, ExPostcode, \
				ExMobile, ExEMail, ExCStatus, vcStatus[ExAStatus], \
				vcGrp, vcJoined
			end if
			
		else
			d+=1
			print "Unable to locate Partner: " & vcTemp[1] & "," & vcTemp[2] & "," & vcTemp[9]
			if vctemp[2] = "GL", "SGL" then
				e+=1	
			end if
		end if
	end subtable
	
	if a mod 10 = 0 then
		ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
	end if

	fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9]

end while

FileClose hnd[1]
FileClose hnd[2]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	07-03-2018
Date Modified:	13-03-2018
Request ID:		BIM-928
Requested by:	Gary Kaufman
Notes:			Express Day 2018 Data Export: PARTNERS
				This method will create a data dump for the 
				Express Day prize draw application and the 
				"Win a Mini" draw reference data...

***********************************************************************|

handle hnd[1]
number a, b, c, d, e
string vcGrp, vcDebt, vcPartnerAccount, vcStatus[20], vcKlaxon
number vnAge, vnCusts, vnVCusts, vnPartners
date vdStartDate, vdEndDate
logical vlUpdate


DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

DEFINE CR Chr(13) & Chr(10)


ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

vlUpdate = false

vdStartDate = '19-03-2017'
vdEndDate = Today

SysFilename = LOC & "ED2018_Draw-Execs.txt"
FileOpen SysFilename, streamcreate, hnd[1]
if SysError = 0 then
		fileprint hnd[1], "ExID", "ExName", "ExStartDate", "ExEndDate", "Age", \
		"ExTitle", "ExInits", "ExFornames", "ExSurname", \
		"ExAddress1", "ExAddress2", "ExAddress3", "ExAddress4", "ExAddress5", "ExPostcode", \
		"ExPhone", "ExMobile", "ExEMail", "ExServiceLvl",  \
		"Personal_Customers", "Group_Customers", "Partner_CustAccount", "Partner_Status", "Partner_Title", "ExRecruitedByID", "ExTypeIRorID", \
		"Customers_since_ED2017", "Virtual_Customers_since_ED2017", "Partners_since_ED2017", "Klaxon?"
else
	PopupTitle "Error"
	Alert "Unable to open file", SysFilename
	FileCloseAll
	exit method
end if

|For referencing the Partner Title...
vcStatus = "D", "QD", "TL", "STL", "GL", "SGL", "NGL", "NNL", "NNL1", "NNL2", "NNL3", "NNL4", "NNL5"

subtable Execs
	SetIndex xgExNetworkExID
	FindRecord eq, 1
	while SysError = 0 and ExNetwork = 1
		a+=1

		if ExRecruitedByID <> "TEL0002" and (ExID <> "SALE00", "SALE01", "SALE99", "TEL0000", "TEL0001", "TEL0002", "TEL0003", "Z12345") and ExStartDate <> '' and ExEndDate = '' then
			b+=1
			if ExDOB <> '' then
				vnAge = Years(ExDOB, Today)
			elseif ExDOB2 <> '' then
				vnAge = Years(ExDOB2, Today)
			else
				vnAge = 0
			end if
			
			vnCusts = 0
			vnVCusts = 0
			vnPartners = 0
			
			|Count customer gathering activity...
			lpCountCustomers ExID, vdStartDate, vdEndDate, vnCusts, vnVCusts
			|Count partner recruitment activity...
			lpCountPartners ExID, vdStartDate, vdEndDate, vnPartners
			
			|Eligible for Klaxon draw?...
			vcKlaxon = "No"
			if vnPartners >= 1 or vnCusts >= 1 or vnVCusts >= 1 then
				c+=1
				if ExAStatus <= 5 then
					d+=1
					vcKlaxon = "Yes"
				end if
			end if
			
			fileprint hnd[1], ExID, ExName, ExStartDate, ExEndDate, vnAge, \
			ExTitle, ExInits, ExFornames, ExSurname, \
			ExAddress1, ExAddress2, ExAddress3, ExAddress4, ExAddress5, ExPostcode, \
			ExPhone, ExMobile, ExEMail, ExServiceLvl, \
			ExNoPCustomers, ExGroupVol, ExCustAccount, ExCStatus, vcStatus[ExAStatus], ExRecruitedByID, ExTypeIRorID, \
			vnCusts, vnVCusts, vnPartners, vcKlaxon
		end if
		
		if a mod 1000 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert a, b, c, d

ppMessage "", 0

|*****************************************************************************************|

procedure lpCountCustomers string sExID, date dStartDate, date dEndDate, number nCusts, number nVCusts

	|Count Pure Sales...
	subtable Customer
		SetIndex xgCustExecID
		FindRecord ge, sExID, dStartDate
		while SysError = 0 and CustExecID = sExID and CustDateEntered <= dEndDate
			if (CustServiceLvl contains ".IDP") > 0 and \
			((CustLiveDate <> '' and CustLiveDate <> CustEndDate) or (CustLiveDate = '' and CustDateEntered >= DmyAdd(dEndDate,,-2))) and Left(UpperCase(CustName), 5) <> "CANC" then
				nCusts +=1
			end if
			NextRecord
		end while
	end subtable

	|Also count virtual Customers...
	subtable Customer
		SetIndex xgCustOriginalEx
		FindRecord ge, sExID, dStartDate
		while SysError = 0 and CustOriginalExec = sExID and CustDateEntered <= dEndDate
			if (CustServiceLvl contains ".IDP") > 0 and \
			((CustLiveDate <> '' and CustLiveDate <> CustEndDate) or (CustLiveDate = '' and CustDateEntered >= DmyAdd(dEndDate,,-2))) and Left(UpperCase(CustName), 5) <> "CANC" then
				if CustOriginalExec <> CustExecID, "" then
					nVCusts +=1
				end if
			end if
			NextRecord
		end while
	end subtable

end procedure

|*****************************************************************************************|

procedure lpCountPartners string sExID, date dStartDate, date dEndDate, number nPartners

	SubTable Execs, Unlinked
		|Pass 1...
		SetIndex xgExSponsorID
		FindRecord Eq, sExID
		While SysError = 0 and sExID = ExSponsorID
			if ExTypeIRorID = "ID" and ExRecruitedByID = "", sExID then
				If ExStartDate >= dStartDate and ExStartDate <= dEndDate then
					nPartners +=1
				end if
			end if
			NextRecord
		End While
	
		|Pass 2...
		SetIndex xgExRecuiter2
		FindRecord ge, sExID, dStartDate
		While SysError = 0 and sExID = ExRecruitedByID
			If ExTypeIRorID = "ID" and ExRecruitedByID <> ExSponsorID Then
				If ExStartDate >= dStartDate and ExStartDate <= dEndDate then
					nPartners +=1
				end if
			end if
			NextRecord
		End While
		
	End SubTable

end procedure

|*****************************************************************************************|

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	07-03-2018
Date Modified:	13-03-2018
Request ID:		BIM-928
Requested by:	Gary Kaufman
Notes:			Express Day 2018 Data Export: CUSTOMERS
				This method will create a data dump for the 
				Express Day prize draw application and the 
				"Win a Mini" draw reference data...

***********************************************************************|

handle hnd[1]
number a, b, c, d, e
string vcGrp, vcDebt, vcPartnerAccount
number vnAge

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

DEFINE CR Chr(13) & Chr(10)


ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0


SysFilename = LOC & "ED2018_Draw-Custs.txt"
FileOpen SysFilename, streamcreate, hnd[1]
if SysError = 0 then
	fileprint hnd[1], "CustAccountNo", "CustName", "Grp", "Age", \
	"CustContTitle", "CustContInitials", "CustContFirstnam", "CustContSurname", \
	"CustAdd1", "CustAdd2", "CustAdd3", "CustAdd4", "CustCounty", "CustPostCode", \
	"CustPhone", "CustMobile", "CustEmail", \
	"CustExecID", "CustServiceLvl", "CustDateEntered", "CustLiveDate", "CustEndDate", \
	"CustConnServices", "CustStatus", "Debt?", "CustOriginalExec", "Partner Account?"
else
	PopupTitle "Error"
	Alert "Unable to open file", SysFilename
	FileCloseAll
	exit method
end if

subtable Customer
	SetIndex xgCustDateEntrd
	FindRecord ge, '01-01-2017'
	while SysError = 0
		a+=1
		if CustBillingGroup = 3, 4 and (CustServiceLvl contains ".IDP") > 0 and Left(UpperCase(CustName), 5) <> "CANC" then
			b+=1
			if CustBillingGroup = 3 then
				c+=1
				vcGrp = "UWDC"
			else
				d+=1
				vcGrp = "C4B"
			end if
			
			if CustDOB <> '' then
				vnAge = Years(CustDOB, Today)
			else
				vnAge = 0
			end if
			
			if CustOutstanding > 0 then
				vcDebt = "Yes"
			else
				vcDebt = "No"
			end if
			
			if Lookup(ExID, CustAccountNo, xgExCustAccount) <> "" then
				vcPartnerAccount = "Yes"
			else
				vcPartnerAccount = "No"
			end if
			
			fileprint hnd[1], CustAccountNo, CustName, vcGrp, vnAge, \
			CustContTitle, CustContInitials, CustContFirstnam, CustContSurname, \
			CustAdd1, CustAdd2, CustAdd3, CustAdd4, CustCounty, CustPostCode, \
			CustPhone, CustMobile, CustEmail, \
			CustExecID, CustServiceLvl, CustDateEntered, CustLiveDate, CustEndDate, \
			CustConnServices, CustStatus, vcDebt, CustOriginalExec, vcPartnerAccount
			
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert a, b, c, d

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	06-03-2018
Date Modified:	06-03-2018
Request ID:		xxxxx
Requested by:	Charles Wigoder
Notes:			This method will report on the distributors that have 
				booked for Express Day and output to file so that the 
				data can be de-duped (by Exec ID) and then presented 
				in a pivot report to show unique numbers of partner 
				ID's that have booked and analyse how long they have 
				been a distributor and how old they are...

***********************************************************************|

handle hnd[1]
number a, b, c, d
string vcExecID
logical vlDD, vlFailed
number vnCounter, vnCommis, vnCommisAve
string vcDayAttending
number vnExExpressSatAmt, vnExExpressSunAmt

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

FileOpen "\\it-nas001\share\billdata\gk\logs\expressday2018.txt", streamcreate, hnd[1]
fileprint hnd[1], "ExecID", "Day", "Exprs_ID", "ExDOB", "ExStartDate", "Age", \
"DD?", "Tot_Commis", "Qty_Commis", "Ave_Commis", "Failed_Both?", "Exprs_Email", \
"Total_Tickets", "ExExpressSatAmt", "ExExpressSunAmt", \
"ExExpressSat_Act", "ExExpressSatAmt_Act", "ExExpressSun_Act", "ExExpressSunAmt_Act"

lpExpressDayBookingsNew

FileClose hnd[1]

Alert "Processed: " & a, "Sent to file: " & b

ppMessage "", 0

|******************************************************************************************|

procedure lpExpressDayBookingsNew

	date vdToday
	
	vdToday = '01-03-2018'
	
	subtable Execs
		SetIndex xgExNetworkExID
		FindRecord eq, 1
		while SysError = 0 and ExNetwork = 1
			a+=1

			vlDD = 0
			vnCommis = 0
			vnCommisAve = 0
			vnCounter = 0
			vlFailed = 0
			
			|if (ExExpressSat >= vdToday and ExExpressSatAmt > 0 ) Or (ExExpressSun >= vdToday  and ExExpressSunAmt > 0) then
				b+=1
				if ExDebitSortCode <> "" and ExDebitAccNo <> "" and ExDebitAccName <> "" and ExAuddisDate <> '' and ExAuddisDate > '01-01-1990' then
					vlDD = 1
				end if
				subtable ExTPay
					SetIndex xcExTPayPeriod
					|FindRecord eq, "2016/01"
					FindRecord eq, "2018/01"
					if SysError then
						|Skip...
					else
						while SysError = 0 and vnCounter < 3
							vnCounter +=1
							|vnCommis += ExTPayTotal
							vnCommis += ExTPayTotalCVC
							PreviousRecord
						end while
					end if
				end subtable

				if vnCounter <> 0 then
					vnCommisAve = vnCommis / vnCounter
				end if
				|*********************************************|
				|Mark these with a "Q"...
				if vnCommisAve < 15 and vlDD = 0 then
					vlFailed = 1
				end if
				|*********************************************|

				vcDayAttending = ""
				if (ExExpressSat >= vdToday and ExExpressSatAmt > 0 ) then
					vcDayAttending = "SAT"
					if (ExExpressSun >= vdToday  and ExExpressSunAmt > 0) then
						vcDayAttending = "BOTH"
					end if
				else
					vcDayAttending = "SUN"
				end if
				
				vnExExpressSatAmt  = 0
				vnExExpressSunAmt = 0
				
				if ExExpressSat >= vdToday and ExExpressSatAmt > 0 then
					vnExExpressSatAmt = ExExpressSatAmt
				end if
				if ExExpressSun >= vdToday  and ExExpressSunAmt > 0 then
					vnExExpressSunAmt = ExExpressSunAmt
				end if
				

				vnExExpressSatAmt  = 0
				vnExExpressSunAmt = 0
				
				vcDayAttending = ""
				
				fileprint hnd[1], ExID, vcDayAttending, 0, ExDOB, ExStartDate, Years(ExDOB, vdToday), \
				vlDD, vnCommis, vnCounter, vnCommisAve, vlFailed, ExEMail, \
				vnExExpressSatAmt + vnExExpressSunAmt, vnExExpressSatAmt, vnExExpressSunAmt, \
				ExExpressSat, ExExpressSatAmt, ExExpressSun, ExExpressSunAmt
				
			|end if

			if a mod 100 = 0 then
				ppMessage "Please wait ... " & a & " ... " & b, 0
			end if
			
			NextRecord
		end while
	end subtable

end procedure

|******************************************************************************************|

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	07-02-2018
Date modified:	07-02-2018
Request ID:		EQN-913
Requested by:	Richard Seddon
Notes:			Method to take a list of accounts and add contact 
				details to them for the churn prediction analysis...

***********************************************************************|

number a, b, c, d, e
handle hnd[2]
string vcAccount, vcExID
number vnCounter[10]
string vcTemp[100], vcSysFileName

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*****************************************************************|

|Define output file...
vcSysFilename = LOC & "ChurnPrediction_" & FILEDATE & ".txt"
FileOpen vcSysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", vcSysFilename
	exit method
end if

|*****************************************************************|

|Define input file...
SysFilename = "\\It-nas001\share\Billdata\GK\Logs\ChurnPrediction.csv"
FileOpen SysFilename, streamreadonly, hnd[2]
if SysError  then
	Alert "Failed to open file", SysFilename
	exit method
end if

|*****************************************************************|
|Load & Print Header 1...

fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], \
vcTemp[21], vcTemp[22], vcTemp[23], vcTemp[24], vcTemp[25], vcTemp[26], vcTemp[27], vcTemp[28], vcTemp[29], vcTemp[30], \
vcTemp[31], vcTemp[32], vcTemp[33], vcTemp[34], vcTemp[35], vcTemp[36], vcTemp[37], vcTemp[38], vcTemp[39], vcTemp[40], \
vcTemp[41], vcTemp[42]

fileprint hnd[1], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], \
vcTemp[21], vcTemp[22], vcTemp[23], vcTemp[24], vcTemp[25], vcTemp[26], vcTemp[27], vcTemp[28], vcTemp[29], vcTemp[30], \
vcTemp[31], vcTemp[32], vcTemp[33], vcTemp[34], vcTemp[35], vcTemp[36], vcTemp[37], vcTemp[38], vcTemp[39], vcTemp[40], \
vcTemp[41], vcTemp[42], \
"CustName", "CustInvTitle", "CustInvFirstname", "CustInvSurname", \
"CustInvAdd1", "CustInvAdd2", "CustInvAdd3", "CustInvAdd4", "CustInvCounty", "CustInvPostCode", \
"CustInvMobile", "CustInvPhone", "CustInvEmail"

fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], \
vcTemp[21], vcTemp[22], vcTemp[23], vcTemp[24], vcTemp[25], vcTemp[26], vcTemp[27], vcTemp[28], vcTemp[29], vcTemp[30], \
vcTemp[31], vcTemp[32], vcTemp[33], vcTemp[34], vcTemp[35], vcTemp[36], vcTemp[37], vcTemp[38], vcTemp[39], vcTemp[40], \
vcTemp[41], vcTemp[42]


|*****************************************************************|

while SysError <> 4
	a+=1
	subtable Customer
		SetIndex xgCustAccountNo
		FindRecord eq, vcTemp[2]
		if SysError = 0 then
			b+=1
		
			|Print to file..
			fileprint hnd[1], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
			vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], \
			vcTemp[21], vcTemp[22], vcTemp[23], vcTemp[24], vcTemp[25], vcTemp[26], vcTemp[27], vcTemp[28], vcTemp[29], vcTemp[30], \
			vcTemp[31], vcTemp[32], vcTemp[33], vcTemp[34], vcTemp[35], vcTemp[36], vcTemp[37], vcTemp[38], vcTemp[39], vcTemp[40], \
			vcTemp[41], vcTemp[42], \			
			CustName, CustInvTitle, CustInvFirstname, CustInvSurname, \
			CustInvAdd1, CustInvAdd2, CustInvAdd3, CustInvAdd4, CustInvCounty, CustInvPostCode, \
			CustInvMobile, CustInvPhone, CustInvEmail
		else
			e+=1
		end if
	end subtable
	
	if a mod 10 = 0 then
		ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
	end if

	fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
	vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], \
	vcTemp[21], vcTemp[22], vcTemp[23], vcTemp[24], vcTemp[25], vcTemp[26], vcTemp[27], vcTemp[28], vcTemp[29], vcTemp[30], \
	vcTemp[31], vcTemp[32], vcTemp[33], vcTemp[34], vcTemp[35], vcTemp[36], vcTemp[37], vcTemp[38], vcTemp[39], vcTemp[40], \
	vcTemp[41], vcTemp[42]


end while

FileClose hnd[1]
FileClose hnd[2]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	01-02-2018
Date modified:	01-02-2018
Request ID:		BIM-849
Requested by:	David Stewart
Notes:			Version 2:
				Method to append the Partner's Title (and status) 
				and age(s) to the Express Day 2018 bookings from 
				the Eventbrite booking system...

***********************************************************************|

number a, b, c, d, e
handle hnd[2]
string vcSysFilename[2], vcTemp[30], vcStatus[20]
logical vlUpdate
string vcDay

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

DEFINE CR Chr(13) & Chr(10)

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

vlUpdate = false

|*****************************************************************|

|Define output file...
vcSysFilename[1] = LOC & "Express Day Attendees (2018-01-31)_out.csv"
FileOpen vcSysFilename[1], streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", vcSysFilename[1]
	exit method
end if


|*****************************************************************|

|Define input file...
vcSysFilename[2] = LOC & "Express Day Attendees (2018-01-31).csv"
FileOpen vcSysFilename[2], streamreadonly, hnd[2]
if SysError  then
	Alert "Failed to open file", vcSysFilename[2]
	exit method
end if
fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], vcTemp[21], \
vcTemp[22], vcTemp[23], vcTemp[24]

|*****************************************************************|

fileprint hnd[1], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], vcTemp[21], \
vcTemp[22], vcTemp[23], vcTemp[24], \
"PartnerStatus", "PartnerTitle", "Partner Age 1", "Partner Age 2", "ExStartDate", "ExDOB", "ExDOB2", \
"ExName", "ExFornames", "ExSurname", "ExFornames2", "ExSurname2", "ExEmail", "ExEndDate"

|*****************************************************************|

fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], vcTemp[21], \
vcTemp[22], vcTemp[23], vcTemp[24]

|*****************************************************************|

vcStatus = "D", "QD", "TL", "STL", "GL", "SGL", "NGL", "NNL", "NNL1", "NNL2", "NNL3", "NNL4", "NNL5"

while SysError <> 4
	a+=1
	subtable Execs
		SetIndex xgExID
		FindRecord eq, vcTemp[18]
		if SysError = 0 then
			b+=1

			fileprint hnd[1], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
			vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], vcTemp[21], \
			vcTemp[22], vcTemp[23], vcTemp[24], \
			ExCStatus, vcStatus[ExAStatus], Years(ExDOB, Today), Years(ExDOB2, Today), ExStartDate, ExDOB, ExDOB2, \
			ExName, ExFornames, ExSurname, ExFornames2, ExSurname2, ExEMail, ExEndDate
		
		else
			c+=1
			fileprint hnd[1], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
			vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], vcTemp[21], \
			vcTemp[22], vcTemp[23], vcTemp[24], \
			"Not found", "Not found", "Not found", "Not found", "Not found", "Not found", "Not found", \
			"Not found", "Not found", "Not found", "Not found", "Not found", "Not found", "Not found"

		end if
	end subtable
	
	if a mod 100 = 0 then
		ppMessage "Please wait... " & vcDay & "\n " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
	end if

	fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
	vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], vcTemp[21], \
	vcTemp[22], vcTemp[23], vcTemp[24]
	
end while

FileClose hnd[1]
FileClose hnd[2]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	12-01-2018
Date modified:	29-01-2018
Request ID:		BIM-840
Requested by:	Simon Thompson / Lee Pettit
Notes:			Method to identify and report on all Partners that 
				have gathered 10 or less Customers that still have 
				pending to go live services on their accounts...

***********************************************************************|

number a, b, c, d, e
int i
handle hnd[1]
string vcCnxInitServices, vcPot
string vcExID, vcExName, vcGrp, vcError[20]
number vnCustGathered, vnExNoPCustomers
date vdExStartDate, vdExEndDate
logical vlPureSale

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\it-nas001\share\billdata\gk\logs\DailyPartnerOrders\"
|DEFINE LOC "\\it-nas004.tp.private\departments\Home Moves\Private\Welcome Team Daily Reporting\"

DEFINE CR Chr(13) & Chr(10)

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0


|Define output file...
SysFilename = LOC & "Exec_Orders_" & FILEDATE & ".csv"
FileOpen SysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", SysFilename
	exit method
end if
fileprint hnd[1], "ExID", "ExName", \
"Partner Contact No Day", "Partner Contact Mob", \
"ExStartDate", "ExNoPCustomers" , \
"CustAccountNo", "CustName", \
"Cust Contact Phone", "Customer Contact Mobile", \
"Grp", "CustDateEntered", \
"Sign-up", \
"Landline", "Mobile", "Internet", "BroadCall", "Gas", "Electric", "CashBack Card", \
"Pure Sale?", "CustEnteredBy"

subtable Customer
	SetIndex xgCustDateEntrd
	FindRecord ge, DmyAdd(Today,-1)
	while SysError = 0 and CustDateEntered = DmyAdd(Today, -1)
		a+=1
		ppPureSale Today, vlPureSale
		if vlPureSale = true then
			b+=1
			
			vcExID = CustExecID
			vcExName = Lookup(ExName, vcExID, xgExID)
			vdExStartDate = Lookup(ExStartDate, vcExID, xgExID)
			vdExEndDate = Lookup(ExEndDate, vcExID, xgExID)
			vnExNoPCustomers  = Lookup(ExNoPCustomers, vcExID, xgExID)

			if CustEndDate = '' then
				c+=1
				vcError = ""
				vcCnxInitServices = Lookup(CnxInitServices, CustAccountNo, xgCnxAccountNo)
				for i = 1 to 20
					if (Mid(CustConnServices, i, 1) = "", "0") and (Mid(vcCnxInitServices, i, 1) <> "", "0") then
						vcError[i] = "Pending"
					end if
				next i
				
				switch CustBillingGroup
					case 2
						vcGrp = "TML"
					case 3
						vcGrp = "UWDC"
					case 4
						vcGrp = "C4B"
					default
						vcGrp = "ERROR"
				end switch

				vcPot = ""
				if (CustServiceLvl contains ".SUD") > 0 then
					|Double Gold...
					vcPot = "Double Gold"
					if (CustServiceLvl contains ".LE") > 0 then
						|Daffodil...
						vcPot = "Daffodil Double Gold"
						if (CustServiceLvl contains ".LE2") > 0 then
							vcPot = "Daffodil Double Gold Fitted"
						end if
					end if
				elseif (CustServiceLvl contains ".SUG") > 0 then
					|Gold...
					vcPot = "Gold"
				elseif (CustServiceLvl contains ".SUT") > 0 then
					|GoldTalk...
					vcPot = "GoldTalk"
				else
					if Mid(Lookup(CnxInitServices, CustAccountNo, xgCnxAccountNo), 10, 2) = "00" then
						vcPot = "Other (non-energy)"
					else
						vcPot = "Value"
					end if
				end if

				if (vcError contains "Pending") > 0 then
					e+=1
					fileprint hnd[1], vcExID, vcExName, \
					Lookup(ExPhone, vcExID, xgExID), Lookup(ExMobile, vcExID, xgExID), \
					vdExStartDate, vnExNoPCustomers , \
					CustAccountNo, CustName, \
					CustPhone, CustMobile, \
					vcGrp, CustDateEntered,  \
					vcPot, \
					vcError[1], vcError[3], vcError[4], vcError[5], vcError[10], vcError[11], vcError[15], \
					vlPureSale, CustEnteredBy
				end if
			end if
		else
			d+=1
		end if

		if a mod 10 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

ppSendEQMail "Bill", "lpettit@utilitywarehouse.co.uk", "jreid@utilitywarehouse.co.uk", "gkaufman@utilitywarehouse.co.uk", "Daily Customer Gathering Report for " & DmyAdd(Today,-1), "Attached are the Partner Orders for yesterday", SysFilename, ""

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	22-01-2018
Date modified:	24-01-2018
Request ID:		BIM-849
Requested by:	Wayne Coupland / Ayelet Dechner
Notes:			Method to append the Partner's Title (and status) 
				and age(s) to the Express Day 2018 bookings from 
				the Eventbrite booking system...

***********************************************************************|

number a, b, c, d, e
handle hnd[2]
string vcSysFilename[2], vcTemp[30], vcStatus[20]
logical vlUpdate
string vcDay

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

DEFINE CR Chr(13) & Chr(10)

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

vlUpdate = false

|*****************************************************************|

PopupSize ,,50
PopupTitle "Express Day 2018 Attendees Report"
AlertButtons "Saturday", "Sunday", "Quit"
Alert "Please choose day"
switch SysReply
	case 1
		vcDay = "Sat"
	case 2
		vcDay = "Sun"
	default
		exit method
end switch

|*****************************************************************|

|Define output file...
if vcDay = "Sat" then
	vcSysFilename[1] = LOC & "ED Saturday_out.txt"
else
	vcSysFilename[1] = LOC & "ED Sunday_out.txt"
end if
FileOpen vcSysFilename[1], streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", vcSysFilename[1]
	exit method
end if

|*****************************************************************|

|Define input file...
if vcDay = "Sat" then
	vcSysFilename[2] = LOC & "ED Saturday.csv"
else
	vcSysFilename[2] = LOC & "ED Sunday.csv"
end if
FileOpen vcSysFilename[2], streamreadonly, hnd[2]
if SysError  then
	Alert "Failed to open file", vcSysFilename[2]
	exit method
end if
fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], vcTemp[21]

|*****************************************************************|

fileprint hnd[1], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], vcTemp[21], \
"PartnerStatus", "PartnerTitle", "Partner Age 1", "Partner Age 2", "ExStartDate", "ExDOB", "ExDOB2"

|*****************************************************************|

fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], vcTemp[21]

|*****************************************************************|

vcStatus = "D", "QD", "TL", "STL", "GL", "SGL", "NGL", "NNL", "NNL1", "NNL2", "NNL3", "NNL4", "NNL5"

while SysError <> 4
	a+=1
	subtable Execs
		SetIndex xgExID
		FindRecord eq, vcTemp[15]
		if SysError = 0 then
			b+=1

			fileprint hnd[1], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
			vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], vcTemp[21], \
			ExCStatus, vcStatus[ExAStatus], Years(ExDOB, Today), Years(ExDOB2, Today), ExStartDate, ExDOB, ExDOB2
		
		else
			c+=1
			fileprint hnd[1], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
			vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], vcTemp[21], \
			"Not found", "Not found", "Not found", "Not found", "Not found", "Not found", "Not found"

		end if
	end subtable
	
	if a mod 100 = 0 then
		ppMessage "Please wait... " & vcDay & "\n " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
	end if

	fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
	vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], vcTemp[21]
	
end while

FileClose hnd[1]
FileClose hnd[2]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	20-01-2018
Date modified:	20-01-2018
Request ID:		BIM-843
Requested by:	Justin Bozzino
Notes:			Method to identify and export all Partners that are 
				UW Customers so that they can be analysed with the 
				CACI Insite software to create an Acorn report...

***********************************************************************|

number a, b, c, d, e
handle hnd[1]

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

DEFINE CR Chr(13) & Chr(10)
ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*****************************************************************|
|Define output file...
SysFilename = LOC & "Partner_Customers_" & FILEDATE & ".txt"
FileOpen SysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", SysFilename
	exit method
end if
fileprint hnd[1], "ExID", "ExName", "ExCStatus", "ExAddress1", "ExAddress2", "ExAddress3", "ExAddress4", "ExAddress5", "ExPostcode"
|*****************************************************************|

subtable Execs
	SetIndex xgExNetworkExID
	FindRecord eq, 1
	while SysError = 0 and ExNetwork = 1
		a+=1
		if ExStartDate <> '' and ExEndDate = '' then
			b+=1
			if ExCustAccount <> "" then
				c+=1
				fileprint hnd[1], ExID, ExName, ExCStatus, ExAddress1, ExAddress2, ExAddress3, ExAddress4, ExAddress5, ExPostcode
			else
				d+=1
			end if
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
			
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	16-01-2018
Date modified:	16-01-2018
Request ID:		BIM-845
Requested by:	Wayne Coupland
Notes:			Method to append the Partner's Title (and status) 
				to last years Express Day 2017 attendees report...

***********************************************************************|

number a, b, c, d, e
handle hnd[2]
string vcSysFilename[2], vcTemp[20], vcStatus[20]
logical vlUpdate

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

DEFINE CR Chr(13) & Chr(10)

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

vlUpdate = false

|*****************************************************************|

|Define output file...
vcSysFilename[1] = LOC & "ExpressDay2017_out.txt"
FileOpen vcSysFilename[1], streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", vcSysFilename[1]
	exit method
end if

|*****************************************************************|

|Define input file...
vcSysFilename[2] = LOC & "ExpressDay2017.txt"
FileOpen vcSysFilename[2], streamreadonly, hnd[2]
if SysError  then
	Alert "Failed to open file", vcSysFilename[2]
	exit method
end if
fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19]

|*****************************************************************|

fileprint hnd[1], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], \
"PartnerStatus", "PartnerTitle"

|*****************************************************************|

fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19]

|*****************************************************************|

vcStatus = "D", "QD", "TL", "STL", "GL", "SGL", "NGL", "NNL", "NNL1", "NNL2", "NNL3", "NNL4", "NNL5"

while SysError <> 4
	a+=1
	subtable Execs
		SetIndex xgExID
		FindRecord eq, vcTemp[1]
		if SysError = 0 then
			b+=1

			fileprint hnd[1], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
			vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], \
			ExCStatus, vcStatus[ExAStatus]
			
		end if
	end subtable
	
	|if a mod 10 = 0 then
		ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
	|end if

	fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
	vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19]
	
end while

FileClose hnd[1]
FileClose hnd[2]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	12-01-2018
Date modified:	12-01-2018
Request ID:		BIM-840
Requested by:	Simon Thompson / Lee Pettit
Notes:			Method to identify and report on all Partners that 
				have gathered 10 or less Customers that still have 
				pending to go live services on their accounts...

***********************************************************************|

number a, b, c, d, e
int i
handle hnd[1]
string vcCnxInitServices, vcPot
string vcExID, vcExName, vcGrp, vcError[20]
number vnCustGathered, vnExNoPCustomers
date vdExStartDate, vdExEndDate
logical vlPureSale

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

DEFINE CR Chr(13) & Chr(10)

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0


|Define output file...
SysFilename = LOC & "Exec_1st10Custs_" & FILEDATE & ".txt"
FileOpen SysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", SysFilename
	exit method
end if
fileprint hnd[1], "ExID", "ExName", "ExStartDate", "ExNoPCustomers" , \
"CustAccountNo", "CustName", "Grp", "CustDateEntered", "CnxInitServices", "CustConnServices", \
"Sign-up", "PureSale?", \
"Landline", "NGN", "Mobile", "Internet", "BroadCall", "Gas", "Electric", "CashBack Card"


subtable Execs
	SetIndex xgExNetworkExID
	FindRecord eq, 1
	while SysError = 0 and ExNetwork = 1
		a+=1
		
		if ExNoPCustomers <= 10 and ExStartDate <> '' and ExEndDate = '' then
			b+=1
			vcExID = ExID
			vcExName = ExName
			vdExStartDate = ExStartDate
			vdExEndDate = ExEndDate
			vnExNoPCustomers  = ExNoPCustomers
			
			vnCustGathered = 0
			subtable Customer
				SetIndex xgCustExecID
				FindRecord eq, vcExID
				while SysError = 0 and CustExecID = vcExID
					|Count how many Customers the Partner has ever gathered...
					ppPureSale Today, vlPureSale
					if vlPureSale = true then
						vnCustGathered += 1
					end if
					NextRecord
				end while
				|Partner is still on their way to gathering their first 10 Customers?...
				if vnCustGathered <= 10 then
					c+=1
					SetIndex xgCustExecID
					FindRecord eq, vcExID
					while SysError = 0 and CustExecID = vcExID

						if CustEndDate = '' then
							d+=1
							vcError = ""
							vcCnxInitServices = Lookup(CnxInitServices, CustAccountNo, xgCnxAccountNo)
							for i = 1 to 20
								if (Mid(CustConnServices, i, 1) = "", "0") and (Mid(vcCnxInitServices, i, 1) <> "", "0") then
									vcError[i] = "Pending"
								end if
							next i
							
							switch CustBillingGroup
								case 2
									vcGrp = "TML"
								case 3
									vcGrp = "UWDC"
								case 4
									vcGrp = "C4B"
								default
									vcGrp = "ERROR"
							end switch

							vcPot = ""
							if (CustServiceLvl contains ".SUD") > 0 then
								|Double Gold...
								vcPot = "Double Gold"
								if (CustServiceLvl contains ".LE") > 0 then
									|Daffodil...
									vcPot = "Daffodil Double Gold"
									if (CustServiceLvl contains ".LE2") > 0 then
										vcPot = "Daffodil Double Gold Fitted"
									end if
								end if
							elseif (CustServiceLvl contains ".SUG") > 0 then
								|Gold...
								vcPot = "Gold"
							elseif (CustServiceLvl contains ".SUT") > 0 then
								|GoldTalk...
								vcPot = "GoldTalk"
							else
								if Mid(Lookup(CnxInitServices, CustAccountNo, xgCnxAccountNo), 10, 2) = "00" then
									vcPot = "Other (non-energy)"
								else
									vcPot = "Value"
								end if
							end if

							ppPureSale Today, vlPureSale
							
							if (vcError contains "Pending") > 0 then
								e+=1
								fileprint hnd[1], vcExID, vcExName, vdExStartDate, vnExNoPCustomers , \
								CustAccountNo, CustName, vcGrp, CustDateEntered, vcCnxInitServices, CustConnServices, \
								vcPot, vlPureSale, \
								vcError[1], vcError[2], vcError[3], vcError[4], vcError[5], vcError[10], vcError[11], vcError[15]
							end if

							
							|*
							subtable CLI
								setindex xcCLIServiceType
								firstrecord
								while syserror = 0
									if CLILiveDate = '' or CLILiveDate > today then
										switch CLIServiceType
											case "01"
												fileprint hnd[1], "Pending landline", CLINumber, CLILiveDate, \
												vcExID, vcExName, vdExStartDate, vnExNoPCustomers , \
												lookup(CustAccountNo), lookup(CustName), vcGrp, lookup(CustDateEntered)
										
											case "02"
												fileprint hnd[1], "Pending NGN", CLINumber, CLILiveDate, \
												vcExID, vcExName, vdExStartDate, vnExNoPCustomers , \
												lookup(CustAccountNo), lookup(CustName), vcGrp, lookup(CustDateEntered)
										
											case "03"
												fileprint hnd[1], "Pending mobile", CLINumber, CLILiveDate, \
												vcExID, vcExName, vdExStartDate, vnExNoPCustomers , \
												lookup(CustAccountNo), lookup(CustName), vcGrp, lookup(CustDateEntered)
											
											case "04"
												fileprint hnd[1], "Pending internet", CLINumber, CLILiveDate, \
												vcExID, vcExName, vdExStartDate, vnExNoPCustomers , \
												lookup(CustAccountNo), lookup(CustName), vcGrp, lookup(CustDateEntered)
											
											case "05"
												fileprint hnd[1], "Pending BroadCall", CLINumber, CLILiveDate, \
												vcExID, vcExName, vdExStartDate, vnExNoPCustomers , \
												lookup(CustAccountNo), lookup(CustName), vcGrp, lookup(CustDateEntered)
											
											case "10"
												fileprint hnd[1], "Pending gas", CLINumber, CLILiveDate, \
												vcExID, vcExName, vdExStartDate, vnExNoPCustomers , \
												lookup(CustAccountNo), lookup(CustName), vcGrp, lookup(CustDateEntered)
											
											case "11"
												fileprint hnd[1], "Pending electric", CLINumber, CLILiveDate, \
												vcExID, vcExName, vdExStartDate, vnExNoPCustomers , \
												lookup(CustAccountNo), lookup(CustName), vcGrp, lookup(CustDateEntered)
											
											case "15"
												fileprint hnd[1], "Pending CashBack card", CLINumber, CLILiveDate, \
												vcExID, vcExName, vdExStartDate, vnExNoPCustomers , \
												lookup(CustAccountNo), lookup(CustName), vcGrp, lookup(CustDateEntered)
											
											default
												fileprint hnd[1], "Pending Unknown service!", CLINumber, CLILiveDate, \
												vcExID, vcExName, vdExStartDate, vnExNoPCustomers , \
												lookup(CustAccountNo), lookup(CustName), vcGrp, lookup(CustDateEntered)
											
										end switch
									end if
									
									if CLILiveDate = '' or CLILiveDate > today then
									
									end if
									nextrecord
								end while
							end subtable
							*|
						end if
						|fileprint hnd[1], CustAccountNo, CustAdd1, CustAdd2, CustAdd3, CustAdd4, CustCounty, CustPostCode, vcStatus, CustDateEntered, vcProperty
						NextRecord
					end while
				else
					|Skip as has gathered more than 10 Customers in lifetime!...
					|e+=1
				end if
			end subtable
		end if
		
		if a mod 1000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	12-01-2018
Date modified:	20-02-2018
Request ID:		BIM-839
Requested by:	Justin Bozzino / Ines Cornwall
Notes:			Method to identify and report on all Customers in the 
				postcode areas BS, NN, MK where the account was 
				entered as part of a home move so that Outra can 
				run some analysis on these Customer accounts...

***********************************************************************|

number a, b, c, d, e
handle hnd[1]
string vcProperty, vcStatus

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

DEFINE CR Chr(13) & Chr(10)

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0


|Define output file...
SysFilename = LOC & "Outra_NewOccupiers-" & FILEDATE & ".txt"
FileOpen SysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", SysFilename
	exit method
end if
fileprint hnd[1], "Our Reference", "Address1", "Address2", "Address3", "Address4", "County", "Postcode", "Status", "Date entered", "Property", "First Service Live", "Last Service Left"

subtable Customer
	SetIndex xgCustBilGrpAccN
	FindRecord eq, 3
	while SysError = 0 and CustBillingGroup = 3
		a+=1
		
		if UpperCase(CustEnteredBy) = "HOMEMOVE" then
			b+=1
			if CustLiveDate <> ''and (CustEndDate = '' or CustEndDate >= DmyAdd(Today,,-12)) then
				c+=1
				if Left(CustPostCode, 2) = "BS", "NN", "MK" then
					d+=1

					if (CustServiceLvl contains ".LRO") > 0 then
						vcProperty = "Owner"
					elseif (CustServiceLvl contains ".LRU") > 0 then
						vcProperty = "Unknown"
					else
						vcProperty = "Tenant"
					end if
					
					if CustEndDate = '' then
						vcStatus = "Live"
					else
						vcStatus = "Lapsed"
					end if
					
					fileprint hnd[1], CustAccountNo, CustAdd1, CustAdd2, CustAdd3, CustAdd4, CustCounty, CustPostCode, vcStatus, CustDateEntered, vcProperty, CustLiveDate, CustEndDate
				end if
			end if
		end if
		
		if a mod 1000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	16-12-2017
Date modified:	16-12-2017
Request ID:		EQN-737
Requested by:	Wayne Coupland / Alex Haitoglou / Keith Nicholson
Notes:			Henley 90 day promotion December 2017 to February 2018:
				Method to identify and report on all Partners that 
				have achieved 6 points of more based on their 
				confirmed and pending points...

***********************************************************************|

number a, b, c, d, e
string vcResult[2]
string vcExPostCode, vcExAddress1, vcExAcornRef


DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

DEFINE CR Chr(13) & Chr(10)

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

subtable Execs
	SetIndex xgExNetworkExID
	FindRecord eq, 1
	while SysError = 0 and ExNetwork = 1
		a+=1

		|*
		|Set a default "AR" reference to "AR99"...
		ppCLIServiceLvlReplace ExServiceLvl, ".AR", ".AR99"
		|Capture variables for CACI table...
		vcExPostCode = ExPostcode
		vcExAddress1 = ExAddress1
		vcExAcornRef = ""
		Remove vcExAddress1, "0123456789", 12
		subtable CACI
			SetIndex xgCACI_PostcodeN
			FindRecord eq, vcExPostCode
			while SysError = 0 and CACI_PostcodeNew = vcExPostCode
				vcExAcornRef = CACI_AcornType
				if (CACI_Address_1 <> "0", "") and vcExAddress1 <> "" then
					if CACI_Address_1 = vcExAddress1 then
						vcExAcornRef = CACI_AcornType
						exit while
					end if
				elseif (CACI_Address_1 = "0", "") and vcExAddress1 = "" then
					vcExAcornRef = CACI_AcornType
					exit while
				end if
				NextRecord
			end while
		end subtable
		|Update the located Acorn reference...
		if vcExAcornRef <> "" then
			ppCLIServiceLvlReplace ExServiceLvl, ".AR", ".AR" & Right("0" & vcExAcornRef, 2)
			ReplaceRecord
		end if
		*|
		
		ppCLIServiceLvlGet ExServiceLvl, ".BBC", vcResult[1]
		ppCLIServiceLvlGet ExServiceLvl, ".BBP", vcResult[2]
		
		if vcResult[1] <> "" or vcResult[2] <> "" then
			b+=1
			Remove vcResult[1], "0123456789", 12
			Remove vcResult[2], "0123456789", 12
			|print ExID & "," & ExServiceLvl & "," & vcResult[1] & "," & vcResult[2]
			if vcResult[1] + vcResult[2] >= 6 then
				c+=1
				print ExID & "," & vcResult[1] & "," & vcResult[2] & "," & ExServiceLvl & "," & ExName & "," & ExCStatus
			end if
		end if

		if a mod 100 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable


FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	07-12-2017
Date modified:	08-12-2017
Request ID:		BIM-811
Requested by:	Wayne Coupland / Alex Haitoglou
Notes:			Method to identify and report on all SGL or GL Partners 
				where in their downline a Partner booked for Express 
				Day 2017 and then attribute booking points to try and 
				model for a Express Day booking promotion...

***********************************************************************|

number a, b, c, d, e
handle hnd[2]
string vcFile[2]
string aValue[1][200], vcExpressDay
number nValue, ind
int i


DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

DEFINE CR Chr(13) & Chr(10)

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*****************************************************************|

|Define output file...
vcFile[1] = LOC & "ExpressDay_Booking_Leaders-" & FILEDATE & ".txt"
FileOpen vcFile[1], streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", vcFile[1]
	exit method
end if
|fileprint hnd[1], "ExID", "ExName", "Qty", "Status"
fileprint hnd[1], "ExID", "ExName", "Qty", "Title"

|*****************************************************************|

subtable Execs
	SetIndex xgExNetworkExID
	FindRecord eq, 1
	while SysError = 0 and ExNetwork = 1
		a+=1
		subtable ExComs
			SetIndex xcExComProbCod
			FindRecord ge, "EX0180", '01-06-2016'
			while SysError = 0 and ExComProbCode = "EX0180"
				b+=1
				vcExpressDay = "Y"
				lpFindUpLine Lookup(ExID)
				exit while
				NextRecord
			end while
		end subtable
		
		if a mod 100 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

For i = 1 To nValue
	e+=1
	|Report to file (summary)...
	fileprint hnd[1],  aValue[i][1], Lookup(ExName, aValue[i][1], xgExID), aValue[i][2],  aValue[i][3]
next i

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

|**************************************************************************|
Procedure lpFindUpLine string sExID	|, string sUplineID
	
	String vsExecID
	Logical lFound, vlGLFound, vlSGLFound

	vsExecID = sExID
	lFound = 0
	vlGLFound = false
	vlSGLFound = false
	Subtable Execs
		SetIndex xgExID
		FindRecord eq, sExID
		While Not SysError
			SetIndex xgExID
			FindRecord	Eq, ExSponsorID
			if SysError <> 0 then exit while
			if ExID = vsExecID , "TEL0000", "SALE00", "SALE01", "SALE99" then exit While			
			vsExecID = ExID
			|if ExStatus = 5 and vlSGLFound = false then  |GL in Status
			if ExAStatus = 5 and vlSGLFound = false then  |GL in Title
				c+=1
				vlGLFound = true
				ppAddArrayEntry ExID, aValue, nValue, ind
				aValue[ind][2] += 1
				aValue[ind][3] = "GL"
				
			|elseif ExStatus = 6 then	|SGL in Status
			elseif ExAStatus = 6 then	|SGL in Title
				d+=1
				vlSGLFound = true
				ppAddArrayEntry ExID, aValue, nValue, ind
				aValue[ind][2] += 1
				aValue[ind][3] = "SGL"
			
			end if
		End While
	end subtable
End Procedure
|**************************************************************************|

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	06-12-2017
Date modified:	08-12-2017
Request ID:		BIM-692
Requested by:	Andrew Lindsay / Keith Nicholson
Notes:			Method to mine the data for Fortnum and Mason 
				£300 & £500 hampers and flag the Partners that 
				qualified for Andrew's MAD 2017 Hamper Promotion...

***********************************************************************|

number a, b, c, d, e
handle hnd[2]
string vcSysFilename[2], vcTemp[10], vcHamperType, vcContact, vcGroup
logical vlUpdate, vlSkip
number vnChoice

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

DEFINE CR Chr(13) & Chr(10)

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

vlUpdate = false

|*****************************************************************|

vnChoice = 0

PopupTitle "Hamper Order Report"
AlertButtons "£300", "£300 5 to 9", "£500", "£500 + CL"
Alert "Please choose option"
switch SysReply
	case 1
		vnChoice = 1
	case 2
		vnChoice = 2
	case 3
		vnChoice = 3
	case 4
		vnChoice = 4
	default
		exit method
end switch

|*****************************************************************|

|Define output file...
if vnChoice = 1 then
	vcSysFilename[1] = LOC & "HamperReport_300_" & FILEDATE & "_" & FILETIME & ".txt"
elseif vnChoice = 2 then
	vcSysFilename[1] = LOC & "HamperReport_300-5-9_" & FILEDATE & "_" & FILETIME & ".txt"
elseif vnChoice = 3 then
	vcSysFilename[1] = LOC & "HamperReport_500_" & FILEDATE & "_" & FILETIME & ".txt"
elseif vnChoice = 4 then
	vcSysFilename[1] = LOC & "HamperReport_500_CL_" & FILEDATE & "_" & FILETIME & ".txt"
end if

FileOpen vcSysFilename[1], streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", vcSysFilename[1]
	exit method
end if
fileprint hnd[1], "ExID", "ExName", "ExTitle", "ExFornames", "ExSurname", \
"ExAddress1", "ExAddress2", "ExAddress3", "ExAddress4", "ExAddress5", "ExPostcode", \
"Contact number", "Group"

|*****************************************************************|

|Define input file...
if vnChoice = 1 then
	vcSysFilename[2] = LOC & "HamperReport_300.csv"
elseif vnChoice = 2 then
	vcSysFilename[2] = LOC & "HamperReport_300-5-9.csv"
elseif vnChoice = 3 then
	vcSysFilename[2] = LOC & "HamperReport_500.csv"
elseif vnChoice = 4 then
	vcSysFilename[2] = LOC & "HamperReport_500_CL.csv"
end if

FileOpen vcSysFilename[2], streamreadonly, hnd[2]
if SysError  then
	Alert "Failed to open file", vcSysFilename[2]
	exit method
end if
fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10]

|*****************************************************************|

if vnChoice = 1 then
	vcHamperType = "£300 Fortnum & Mason Christmas Hamper"
	vcGroup = "£300"
elseif vnChoice = 2 then
	vcHamperType = "£300 Fortnum & Mason Christmas Hamper"
	vcGroup = "£300"
elseif vnChoice = 3 then
	vcHamperType = "£500 Fortnum & Mason Christmas Hamper and invite to Express Day 2018 Champagne Reception"
	vcGroup = "£500"
elseif vnChoice = 4 then
	vcHamperType = "£500 Fortnum & Mason Christmas Hamper and invite to Express Day 2018 Chairman's Lunch"
	vcGroup = "£500 + Chairman's Lunch"
end if

|*****************************************************************|

fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10]

|*****************************************************************|

while SysError <> 4
	a+=1
	
	vlSkip = false
	subtable Execs
		SetIndex xgExID
		FindRecord eq, vcTemp[1]
		if SysError = 0 then
			b+=1
			vcContact = ""
			subtable ExComs
				SetIndex xcExComProbCod
				FindRecord eq, "EX2000"
				if SysError = 0 then
					vlSkip = true
				end if
			end subtable
			if vlSkip = false then
				c+=1
				if ExMobile <> "" then
					vcContact = ExMobile
				else
					vcContact = ExPhone
				end if
				fileprint hnd[1], ExID, ExName, ExTitle, ExFornames, ExSurname, \
				ExAddress1, ExAddress2, ExAddress3, ExAddress4, ExAddress5, ExPostcode, \
				vcContact, vcGroup
				
				subtable ExComs
					BlankRecord
					ppUniqueSys ExComUniqueSys
					ExComDate = Today
					ExComTime = Now
					ExComProbCode = "EX2000"		|Partner Promotion Result
					ExComAdditional1 = "Andrew's Xmas 2017 Hamper Promo"
					ExComAdditional2 = vcGroup		|Reward i.e. £300, £500 or £500 + Chairman's Lunch
					ExComAdditional3 = vcTemp[6]	|Qualified / confirmed points
					ExComEnteredBy = "SYSTEM"
					ExComStatus = 1
					ExComCompleteD = Today
					ExComCompletBy = "SYSTEM"
					ExComActionDate = Today
					ExComDetails = "Added as part of the 2017 Christmas Hamper Promotion launched at MAD 2017, where the partner qualified for a " & vcHamperType & "." & CR & CR & \
					"Rules were to recruit at least 3 x partners between 09-09-2017 and 30-11-2017 who completed the online training by 07-12-2017 and became a " & \
					"Customer during that period and depending on the number of activity points earned the partner qualified for a £300 or £500 hamper."
					if vlUpdate = true then
						d+=1
						InsertRecord
					end if
				end subtable
			end if
		end if
	end subtable
	
	|if a mod 10 = 0 then
		ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
	|end if

	fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10]
	
end while

FileClose hnd[1]
FileClose hnd[2]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	01-12-2017
Date modified:	01-12-2017
Request ID:		BIM-769
Requested by:	Justin Bozzino
Notes:			Method to look at all BC0014, GN0799 and BC0105 
				comments entered in 2016 and (if there are 2 or
				more of any of the comments) then report the date 
				if there is a subsequent BC0007 comment on the 
				account...

***********************************************************************|

number a, b, c, d, e
handle hnd[2]
string vcComProbCode[3]
int i
date vdComDate[2]
string vcSysFileName
number vnComCounter[3]

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*****************************************************************|

|Define output file...
vcSysFilename = LOC & "Subsequent_BC0007_Version-2_" & FILEDATE & ".txt"
FileOpen vcSysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", vcSysFilename
	exit method
end if
fileprint hnd[1], "CustAccountNo", "CustStatus", "CustOutStanding", "Core Services", \
"Qty BC0014", "Qty GN0799", "Qty BC0105", "Earliest Comment Date for 2016", "Date of BC0007"

|*****************************************************************|

vcComProbCode = "BC0014", "GN0799", "BC0105"

subtable Customer
	SetIndex xgCustBilGrpAccN
	FindRecord eq, 3
	while SysError = 0 and CustBillingGroup = 3
		a+=1
		vdComDate = ''
		vnComCounter = 0
		
		for i = 1 to 3
			subtable Comms
				SetIndex xcComProbCode
				FindRecord ge, vcComProbCode[i], '01-01-2016'
				while SysError = 0 and ComProbCode = vcComProbCode[i] and ComDate <= '31-12-2016'
					b+=1
					if vdComDate[1] = '' or vdComDate[1] < ComDate then
						vdComDate[1] = ComDate
					end if
					vnComCounter[i] +=1
					NextRecord
				end while
			end subtable
		next i
		
		if vnComCounter[1] > 1 or vnComCounter[2] > 1 or vnComCounter[3] > 1 then
			b+=1
			subtable Comms
				SetIndex xcComProbCode
				FindRecord ge, "BC0007", vdComDate[1]
				while SysError = 0 and ComProbCode = "BC0007" and ComDate > vdComDate[1]
					c+=1
					vdComDate[2] = ComDate
					exit while
					NextRecord
				end while
			end subtable
			|Report to file here...
			fileprint hnd[1], CustAccountNo, CustStatus, CustOutstanding, CustCashBack, \
			vnComCounter[1], vnComCounter[2], vnComCounter[3], vdComDate[1], vdComDate[2]
		end if
			
			
		if a mod 1000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if

		NextRecord
	end while 
end subtable

FileClose hnd[1]
FileClose hnd[2]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	29-11-2017
Date modified:	29-11-2017
Request ID:		BIM-769
Requested by:	Justin Bozzino
Notes:			Method to look at all BC0014, GN0799 and BC0105 
				comments entered in 2016 and then report (the date) 
				if there is a subsequent BC0007 comment on the 
				account...

***********************************************************************|

number a, b, c, d, e
handle hnd[2]
string vcComProbCode[3]
int i
date vdComDate[2]
string vcSysFileName

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*****************************************************************|

|Define output file...
vcSysFilename = LOC & "Subsequent_BC0007_" & FILEDATE & ".txt"
FileOpen vcSysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", vcSysFilename
	exit method
end if
fileprint hnd[1], "CustAccountNo", "CustStatus", "CustOutStanding", "ComProbCode", "ComDate", "Date of BC0007"

|*****************************************************************|

vcComProbCode = "BC0014", "GN0799", "BC0105"

for i = 1 to 3
	a+=1
	subtable Comms
		SetIndex xgComProbCode
		FindRecord ge, vcComProbCode[i], '01-01-2016'
		while SysError = 0 and ComProbCode = vcComProbCode[i] and ComDate <= '31-12-2016'
			b+=1
			vdComDate = ''
			vdComDate[1] = ComDate
			subtable Customer
				SameRecord
				subtable Comms
					SetIndex xcComProbCode
					FindRecord ge, "BC0007", vdComDate[1]
					while SysError = 0 and ComProbCode = "BC0007" and ComDate > vdComDate[1]
						c+=1
						vdComDate[2] = ComDate
						exit while
						NextRecord
					end while
				end subtable
			end subtable
			
			|Report to file here...
			fileprint hnd[1], Lookup(CustAccountNo), Lookup(CustStatus), Lookup(CustOutstanding), ComProbCode, vdComDate[1], vdComDate[2]
			
			if b mod 1000 = 0 then
				ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
			end if

			NextRecord
		end while 
	end subtable
next i

FileClose hnd[1]
FileClose hnd[2]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	26-11-2017
Date modified:	29-11-2017
Request ID:		BIM-769
Requested by:	Justin Bozzino
Notes:			Method to take a list of accounts and add Budget Plan 
				credits / debits data from the Charges screen for 
				analysis...

***********************************************************************|

number a, b, c, d, e
handle hnd[2]
string vcAccount, vcExID
number vnCounter[10]
string vcTemp[100], vcSysFileName
number vnIntermittent, vnSpeed, vnBC0014, vnGN0799, vnGN0324, vnGN0801, vnBC0105, vnGN0322, vnGN0802, vnGN0560

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*****************************************************************|

|Define output file...
vcSysFilename = LOC & "BC0007_311002_Nov-out_" & FILEDATE & ".txt"
FileOpen vcSysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", vcSysFilename
	exit method
end if

|*****************************************************************|

|Define input file...
SysFilename = "\\It-nas001\share\Billdata\GK\Logs\BC0007_31102 Nov.csv"
FileOpen SysFilename, streamreadonly, hnd[2]
if SysError  then
	Alert "Failed to open file", SysFilename
	exit method
end if

|*****************************************************************|
|Load & Print Header 1...
fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], \
vcTemp[21], vcTemp[22], vcTemp[23], vcTemp[24], vcTemp[25], vcTemp[26], vcTemp[27], vcTemp[28], vcTemp[29], vcTemp[30], \
vcTemp[31], vcTemp[32], vcTemp[33], vcTemp[34], vcTemp[35], vcTemp[36], vcTemp[37], vcTemp[38], vcTemp[39], vcTemp[40], \
vcTemp[41], vcTemp[42], vcTemp[43], vcTemp[44], vcTemp[45], vcTemp[46], vcTemp[47], vcTemp[48], vcTemp[49], vcTemp[50], \
vcTemp[51], vcTemp[52], vcTemp[53], vcTemp[54], vcTemp[55]

fileprint hnd[1], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], \
vcTemp[21], vcTemp[22], vcTemp[23], vcTemp[24], vcTemp[25], vcTemp[26], vcTemp[27], vcTemp[28], vcTemp[29], vcTemp[30], \
vcTemp[31], vcTemp[32], vcTemp[33], vcTemp[34], vcTemp[35], vcTemp[36], vcTemp[37], vcTemp[38], vcTemp[39], vcTemp[40], \
vcTemp[41], vcTemp[42], vcTemp[43], vcTemp[44], vcTemp[45], vcTemp[46], vcTemp[47], vcTemp[48], vcTemp[49], vcTemp[50], \
vcTemp[51], vcTemp[52], vcTemp[53], vcTemp[54], vcTemp[55]

fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], \
vcTemp[21], vcTemp[22], vcTemp[23], vcTemp[24], vcTemp[25], vcTemp[26], vcTemp[27], vcTemp[28], vcTemp[29], vcTemp[30], \
vcTemp[31], vcTemp[32], vcTemp[33], vcTemp[34], vcTemp[35], vcTemp[36], vcTemp[37], vcTemp[38], vcTemp[39], vcTemp[40], \
vcTemp[41], vcTemp[42], vcTemp[43], vcTemp[44], vcTemp[45], vcTemp[46], vcTemp[47], vcTemp[48], vcTemp[49], vcTemp[50], \
vcTemp[51], vcTemp[52], vcTemp[53], vcTemp[54], vcTemp[55]


|*

"intermittent"	"speed"	BC0014	GN0799	GN0324	GN0801	BC0105	GN0322	GN0802	GN0560

*|

|*****************************************************************|

while SysError <> 4
	a+=1

	vnIntermittent = 0
	vnSpeed = 0
	vnBC0014 = 0
	vnGN0799 = 0
	vnGN0324 = 0
	vnGN0801 = 0
	vnBC0105 = 0
	vnGN0322 = 0
	vnGN0802 = 0
	vnGN0560 = 0
	
	subtable Customer
		SetIndex xgCustAccountNo
		FindRecord eq, vcTemp[11]
		if SysError = 0 then
			b+=1
			
			subtable Comms
				SetIndex xcComProbCode
				FirstRecord
				while SysError = 0
					if ComDate >= DmyAdd(vcTemp[18],,-12) then
						if ComDate <= vcTemp[18] and (LowerCase(ComDetails) contains "intermittent") > 0 then
							vnIntermittent +=1
						end if
						if ComDate <= vcTemp[18] and (LowerCase(ComDetails) contains "speed") > 0 then
							vnSpeed +=1
						end if
						if ComDate <= vcTemp[18] and ComProbCode = "BC0014" then
							vnBC0014 +=1
						end if
						if ComDate <= vcTemp[18] and ComProbCode = "GN0799" then
							vnGN0799 +=1
						end if
						if ComDate <= vcTemp[18] and ComProbCode = "GN0324" then
							vnGN0324 +=1
						end if
						if ComDate <= vcTemp[18] and ComProbCode = "GN0801" then
							vnGN0801 +=1
						end if
						if ComDate <= vcTemp[18] and ComProbCode = "BC0105" then
							vnBC0105 +=1
						end if
						if ComDate <= vcTemp[18] and ComProbCode = "GN0322" then
							vnGN0322 +=1
						end if
						if ComDate <= vcTemp[18] and ComProbCode = "GN0802" then
							vnGN0802 +=1
						end if
						if ComDate <= vcTemp[18] and ComProbCode = "GN0560" then
							vnGN0560 +=1
						end if
					end if

					NextRecord
				end while
			end subtable

			fileprint hnd[1], vnIntermittent, vnSpeed, vnBC0014, vnGN0799, vnGN0324, vnGN0801, vnBC0105, vnGN0322, vnGN0802, vnGN0560, \
			vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], \
			vcTemp[21], vcTemp[22], vcTemp[23], vcTemp[24], vcTemp[25], vcTemp[26], vcTemp[27], vcTemp[28], vcTemp[29], vcTemp[30], \
			vcTemp[31], vcTemp[32], vcTemp[33], vcTemp[34], vcTemp[35], vcTemp[36], vcTemp[37], vcTemp[38], vcTemp[39], vcTemp[40], \
			vcTemp[41], vcTemp[42], vcTemp[43], vcTemp[44], vcTemp[45], vcTemp[46], vcTemp[47], vcTemp[48], vcTemp[49], vcTemp[50], \
			vcTemp[51], vcTemp[52], vcTemp[53], vcTemp[54], vcTemp[55]
			
		else
			e+=1
			
			fileprint hnd[1], vnIntermittent, vnSpeed, vnBC0014, vnGN0799, vnGN0324, vnGN0801, vnBC0105, vnGN0322, vnGN0802, vnGN0560, \
			vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], \
			vcTemp[21], vcTemp[22], vcTemp[23], vcTemp[24], vcTemp[25], vcTemp[26], vcTemp[27], vcTemp[28], vcTemp[29], vcTemp[30], \
			vcTemp[31], vcTemp[32], vcTemp[33], vcTemp[34], vcTemp[35], vcTemp[36], vcTemp[37], vcTemp[38], vcTemp[39], vcTemp[40], \
			vcTemp[41], vcTemp[42], vcTemp[43], vcTemp[44], vcTemp[45], vcTemp[46], vcTemp[47], vcTemp[48], vcTemp[49], vcTemp[50], \
			vcTemp[51], vcTemp[52], vcTemp[53], vcTemp[54], vcTemp[55]
			
		end if
	end subtable
	
	if a mod 100 = 0 then
		ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
	end if

	fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
	vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], \
	vcTemp[21], vcTemp[22], vcTemp[23], vcTemp[24], vcTemp[25], vcTemp[26], vcTemp[27], vcTemp[28], vcTemp[29], vcTemp[30], \
	vcTemp[31], vcTemp[32], vcTemp[33], vcTemp[34], vcTemp[35], vcTemp[36], vcTemp[37], vcTemp[38], vcTemp[39], vcTemp[40], \
	vcTemp[41], vcTemp[42], vcTemp[43], vcTemp[44], vcTemp[45], vcTemp[46], vcTemp[47], vcTemp[48], vcTemp[49], vcTemp[50], \
	vcTemp[51], vcTemp[52], vcTemp[53], vcTemp[54], vcTemp[55]

end while

FileClose hnd[1]
FileClose hnd[2]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	26-11-2017
Date modified:	26-11-2017
Request ID:		BIM-795
Requested by:	Richard Seddon
Notes:			Method to report on a specific partner's activity...

***********************************************************************|

number a, b, c, d, e
handle hnd[1]
logical vlPureSale
string vcEnergyTariff
logical vlHP, vlNGN, vlMob, vlBB, vlGas, vlElec, vlCBC

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|Define output file...
SysFilename = LOC & "185085-Activity_" & FILEDATE & ".txt"
FileOpen SysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", SysFilename
	exit method
end if
fileprint hnd[1], "CustAccountNo", "CustName", "CustAdd1", "CustAdd2", "CustAdd3", "CustAdd4", "CustCounty", "CustPostCode", \
"CustPhone", "CustMobile", "CustEmail", \
"HP?", "NGN?", "Mobile?", "Broadband?", "Gas?", "Elec?", "CBC?", \
"Energy Tariff", "CustEnteredBy"

subtable Customer
	SetIndex xgCustExecID
	FindRecord eq, "185085"
	while SysError = 0 and CustExecID = "185085"
		a+=1
		ppPureSale Today, vlPureSale
		if vlPureSale = true then
			b+=1
			if CustLiveDate <> '' and CustEndDate = '' then
				c+=1
				
				vlHP = 0
				vlNGN = 0
				vlMob = 0
				vlBB = 0 
				vlGas = 0
				vlElec = 0
				vlCBC = 0
				
				if Mid(CustConnServices, 1, 1) <> "0" then
					vlHP = 1
				end if
				if Mid(CustConnServices, 2, 1) <> "0" then
					vlNGN = 1
				end if
				if Mid(CustConnServices, 3, 1) <> "0" then
					vlMob = 1
				end if
				if Mid(CustConnServices, 4, 1) <> "0" then
					vlBB = 1
				end if
				if Mid(CustConnServices, 5, 1) <> "0" then
					vlHP = 1
					vlBB = 1
				end if
				if Mid(CustConnServices, 10, 1) <> "0" then
					vlGas = 1
				end if
				if Mid(CustConnServices, 11, 1) <> "0" then
					vlElec = 1
				end if
				if Mid(CustConnServices, 15, 1) <> "0" then
					vlCBC = 1
				end if
				
				vcEnergyTariff = "None"
				if vlGas = 1 or vlElec = 1 then
					if (CustServiceLvl contains ".GE2.") > 0 then
						vcEnergyTariff = "Double Gold"
					elseif (CustServiceLvl contains ".GE1.") > 0 then
						vcEnergyTariff = "Gold"
					else
						vcEnergyTariff = "Value"
					end if
				end if

				fileprint hnd[1], CustAccountNo, CustName, CustAdd1, CustAdd2, CustAdd3, CustAdd4, CustCounty, CustPostCode, \
				CustPhone, CustMobile, CustEmail, \
				vlHP, vlNGN, vlMob, vlBB, vlGas, vlElec, vlCBC, \
				vcEnergyTariff, CustEnteredBy

			end if
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	End While
End SubTable

FileClose hnd[1]
FileCloseAll

PopupTitle "Total Processed: " & a
Alert "Finished: " & b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	12-11-2017
Date modified:	13-11-2017
Request ID:		BIM-xxx
Requested by:	Ayelet Dechner
Notes:			Method to report on Partner activity in October 2017 
				due to issue with training data being imported with 
				delays that may affect commission for Partners 
				receiving QUIP...

***********************************************************************|

number a, b, c, d, e
string vcType, vcCustomer, vcCustomerStatus, vcCustomerDebt
handle hnd[1]


number vnActivity, vnOrderCounter, vnDaffiCounter[2]
logical vlTraining
string vcStatus[20], vcExID, vcCnxInitServices

logical vlDaffi, vlRecruit
logical vlPPMGas, vlPPMElec, vlCreditMeter

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|Define output file...
SysFilename = LOC & "ID_October2017-Activity_" & FILEDATE & ".txt"
FileOpen SysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", SysFilename
	exit method
end if
fileprint hnd[1], "ExID", "ExName", "# Partners Recruited in period", "# Eligible Customers gathered in period", "# Daffi HO in period", "# Daffi Tenants in period"

SubTable Execs
	SetIndex xgExID
	FirstRecord
	While SysError = 0
		a+=1
			
		If ExNetwork = 1 and ExTenantsPerCent <= 45 Then

			b+=1
			
			vlDaffi = false
			vlRecruit = false
			
			|**********************************************************|
			|PUBLISH:BIM-692 22-09-2017 GK - Andrew's MAD 2017 Challenge Activity Tracker...
			lpGoGetActivity ExID, vnActivity
			if vnActivity >= 1 then
				vcExID = ExID
				c+=1
				vlRecruit = true
				vnOrderCounter = 0
				vnDaffiCounter = 0
				subtable Customer
					SetIndex xgCustExecID
					FindRecord ge, vcExID, '01-10-2017'
					while SysError = 0 and CustExecID = vcExID and CustDateEntered >= '01-10-2017' and CustDateEntered <= '31-10-2017'
						
						if (CustServiceLvl contains ".IDP") > 0 then
							|Include only ID Pure Sale Customer Activity...
							vlPPMGas = false
							vlPPMElec = false
							vlCreditMeter = false
							
							vcCnxInitServices = Lookup(CnxInitServices, CustAccountNo, xgCnxAccountNo)
							
							if Mid(vcCnxInitServices, 3, 1) <> "0" and Mid(vcCnxInitServices, 10, 2) <> "00" and \
							(Mid(vcCnxInitServices, 5, 1) <> "0" or (Mid(vcCnxInitServices, 1, 1) <> "0" and Mid(vcCnxInitServices, 4, 1) <> "0")) and \
							(CustServiceLvl contains ".LE") > 0 then
								d+=1
								vlDaffi = true
								if (CustServiceLvl contains ".LRT") > 0 then
									|Daffodil Gold Tenants...
									vnDaffiCounter[2] +=1
								else
									|Daffodil Gold Owners...
									vnDaffiCounter[1] +=1
								end if
								vnOrderCounter +=1
							elseif Mid(vcCnxInitServices, 3, 1) <> "0" and Mid(vcCnxInitServices, 1, 2) = "00" and Mid(vcCnxInitServices, 4, 8) = "00000000" then
								|Do not count as Mobile only...
							elseif Mid(vcCnxInitServices, 2, 1) <> "0" and Mid(vcCnxInitServices, 1, 1) = "0" and Mid(vcCnxInitServices, 3, 9) = "000000000" then
								|Do not count as NGN Only...
							elseif Mid(vcCnxInitServices, 1, 9) = "000000000" and Mid(vcCnxInitServices, 10, 2) <> "00" then
								|Energy only...
								if Mid(vcCnxInitServices, 10, 1) <> "0" and (Mid(vcCnxInitServices, 10, 1) and 4) = 4 then
									vlPPMGas = true
								elseif Mid(vcCnxInitServices, 10, 1) <> "0" then
									vlCreditMeter = true
								end if
								if Mid(vcCnxInitServices, 11, 1) <> "0" and (Mid(vcCnxInitServices, 11, 1) and 4) = 4 then
									|PPM only?...
									vlPPMElec = true
								elseif Mid(vcCnxInitServices, 11, 1) <> "0" then
									vlCreditMeter = true
								end if
								if vlCreditMeter = false and vlPPMGas = true or vlPPMElec = true then
									|Do not count as PPM only energy...
								else
									|OK to count the energy only Customer...
									vnOrderCounter +=1
								end if
							else
								|OK to count...
								vnOrderCounter +=1
							end if
						end if
						NextRecord
					end while
				end subtable
			end if
			
			if vlDaffi = true and vlRecruit = true then
				e+=1
				fileprint hnd[1], ExID, ExName, vnActivity, vnOrderCounter, vnDaffiCounter[1], vnDaffiCounter[2]
			end if
			
			|**********************************************************|
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	End While
End SubTable

FileClose hnd[1]
FileCloseAll

PopupTitle "Total Processed: " & a
Alert "Finished: " & b, c, d, e

ppMessage "", 0

|**********************************************************************************|
|PUBLISH:BIM-692 22-09-2017 GK - Andrew's MAD 2017 Challenge Activity Tracker...
procedure lpGoGetActivity string sExID, number vnPartnersGathered
	logical vlCustomer, vlActivity
	string vcExistingCustomer
	date vdStartDate, vdTrainingDate
	
	
	
	vnPartnersGathered  = 0
	|lTraining = 0
	vdTrainingDate = ''
	
	subtable Execs
		SetIndex xgExRecuiter2
		FindRecord ge, sExID, '01-10-2017'
		while SysError = 0 and ExRecruitedByID = sExID
			|lTraining = false
			vlCustomer = false
			vcExistingCustomer = "No"
			vlActivity = false
			vdTrainingDate = ''
			if ExStartDate >= '01-10-2017' and ExStartDate <= '31-10-2017' and ExTypeIRorID = "ID" then
			
				vnPartnersGathered +=1
				
				vdStartDate = ExStartDate
				subtable ExComs
					SetIndex xcExComProbCod
					FindRecord eq, "EX0550"
					|if SysError = 0 and ExComDate <= DmyAdd(vdStartDate, 7) then
					if SysError = 0 and ExComDate <= '08-12-2017' then
						|lTraining = true
						vdTrainingDate = ExComDate
					else
						|*
						if DmyAdd(vdStartDate, 7) <= Today then
							lTraining = true
						end if
						*|
					end if
				end subtable
				
			end if
			NextRecord
		end while
	end subtable
	
end procedure
|**********************************************************************************|

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	09-11-2017
Date modified:	09-11-2017
Request ID:		BIM-783
Requested by:	Gary Kaufman
Notes:			Method to set everyones PureSale CustServiceLvl flag...

***********************************************************************|

number a, b, c, d, e
handle hnd[1]
logical vlPureSale, vlUpdate

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

vlUpdate = false

subtable Customer
	SetIndex xgCustBilGrpAccN
	FindRecord eq, 3
	while SysError = 0
		a+=1
		|PUBLISH:BIM-783 08-11-2017 GK - added flag to Customer account to show if ID Pure Sale...	
		if (CustBillingGroup = 3, 4) and (CustServiceLvl contains ".IDP") = 0  then
			b+=1
			ppPureSale Today, vlPureSale
			if vlPureSale = true then
				c+=1
				ppCLIServiceLvlReplace CustServiceLvl, ".IDP", ".IDP"
				if vlUpdate = true then
					d+=1
					ReplaceRecord
				end if
			end if
		elseif (CustBillingGroup = 3, 4) and (CustServiceLvl contains ".IDP") > 0  then
			e+=1
		end if
		
		if a mod 1000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileCloseAll

PopupTitle "Total Processed: " & a
Alert "Finished: " & b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	05-11-2017
Date modified:	07-11-2017
Request ID:		BIM-692
Requested by:	Andrew Lindsay
Notes:			Method to report on Andrew's MAD 2017 Hamper Promotion...

***********************************************************************|

number a, b, c, d, e
string vcType, vcCustomer, vcCustomerStatus, vcCustomerDebt
handle hnd[1]


number vnHamperPoints[10], vnActivity
logical vlTraining
string vcStatus[20]

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|Define output file...
SysFilename = LOC & "HamperReport_" & FILEDATE & "-new.txt"
FileOpen SysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", SysFilename
	exit method
end if
fileprint hnd[1], "ExID", "ExName", "ExEmail", "Activity Point", "ExStatus", "ExTitle", \
"Partner ID Recruited", "Recruit is Customer?", "Recruit is Trained?", "Training Date", "Recruit was Existing Customer?"

SubTable Execs
	SetIndex xgExID
	FirstRecord
	While SysError = 0
		a+=1
			
		If ExNetwork = 1 Then

			b+=1
			
			|**********************************************************|
			|PUBLISH:BIM-692 22-09-2017 GK - Andrew's MAD 2017 Challenge Activity Tracker...
			lpGoGetActivity ExID, vnActivity, vlTraining
			switch vnActivity
				case 0
					|No activity...
				case 1
					vnHamperPoints[1] +=1
				case 2
					vnHamperPoints[2] +=1
				case 3
					vnHamperPoints[3] +=1
				case 4
					vnHamperPoints[4] +=1
				case 5 to 9
					vnHamperPoints[5] +=1
				default
					vnHamperPoints[6] +=1
			end switch

			vcStatus	= "D", "QD", "TL", "STL", "GL", "SGL", "NGL", "NNL", "NNL1", "NNL2", "NNL3", "NNL4", "NNL5"
				
			if vnActivity >= 1 then
				c+=1
				if vnActivity >= 3 then
					d+=1
				end if
				|fileprint hnd[1], ExID, ExName, ExEMail, vnActivity, ExCStatus, vcStatus[ExAStatus], vlTraining
			end if
			
			|**********************************************************|
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	End While
End SubTable

FileClose hnd[1]
FileCloseAll

PopupTitle "Total Processed: " & a
Alert "Finished: " & b, c, d, e

print "vnHamperPoints[1] : " & vnHamperPoints[1]
print "vnHamperPoints[2] : " & vnHamperPoints[2]
print "vnHamperPoints[3] : " & vnHamperPoints[3]
print "vnHamperPoints[4] : " & vnHamperPoints[4]
print "vnHamperPoints[5] : " & vnHamperPoints[5]
print "vnHamperPoints[6] : " & vnHamperPoints[6]

ppMessage "", 0

|**********************************************************************************|
|PUBLISH:BIM-692 22-09-2017 GK - Andrew's MAD 2017 Challenge Activity Tracker...
procedure lpGoGetActivity string sExID, number nActivity, logical lTraining
	logical vlCustomer, vlActivity
	string vcExistingCustomer
	date vdStartDate, vdTrainingDate
	
	nActivity  = 0
	lTraining = 0
	vdTrainingDate = ''
	
	subtable Execs
		SetIndex xgExRecuiter2
		FindRecord ge, sExID, '09-09-2017'
		while SysError = 0 and ExRecruitedByID = sExID
			lTraining = false
			vlCustomer = false
			vcExistingCustomer = "No"
			vlActivity = false
			vdTrainingDate = ''
			if ExStartDate >= '09-09-2017' and ExStartDate <= '30-11-2017' and ExTypeIRorID = "ID" then
				vdStartDate = ExStartDate
				subtable ExComs
					SetIndex xcExComProbCod
					FindRecord eq, "EX0550"
					|if SysError = 0 and ExComDate <= DmyAdd(vdStartDate, 7) then
					if SysError = 0 and ExComDate <= '08-12-2017' then
						lTraining = true
						vdTrainingDate = ExComDate
					else
						|*
						if DmyAdd(vdStartDate, 7) <= Today then
							lTraining = true
						end if
						*|
					end if
					FindRecord eq, "EX0043"
					if SysError = 0 and ExComDate >= '09-09-2017' and ExComDate <= '08-12-2017' then
						if Lookup(CustDateEntered, ExComAdditional1, xgCustAccountNo) >= '09-09-2017' then
							vlCustomer = true
						elseif Lookup(CustDateEntered, ExComAdditional1, xgCustAccountNo) < '09-09-2017' then
							vcExistingCustomer = "Yes"
						end if
					end if
				end subtable
				
				|if lTraining = true and vlCustomer = true then
				if vlCustomer = true then
					nActivity +=1
					|vlActivity = true
				end if
				
				if vlCustomer = true and lTraining = true then
					vlActivity = true
				end if
				
				e+=1
				fileprint hnd[1], sExID, Lookup(ExName, sExID, xgExID), Lookup(ExEMail, sExID, xgExID), vlActivity, Lookup(ExCStatus, sExID, xgExID), vcStatus[Lookup(ExAStatus, sExID, xgExID)], \
				ExID, vlCustomer, vlTraining, vdTrainingDate, vcExistingCustomer
				
			end if
			NextRecord
		end while
	end subtable
	
	if nActivity >= 3 then
		|print sExID &","& nActivity
	end if
end procedure
|**********************************************************************************|

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	13-10-2017
Date modified:	13-10-2017
Request ID:		BIM-739
Requested by:	Charles Wigoder
Notes:			Method to analyse Daffodil Customers for UWDC 
				Pure Sales accounts entered from 01-01-2016 
				to 01-01-2017...

***********************************************************************|

number a, b, c, d, e
string vcType, vcCustomer, vcCustomerStatus, vcCustomerDebt
logical vlPureSale, vlDaffodil
handle hnd[1]

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit


EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|Define output file...
SysFilename = LOC & "Daffodil_Churn_" & FILEDATE & ".txt"
FileOpen SysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", SysFilename
	exit method
end if
fileprint hnd[1], "CustAccountNo", "Property", "Customer Type", "Account Status", "Customer Debt?", "CustDateEntered", "CustLiveDate", "CustEndDate", "CustOutStanding"

subtable Customer
	SetIndex xgCustDateEntrd
	FindRecord ge, '01-01-2016'
	while SysError = 0 and CustDateEntered <= '01-01-2017'
		a+=1
		ppPureSale Today, vlPureSale
		if vlPureSale = true and CustBillingGroup = 3 then
			b+=1
			
			vlDaffodil = false
			
			subtable Comms
				SetIndex xcComProbCode
				FindRecord eq, "GN9100"
				while SysError = 0 and ComProbCode = "GN9100"
					if ComStatus = 1 and UpperCase(ComAdditional3) = "BULBS FITTED" then
						vlDaffodil = true
					end if
					NextRecord
				end while
			end subtable

			if vlDaffodil = true then
				c+=1
				if (CustServiceLvl contains ".LRO") > 0 then
					vcType = "Owner"
				elseif (CustServiceLvl contains ".LRU") > 0 then
					vcType = "Unknown"
				else
					vcType = "Tenant"
				end if
				
				if (CustServiceLvl contains ".GC2") > 0 then
					vcCustomer = "Double Gold"
				elseif (CustServiceLvl contains ".GC1") > 0 then
					vcCustomer = "Gold"
				else
					vcCustomer = "Value"
				end if
				
				if CustEndDate = '' then
					vcCustomerStatus = "LIVE"
				else
					vcCustomerStatus = "DEAD"
				end if
				
				if CustOutstanding > 0 then
					vcCustomerDebt = "YES"
				else
					vcCustomerDebt = "NO"
				end if
				
				fileprint hnd[1], CustAccountNo, vcType, vcCustomer, vcCustomerStatus, vcCustomerDebt, CustDateEntered, CustLiveDate, CustEndDate, CustOutstanding
				
			end if
		end if

		if a mod 100 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
	
end subtable

FileClose hnd[1]
FileCloseAll
Alert a, b, c, d

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	28-09-2017
Date modified:	28-09-2017
Request ID:		BIM-702
Requested by:	Andrew Lindsay
Notes:			Method to count numbers of FIT electricity Customers...

***********************************************************************|

number a, b, c, d, e

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

subtable CLI
	SetIndex xgCLIServiceType
	FindRecord eq, "11"
	while SysError = 0 and CLIServiceType = "11"
		a+=1
		if CLILiveDate <> '' and CLILiveDate <= '31-08-2017' and (CLIEndDate = '' or CLIEndDate > '31-08-2017') then
			b+=1
			if (Left(CLINumber, 2) = "EX", "EY") then
				if (Left(CLINumber, 2) = "EX") then
					c+=1
				else
					d+=1
				end if
			else
				e+=1
			end if
		end if

		if a mod 10000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileCloseAll

Alert a, b, c, d

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	25-09-2017
Date modified:	25-09-2017
Request ID:		EQN-418
Requested by:	Thav Andiyapan
Notes:			Method to take a list of accounts and add Budget Plan 
				credits / debits data from the Charges screen for 
				analysis...

***********************************************************************|

number a, b, c, d, e
handle hnd[2]
string vcAccount, vcExID
number vnCounter[10]
string vcTemp[100], vcSysFileName

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*****************************************************************|

|Define output file...
vcSysFilename = LOC & "BP_Rec_Info_" & FILEDATE & ".txt"
FileOpen vcSysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", vcSysFilename
	exit method
end if

|*****************************************************************|

|Define input file...
SysFilename = "\\It-nas001\share\Billdata\GK\Logs\BP_Rec_Info.txt"
FileOpen SysFilename, streamreadonly, hnd[2]
if SysError  then
	Alert "Failed to open file", SysFilename
	exit method
end if

|*****************************************************************|
|Load & Print Header 1...
fileinputline hnd[2], vcTemp[1]
fileprint hnd[1], "CustAccountNo", "ChgDate", "ChgProbCode", "ChgDescription", "ChgNet", "ChgVATStd", "ChgVATNRG", "ChgTotal", "ChgBillNo", "ChgBillPeriod"
fileinputline hnd[2], vcTemp[1]

|*****************************************************************|

while SysError <> 4
	a+=1
	subtable Customer
		SetIndex xgCustAccountNo
		FindRecord eq, vcTemp[1]
		if SysError = 0 then
			b+=1
			
			subtable Charges
				SetIndex xcChgDate
				FirstRecord
				while SysError = 0
					c+=1
					if (UpperCase(ChgDescription) contains "BUDGET PLAN") > 0 then
						d+=1
						|Print to file..
						fileprint hnd[1], Lookup(CustAccountNo), ChgDate, ChgProbCode, ChgDescription, ChgNet, ChgVATStd, ChgVATNRG, ChgTotal, ChgBillNo, ChgBillPeriod
					end if
					NextRecord
				end while
			end subtable
		else
			e+=1
		end if
	end subtable
	
	if a mod 100 = 0 then
		ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
	end if

	fileinputline hnd[2], vcTemp[1]

end while

FileClose hnd[1]
FileClose hnd[2]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	22-09-2017
Date Modified:	22-09-2017
Request ID:		BIM-692
Requested by:	Charles Wigoder
Notes:			This method will report distributor activity between 
				09-09-2017 and 30-11-2017 for Andrew's challenge:
				Rules: Sign-up and ID between promotion dates and 
				the ID must complete the online training within 7 
				days of sogn up and become a new Customer between 
				the promotion dates...

***********************************************************************|

number a, b, c, d, e
string vcExecID
number vnActivity
number vnHamperPoints[10]

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

subtable Execs
	SetIndex xgExNetworkExID
	FindRecord eq, 1
	while SysError = 0 and ExNetwork = 1
		a+=1
		vcExecID = ExID
		
		lpGoGetActivity vcExecID, vnActivity
		
		switch vnActivity
			case 0
				|No activity...
				|vnHamperPoints[1] +=1
			case 1
				vnHamperPoints[1] +=1
			case 2
				vnHamperPoints[2] +=1
			case 3
				vnHamperPoints[3] +=1
			case 4
				vnHamperPoints[4] +=1
			case 5 to 9
				vnHamperPoints[5] +=1
			default
				|10+...
				vnHamperPoints[6] +=1
		end switch
		
		if a mod 100 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c, 0
		end if

		NextRecord
	end while
end subtable

FileCloseAll

print "1 Point: " & vnHamperPoints[1]
print "2 Points: " & vnHamperPoints[2]
print "3 Points: " & vnHamperPoints[3]
print "4 Points: " & vnHamperPoints[4]
print "5 to 9 Points: " & vnHamperPoints[5]
print "10+ Points: " & vnHamperPoints[6]

Alert "Processed: " & c, "Sent to file: " & a, "Errors: " & b

ppMessage "", 0

|**********************************************************************************|
procedure lpGoGetActivity string sExID, number nActivity
	logical vlTraining, vlCustomer
	date vdStartDate
	
	nActivity  = 0
	
	subtable Execs
		SetIndex xgExRecuiter2
		FindRecord ge, sExID, '09-09-2017'
		while SysError = 0 and ExRecruitedByID = sExID
			vlTraining = false
			vlCustomer = false
			if ExStartDate >= '09-09-2017' and ExStartDate <= '30-11-2017' and ExTypeIRorID = "ID" then
				vdStartDate = ExStartDate
				subtable ExComs
					SetIndex xcExComProbCod
					FindRecord eq, "EX0550"
					if SysError = 0 and ExComDate <= DmyAdd(vdStartDate, 7) then
						vlTraining = true
					else
						if DmyAdd(vdStartDate, 7) <= Today then
							vlTraining = true
						end if
					end if
					FindRecord eq, "EX0043"
					if SysError = 0 and ExComDate >= '09-09-2017' and ExComDate <= '30-11-2017' then
						if Lookup(CustDateEntered, ExComAdditional1, xgCustAccountNo) >= '09-09-2017' then
							vlCustomer = true
						end if
					end if
				end subtable
				
				if vlTraining = true and vlCustomer = true then
					b+=1
					nActivity +=1
				end if
				
			end if
			NextRecord
		end while
	end subtable
	
	if nActivity >= 3 then
		|print sExID &","& nActivity
	end if
end procedure
|**********************************************************************************|

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	15-09-2017
Date Modified:	15-09-2017
Request ID:		BIM-684
Requested by:	Charles Wigoder
Notes:			This method will report on the distributors that 
				attended MAD 201 and output to file so that the 
				data can be de-duped (by Exec ID) and then presented 
				in a pivot report to show unique numbers of partner 
				ID's that have booked and analyse how long they have 
				been a distributor and how old they are...

***********************************************************************|

handle hnd[2]
number a, b, c, d
string vcExecID
logical vlDD, vlFailed
number vnCounter, vnCommis, vnCommisAve
string vcDayAttending

number vnExExpressSatAmt, vnExExpressSunAmt
string vcVenue

string vcTemp[100]

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*****************************************************************|

FileOpen "\\it-nas001\share\billdata\gk\logs\MAD-2017.txt", streamcreate, hnd[1]

fileprint hnd[1], "ExecID", "Day", "Exprs_ID", "ExDOB", "ExStartDate", "Age", \
"DD?", "Tot_Commis", "Qty_Commis", "Ave_Commis", "Failed_Both?", "Exprs_Email", \
"Total_Tickets", "ExExpressSatAmt", "ExExpressSunAmt", \
"ExExpressSat_Act", "ExExpressSatAmt_Act", "ExExpressSun_Act", "ExExpressSunAmt_Act", \
"Gender", "ExTitle", "Custs in last 3 months"

|*****************************************************************|

|Define input file...
SysFilename = "\\It-nas001\share\Billdata\GK\Logs\MAD 2017 - Attended.csv"
FileOpen SysFilename, streamreadonly, hnd[2]
if SysError  then
	Alert "Failed to open file", SysFilename
	exit method
end if

|*****************************************************************|
|Load & Print Header 1...
fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], \
vcTemp[21], vcTemp[22]

|*****************************************************************|

while SysError <> 4
	
	c+=1
	
	if (vcTemp[1] contains "Sunday") > 0 then
		vcVenue = "Cheltenham"
	else
		vcVenue = "Sheffield"
	end if
	
	lpMADBookingsNew UpperCase(vcTemp[16]), vcVenue
	
	fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
	vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], \
	vcTemp[21], vcTemp[22]

end while

FileClose hnd[1]
FileClose hnd[2]
FileCloseAll


Alert "Processed: " & c, "Sent to file: " & a, "Errors: " & b

ppMessage "", 0

|******************************************************************************************|



|******************************************************************************************|

procedure lpMADBookingsNew string sExID, string sVenue

	date vdToday
	string vcGender
	number vnCusts
	logical vlPureSale
	
	vdToday = '01-09-2017'
	
	subtable Execs
		SetIndex xgExID
		FindRecord eq, sExID
		if SysError = 0 then
			a+=1

			vlDD = 0
			vnCommis = 0
			vnCommisAve = 0
			vnCounter = 0
			vlFailed = 0
			
			vnCusts = 0
			
			|if (ExExpressSat >= vdToday and ExExpressSatAmt > 0 ) Or (ExExpressSun >= vdToday  and ExExpressSunAmt > 0) then
			if 1 = 1 then
				|b+=1
				if ExDebitSortCode <> "" and ExDebitAccNo <> "" and ExDebitAccName <> "" and ExAuddisDate <> '' and ExAuddisDate > '01-01-1990' then
					vlDD = 1
				end if
				subtable ExTPay
					SetIndex xcExTPayPeriod
					|FindRecord eq, "2016/01"
					FindRecord eq, "2017/08"
					if SysError then
						|Skip...
					else
						while SysError = 0 and vnCounter < 3
							vnCounter +=1
							|vnCommis += ExTPayTotal
							vnCommis += ExTPayTotalCVC
							PreviousRecord
						end while
					end if
				end subtable

				if vnCounter <> 0 then
					vnCommisAve = vnCommis / vnCounter
				end if
				|*********************************************|
				|Mark these with a "Q"...
				if vnCommisAve < 15 and vlDD = 0 then
					vlFailed = 1
				end if
				|*********************************************|

				vcDayAttending = vcVenue
				|*
				if (ExExpressSat >= vdToday and ExExpressSatAmt > 0 ) then
					vcDayAttending = "SAT"
					if (ExExpressSun >= vdToday  and ExExpressSunAmt > 0) then
						vcDayAttending = "BOTH"
					end if
				else
					vcDayAttending = "SUN"
				end if
				*|
				
				vnExExpressSatAmt  = 0
				vnExExpressSunAmt = 0
				
				|*
				if ExExpressSat >= vdToday and ExExpressSatAmt > 0 then
					vnExExpressSatAmt = ExExpressSatAmt
				end if
				if ExExpressSun >= vdToday  and ExExpressSunAmt > 0 then
					vnExExpressSunAmt = ExExpressSunAmt
				end if
				*|
				
				|Get gender details of the Partner...
				switch UpperCase(ExTitle)
					case "MR", "LORD", "SIR"
						vcGender = "M"
					case "MRS", "MISS", "MS", "LADY", "DAME"
						vcGender = "F"
					default
						vcGender = "U"
				end switch
				
				|Check Customer gathering activity...
				subtable Customer
					SetIndex xgCustExecID
					FindRecord ge, sExID
					while SysError = 0 and CustExecID = sExID
						ppPureSale Today, vlPureSale
						if vlPureSale = true then
							if CustDateEntered >= '01-06-2017' and CustDateEntered <= '31-08-2017' then
								vnCusts +=1
							end if
						end if
						NextRecord
					end while
					|Now check for the original Exec (i.e if the Exec has been moved)...
					SetIndex xgCustOriginalEx
					FindRecord ge, sExID
					while SysError = 0 and CustOriginalExec = sExID
						ppPureSale Today, vlPureSale
						if vlPureSale = true and CustOriginalExec <> CustExecID then
							if CustDateEntered >= '01-06-2017' and CustDateEntered <= '31-08-2017' then
								vnCusts +=1
							end if
						end if
						NextRecord
					end while
				end subtable

				
				fileprint hnd[1], ExID, vcDayAttending, 0, ExDOB, ExStartDate, Years(ExDOB, vdToday), \
				vlDD, vnCommis, vnCounter, vnCommisAve, vlFailed, ExEMail, \
				vnExExpressSatAmt + vnExExpressSunAmt, vnExExpressSatAmt, vnExExpressSunAmt, \
				ExExpressSat, ExExpressSatAmt, ExExpressSun, ExExpressSunAmt, \
				vcGender, ExTitle, vnCusts
			
			end if

			if a mod 100 = 0 then
				ppMessage "Please wait ... " & a & " ... " & b & " ... " & c, 0
			end if
		
		else
			b+=1	
		end if
	end subtable

end procedure

|******************************************************************************************|

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	15-09-2017
Date modified:	15-09-2017
Request ID:		BIM-682
Requested by:	Wayne Coupland
Notes:			Method to append a list of QUIP receiving Partners 
				with their activity since January 2017 to end of 
				July 2017, so we can see how the new QUIP may 
				affect them financially...

***********************************************************************|

number a, b, c, d, e
handle hnd[2]
string vcAccount, vcExID
number vnCounter[10]
string vcTemp[100], vcSysFileName
date vdLastCustomer, vdIDLastRecruited
logical vlPureSale
number vnCusts, vnExecs, vnAge
string vcPostCode

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*****************************************************************|

|Define output file...
vcSysFilename = LOC & "QUIP - Fraud - 2017 08-updated.txt"
FileOpen vcSysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", vcSysFilename
	exit method
end if

|*****************************************************************|

|Define input file...
SysFilename = "\\It-nas001\share\Billdata\GK\Logs\QUIP - Fraud - 2017 08.csv"
FileOpen SysFilename, streamreadonly, hnd[2]
if SysError  then
	Alert "Failed to open file", SysFilename
	exit method
end if

|*****************************************************************|
|Load & Print Header 1...
fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], \
vcTemp[21], vcTemp[22], vcTemp[23], vcTemp[24], vcTemp[25], vcTemp[26]

fileprint hnd[1], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], \
vcTemp[21], vcTemp[22], vcTemp[23], vcTemp[24], vcTemp[25], vcTemp[26], "", "", "", ""

|*****************************************************************|
|Load & Print Header 2...
fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], \
vcTemp[21], vcTemp[22], vcTemp[23], vcTemp[24], vcTemp[25], vcTemp[26]

fileprint hnd[1], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], \
vcTemp[21], vcTemp[22], vcTemp[23], vcTemp[24], vcTemp[25], vcTemp[26], "Period 01-01-2017 to 31-07-2017", "Period 01-01-2017 to 31-07-2017", "", ""

|*****************************************************************|
|Load & Print Header 3 (with additional titles)...
fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], \
vcTemp[21], vcTemp[22], vcTemp[23], vcTemp[24], vcTemp[25], vcTemp[26]

fileprint hnd[1], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], \
vcTemp[21], vcTemp[22], vcTemp[23], vcTemp[24], vcTemp[25], vcTemp[26], "Customers Gathered (pure sales)", "Partners Recruited", "Age", "Postal Area"

|*****************************************************************|

|Load in first line for processing...
fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], \
vcTemp[21], vcTemp[22], vcTemp[23], vcTemp[24], vcTemp[25], vcTemp[26]

|*****************************************************************|

while SysError <> 4
	a+=1
	subtable Execs
		SetIndex xgExID
		FindRecord eq, vcTemp[1]
		if SysError = 0 then
			b+=1
			vcExID = ExID

			vnCusts = 0
			vnExecs = 0
			vnAge = 0
			
			|Check for Customer gathering activity here...
			vdLastCustomer = ''
			subtable Customer
				SetIndex xgCustExecID
				FindRecord ge, vcExID
				while SysError = 0 and CustExecID = vcExID
					ppPureSale Today, vlPureSale
					if vlPureSale = true then
						if CustDateEntered >= '01-01-2017' and CustDateEntered <= '31-07-2017' then
							c+=1
							vnCusts +=1
						end if
					end if
					NextRecord
				end while
				|Now check for the original Exec (i.e if the Exec has been moved)...
				SetIndex xgCustOriginalEx
				FindRecord ge, vcExID
				while SysError = 0 and CustOriginalExec = vcExID
					ppPureSale Today, vlPureSale
					if vlPureSale = true and CustOriginalExec <> CustExecID then
						if CustDateEntered >= '01-01-2017' and CustDateEntered <= '31-07-2017' then
							c+=1
							vnCusts +=1
						end if
					end if
					NextRecord
				end while
			end subtable
			
			|Check for recruitment activity here...
			vdIDLastRecruited = ''
			subtable Execs, unlinked
				|Pass 1...
				SetIndex xgExSponsorID
				FindRecord Eq, vcExID
				While SysError = 0 and vcExID = ExSponsorID
					if ExTypeIRorID = "ID" then
						if ExStartDate >= '01-01-2017' and ExStartDate <= '31-07-2017' then
							d+=1
							vnExecs +=1
						end if
					end if
					NextRecord
				end while
				|Pass 2...
				SetIndex xgExRecuiter
				FindRecord Eq, vcExID
				While SysError = 0 and vcExID = ExRecruitedByID
					If ExTypeIRorID = "ID" and ExRecruitedByID <> ExSponsorID Then		|Saves on double counting
						if ExStartDate >= '01-01-2017' and ExStartDate <= '31-07-2017' then
							d+=1
							vnExecs +=1
						end if
					end if
					NextRecord
				end while
			end subtable
			
			if ExDOB <> '' then
				vnAge = Years(ExDOB, Today)
			elseif ExDOB2 <> '' then
				vnAge = Years(ExDOB2, Today)
			else
				vnAge = 0
			end if

			|Get outer postcode boundary...
			vcPostCode = Left(ExPostcode, 2)
			Remove vcPostCode, " "
			Remove vcPostCode, "0123456789"
			
			|Print to file..
			fileprint hnd[1], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
			vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], \
			vcTemp[21], vcTemp[22], vcTemp[23], vcTemp[24], vcTemp[25], vcTemp[26], vnCusts, vnExecs, vnAge, vcPostCode
			
		end if
	end subtable
	
	if a mod 10 = 0 then
		ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d, 0
	end if

	fileinputline hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10], \
	vcTemp[11], vcTemp[12], vcTemp[13], vcTemp[14], vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], vcTemp[19], vcTemp[20], \
	vcTemp[21], vcTemp[22], vcTemp[23], vcTemp[24], vcTemp[25], vcTemp[26]

end while

FileClose hnd[1]
FileClose hnd[2]
FileCloseAll

Alert a, b, c, d

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	06-09-2017
Date modified:	13-09-2017
Request ID:		EQN-249
Requested by:	Kerri Kean
Notes:			Method to identify Customers that were billed in 
				September 2017 and charged for a paper bill to see 
				what the impact is if we change the current paper 
				bill charge rules...

***********************************************************************|

number a, b, c, d, e
logical vlFoundBill
number vnBillDebit, vnBillTotal
date vdBillDate

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0


print "Type,Account,CustServices,BillDebit,BillTotal,EnteredBy,CustClubLevel,CustProtectFee,CustEndDate"


subtable Customer
	SetIndex xgCustBilGrpAccN
	FindRecord eq, 3
	while SysError = 0 and CustBillingGroup = 3
		a+=1
		|Added - GK - 27-02-2017 - ED 2017 - Paper billing charge @ £1.50 per month - start
		vlFoundBill = false
		vnBillDebit = 0
		vnBillTotal = 0
		vdBillDate = ''
		subtable Bills
			SetIndex xcBillPeriod
			FindRecord eq, "08/2017"
			if SysError = 0 and BillComplete <> "" then
				vlFoundBill = true
				vnBillDebit = BillDebitStd
				vnBillTotal = BillTotal
				vdBillDate = BillDate
			end if
		end subtable
		if CustBillingGroup = 3 and vlFoundBill = true then
			|b+=1
			
			if (CustBillDelivery and 8) = 8 or (CustServiceLvl contains ".FPB.") > 0 then
				|Do nothing as NO PAPER = no charge...
				c+=1
			elseif CustStatus = "D" and CustEndDate <= vdBillDate then
				|Do nothing as DEAD account = no charge...
				d+=1
				print "Dead" &","& CustAccountNo &","& CustServices &","& vnBillDebit &","& vnBillTotal &","& CustEnteredBy &","& CustClubLevel &","& CustProtectFee &","& CustEndDate
			elseif (Left(CustServices, 9) = "000000000" and Mid(CustServices, 15, 1) = "0" and Mid(CustServices, 10, 2) <> "00" and ((Mid(CustServices, 10, 1) = "5", "0") and (Mid(CustServices, 11, 1) = "5", "0"))) then
				|Do nothing as PPM Only = no charge...
				e+=1
				print "PPM Only" &","& CustAccountNo &","& CustServices &","& vnBillDebit &","& vnBillTotal &","& CustEnteredBy &","& CustClubLevel &","& CustProtectFee &","& CustEndDate
			else
				|Charge for paper bill...
				b+=1
			end if

			|*
			if (CustBillDelivery and 8) = 8 or (CustServiceLvl contains ".FPB.") > 0 or CustStatus = "D" or \
			(Left(CustConnServices, 9) = "000000000" and Mid(CustConnServices, 15, 1) = "0" and Mid(CustConnServices, 10, 2) <> "00" and ((Mid(CustConnServices, 10, 1) = "5", "0") and (Mid(CustConnServices, 11, 1) = "5", "0"))) \
			then
				|Do nothing as NO PAPER...
				c+=1
			else
				d+=1
			end if
			*|
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	15-08-2017
Date modified:	15-08-2017
Request ID:		BIM-642
Requested by:	Justin Bozzino
Notes:			Method to identify pure sales that were signed up in 
				July 2017 and August 2017 and then report if the ID 
				had completed the insurance training (EX0557 & EX0558)
				at point of sale...

***********************************************************************|

number a, b, c, d, e
logical vlPureSale
string vcCustExecID, vcTraining
logical vlEX0557, vlEX0558
date vdCustDateEntered
handle hnd[1]

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|Define output file...
SysFilename = LOC & "ID_InsuranceSales_" & FILEDATE & ".txt"
FileOpen SysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", SysFilename
	exit method
end if
fileprint hnd[1], "CustAccountNo", "CustDateEntered", "CustExecID", "Training?"

subtable Customer
	SetIndex xgCustDateEntrd
	FindRecord ge, '01-07-2017'
	while SysError = 0 and CustDateEntered <= '31-08-2017'
		a+=1
		if CustBillingGroup = 3 then
			b+=1
			ppPureSale Today, vlPureSale
			if vlPureSale = true then
				c+=1
				vcCustExecID = CustExecID
				vdCustDateEntered = CustDateEntered
				vlEX0557 = false
				vlEX0558 = false
				subtable Execs
					SetIndex xgExID
					FindRecord eq, vcCustExecID
					if SysError = 0 then
						subtable ExComs
							SetIndex xcExComProbCod
							FindRecord eq, "EX0557"
							if SysError = 0 and ExComDate <= vdCustDateEntered then
								vlEX0557 = true
								FindRecord eq, "EX0558"
								if SysError = 0 and ExComDate <= vdCustDateEntered then
									vlEX0558 = true
								end if
							end if
						end subtable
					end if
				end subtable
				if vlEX0557 = true and vlEX0558 = true then
					vcTraining = "Y"
				else
					vcTraining = "N"
				end if
				fileprint hnd[1], CustAccountNo, CustDateEntered, CustExecID, vcTraining
			end if
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	27-07-2017
Date modified:	14-08-2017
Request ID:		BIM-610
Requested by:	Kerri Kean
Notes:			Method to identify and report on all live TX flagged 
				Customers where Customer no longer qualifies for 
				GoldTalk benefits...

***********************************************************************|

number a, b, c, d, e
handle hnd[1]
string vcAccount, vcTemp[10]
number vnDataM0, vnDataM1, vnDataM2, vnDataM3


DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|Define output file...
SysFilename = LOC & "TX_Flagged_Customers_" & FILEDATE & ".txt"
FileOpen SysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", SysFilename
	exit method
end if
fileprint hnd[1], "CustAccountNo", "CLINumber", "CLIPromoCode", "Extra Data", "DataM0", "DataM1", "DataM2", "DataM3", "Average M1 to M3"

|*
if not (CustServices position 1 is 4 and position 4 is 2)
or if CustServices position 5 is < 1
CustServices position 3 is not equal to 0
CLISeviceType 03 
CLIPromoCode equals any MP088, MP088C, MP092, MP092C (all 2GB extra)  MP097, MP097C, MP102, MP102C (all 6GB extra).
*|

subtable Customer
	SetIndex xgCustBilGrpAccN
	FindRecord eq, 3
	while SysError = 0 and CustBillingGroup = 3
		a+=1
		vcTemp = ""
		if CustStatus <> "D" and (CustServiceLvl contains ".TX") > 0 then
			b+=1
			if (CustServiceLvl contains "GT2") = 0 then
			|if ((not(Mid(CustServices, 1, 1) = "4" and Mid(CustServices, 4, 1) = "2")) or Mid(CustServices, 5, 1) = "0") and Mid(CustServices, 3, 1) <> "0" then
				c+=1
				vcAccount = CustAccountNo
				subtable CLI
					SetIndex xcCLIServiceType
					FindRecord eq, "03"
					while SysError = 0 and CLIServiceType = "03"
						if CLILiveDate <> '' and CLIEndDate = '' then
							if CLIPromoCode = "MP088", "MP088C", "MP092", "MP092C" then
								|Extra 2GB Data...
								d+=1
								vcTemp[1] = "Extra 2GB"
								lpGetData CLINumber
								fileprint hnd[1], vcAccount, CLINumber, CLIPromoCode, vcTemp[1], vnDataM0, vnDataM1, vnDataM2, vnDataM3, (vnDataM1 + vnDataM2 + vnDataM3) / 3
							elseif CLIPromoCode = "MP097", "MP097C", "MP102", "MP102C" then
								|Extra 6GB Data...
								e+=1
								vcTemp[1] = "Extra 6GB"
								lpGetData CLINumber
								fileprint hnd[1], vcAccount, CLINumber, CLIPromoCode, vcTemp[1], vnDataM0, vnDataM1, vnDataM2, vnDataM3, (vnDataM1 + vnDataM2 + vnDataM3) / 3
							end if
						end if
						NextRecord
					end while
				end subtable
			end if
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

|***************************************************************|
procedure lpGetData string sCLINumber
	vnDataM0 = 0
	vnDataM1 = 0
	vnDataM2 = 0
	vnDataM3 = 0
	|Get data usage for the mobile CLI number...
	subtable Fraud
		SetIndex xgFrdCLI
		FindRecord eq, sCLINumber
		if SysError = 0 then
			vnDataM0 = Str((FrdDataM0 / 1000),,1,1)
			vnDataM1 = Str((FrdDataM1 / 1000),,1,1)
			vnDataM2 = Str((FrdDataM2 / 1000),,1,1)
			vnDataM3 = Str((FrdDataM3 / 1000),,1,1)
		end if
	end subtable
end procedure
|***************************************************************|

*|


|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	27-07-2017
Date modified:	28-07-2017
Request ID:		BIM-610
Requested by:	Kerri Kean
Notes:			Method to identify and report on all live TX flagged 
				Customers where Customer no longer qualifies for 
				GoldTalk benefits...

***********************************************************************|

number a, b, c, d, e
handle hnd[1]
string vcAccount, vcTemp[10]



DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|Define output file...
SysFilename = LOC & "TX_Flagged_Customers_" & FILEDATE & ".txt"
FileOpen SysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", SysFilename
	exit method
end if
fileprint hnd[1], "CustAccountNo", "Extra Data"

|*
if not (CustServices position 1 is 4 and position 4 is 2)
or if CustServices position 5 is < 1
CustServices position 3 is not equal to 0
CLISeviceType 03 
CLIPromoCode equals any MP088, MP088C, MP092, MP092C (all 2GB extra)  MP097, MP097C, MP102, MP102C (all 6GB extra).
*|

subtable Customer
	SetIndex xgCustBilGrpAccN
	FindRecord eq, 3
	while SysError = 0 and CustBillingGroup = 3
		a+=1
		vcTemp = ""
		if CustStatus <> "D" and (CustServiceLvl contains ".TX") > 0 then
			b+=1
			if ((not(Mid(CustServices, 1, 1) = "4" and Mid(CustServices, 4, 1) = "2")) or Mid(CustServices, 5, 1) = "0") and Mid(CustServices, 3, 1) <> "0" then
				c+=1
				vcAccount = CustAccountNo
				subtable CLI
					SetIndex xcCLIServiceType
					FindRecord eq, "03"
					while SysError = 0 and CLIServiceType = "03"
						if CLILiveDate <> '' and CLIEndDate = '' then
							if CLIPromoCode = "MP088", "MP088C", "MP092", "MP092C" then
								|Extra 2GB Data...
								d+=1
								vcTemp[1] = "Extra 2GB"
								fileprint hnd[1], vcAccount, vcTemp[1]
							elseif CLIPromoCode = "MP097", "MP097C", "MP102", "MP102C" then
								|Extra 6GB Data...
								e+=1
								vcTemp[1] = "Extra 6GB"
								fileprint hnd[1], vcAccount, vcTemp[1]
							end if
						end if
						NextRecord
					end while
				end subtable
			end if
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	28-07-2017
Last Modified:	28-07-2017
Request ID:		BIM-624
Requested by:	Doug Kuit
Notes:			Analyse our Mobile Customers by Tariff...
			
***********************************************************************|

number a, b, c, d, e
handle hnd[1]
string sFile[1]
number vnCustOutStanding
logical vlDebt, vlPureSale

string vcIEMI, vcMake, vcModel, vcProperty, vcHSType, vcContract
logical vlReport
date vdHSDate
number vnHSPrice, vnMonths

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

|Define new output file here...
sFile[1] = LOC & "Mobile-CLIPromoCode_Analysis-" & FILEDATE & ".txt"
FileOpen sFile[1], StreamCreate, hnd[1]
If SysError Then
	Print "Failed to open file", sFile[1]
	exit method
EndIf
fileprint hnd[1], "CustAccountNo", "CustName", "Grp", "CLINumber", "Handset", \
"CLIMobPrice", "CLIContractTerm", "CLIMinTermEnd", "CLIPromoCode", "Property", \
"CLILiveDate", "CLIEndDate", "HSType", "HSDate", "HSPrice", "Contract", "PromoDescrip", "Months Left"

subtable Customer
	SetIndex xgCustBilGrpAccN
	FindRecord eq, 3
	while SysError = 0 and (CustBillingGroup = 3, 4)
		a+=1
		if CustLiveDate <> '' and CustEndDate = '' then
			b+=1
			if (CustServiceLvl contains ".LRT", ".LRE", ".LRP") > 0 then
				vcProperty = "Tenant"
			elseif (CustServiceLvl contains ".LRU") > 0 then
				vcProperty = "Unknown"
			else
				vcProperty = "Owner"
			end if
			
			subtable CLI
				SetIndex xcCLIServiceType
				FindRecord eq, "03"
				while SysError = 0 and CLIServiceType = "03"
					vlReport = false
					vcContract = ""
					if CLILiveDate <> '' and CLIEndDate = '' then
						vcIEMI	= Left(CLISerialNumber2,8)
						vcMake	= Lookup(IMEI_Make, vcIEMI, xgIMEI)
						vcModel	= Lookup(IMEI_Model, vcIEMI, xgIMEI)

						vlReport = true
						
						vdHSDate = CLILastUpgrade
						if vdHSDate = '' then
							vdHSDate = CLILiveDate
						end if
						vnHSPrice = 0
						
						if CLIMinTermEnd <> '' and CLIMinTermEnd > Today then
							vcContract = "Yes"
						else
							vcContract = "No"
						end if
					
						Subtable HANDSET
							SetIndex xgHS_MakeModel
							FindRecord eq, vcMake, vcModel
							If SysError then
								vcHSType = "Unknown"
							Else
								switch HS_SmartPhone
									case 0
										vcHSType = "Standard"
									case 1
										vcHSType = "Smartphone"
									case 2
										vcHSType = "Premium Smartphone"
									case 3
										vcHSType = "New Handset"
									default
										vcHSType = "Unknown"
								end switch
								Subtable HS_Hist
									SetIndex xcHS_Hist_Date
									LastRecord
									If HS_Hist_Date >= vdHSDate then
										|Continue...
									else
										FirstRecord
										While SysError = 0
											If HS_Hist_Date <= vdHSDate then Exit While
											NextRecord
										End While
									end if
									vnHSPrice = (HS_HistCost - HS_HistContribut) / (1 + pwVATStdRate)
								End subtable
							End If
						End Subtable
					end if
					if vlReport = true then
						c+=1
						if UpperCase(vcContract) = "YES" then
							vnMonths = Months(Today, CLIMinTermEnd)
						else
							vnMonths = 0
						end if
						fileprint hnd[1], Lookup(CustAccountNo), Lookup(CustName), Lookup(CustBillingGroup), CLINumber, vcMake & " " & vcModel, \
						CLIMobPrice, CLIContractTerm, CLIMinTermEnd, CLIPromoCode, vcProperty, \
						CLILiveDate, CLIEndDate, vcHSType, vdHSDate, vnHSPrice, vcContract, Lookup(PromoDescrip, CLIPromoCode, xgPromocode), vnMonths
					end if
					NextRecord
				end while
			End subtable
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	05-07-2017
Date modified:	05-07-2017
Request ID:		FIN-699
Requested by:	Thav Andiyapan
Notes:			Method to set all staff to paper billing and set 
				the free paper bill flag for the purposes of the 
				new bill format trial...

***********************************************************************|

number a, b, c, d, e
logical vlUpdate

vlUpdate = true

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

subtable Customer
	SetIndex noindex
	FirstRecord
	while SysError = 0
		a+=1
		if CustCorporate = "STAFF" then
			if CustLiveDate <> '' and CustEndDate = '' then
				c+=1
				if CustBillDelivery = 9 then
					d+=1
					CustBillDelivery = 1
					ppCLIServiceLvlReplace CustServiceLvl, ".FPB", "FPB"
					if vlUpdate = true then
						ReplaceRecord
					end if
				elseif CustBillDelivery = 11 then
					e+=1
					CustBillDelivery = 3
					ppCLIServiceLvlReplace CustServiceLvl, ".FPB", "FPB"
					if vlUpdate = true then
						ReplaceRecord
					end if
				end if
			elseif CustEndDate <> '' then
				|Remove staff flag...
				b+=1				
				CustCorporate = ""
				if vlUpdate = true then
					ReplaceRecord
				end if
			end if
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
			
		NextRecord
	end while
end subtable

FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	05-07-2017
Date modified:	05-07-2017
Request ID:		BIM-569 (Part 1)
Requested by:	Ayelet Dechner
Notes:			Method to identify and report on all live SGL (in title) 
				Partners for the upcoming SGL forum on 12-07-2017. 
				Data requested by Andrew Lindsay and Wayne Coupland...

***********************************************************************|

number a, b, c, d, e
handle hnd[1]
string vcAccount, vcExID, vcExStatus
number vnCounter[10]
string aStatus[13]


DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|Define output file...
SysFilename = LOC & "LiveSGL_Title-List_" & FILEDATE & ".txt"
FileOpen SysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", SysFilename
	exit method
end if
fileprint hnd[1], "ExID", "ExName", "ExStatus", "Personal Customers", "Group Customers", \
"Live Partners in team", "Partners recruited in March 2017", "Partners recruited in April 2017", "Partners recruited in May 2017"

subtable Execs
	SetIndex xgExNetworkExID
	FindRecord eq, 1
	while SysError = 0 and ExNetwork = 1
		a+=1
		if ExStartDate <> '' and ExEndDate = '' then
			b+=1
			|Report on LIVE SGL (in Title) Partners...
			if ExAStatus = 6 then
				c+=1
				
				vnCounter = 0
				
				vcExID = ExID



				|Check for recruitment activity here...
				subtable Execs, unlinked
					|Pass 1...
					SetIndex xgExSponsorID
					FindRecord Eq, vcExID
					While SysError = 0 and vcExID = ExSponsorID
						if ExTypeIRorID = "ID" and ExRecruitedByID = "", vcExID then
							if ExStartDate <> '' and ExEndDate = '' then
								vnCounter[1] +=1
							end if
							if ExStartDate >= '01-03-2017' and ExStartDate <= '31-03-2017' then
								vnCounter[2] +=1
							end if
							if ExStartDate >= '01-04-2017' and ExStartDate <= '30-04-2017' then
								vnCounter[3] +=1
							end if
							if ExStartDate >= '01-05-2017' and ExStartDate <= '31-05-2017' then
								vnCounter[4] +=1
							end if
						end if
						NextRecord
					end while
					|Pass 2...
					SetIndex xgExRecuiter
					FindRecord Eq, vcExID
					While SysError = 0 and vcExID = ExRecruitedByID
						If ExTypeIRorID = "ID" and ExRecruitedByID <> ExSponsorID Then		|Saves on double counting
							if ExStartDate <> '' and ExEndDate = '' then
								vnCounter[1] +=1
							end if
							if ExStartDate >= '01-03-2017' and ExStartDate <= '31-03-2017' then
								vnCounter[2] +=1
							end if
							if ExStartDate >= '01-04-2017' and ExStartDate <= '30-04-2017' then
								vnCounter[3] +=1
							end if
							if ExStartDate >= '01-05-2017' and ExStartDate <= '31-05-2017' then
								vnCounter[4] +=1
							end if
						end if
						NextRecord
					end while
				end subtable
				
				|*
				subtable Execs
					SetIndex xgExSponsorID
					FindRecord eq, vcExID
					while SysError = 0 and ExSponsorID = vcExID
						if ExStartDate <> '' and ExEndDate = '' then
							vnCounter[1] +=1
						end if
						if ExStartDate >= '01-03-2017' and ExStartDate <= '31-03-2017' then
							vnCounter[2] +=1
						end if
						if ExStartDate >= '01-04-2017' and ExStartDate <= '30-04-2017' then
							vnCounter[3] +=1
						end if
						if ExStartDate >= '01-05-2017' and ExStartDate <= '31-05-2017' then
							vnCounter[4] +=1
						end if
						NextRecord
					end while
				end subtable
				*|
				
				aStatus	= "D", "QD", "TL", "STL", "GL", "SGL", "NGL", "NNL", "NNL1", "NNL2", "NNL3", "NNL4", "NNL5"
				
				vcExStatus = aStatus[ExStatus]
				
				fileprint hnd[1], ExID, ExName, vcExStatus, ExNoPCustomers, ExGroupVol, \
				vnCounter[1], vnCounter[2], vnCounter[3], vnCounter[4]
			end if
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

Alert a, b, c, d

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	05-07-2017
Date modified:	05-07-2017
Request ID:		BIM-569 (Part 2)
Requested by:	Ayelet Dechner
Notes:			Method to identify and report on all live SGL (in title) 
				Partners for the upcoming SGL forum on 12-07-2017. 
				Data requested by Andrew Lindsay and Wayne Coupland...

***********************************************************************|

number a, b, c, d, e
handle hnd[2]
string vcFile[2]
string vcAccount, vcExID, vcExStatus
number vnCounter[10]
string aStatus[13]
string vcSGLPartners[1000], vcTemp[10], vcUplineID
int i
string vcExpressDay, vcCustSinceED, vcTrainingStatus, vcRecruit
date vdCustDateEntered
logical vlPureSale
string vcGrp[10]


DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*****************************************************************|

|Define output file...
vcFile[1] = LOC & "LiveSGL_Team_Activity-List_" & FILEDATE & ".txt"
FileOpen vcFile[1], streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", vcFile[1]
	exit method
end if
fileprint hnd[1], "ED2017 but no Custs since", "3+ Custs in 2016 but none in 2017", "QUIP paid 02/03/04 but NOT in May 2017", "Recruited in last 2 months", \
"Upline SGL", "Upline SGL Name", "Partner ID", "Partner Name", "Title", "Firstname", "Surname", \
"Partner Phone", "Partner Mobile", "Partner EMail", "Partner Status", "Partner Title", "No of P Customers", "Partner Start Date", "Partner End Date", \
"Last Customer signed up on", \
"SponsorID", "Sponsor Name", \
"Express Day 2017?", "CustSinceED?", "2016 Custs", "2017 Custs", \
"£ 2017/02 Quip", "£ 2017/03 Quip", "£ 2017/04 Quip", "£ 2017/05 Quip", \
"Last Recruit ID", "Last Recruit Name", "Last Recruit Training Status", "Last Recruit Start Date", \
"Last Recruit Phone", "Last Recruit Mobile"

|*****************************************************************|
vcFile[2] = "\\It-nas001\share\Billdata\GK\Logs\SGL_Partners.txt"
FileOpen vcFile[2], streamreadonly, hnd[2]
if SysError  then
	Alert "Failed to open file", vcFile[2]
	exit method
end if
fileinputline hnd[2], vcTemp[1]

|*****************************************************************|

|Start by loading the attending SGLs into an array...
while SysError <> 4
	i+=1
	d+=1
	vcSGLPartners[i] = vcTemp[1]
	fileinputline hnd[2], vcTemp[1]
end while

|Load status / title names here...
aStatus	= "D", "QD", "TL", "STL", "GL", "SGL", "NGL", "NNL", "NNL1", "NNL2", "NNL3", "NNL4", "NNL5"

subtable Execs
	SetIndex xgExNetworkExID
	FindRecord eq, 1
	while SysError = 0 and ExNetwork = 1
		a+=1
		|Select all live Partners...
		if ExStartDate <> '' and ExEndDate = '' and ExTypeIRorID = "ID" then
			b+=1
			
			vcExID = ExID
			
			|Get the upline SGL...
			ppFindUpLineSGLonly ExID, vcUplineID
			
			|If upline GL is located...
			if vcUplineID <> "" then
				e+=1
				|Check if the upline SGL is in the attendees list...
				if (vcSGLPartners contains vcUplineID) > 0 then
					c+=1
					vnCounter = 0
					vcExpressDay = "N"
					subtable ExComs
						SetIndex xcExComProbCod
						FindRecord ge, "EX0180", '01-06-2016'
						while SysError = 0 and ExComProbCode = "EX0180"
							vcExpressDay = "Y"
							exit while
							NextRecord
						end while
					end subtable
					
					subtable ExTPay
						SetIndex xcExTPayPeriod
						FirstRecord
						while SysError = 0
							switch ExTPayPeriod
								case "2017/02"
									if ExTOther > 0 then
										vnCounter[3] += ExTOther
									end if
								case "2017/03"
									if ExTOther > 0 then
										vnCounter[4] += ExTOther
									end if
								case "2017/04"
									if ExTOther > 0 then
										vnCounter[5] += ExTOther
									end if
								case "2017/05"
									if ExTOther > 0 then
										vnCounter[6] += ExTOther
									end if
								default
								
							end switch
							NextRecord
						end while
					end subtable
					
					vcCustSinceED = "N"
					vdCustDateEntered = ''
					
					|Check for Customer gathering activity here...
					subtable Customer
						SetIndex xgCustExecID
						FindRecord ge, vcExID
						while SysError = 0 and CustExecID = vcExID
							ppPureSale Today, vlPureSale
							if vlPureSale = true then
								if Year(CustDateEntered) = 2016 then
									vnCounter[1] +=1
								elseif Year(CustDateEntered) = 2017 then
									vnCounter[2] +=1
								end if
								if vdCustDateEntered < CustDateEntered then
									vdCustDateEntered = CustDateEntered
								end if
								if CustExecID = vcExID and CustDateEntered >= '20-03-2017' then
									vcCustSinceED = "Y"
								end if
							end if
							NextRecord
						end while
					end subtable
					
					|Check for recruitment activity here...
					vcRecruit = ""
					subtable Execs, unlinked
						|Pass 1...
						SetIndex xgExSponsorID
						FindRecord Eq, vcExID
						While SysError = 0 and vcExID = ExSponsorID
							if ExTypeIRorID = "ID" then		|and ExRecruitedByID = "", vcExID then
								If ExStartDate >= DmyAdd(Today,,-2) then
									|Recruited in last 2 months?
									vcRecruit = ExID
									exit while
								end if
							end if
							NextRecord
						end while
						|Pass 2...
						if vcRecruit = "" then
							SetIndex xgExRecuiter
							FindRecord Eq, vcExID
							While SysError = 0 and vcExID = ExRecruitedByID
								If ExTypeIRorID = "ID" and ExRecruitedByID <> ExSponsorID Then		|Saves on double counting
									If ExStartDate >= DmyAdd(Today,,-2) then
										|Recruited in last 2 months?
										vcRecruit = ExID
										exit while
									end if
								end if
								NextRecord
							end while
						end if
					end subtable
					
					lpExecTraining Lookup(ExStartDate, vcRecruit, xgExID), vcRecruit, vcTrainingStatus
					
					|Create groups...
					vcGrp = ""
					|People who attended Express Day 2017 but have not signed up a customer since ED...
					if vcExpressDay = "Y" and vcCustSinceED = "N" then
						vcGrp[1] = "Y"
					else
						vcGrp[1] = "N"
					end if
					|People who signed up 3 or more Customers in 2016 but, NO customers signed up in 2017...
					if vnCounter[1] >= 3 and vnCounter[2] = 0 then
						vcGrp[2] = "Y"
					else
						vcGrp[2] = "N"
					end if
					|People who received a QUIP payment in February or March or April but NOT in May 2017...
					if (vnCounter[3] <> 0 or vnCounter[4] <> 0 or vnCounter[5] <> 0) and vnCounter[6] = 0 then
						vcGrp[3] = "Y"
					else
						vcGrp[3] = "N"
					end if
					|People who recruited someone in the last 2 weeks...
					if vcRecruit <> "" then
						vcGrp[4] = "Y"
					else
						vcGrp[4] = "N"
					end if
					
					|Report to file...
					fileprint hnd[1], vcGrp[1], vcGrp[2], vcGrp[3], vcGrp[4], \
					vcUplineID, Lookup(ExName, vcUplineID, xgExID), ExID, ExName, ExTitle, ExFornames, ExSurname, \
					ExPhone, ExMobile, ExEMail, aStatus[ExStatus], aStatus[ExAStatus], ExNoPCustomers, ExStartDate, ExEndDate, \
					vdCustDateEntered, \
					ExSponsorID, Lookup(ExName, ExSponsorID, xgExID), \
					vcExpressDay, vcCustSinceED, vnCounter[1], vnCounter[2], \
					vnCounter[3], vnCounter[4], vnCounter[5], vnCounter[6], \
					vcRecruit, Lookup(ExName, vcRecruit, xgExID), vcTrainingStatus, Lookup(ExStartDate, vcRecruit, xgExID), \
					Lookup(ExPhone, vcRecruit, xgExID), Lookup(ExMobile, vcRecruit, xgExID)
				end if
			end if
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileClose hnd[2]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0


|**************************************************************************************************************************|

Procedure lpExecTraining Date dExecJoined, string s_ExID, string vcTraining

	|***********************************************************
	 	Looks to see if the Exec has attended Skills and / or 
		Online training ("COE 1", COEC" and COEO") courses
	 	and will then work out the number of days since the 
		Exec joined to when the training was first attended 
		(or not as the case may be)
	 ***********************************************************|


	logical l_COEC, l_COE1, l_COEO, l_COES, l_COEL
	number nOnline, nSkills
	Date dTrainingDate_S, dTrainingDate_O, dTrainingDate_L

	l_COEC = false
	l_COE1 = false
	l_COEO = false
	l_COES = false
	l_COEL = false

	dTrainingDate_S = ''
	dTrainingDate_O = ''
	dTrainingDate_L = ''
	
	nOnline = 0
	nSkills = 0
	
	vcTraining = ""
	
	Subtable Execs
		SetIndex xgExID
		FindRecord eq, s_ExID
		IF SysError = 0  Then
			SubTable O_ATTEND, Unlinked
				SetIndex xgOAExecID		
				FindRecord EQ, s_ExID
				While SysError = 0 And s_ExID = OA_EXEC_ID
					If OA_LEVEL = "COEC", "COES" And OA_COMPLETED = True Then
						dTrainingDate_S = OE_EVENT_DATE
						l_COEC = true
					|Added - GK - 08-10-2012 - Team Building Training - as per request from Andrew Lindsay...
					elseif OA_LEVEL = "COEL" And OA_COMPLETED = True Then
						dTrainingDate_L = OE_EVENT_DATE
						l_COEL = true
					End If
					NextRecord
				End While
			End SubTable
					
			SubTable Attendee, Unlinked
				SetIndex xgAtt_ExID
				FindRecord EQ, s_ExID, "COEC"
				While SysError = 0 And Att_ExID = s_ExID And Att_Level = "COEC"
					If Att_Completed = True Then
						l_COEC = true
						If  TrDate < dTrainingDate_S or dTrainingDate_S = '' Then
							dTrainingDate_S = TrDate
						End if
					End If
					NextRecord
				End While

				FindRecord EQ, s_ExID, "COE 1"
				While SysError = 0 And Att_ExID = s_ExID And Att_Level = "COE 1"
					If Att_Completed = True Then
						l_COE1 = true
						If  TrDate < dTrainingDate_S or dTrainingDate_S = ''  Then
							dTrainingDate_S = TrDate
						End if
					End if
					NextRecord
				End While
				
				FindRecord EQ, s_ExID, "COES"
				While SysError = 0 And Att_ExID = s_ExID And Att_Level = "COES"
					If Att_Completed = True Then
						l_COES = true
						If  TrDate < dTrainingDate_S or dTrainingDate_S = ''  Then
							dTrainingDate_S = TrDate
						End if
					End if
					NextRecord
				End While
			End Subtable	
			
			|Check for online training...
			SubTable ExComs
				SetIndex xcExComProbCod
				FindRecord EQ, "EX0550"
				If SysError = 0 Then
					l_COEO = true
					If ExComDate < dTrainingDate_O or dTrainingDate_O = '' Then
						dTrainingDate_O = ExComDate - 1
					End If
				End If
			End SubTable

			|Check for classroom training...
			SubTable ExComs
				SetIndex xcExComProbCod
				FindRecord EQ, "EX0530"
				If SysError = 0 Then
					l_COEC = true
					If ExComDate < dTrainingDate_S or dTrainingDate_S = '' Then
						dTrainingDate_S = ExComDate - 1
					End If
				End If
			End SubTable
			
			if l_COEC = true or l_COE1 = true or l_COEO = true or l_COES = true or l_COEL = true then
				vcTraining = "BOOKED"
				if dTrainingDate_S <> '' or dTrainingDate_O <> '' or dTrainingDate_L <> '' then
					vcTraining = "BOOKED & ATTENDED"
				end if
			end if
		End If
	End Subtable

End Procedure
|**************************************************************************************************************************|

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	27-06-2017
Date modified:	27-06-2017
Request ID:		BIM-558
Requested by:	Charles Wigoder
Notes:			Method to create a list of "Customer" and "Partner" 
				tokens for the PiggyFest 2017 £5000 prize draw 
				based on a list of attendees and their activity 
				in June 2017...

***********************************************************************|

number a, b, c, d, e
handle hnd[2]
string vcAccount, vcExID, vcExStatus
number vnCounter[10]
string aStatus[13]
string vcTemp[10], vcSysFileName, vcExpressDay, vcExTPayPeriod
number vnExTPayTotal
date vdLastCustomer, vdIDLastRecruited
logical vlPureSale

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*****************************************************************|

|Define output file...
vcSysFilename = LOC & "PiggyFest2017-Partner_Draw.txt"
FileOpen vcSysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", vcSysFilename
	exit method
end if
fileprint hnd[1], "ExID", "ExName", "ExFirstname", "ExSurname", \
"ExStatus", "ExTitle", "Token Type"

|*****************************************************************|

|Define input file...
SysFilename = "\\It-nas001\share\Billdata\GK\Logs\PiggyFest2017-Partners.txt"
FileOpen SysFilename, streamreadonly, hnd[2]
if SysError  then
	Alert "Failed to open file", SysFilename
	exit method
end if
fileinputline hnd[2], vcTemp[1]

|*****************************************************************|


while SysError <> 4
	a+=1
	subtable Execs
		SetIndex xgExID
		FindRecord eq, vcTemp[1]
		if SysError = 0 then
			b+=1
			vcExID = ExID

			aStatus	= "D", "QD", "TL", "STL", "GL", "SGL", "NGL", "NNL", "NNL1", "NNL2", "NNL3", "NNL4", "NNL5"
			vcExStatus = aStatus[ExStatus]
			
			|Check for Customer gathering activity here...
			vdLastCustomer = ''
			subtable Customer
				SetIndex xgCustExecID
				FindRecord ge, vcExID
				while SysError = 0 and CustExecID = vcExID
					ppPureSale Today, vlPureSale
					if vlPureSale = true then
						if CustDateEntered >= '01-06-2017' and CustDateEntered <= '30-06-2017' then
							c+=1
							fileprint hnd[1], vcExID, Lookup(ExName, vcExID, xgExID), Lookup(ExFornames, vcExID, xgExID), Lookup(ExSurname, vcExID, xgExID), \
							vcExStatus, aStatus[ExAStatus], "Customer Token"
						end if
					end if
					NextRecord
				end while
			end subtable
			
			|Check for recruitment activity here...
			vdIDLastRecruited = ''
			subtable Execs, unlinked
				|Pass 1...
				SetIndex xgExSponsorID
				FindRecord Eq, vcExID
				While SysError = 0 and vcExID = ExSponsorID
					if ExTypeIRorID = "ID" then
						if ExStartDate >= '01-06-2017' and ExStartDate <= '30-06-2017' then
							d+=1
							fileprint hnd[1], vcExID, Lookup(ExName, vcExID, xgExID), Lookup(ExFornames, vcExID, xgExID), Lookup(ExSurname, vcExID, xgExID), \
							vcExStatus, aStatus[ExAStatus], "Partner Token"
						end if
					end if
					NextRecord
				end while
				|Pass 2...
				SetIndex xgExRecuiter
				FindRecord Eq, vcExID
				While SysError = 0 and vcExID = ExRecruitedByID
					If ExTypeIRorID = "ID" and ExRecruitedByID <> ExSponsorID Then		|Saves on double counting
						if ExStartDate >= '01-06-2017' and ExStartDate <= '30-06-2017' then
							d+=1
							fileprint hnd[1], vcExID, Lookup(ExName, vcExID, xgExID), Lookup(ExFornames, vcExID, xgExID), Lookup(ExSurname, vcExID, xgExID), \
							vcExStatus, aStatus[ExAStatus], "Partner Token"
						end if
					end if
					NextRecord
				end while
			end subtable
		end if
	end subtable

	if a mod 10 = 0 then
		ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d, 0
	end if

	fileinputline hnd[2], vcTemp[1]
	
end while

FileClose hnd[1]
FileClose hnd[2]
FileCloseAll

Alert a, b, c, d

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	25-06-2017
Date modified:	26-06-2017
Request ID:		BIM-558
Requested by:	Charles Wigoder
Notes:			Method to identify and append data to a list of 
				Partners that have qualified for PiggyFest 2017...

***********************************************************************|

|******************************************************
(i)		Their age
(ii)	The date they joined as a Partner
(iii)	Their total personal customer base
(iv)	The date they last signed up a customer
(v)		The date they last recruited someone as a Partner (irrespective of whether front line or placed)
(vi)	Their Status
(vii)	Their Title
(viii)	Their last monthly commission amount
(ix)	Attended (or booked) for ED 2017
******************************************************|

number a, b, c, d, e
handle hnd[2]
string vcAccount, vcExID, vcExStatus
number vnCounter[10]
string aStatus[13]
string vcTemp[10], vcSysFileName, vcExpressDay, vcExTPayPeriod
number vnExTPayTotal
date vdLastCustomer, vdIDLastRecruited
logical vlPureSale

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*****************************************************************|

|Define output file...
vcSysFilename = LOC & "PiggyFest2017-Partners-Out.txt"
FileOpen vcSysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", vcSysFilename
	exit method
end if
fileprint hnd[1], "ExID", "ExName", "ExFirstname", "ExSurname", "ExStatus", "ExTitle", \
"Age", "Date Joined", "Date Left", "Personal Customers", "Group Customers", \
"Last Customer Recruited", "Last ID Recruited", "Booked Express Day 2017?", \
"Last Commission Earned", "Last Commission Period", "Postcode", "Postcode Area"

|*****************************************************************|

|Define input file...
SysFilename = "\\It-nas001\share\Billdata\GK\Logs\PiggyFest2017-Partners.txt"
FileOpen SysFilename, streamreadonly, hnd[2]
if SysError  then
	Alert "Failed to open file", SysFilename
	exit method
end if
fileinputline hnd[2], vcTemp[1]

|*****************************************************************|


while SysError <> 4
	a+=1
	subtable Execs
		SetIndex xgExID
		FindRecord eq, vcTemp[1]
		if SysError = 0 then
			b+=1
			vcExID = ExID
			vcExpressDay = "N"
			subtable ExComs
				SetIndex xcExComProbCod
				FindRecord ge, "EX0180", '01-06-2016'
				while SysError = 0 and ExComProbCode = "EX0180"
					vcExpressDay = "Y"
					exit while
					NextRecord
				end while
			end subtable

			vcExTPayPeriod = ""
			vnExTPayTotal = 0
			subtable ExTPay
				SetIndex xcExTPayPeriod
				LastRecord
				if SysError = 0 then
					vcExTPayPeriod = ExTPayPeriod
					vnExTPayTotal = ExTPayTotal
				end if
			end subtable
			
			|Check for Customer gathering activity here...
			vdLastCustomer = ''
			subtable Customer
				SetIndex xgCustExecID
				FindRecord ge, vcExID
				while SysError = 0 and CustExecID = vcExID
					ppPureSale Today, vlPureSale
					if vlPureSale = true then
						if CustDateEntered > vdLastCustomer then
							vdLastCustomer = CustDateEntered
						end if
					end if
					NextRecord
				end while
			end subtable
			

			|Check for recruitment activity here...
			vdIDLastRecruited = ''
			subtable Execs, unlinked
				|Pass 1...
				SetIndex xgExSponsorID
				FindRecord Eq, vcExID
				While SysError = 0 and vcExID = ExSponsorID
					if ExTypeIRorID = "ID" then
						if ExStartDate > vdIDLastRecruited then
							vdIDLastRecruited = ExStartDate
						end if
					end if
					NextRecord
				end while
				|Pass 2...
				SetIndex xgExRecuiter
				FindRecord Eq, vcExID
				While SysError = 0 and vcExID = ExRecruitedByID
					If ExTypeIRorID = "ID" and ExRecruitedByID <> ExSponsorID Then		|Saves on double counting
						if ExStartDate > vdIDLastRecruited then
							vdIDLastRecruited = ExStartDate
						end if
					end if
					NextRecord
				end while
			end subtable
			
			vcTemp[2] = Left(ExPostcode, 2)
			Remove vcTemp[2], "1234567890"
			
			aStatus	= "D", "QD", "TL", "STL", "GL", "SGL", "NGL", "NNL", "NNL1", "NNL2", "NNL3", "NNL4", "NNL5"
			
			vcExStatus = aStatus[ExStatus]
			
			fileprint hnd[1], ExID, ExName, ExFornames, ExSurname, vcExStatus, aStatus[ExAStatus], \
			Years(ExDOB, Today), ExStartDate, ExEndDate, ExNoPCustomers, ExGroupVol, \
			vdLastCustomer, vdIDLastRecruited, vcExpressDay, \
			vnExTPayTotal, vcExTPayPeriod, ExPostcode, vcTemp[2]

		end if

	end subtable

	if a mod 10 = 0 then
		ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d, 0
	end if

	fileinputline hnd[2], vcTemp[1]
	
end while

FileClose hnd[1]
FileClose hnd[2]
FileCloseAll

Alert a, b, c, d

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	19-06-2017
Date modified:	21-06-2017
Request ID:		BIM-547 (Part 2)
Requested by:	Ayelet Dechner
Notes:			Method to identify and report on all live GL (in title) 
				Partners for the upcoming GL forum on 22-06-2017. 
				Data requested by Andrew Lindsay and Wayne Coupland...

***********************************************************************|

number a, b, c, d, e
handle hnd[2]
string vcFile[2]
string vcAccount, vcExID, vcExStatus
number vnCounter[10]
string aStatus[13]
string vcGLPartners[1000], vcTemp[10], vcUplineID
int i
string vcExpressDay, vcCustSinceED, vcTrainingStatus, vcRecruit
date vdCustDateEntered
logical vlPureSale
string vcGrp[10]


DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*****************************************************************|

|Define output file...
vcFile[1] = LOC & "LiveGL_Team_Activity-List_" & FILEDATE & ".txt"
FileOpen vcFile[1], streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", vcFile[1]
	exit method
end if
fileprint hnd[1], "ED2017 but no Custs since", "3+ Custs in 2016 but none in 2017", "QUIP paid 02/03/04 but NOT in May 2017", "Recruited in last 2 weeks", \
"Upline GL", "Upline GL Name", "Partner ID", "Partner Name", "Title", "Firstname", "Surname", \
"Partner Phone", "Partner Mobile", "Partner EMail", "Partner Status", "Partner Title", "No of P Customers", "Partner Start Date", "Partner End Date", \
"Last Customer signed up on", \
"SponsorID", "Sponsor Name", \
"Express Day 2017?", "CustSinceED?", "2016 Custs", "2017 Custs", \
"£ 2017/02 Quip", "£ 2017/03 Quip", "£ 2017/04 Quip", "£ 2017/05 Quip", \
"Last Recruit ID", "Last Recruit Name", "Last Recruit Training Status", "Last Recruit Start Date"

|*****************************************************************|
vcFile[2] = "\\It-nas001\share\Billdata\GK\Logs\GL_Partners.txt"
FileOpen vcFile[2], streamreadonly, hnd[2]
if SysError  then
	Alert "Failed to open file", vcFile[2]
	exit method
end if
fileinputline hnd[2], vcTemp[1]

|*****************************************************************|

|Start by loading the attending GLs into an array...
while SysError <> 4
	i+=1
	d+=1
	vcGLPartners[i] = vcTemp[1]
	fileinputline hnd[2], vcTemp[1]
end while

|Load status / title names here...
aStatus	= "D", "QD", "TL", "STL", "GL", "SGL", "NGL", "NNL", "NNL1", "NNL2", "NNL3", "NNL4", "NNL5"

subtable Execs
	SetIndex xgExNetworkExID
	FindRecord eq, 1
	while SysError = 0 and ExNetwork = 1
		a+=1
		|Select all live Partners...
		if ExStartDate <> '' and ExEndDate = '' and ExTypeIRorID = "ID" then
			b+=1
			
			vcExID = ExID
			
			|Get the upline GL...
			ppFindUpLineGLonly ExID, vcUplineID
			
			|If upline GL is located...
			if vcUplineID <> "" then
				e+=1
				|Check if the upline GL is in the attendees list...
				if (vcGLPartners contains vcUplineID) > 0 then
					c+=1
					vnCounter = 0
					vcExpressDay = "N"
					subtable ExComs
						SetIndex xcExComProbCod
						FindRecord ge, "EX0180", '01-06-2016'
						while SysError = 0 and ExComProbCode = "EX0180"
							vcExpressDay = "Y"
							exit while
							NextRecord
						end while
					end subtable
					
					subtable ExTPay
						SetIndex xcExTPayPeriod
						FirstRecord
						while SysError = 0
							switch ExTPayPeriod
								case "2017/02"
									if ExTOther > 0 then
										vnCounter[3] += ExTOther
									end if
								case "2017/03"
									if ExTOther > 0 then
										vnCounter[4] += ExTOther
									end if
								case "2017/04"
									if ExTOther > 0 then
										vnCounter[5] += ExTOther
									end if
								case "2017/05"
									if ExTOther > 0 then
										vnCounter[6] += ExTOther
									end if
								default
								
							end switch
							NextRecord
						end while
					end subtable
					
					vcCustSinceED = "N"
					vdCustDateEntered = ''
					
					|Check for Customer gathering activity here...
					subtable Customer
						SetIndex xgCustExecID
						FindRecord ge, vcExID
						while SysError = 0 and CustExecID = vcExID
							ppPureSale Today, vlPureSale
							if vlPureSale = true then
								if Year(CustDateEntered) = 2016 then
									vnCounter[1] +=1
								elseif Year(CustDateEntered) = 2017 then
									vnCounter[2] +=1
								end if
								if vdCustDateEntered < CustDateEntered then
									vdCustDateEntered = CustDateEntered
								end if
								if CustExecID = vcExID and CustDateEntered >= '20-03-2017' then
									vcCustSinceED = "Y"
								end if
							end if
							NextRecord
						end while
					end subtable
					
					|Check for recruitment activity here...
					vcRecruit = ""
					subtable Execs, unlinked
						|Pass 1...
						SetIndex xgExSponsorID
						FindRecord Eq, vcExID
						While SysError = 0 and vcExID = ExSponsorID
							if ExTypeIRorID = "ID" then		|and ExRecruitedByID = "", vcExID then
								If ExStartDate >= DmyAdd(Today, -14) then
									|Recruited in last 2 weeks?
									vcRecruit = ExID
									exit while
								end if
							end if
							NextRecord
						end while
						|Pass 2...
						if vcRecruit = "" then
							SetIndex xgExRecuiter
							FindRecord Eq, vcExID
							While SysError = 0 and vcExID = ExRecruitedByID
								If ExTypeIRorID = "ID" and ExRecruitedByID <> ExSponsorID Then		|Saves on double counting
									If ExStartDate >= DmyAdd(Today, -14) then
										|Recruited in last 2 weeks?
										vcRecruit = ExID
										exit while
									end if
								end if
								NextRecord
							end while
						end if
					end subtable
					
					lpExecTraining Lookup(ExStartDate, vcRecruit, xgExID), vcRecruit, vcTrainingStatus
					
					|Create groups...
					vcGrp = ""
					|People who attended Express Day 2017 but have not signed up a customer since ED...
					if vcExpressDay = "Y" and vcCustSinceED = "N" then
						vcGrp[1] = "Y"
					else
						vcGrp[1] = "N"
					end if
					|People who signed up 3 or more Customers in 2016 but, NO customers signed up in 2017...
					if vnCounter[1] >= 3 and vnCounter[2] = 0 then
						vcGrp[2] = "Y"
					else
						vcGrp[2] = "N"
					end if
					|People who received a QUIP payment in February or March or April but NOT in May 2017...
					if (vnCounter[3] <> 0 or vnCounter[4] <> 0 or vnCounter[5] <> 0) and vnCounter[6] = 0 then
						vcGrp[3] = "Y"
					else
						vcGrp[3] = "N"
					end if
					|People who recruited someone in the last 2 weeks...
					if vcRecruit <> "" then
						vcGrp[4] = "Y"
					else
						vcGrp[4] = "N"
					end if
					
					|Report to file...
					fileprint hnd[1], vcGrp[1], vcGrp[2], vcGrp[3], vcGrp[4], \
					vcUplineID, Lookup(ExName, vcUplineID, xgExID), ExID, ExName, ExTitle, ExFornames, ExSurname, \
					ExPhone, ExMobile, ExEMail, aStatus[ExStatus], aStatus[ExAStatus], ExNoPCustomers, ExStartDate, ExEndDate, \
					vdCustDateEntered, \
					ExSponsorID, Lookup(ExName, ExSponsorID, xgExID), \
					vcExpressDay, vcCustSinceED, vnCounter[1], vnCounter[2], \
					vnCounter[3], vnCounter[4], vnCounter[5], vnCounter[6], \
					vcRecruit, Lookup(ExName, vcRecruit, xgExID), vcTrainingStatus, Lookup(ExStartDate, vcRecruit, xgExID)
				end if
			end if
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileClose hnd[2]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0


|**************************************************************************************************************************|

Procedure lpExecTraining Date dExecJoined, string s_ExID, string vcTraining

	|***********************************************************
	 	Looks to see if the Exec has attended Skills and / or 
		Online training ("COE 1", COEC" and COEO") courses
	 	and will then work out the number of days since the 
		Exec joined to when the training was first attended 
		(or not as the case may be)
	 ***********************************************************|


	logical l_COEC, l_COE1, l_COEO, l_COES, l_COEL
	number nOnline, nSkills
	Date dTrainingDate_S, dTrainingDate_O, dTrainingDate_L

	l_COEC = false
	l_COE1 = false
	l_COEO = false
	l_COES = false
	l_COEL = false

	dTrainingDate_S = ''
	dTrainingDate_O = ''
	dTrainingDate_L = ''
	
	nOnline = 0
	nSkills = 0
	
	vcTraining = ""
	
	Subtable Execs
		SetIndex xgExID
		FindRecord eq, s_ExID
		IF SysError = 0  Then
			SubTable O_ATTEND, Unlinked
				SetIndex xgOAExecID		
				FindRecord EQ, s_ExID
				While SysError = 0 And s_ExID = OA_EXEC_ID
					If OA_LEVEL = "COEC", "COES" And OA_COMPLETED = True Then
						dTrainingDate_S = OE_EVENT_DATE
						l_COEC = true
					|Added - GK - 08-10-2012 - Team Building Training - as per request from Andrew Lindsay...
					elseif OA_LEVEL = "COEL" And OA_COMPLETED = True Then
						dTrainingDate_L = OE_EVENT_DATE
						l_COEL = true
					End If
					NextRecord
				End While
			End SubTable
					
			SubTable Attendee, Unlinked
				SetIndex xgAtt_ExID
				FindRecord EQ, s_ExID, "COEC"
				While SysError = 0 And Att_ExID = s_ExID And Att_Level = "COEC"
					If Att_Completed = True Then
						l_COEC = true
						If  TrDate < dTrainingDate_S or dTrainingDate_S = '' Then
							dTrainingDate_S = TrDate
						End if
					End If
					NextRecord
				End While

				FindRecord EQ, s_ExID, "COE 1"
				While SysError = 0 And Att_ExID = s_ExID And Att_Level = "COE 1"
					If Att_Completed = True Then
						l_COE1 = true
						If  TrDate < dTrainingDate_S or dTrainingDate_S = ''  Then
							dTrainingDate_S = TrDate
						End if
					End if
					NextRecord
				End While
				
				FindRecord EQ, s_ExID, "COES"
				While SysError = 0 And Att_ExID = s_ExID And Att_Level = "COES"
					If Att_Completed = True Then
						l_COES = true
						If  TrDate < dTrainingDate_S or dTrainingDate_S = ''  Then
							dTrainingDate_S = TrDate
						End if
					End if
					NextRecord
				End While
			End Subtable	
				
			SubTable ExComs
				SetIndex xcExComProbCod
				FindRecord EQ, "EX0550"
				If SysError = 0 Then
					l_COEO = true
					If ExComDate < dTrainingDate_O or dTrainingDate_O = '' Then
						dTrainingDate_O = ExComDate - 1
					End If
				End If
			End SubTable
			
			if l_COEC = true or l_COE1 = true or l_COEO = true or l_COES = true or l_COEL = true then
				vcTraining = "BOOKED"
				if dTrainingDate_S <> '' or dTrainingDate_O <> '' or dTrainingDate_L <> '' then
					vcTraining = "BOOKED & ATTENDED"
				end if
			end if
		End If
	End Subtable

End Procedure
|**************************************************************************************************************************|

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	19-06-2017
Date modified:	20-06-2017
Request ID:		BIM-547 (Part 1)
Requested by:	Ayelet Dechner
Notes:			Method to identify and report on all live GL (in title) 
				Partners for the upcoming GL forum on 22-06-2017. 
				Data requested by Andrew Lindsay and Wayne Coupland...

***********************************************************************|

number a, b, c, d, e
handle hnd[1]
string vcAccount, vcExID, vcExStatus
number vnCounter[10]
string aStatus[13]


DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|Define output file...
SysFilename = LOC & "LiveGL_Title-List_" & FILEDATE & ".txt"
FileOpen SysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", SysFilename
	exit method
end if
fileprint hnd[1], "ExID", "ExName", "ExStatus", "Personal Customers", "Group Customers", \
"Live Partners in team", "Partners recruited in March 2017", "Partners recruited in April 2017", "Partners recruited in May 2017"

subtable Execs
	SetIndex xgExNetworkExID
	FindRecord eq, 1
	while SysError = 0 and ExNetwork = 1
		a+=1
		if ExStartDate <> '' and ExEndDate = '' then
			b+=1
			|Report on LIVE GL (in Title) Partners...
			if ExAStatus = 5 then
				c+=1
				
				vnCounter = 0
				
				vcExID = ExID



				|Check for recruitment activity here...
				subtable Execs, unlinked
					|Pass 1...
					SetIndex xgExSponsorID
					FindRecord Eq, vcExID
					While SysError = 0 and vcExID = ExSponsorID
						if ExTypeIRorID = "ID" and ExRecruitedByID = "", vcExID then
							if ExStartDate <> '' and ExEndDate = '' then
								vnCounter[1] +=1
							end if
							if ExStartDate >= '01-03-2017' and ExStartDate <= '31-03-2017' then
								vnCounter[2] +=1
							end if
							if ExStartDate >= '01-04-2017' and ExStartDate <= '30-04-2017' then
								vnCounter[3] +=1
							end if
							if ExStartDate >= '01-05-2017' and ExStartDate <= '31-05-2017' then
								vnCounter[4] +=1
							end if
						end if
						NextRecord
					end while
					|Pass 2...
					SetIndex xgExRecuiter
					FindRecord Eq, vcExID
					While SysError = 0 and vcExID = ExRecruitedByID
						If ExTypeIRorID = "ID" and ExRecruitedByID <> ExSponsorID Then		|Saves on double counting
							if ExStartDate <> '' and ExEndDate = '' then
								vnCounter[1] +=1
							end if
							if ExStartDate >= '01-03-2017' and ExStartDate <= '31-03-2017' then
								vnCounter[2] +=1
							end if
							if ExStartDate >= '01-04-2017' and ExStartDate <= '30-04-2017' then
								vnCounter[3] +=1
							end if
							if ExStartDate >= '01-05-2017' and ExStartDate <= '31-05-2017' then
								vnCounter[4] +=1
							end if
						end if
						NextRecord
					end while
				end subtable
				
				|*
				subtable Execs
					SetIndex xgExSponsorID
					FindRecord eq, vcExID
					while SysError = 0 and ExSponsorID = vcExID
						if ExStartDate <> '' and ExEndDate = '' then
							vnCounter[1] +=1
						end if
						if ExStartDate >= '01-03-2017' and ExStartDate <= '31-03-2017' then
							vnCounter[2] +=1
						end if
						if ExStartDate >= '01-04-2017' and ExStartDate <= '30-04-2017' then
							vnCounter[3] +=1
						end if
						if ExStartDate >= '01-05-2017' and ExStartDate <= '31-05-2017' then
							vnCounter[4] +=1
						end if
						NextRecord
					end while
				end subtable
				*|
				
				aStatus	= "D", "QD", "TL", "STL", "GL", "SGL", "NGL", "NNL", "NNL1", "NNL2", "NNL3", "NNL4", "NNL5"
				
				vcExStatus = aStatus[ExStatus]
				
				fileprint hnd[1], ExID, ExName, vcExStatus, ExNoPCustomers, ExGroupVol, \
				vnCounter[1], vnCounter[2], vnCounter[3], vnCounter[4]
			end if
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

Alert a, b, c, d

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	16-06-2017
Date modified:	16-06-2017
Request ID:		BILL-760
Requested by:	Martin Garton
Notes:			Method to search and locate a corresponding value
				stored within a memo block based on an input key 
				being provided as part of the Proximo project...

***********************************************************************|


memo mReturn
string sAccount, sKey, sReturn, sValue
number nStartPos, nLength

define sCR Chr(13) & Chr(10)
PrintDevice ""

|********************************************************************************|

|Set and clear variables...
sAccount = "3234465"
sReturn = ""
sValue = ""

|********************************************************************************|

PopupSize ,,40
PopupTitle "Get value from key"
sKey = Input("Please enter key to search ", true)
if SysReply then
	Alert "Error!"
	exit method
end if

|********************************************************************************|

|Create the data block with keys and values...
mReturn &= "Account" &"|"& sAccount & sCR
mReturn &= "UniqueSys" &"|"& "nComUniqueSys" & sCR
mReturn &= "ProbCode" &"|"& "ComProbCode" & sCR
mReturn &= "Description" &"|"& "ProbDescrip" & sCR
mReturn &= "ProbAdd1" &"|"& "ComAdditional1" & sCR
mReturn &= "ProbAdd2" &"|"& "ComAdditional2" & sCR
mReturn &= "ProbAdd3" &"|"& "ComAdditional3" & sCR
mReturn &= "ProbAdd4" &"|"& "ComAdditional4" & sCR
mReturn &= "ProbAdd5" &"|"& "ComAdditional5" & sCR
mReturn &= "ProbAdd6" &"|"& "ComAdditional6" & sCR
mReturn &= "Status" &"|"& "ComStatus" & sCR

|********************************************************************************|

print "=========================================================="
print "Key to search for '" & sKey & "'"
print "=========================================================="
print "Data Block:"
print mReturn
Search mReturn, sKey & "*\n", nStartPos, nLength, 1		|1 = ignore case and recognise special characters
if nStartPos = 0 then
	print "=========================================================="
	print "Error, key '" & sKey & "' not found!"
else
	|*
	print "nStartPos: " & nStartPos
	print "nLength: " & nLength
	print Mid(mReturn, nStartPos, nLength)
	*|

	print "=========================================================="

	sReturn = Mid(mReturn, nStartPos, nLength)
	Remove sReturn, sCR
	Search sReturn, "|" & "*", nStartPos, nLength
	if nStartPos > 0 then
		sValue = Mid(sReturn, nStartPos + 1, nLength)
	else
		sValue = "Error, value for key not found!"
	end if
	print "Returned string: " & sReturn
	print "Value for key: " & sValue
end if
print "=========================================================="

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	13-06-2017
Date modified:	13-06-2017
Request ID:		BIM-534
Requested by:	Richard Seddon
Notes:			Report to create a list of Customers that have given 
				an IVR reading between 01-02-2017 and 31-03-2017 and 
				have then subsequently had an HM0000 comment applied 
				after the IVR reading but before 31-05-2017...

***********************************************************************|

number a, b, c, d
handle hnd[1]
string vcAccount
date vdComDate

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|Define output file...
SysFilename = LOC & "IVR_Meter_Reads_" & FILEDATE & ".txt"
FileOpen SysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", SysFilename
	exit method
end if
fileprint hnd[1], "AccountNo", "PW0031_Date", "HM0000_Date", "ComAdditional3", "ComAdditional4", "ComAdditional5"

subtable Comms
	SetIndex xgComProbCode
	FindRecord ge, "PW0031", '01-02-2017'
	while SysError = 0 and ComProbCode = "PW0031" and ComDate <= '31-03-2017'
		a+=1
		
		if ComStatus <> 7 and ComDate >= '01-02-2017' and ComDate <= '31-03-2017' and Left(ComEnteredBy, 3) = "IVR" then
			b+=1
			vcAccount = Lookup(CustAccountNo)
			vdComDate = ComDate
			subtable Customer
				SetIndex xgCustAccountNo
				FindRecord eq, vcAccount
				if SysError = 0 then
					subtable Comms
						SetIndex xcComProbCode
						FindRecord eq, "HM0000"
						while SysError  = 0 and ComProbCode = "HM0000"
							if ComDate > vdComDate and ComDate <= '31-05-2017' then
								c+=1
								fileprint hnd[1], vcAccount, vdComDate, ComDate, ComAdditional3, ComAdditional4, ComAdditional5
							end if
							NextRecord
						end while
					end subtable
				end if
			end subtable
		end if
		
		if a mod 1000 = 0 then
			ppMessage "Please wait... " & a & " ... " & b & " ... " & c & " ... " & d, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

Alert a, b, c, d

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	13-06-2017
Last Modified:	13-06-2017
Request ID:		BIM-533
Requested by:	Justin Bozzino
Notes:			Method to export all home move C2 records for a given 
				period to assist with a propensity to debt and new 
				occupier notification trial with CACI and When Fresh...
			
***********************************************************************|

number a, b, c, d, e
string vcSysFileName
logical vlUpdate
handle hnd[1]
date vdStartDate, vdEndDate
number vnDebt
string vcDebt, vcProperty

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

FileCloseAll
EnableInput 1,1,0
ppMessage "", 0
PrintDevice ""

|**************************************************************************************************|
|Define output file...
vcSysFilename = "\\It-nas001\share\Billdata\GK\Logs\C2_HomeMoversTrial_" & FILEDATE & ".txt"
FileOpen vcSysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", vcSysFilename
	exit method
end if
fileprint hnd[1], "CustAccountNo", "CustAdd1", "CustAdd2", "CustAdd3", "CustAdd4", \
"CustCounty", "CustPostCode", "CustDateEntered", "Debt?", \
"Property Tenure", "Risk Level", "Move in Date", "Contact Title", "Contact Firstname", "Contact Surname", \
"UW Property", "UW CustOutstanding", "UW CustName"
|**************************************************************************************************|

vlUpdate = false

vdStartDate = '01-08-2016'
vdEndDate = '31-01-2017'

vnDebt = 10

subtable Customer
	SetIndex xgCustDateEntrd
	FindRecord ge, vdStartDate
	while SysError = 0 and CustDateEntered <= vdEndDate
		a+=1
		if CustBillingGroup = 3 then
			b+=1
			if UpperCase(CustEnteredBy) = "HOMEMOVE" and CustDateEntered >= vdStartDate and CustDateEntered <= vdEndDate then
				c+=1
				vcDebt = "N"
				if CustOutstanding > vnDebt then
					d+=1
					vcDebt = "Y"
				end if
				
				if (CustServiceLvl contains ".LRO") > 0 then
					vcProperty = "Owner"
				elseif (CustServiceLvl contains ".LRU") > 0 then
					vcProperty = "Unknown"
				else
					vcProperty = "Tenant"
				end if
				
				|Send to file...
				fileprint hnd[1], CustAccountNo, CustAdd1, CustAdd2, CustAdd3, CustAdd4, \
				CustCounty, CustPostCode, CustDateEntered, vcDebt, \
				"", "", "", "", "", "", \
				vcProperty, CustOutstanding, CustName
				
			end if
		end if
		if a mod 100 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	09-06-2017
Last Modified:	09-06-2017
Request ID:		BIM-526
Requested by:	Charles Wigoder
Notes:			Method to report all Pure Sales sign-ups for a given 
				period and then look at their churn rates by "pot"...
			
***********************************************************************|

handle hnd[2]
string vcTemp[100], vcGrp, vcMarketing
number a, b, c, d, e
string vcSysFilename[2]
logical vlUpdate, vlLocated

date vdHMDate, vdCustEndDate, vdStartDate, vdEndDate
number vnMonths
string vcAccount, vcPeriod, vcProperty

string aValue[1][200], sKey, vcPPM
number nValue, ind
int i

logical vlComboVersion
string vcBadTenant, vcHeaderField

logical vlPureSale
string vcPot


|*****************************************************************************************|

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

|*****************************************************************************************|

ppMethodInit

FileCloseAll
EnableInput 1,1,0
ppMessage "", 0
PrintDevice ""

vlUpdate = false

|*****************************************************************|
PopupTitle "Churn Report"
AlertButtons "Combined", "Property Split"
Alert "Please choose version of report"
switch SysReply
	case 1
		vlComboVersion = true
		vcHeaderField = "All Properties"
	case 2
		vlComboVersion = false
		vcHeaderField = "Property"
	default
		exit method
end switch
|*****************************************************************|
|Define output file (detailed)...
vcSysFilename[1] = LOC & "PureSales_Churn_Jan-2016_" & vlComboVersion & "_" & FILEDATE & ".txt"
FileOpen vcSysFilename[1], streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", vcSysFilename[1]
	exit method
end if
FilePrint hnd[1], "Account", "HM Date", "End Date", "Months", "Period", "Property", "PPM?", "Pot"
|Define output file (summary)...
vcSysFilename[2] = LOC & "PureSales_Churn_Jan-2016_Summary_" & vlComboVersion & "_" & FILEDATE & ".txt"
FileOpen vcSysFilename[2], streamcreate, hnd[2]
if SysError then
	Alert "Error opening file", vcSysFilename[2]
	exit method
end if

|FilePrint hnd[2], "Period", "PPM?", vcHeaderField, "Pot", "Qty", \
FilePrint hnd[2], "Period", vcHeaderField, "Pot", "Qty", \
"M0", "M1", "M2", "M3", "M4", "M5", "M6", "M7", "M8", "M9", \
"M10", "M11", "M12", "M13", "M14", "M15", "M16", "M17", "M18", "M19", \
"M20", "M21", "M22", "M23", "M24", "M25", "M26", "M27", "M28", "M29", \
"M30", "M31", "M32", "M33", "M34", "M35", "M36", "M37", "M38", "M39", \
"M40", "M41", "M42", "M43", "M44", "M45", "M46", "M47", "M48", "M49", \
"M50", "M51", "M52", "M53", "M54", "M55", "M56", "M57", "M58", "M59", \
"M60", "M61", "M62", "M63", "M64", "M65", "M66", "M67", "M68", "M69", \
"M70", "M71", "M72", "M73", "M74", "M75", "M76", "M77", "M78", "M79", \
"M80", "M81", "M82", "M83", "M84", "M85", "M86", "M87", "M88", "M89", \
"M90", "M91", "M92", "M93", "M94", "M95", "M96", "M97", "M98", "M99", \
"M0 %", "M1 %", "M2 %", "M3 %", "M4 %", "M5 %", "M6 %", "M7 %", "M8 %", "M9 %", \
"M10 %", "M11 %", "M12 %", "M13 %", "M14 %", "M15 %", "M16 %", "M17 %", "M18 %", "M19 %", \
"M20 %", "M21 %", "M22 %", "M23 %", "M24 %", "M25 %", "M26 %", "M27 %", "M28 %", "M29 %", \
"M30 %", "M31 %", "M32 %", "M33 %", "M34 %", "M35 %", "M36 %", "M37 %", "M38 %", "M39 %", \
"M40 %", "M41 %", "M42 %", "M43 %", "M44 %", "M45 %", "M46 %", "M47 %", "M48 %", "M49 %", \
"M50 %", "M51 %", "M52 %", "M53 %", "M54 %", "M55 %", "M56 %", "M57 %", "M58 %", "M59 %", \
"M60 %", "M61 %", "M62 %", "M63 %", "M64 %", "M65 %", "M66 %", "M67 %", "M68 %", "M69 %", \
"M70 %", "M71 %", "M72 %", "M73 %", "M74 %", "M75 %", "M76 %", "M77 %", "M78 %", "M79 %", \
"M80 %", "M81 %", "M82 %", "M83 %", "M84 %", "M85 %", "M86 %", "M87 %", "M88 %", "M89 %", \
"M90 %", "M91 %", "M92 %", "M93 %", "M94 %", "M95 %", "M96 %", "M97 %", "M98 %", "M99 %"
|*****************************************************************|

vdStartDate = '01-01-2016'
vdEndDate = '31-01-2016'

|*****************************************************************|

subtable Customer
	SetIndex xgCustDateEntrd
	FindRecord ge, vdStartDate
	while SysError = 0 and CustDateEntered <= vdEndDate
		a+=1
		if CustBillingGroup = 3 and CustLiveDate <> '' and (CustLiveDate <> CustEndDate) then
		|if CustBillingGroup = 3 then
			b+=1
			|ppLR_Check CustAccountNo, vcProperty
			
			|Check if Pure Sale...
			ppPureSale Today, vlPureSale
			
			if vlPureSale = true then
				c+=1
				
				if vlComboVersion = true then
					vcProperty = "A"
				else
					|Get property details...
					if (CustServiceLvl contains ".LRO") > 0 then
						vcProperty = "O"
					elseif (CustServiceLvl contains ".LRT", ".LRE", ".LRP") > 0 then
						vcProperty = "T"
					elseif (CustServiceLvl contains ".LRU") > 0 then
						vcProperty = "U"
					else
						vcProperty = "?"
					end if
				end if
				
				vcPPM = "N"
				
			
				subtable CLI
					SetIndex xcCLIServiceType
					FindRecord ge, "10"
					while SysError = 0 and CLIServiceType = "10", "11"
						if (CLIServiceLvl contains ".UPP") > 0 then
							vcPPM = "Y"
						end if
						NextRecord
					end while
				end subtable
				
				if (CustServiceLvl contains ".SUD") > 0 then
					|Double Gold...
					vcPot = "DoubleGold"
					if (CustServiceLvl contains ".LE") > 0 then
						|Daffodil...
						vcPot = "Daffodil DoubleGold"
						if (CustServiceLvl contains ".LE2") > 0 then
							vcPot = "Daffodil DoubleGold Fitted"
						end if
					end if
				elseif (CustServiceLvl contains ".SUG") > 0 then
					|Gold...
					vcPot = "Gold"
				elseif (CustServiceLvl contains ".SUT") > 0 then
					|GoldTalk...
					vcPot = "GoldTalk"
				else
					if Mid(Lookup(CnxInitServices, CustAccountNo, xgCnxAccountNo), 10, 2) = "00" then
						vcPot = "Other"
					else
						vcPot = "Value"
					end if
				end if
				
				vcPeriod = MonthName(CustDateEntered) & " " & Year(CustDateEntered)
				vdHMDate = CustDateEntered
				vdCustEndDate = CustEndDate
				if vdCustEndDate  = '' then
					vnMonths = Months(vdHMDate, Dmy(31, Today, Today))
				else
					vnMonths = Months(vdHMDate, Dmy(31, CustEndDate, CustEndDate))
				end if
				if vnMonths < 0 then vnMonths = 0
				
				vcBadTenant = "X"
				subtable Comms
					SetIndex xcComProbCode
					FindRecord eq, "GN0101"
					while SysError = 0 and ComProbCode = "GN0101"
						if UpperCase(ComEnteredBy) = "HOMEMOVE" then
							if ComAdditional10 = "Red" then
								vcBadTenant = "Y"
							else
								vcBadTenant = "N"
							end if
							exit while
						end if
						NextRecord
					end while
				end subtable
				
				|Report to file (detailed)...
				fileprint hnd[1], CustAccountNo, CustDateEntered, CustEndDate, vnMonths, vcPeriod, vcProperty, vcPPM, vcPot
				
				|sKey = Year(CustDateEntered) & Right("0" & Month(CustDateEntered), 2) & vcPPM & Left(vcProperty, 1) & vcPot
				sKey = Year(CustDateEntered) & Right("0" & Month(CustDateEntered), 2) & Left(vcProperty, 1) & vcPot

				ppAddArrayEntry sKey, aValue, nValue, ind
				aValue[ind][2] += 1
				for d = 3 to 102
					if vnMonths >= (d - 3) then
						aValue[ind][d] += 1
					end if
				next d
			end if

		end if

		if a mod 100 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
					
		NextRecord
	end while
end subtable


For i = 1 To nValue
	c+=1
	|Report to file (summary)...
	|fileprint hnd[2], Mid(aValue[i][1], 1, 6), Mid(aValue[i][1], 7, 1), Mid(aValue[i][1], 8, 1), Mid(aValue[i][1], 9, 99), aValue[i][2], \
	fileprint hnd[2], Mid(aValue[i][1], 1, 6), Mid(aValue[i][1], 7, 1), Mid(aValue[i][1], 8, 99), aValue[i][2], \
	aValue[i][3], aValue[i][4], aValue[i][5], aValue[i][6], aValue[i][7], aValue[i][8], aValue[i][9], aValue[i][10], aValue[i][11], aValue[i][12], \
	aValue[i][13], aValue[i][14], aValue[i][15], aValue[i][16], aValue[i][17], aValue[i][18], aValue[i][19], aValue[i][20], aValue[i][21], aValue[i][22], \
	aValue[i][23], aValue[i][24], aValue[i][25], aValue[i][26], aValue[i][27], aValue[i][28], aValue[i][29], aValue[i][30], aValue[i][31], aValue[i][32], \
	aValue[i][33], aValue[i][34], aValue[i][35], aValue[i][36], aValue[i][37], aValue[i][38], aValue[i][39], aValue[i][40], aValue[i][41], aValue[i][42], \
	aValue[i][43], aValue[i][44], aValue[i][45], aValue[i][46], aValue[i][47], aValue[i][48], aValue[i][49], aValue[i][50], aValue[i][51], aValue[i][52], \
	aValue[i][53], aValue[i][54], aValue[i][55], aValue[i][56], aValue[i][57], aValue[i][58], aValue[i][59], aValue[i][60], aValue[i][61], aValue[i][62], \
	aValue[i][63], aValue[i][64], aValue[i][65], aValue[i][66], aValue[i][67], aValue[i][68], aValue[i][69], aValue[i][70], aValue[i][71], aValue[i][72], \
	aValue[i][73], aValue[i][74], aValue[i][75], aValue[i][76], aValue[i][77], aValue[i][78], aValue[i][79], aValue[i][80], aValue[i][81], aValue[i][82], \
	aValue[i][83], aValue[i][84], aValue[i][85], aValue[i][86], aValue[i][87], aValue[i][88], aValue[i][89], aValue[i][90], aValue[i][91], aValue[i][92], \
	aValue[i][93], aValue[i][94], aValue[i][95], aValue[i][96], aValue[i][97], aValue[i][98], aValue[i][99], aValue[i][100], aValue[i][101], aValue[i][102], \
	aValue[i][3] / aValue[i][2], aValue[i][4] / aValue[i][2], aValue[i][5] / aValue[i][2], aValue[i][6] / aValue[i][2], aValue[i][7] / aValue[i][2], aValue[i][8] / aValue[i][2], aValue[i][9] / aValue[i][2], aValue[i][10] / aValue[i][2], aValue[i][11] / aValue[i][2], aValue[i][12] / aValue[i][2], \
	aValue[i][13] / aValue[i][2], aValue[i][14] / aValue[i][2], aValue[i][15] / aValue[i][2], aValue[i][16] / aValue[i][2], aValue[i][17] / aValue[i][2], aValue[i][18] / aValue[i][2], aValue[i][19] / aValue[i][2], aValue[i][20] / aValue[i][2], aValue[i][21] / aValue[i][2], aValue[i][22] / aValue[i][2], \
	aValue[i][23] / aValue[i][2], aValue[i][24] / aValue[i][2], aValue[i][25] / aValue[i][2], aValue[i][26] / aValue[i][2], aValue[i][27] / aValue[i][2], aValue[i][28] / aValue[i][2], aValue[i][29] / aValue[i][2], aValue[i][30] / aValue[i][2], aValue[i][31] / aValue[i][2], aValue[i][32] / aValue[i][2], \
	aValue[i][33] / aValue[i][2], aValue[i][34] / aValue[i][2], aValue[i][35] / aValue[i][2], aValue[i][36] / aValue[i][2], aValue[i][37] / aValue[i][2], aValue[i][38] / aValue[i][2], aValue[i][39] / aValue[i][2], aValue[i][40] / aValue[i][2], aValue[i][41] / aValue[i][2], aValue[i][42] / aValue[i][2], \
	aValue[i][43] / aValue[i][2], aValue[i][44] / aValue[i][2], aValue[i][45] / aValue[i][2], aValue[i][46] / aValue[i][2], aValue[i][47] / aValue[i][2], aValue[i][48] / aValue[i][2], aValue[i][49] / aValue[i][2], aValue[i][50] / aValue[i][2], aValue[i][51] / aValue[i][2], aValue[i][52] / aValue[i][2], \
	aValue[i][53] / aValue[i][2], aValue[i][54] / aValue[i][2], aValue[i][55] / aValue[i][2], aValue[i][56] / aValue[i][2], aValue[i][57] / aValue[i][2], aValue[i][58] / aValue[i][2], aValue[i][59] / aValue[i][2], aValue[i][60] / aValue[i][2], aValue[i][61] / aValue[i][2], aValue[i][62] / aValue[i][2], \
	aValue[i][63] / aValue[i][2], aValue[i][64] / aValue[i][2], aValue[i][65] / aValue[i][2], aValue[i][66] / aValue[i][2], aValue[i][67] / aValue[i][2], aValue[i][68] / aValue[i][2], aValue[i][69] / aValue[i][2], aValue[i][70] / aValue[i][2], aValue[i][71] / aValue[i][2], aValue[i][72] / aValue[i][2], \
	aValue[i][73] / aValue[i][2], aValue[i][74] / aValue[i][2], aValue[i][75] / aValue[i][2], aValue[i][76] / aValue[i][2], aValue[i][77] / aValue[i][2], aValue[i][78] / aValue[i][2], aValue[i][79] / aValue[i][2], aValue[i][80] / aValue[i][2], aValue[i][81] / aValue[i][2], aValue[i][82] / aValue[i][2], \
	aValue[i][83] / aValue[i][2], aValue[i][84] / aValue[i][2], aValue[i][85] / aValue[i][2], aValue[i][86] / aValue[i][2], aValue[i][87] / aValue[i][2], aValue[i][88] / aValue[i][2], aValue[i][89] / aValue[i][2], aValue[i][90] / aValue[i][2], aValue[i][91] / aValue[i][2], aValue[i][92] / aValue[i][2], \
	aValue[i][93] / aValue[i][2], aValue[i][94] / aValue[i][2], aValue[i][95] / aValue[i][2], aValue[i][96] / aValue[i][2], aValue[i][97] / aValue[i][2], aValue[i][98] / aValue[i][2], aValue[i][99] / aValue[i][2], aValue[i][100] / aValue[i][2], aValue[i][101] / aValue[i][2], aValue[i][102] / aValue[i][2]
next i


FileClose hnd[1]
FileClose hnd[2]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	07-06-2017
Last Modified:	08-06-2017
Request ID:		BIM-525
Requested by:	Wayne Coupland
Notes:			Method to report over all Partners and list out their 
				ages for either a FY period or for the live base as a 
				whole today...
			
***********************************************************************|

number a, b, c, d, e
string vcSysFileName
string vcAge, vcExName
date vdStartDate, vdEndDate
number vnAge
int viReply, viYear
handle hnd[1]

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

FileCloseAll
EnableInput 1,1,0
ppMessage "", 0
PrintDevice ""

PopupTitle "Partner Age Report"
AlertButtons "Signed up for FY", "All Live Partners"
Alert "Please choose option"
switch SysReply
	case 1
		viReply = 1
		PopupSize ,,30
		PopupTitle "Partner Age Report"
		viYear = Input("Please enter financial year e.g. 2017")
		if viYear >= 1998 and viYear <= 2100 then
			vdStartDate = Dmy(1, 4, viYear - 1)
			vdEndDate = Dmy(31, 3, viYear)
		else
			PopupTitle "Error!"
			Alert "Invalid year entered: " & viYear
		end if
	case 2
		viReply = 2
	default
		exit method
end switch

|************************************************************************************************************|
|Define output file...
if viReply = 1 then
	vcSysFilename = "\\It-nas001\share\Billdata\GK\Logs\Execs_FY" & Year(vdEndDate) & "_" & FILEDATE & ".txt"
else
	vcSysFilename = "\\It-nas001\share\Billdata\GK\Logs\Execs_Live_Ages_" & Year(Today) & "_" & FILEDATE & ".txt"
end if
FileOpen vcSysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", vcSysFilename
	exit method
end if
fileprint hnd[1], "ExID", "ExName", "ExStartDate", "ExEndDate", "ExDOB", "Age", "Age?", "ExCStatus"
|************************************************************************************************************|

subtable Execs
	SetIndex xgExStartDate
	if viReply = 1 then
		FindRecord ge, vdStartDate
	else
		FirstRecord
	end if
	while SysError = 0
		a+=1
		vcAge = "N"
		if ExDOB = '' then
			vnAge = 0
		else
			if viReply = 1 then
				vnAge = Years(ExDOB, ExStartDate)
			else
				vnAge = Years(ExDOB, Today)
			end if
			vcAge = "Y"
			if vnAge < 16 or vnAge > 100 then
				vnAge = 0
				vcAge = "N"
			end if
		end if
		
		vcExName = ExName
		Remove vcExName, "0123456789 abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ!£$%^&*()_+-={}[]:@~;'#<>?./|\", 12
		
		if viReply = 1 then
			if ExStartDate >= vdStartDate and ExStartDate <= vdEndDate and ExNetwork = 1 then
				b+=1
				fileprint hnd[1], ExID, vcExName, ExStartDate, ExEndDate, ExDOB, vnAge, vcAge, ExCStatus
			end if
		else
			if ExEndDate = '' and ExNetwork = 1 then
				c+=1
				fileprint hnd[1], ExID, vcExName, ExStartDate, ExEndDate, ExDOB, vnAge, vcAge, ExCStatus
			end if
		end if

		if a mod 100 = 0 then
			if viReply = 1 then
				ppMessage "Please wait ... Partner age report for sign-ups in FY" & Year(vdEndDate) & "\n" & \
				a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
			else
				ppMessage "Please wait ... Partner age report live Partner base\n" & \
				a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
			end if
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	06-06-2017
Last Modified:	06-06-2017
Request ID:		xxxxx
Requested by:	Gary Kaufman
Notes:			Method to report over all fibre BroadCall connections
				still in contract...
			
***********************************************************************|

number a, b, c, d, e
string vcSysFileName
string vcFibreContract, sFibre
handle hnd[1]

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"


ppMethodInit

FileCloseAll
EnableInput 1,1,0
ppMessage "", 0
PrintDevice ""

|Define output file...
vcSysFilename = "\\It-nas001\share\Billdata\GK\Logs\Fibre_In_Contract_" & FILEDATE & ".txt"
FileOpen vcSysFilename, streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", vcSysFilename
	exit method
end if
fileprint hnd[1], "CustAccountNo", "CLINumber", "CLILiveDate", "CLIEndDate", "CLIMinTermEnd", "CLIContractTerm", "CLIServiceLvl"

subtable Customer
	SetIndex xgCustBilGrpAccN
	FindRecord eq, 3
	while SysError = 0 and CustBillingGroup = 3
		a+=1
		if CustLiveDate <> '' and CustEndDate = '' and (Mid(CustConnServices, 5, 1) <> "0", "") then
			b+=1
			subtable CLI
				SetIndex xcCLIServiceType
				FindRecord eq, "05"
				while SysError = 0 and CLIServiceType = "05"
					|Added - GK - 18-05-2017 - report on fibre broadband services...
					if (CLIServiceLvl contains ".BCT", ".BCU") > 0 then
						c+=1
						sFibre = "Y"
						|Report on if Fibre in [18 month] contract or not via CLIMinTermEnd...
						if CLIMinTermEnd = '' then
							vcFibreContract = "N"
						elseif CLIEndDate = '' then
							if CLIMinTermEnd > Today then
								d+=1
								vcFibreContract = "Y"
							else
								vcFibreContract = "N"
							end if
						else
							if CLIMinTermEnd > CLIEndDate then
								e+=1
								vcFibreContract = "Y"
							else
								vcFibreContract = "N"
							end if
						end if
						|Report to file...
						if vcFibreContract = "Y" then
							fileprint hnd[1], Lookup(CustAccountNo), CLINumber, CLILiveDate, CLIEndDate, CLIMinTermEnd, CLIContractTerm, CLIServiceLvl
						end if
					end if
					NextRecord
				end while
			end subtable
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	27-05-2017
Last Modified:	27-05-2017
Request ID:		CORE-1067
Requested by:	Carly Lenihan
Notes:			Method to identify and correct any incorrectly entered 
				GN1200 GSOS comments from being debits to credits...
			
***********************************************************************|

number a, b, c, d, e
string vcSysFileName
handle hnd[2]
logical vlUpdate

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"


ppMethodInit

FileCloseAll
EnableInput 1,1,0
ppMessage "", 0
PrintDevice ""

|Define output file...
vcSysFilename = "\\It-nas001\share\Billdata\GK\Logs\GN1200_Errors_" & FILEDATE & ".txt"
FileOpen vcSysFilename, streamcreate, hnd[2]
if SysError then
	Alert "Error opening file", vcSysFilename
	exit method
end if
FilePrint hnd[2], "CustAccountNo", "ChgUniqueSys", "ChgDate", "ChgNet", "ChgVATStd", "ChgVATNRG", "ChgTotal", "ChgBillNo", "ChgBillPeriod", "ChgProbCode", \
"ChgOSNet", "ChgOSVatStd", "ChgOSVatNRG", "ChgOSTotal", "ChgSAPCode"

vlUpdate = false

subtable Charges
	SetIndex xgChgBillPeriod
	FindRecord eq, ""
	while SysError = 0 and ChgBillPeriod = ""
		a+=1
		if ChgProbCode = "GN1200" then
			b+=1
			if ChgTotal > 0 and ChgNet > 0 and ChgBillNo = 0 and ChgBillPeriod = "" then
				c+=1
		
				FilePrint hnd[2], Lookup(CustAccountNo), ChgUniqueSys, ChgDate, ChgNet, ChgVATStd, ChgVATNRG, ChgTotal, ChgBillNo, ChgBillPeriod, ChgProbCode, \
				ChgOSNet, ChgOSVatStd, ChgOSVatNRG, ChgOSTotal, ChgSAPCode

				ChgTotal = 0 - ChgTotal
				ChgNet = 0 - ChgNet

				if vlUpdate = true then
					d+=1
					ReplaceRecord
				end if
			end if
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[2]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	22-05-2017
Last Modified:	22-05-2017
Request ID:		BILL-760
Requested by:	Martin Garton
Notes:			Method to establish connection with Kafka from a 
				producing and consuming perspective...
			
***********************************************************************|

memo vmReturn

intos i
intos err
int c
int64 r
stringz vsmessage, vsConsumerGroup

memo key, value
|long err
memo offset


logical vlType

external "EqKafka.dll" EqKafkaInitialise readonly ptr stringz, intos returns intos
external "EqKafka.dll" EqKafkaDeInitialise
external "EqKafka.dll" EqKafkaProduce readonly ptr stringz, int32, readonly ptr stringz, readonly ptr stringz, int32 returns int32
external "EqKafka.dll" EqKafkaNotBusy
external "EqKafka.dll" EqKafkaResult returns int64
external "EqKafka.dll" EqKafkaConsumeStart readonly ptr stringz, int32, int64, readonly ptr stringz returns int32
external "EqKafka.dll" EqKafkaConsumeStop readonly ptr stringz, int32, returns int32
external "EqKafka.dll" EqKafkaConsume readonly ptr stringz, int32, controlptr memo, controlptr memo returns int64

vsConsumerGroup = "Consumer123"

c = 0

|Alert "synchronous - slow but simple to use"

PopupTitle "Kafka Connection"
AlertButtons "Produce", "Consume", "Quit"
Alert "Select Action"
switch SysReply
	case 1		|Produce...
		vlType = 0
	case 2		|Consume...
		vlType = 1
	default
		exit method
end switch

if vlType = 1 then
	|Produce..
	EqKafkaInitialise "0.kafka.dev.uw.systems:9092", 1

	lpCommentToKafka "7609080", 989883499, vmReturn

	EqKafkaProduce "Comms-Testing", 0, nullptr, vmReturn, 0, err
	if err < 0 then
	    Alert "whoops"
	else
	    Alert "message sent"
	end if
	
	EqKafkaDeinitialise
else
	|Consume...
	EqKafkaInitialise "0.kafka.dev.uw.systems:9092", 4

	|EqKafkaConsumeStart "Comms-Testing", 0, -1, nullptr
	|*
	-1 beginning 
	-3 Zoo Keeper
	n from Message number
	*|
	
	EqKafkaConsumeStart "Comms-In", 0, -1, nullptr

	repeat
	    EqKafkaConsume "Comms-In", 0, key, value, err
	    if err >= 0 |* and err mod 1000 = 0 *| then print err & " " & value
	    if err = -200 then
	        EqKafkaNotBusy
	    end if
	until err < 0 and err <> -200

	EqKafkaConsumeStop "Comms-In", 0

	EqKafkaDeinitialise
	
end if

|*
vsmessage = Input("type message")
EqKafkaProduce "Comms-Testing", 0, nullptr, vsmessage, 0, err
if err < 0 then
    Alert "whoops"
else
    Alert "message sent"
end if
*|

EqKafkaDeinitialise


|--------------------------------------

|Added - GK / MG - 05-05-2017 - processing comments outside of BILL...
procedure lpCommentToKafka string sAccount, number nComUniqueSys, memo mReturn
	
	define sCR Chr(13) & Chr(10)
	number nCount
	
	subtable Customer
		SetIndex xgCustAccountNo
		FindRecord eq, sAccount
		if SysError = 0 then
			subtable Comms
				|SetIndex xcComUniqueSys
				SetIndex xcComDateTime
				|FindRecord eq, nComUniqueSys
				FirstRecord
				while SysError  = 0 and nCount < 10
					nCount+=1
					mReturn &= "Account" &"|"& sAccount & sCR
					mReturn &= "UniqueSys" &"|"& nComUniqueSys & sCR
					mReturn &= "ProbCode" &"|"& ComProbCode & sCR
					mReturn &= "Description" &"|"& ProbDescrip & sCR
					mReturn &= ProbAdd1 &"|"& ComAdditional1 & sCR
					mReturn &= ProbAdd2 &"|"& ComAdditional2 & sCR
					mReturn &= ProbAdd3 &"|"& ComAdditional3 & sCR
					mReturn &= ProbAdd4 &"|"& ComAdditional4 & sCR
					mReturn &= ProbAdd5 &"|"& ComAdditional5 & sCR
					mReturn &= ProbAdd6 &"|"& ComAdditional6 & sCR
					mReturn &= "Status" &"|"& ComStatus & sCR
					NextRecord
				end while
			end subtable
		end if
	end subtable
	Alert nCount
end procedure 

|--------------------------------------

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	18-05-2017
Last Modified:	24-05-2017
Request ID:		BIM-501
Requested by:	Charles Wigoder
Notes:			Method to report all new UWDC occupiers entered in 
				November for the years 2011, 2012, 2013, 2014, 2015 
				and 2016 and plot the trends in terms of months still 
				live in percentage terms over the number entered for 
				the given month and year...
			
***********************************************************************|

handle hnd[2]
string vcTemp[100], vcGrp, vcMarketing
number a, b, c, d, e
string vcSysFilename[2]
logical vlUpdate, vlLocated

date vdHMDate, vdCustEndDate, vdStartDate, vdEndDate
number vnMonths
string vcAccount, vcPeriod, vcProperty

string aValue[1][200], sKey, vcPPM
number nValue, ind
int i

logical vlBadTenantVersion
string vcBadTenant, vcHeaderField

|*****************************************************************************************|

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

|*****************************************************************************************|

ppMethodInit

FileCloseAll
EnableInput 1,1,0
ppMessage "", 0
PrintDevice ""

vlUpdate = false

|*****************************************************************|
PopupTitle "Churn Report"
AlertButtons "Bad Tenant", "Property"
Alert "Please choose version of report"
switch SysReply
	case 1
		vlBadTenantVersion = true
		vcHeaderField = "Bad Tenant?"
	case 2
		vlBadTenantVersion = false
		vcHeaderField = "Property"
	default
		exit method
end switch
|*****************************************************************|
|Define output file (detailed)...
vcSysFilename[1] = LOC & "NewOcc_Churn_Nov-2011to2016_" & FILEDATE & ".txt"
FileOpen vcSysFilename[1], streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", vcSysFilename[1]
	exit method
end if
FilePrint hnd[1], "Account", "HM Date", "End Date", "Months", "Period", "Property", "PPM?", "Bad Tenant?"
|Define output file (summary)...
vcSysFilename[2] = LOC & "NewOcc_Churn_Nov-2011to2016_Summary_" & FILEDATE & ".txt"
FileOpen vcSysFilename[2], streamcreate, hnd[2]
if SysError then
	Alert "Error opening file", vcSysFilename[2]
	exit method
end if

FilePrint hnd[2], "Period", "PPM?", vcHeaderField, "Qty", \
"M0", "M1", "M2", "M3", "M4", "M5", "M6", "M7", "M8", "M9", \
"M10", "M11", "M12", "M13", "M14", "M15", "M16", "M17", "M18", "M19", \
"M20", "M21", "M22", "M23", "M24", "M25", "M26", "M27", "M28", "M29", \
"M30", "M31", "M32", "M33", "M34", "M35", "M36", "M37", "M38", "M39", \
"M40", "M41", "M42", "M43", "M44", "M45", "M46", "M47", "M48", "M49", \
"M50", "M51", "M52", "M53", "M54", "M55", "M56", "M57", "M58", "M59", \
"M60", "M61", "M62", "M63", "M64", "M65", "M66", "M67", "M68", "M69", \
"M70", "M71", "M72", "M73", "M74", "M75", "M76", "M77", "M78", "M79", \
"M80", "M81", "M82", "M83", "M84", "M85", "M86", "M87", "M88", "M89", \
"M90", "M91", "M92", "M93", "M94", "M95", "M96", "M97", "M98", "M99", \
"M0 %", "M1 %", "M2 %", "M3 %", "M4 %", "M5 %", "M6 %", "M7 %", "M8 %", "M9 %", \
"M10 %", "M11 %", "M12 %", "M13 %", "M14 %", "M15 %", "M16 %", "M17 %", "M18 %", "M19 %", \
"M20 %", "M21 %", "M22 %", "M23 %", "M24 %", "M25 %", "M26 %", "M27 %", "M28 %", "M29 %", \
"M30 %", "M31 %", "M32 %", "M33 %", "M34 %", "M35 %", "M36 %", "M37 %", "M38 %", "M39 %", \
"M40 %", "M41 %", "M42 %", "M43 %", "M44 %", "M45 %", "M46 %", "M47 %", "M48 %", "M49 %", \
"M50 %", "M51 %", "M52 %", "M53 %", "M54 %", "M55 %", "M56 %", "M57 %", "M58 %", "M59 %", \
"M60 %", "M61 %", "M62 %", "M63 %", "M64 %", "M65 %", "M66 %", "M67 %", "M68 %", "M69 %", \
"M70 %", "M71 %", "M72 %", "M73 %", "M74 %", "M75 %", "M76 %", "M77 %", "M78 %", "M79 %", \
"M80 %", "M81 %", "M82 %", "M83 %", "M84 %", "M85 %", "M86 %", "M87 %", "M88 %", "M89 %", \
"M90 %", "M91 %", "M92 %", "M93 %", "M94 %", "M95 %", "M96 %", "M97 %", "M98 %", "M99 %"
|*****************************************************************|

vdStartDate = '01-11-2011'
vdEndDate = '30-11-2016'

|*****************************************************************|

subtable Customer
	SetIndex xgCustDateEntrd
	FindRecord ge, vdStartDate
	while SysError = 0 and CustDateEntered <= vdEndDate
		a+=1
		if CustBillingGroup = 3 and CustLiveDate <> '' and (CustLiveDate <> CustEndDate) and UpperCase(CustEnteredBy) = "HOMEMOVE" and \
		((CustDateEntered >= '01-11-2011' and CustDateEntered <= '30-11-2011') or \
		((CustDateEntered >= '01-11-2012' and CustDateEntered <= '30-11-2012')) or \
		((CustDateEntered >= '01-11-2013' and CustDateEntered <= '30-11-2013')) or \
		((CustDateEntered >= '01-11-2014' and CustDateEntered <= '30-11-2014')) or \
		((CustDateEntered >= '01-11-2015' and CustDateEntered <= '30-11-2015')) or \
		(CustDateEntered >= '01-11-2016' and CustDateEntered <= '30-11-2016')) then
			b+=1
			|ppLR_Check CustAccountNo, vcProperty
			
			|Get property details...
			if (CustServiceLvl contains ".LRO") > 0 then
				vcProperty = "O"
			elseif (CustServiceLvl contains ".LRT", ".LRE", ".LRP") > 0 then
				vcProperty = "T"
			elseif (CustServiceLvl contains ".LRU") > 0 then
				vcProperty = "U"
			else
				vcProperty = "?"
			end if
			
			vcPPM = "N"
			subtable CLI
				SetIndex xcCLIServiceType
				FindRecord ge, "10"
				while SysError = 0 and CLIServiceType = "10", "11"
					if (CLIServiceLvl contains ".UPP") > 0 then
						vcPPM = "Y"
					end if
					NextRecord
				end while
			end subtable
			
			vcPeriod = MonthName(CustDateEntered) & " " & Year(CustDateEntered)
			vdHMDate = CustDateEntered
			vdCustEndDate = CustEndDate
			if vdCustEndDate  = '' then
				vnMonths = Months(vdHMDate, Dmy(31, Today, Today))
			else
				vnMonths = Months(vdHMDate, Dmy(31, CustEndDate, CustEndDate))
			end if
			if vnMonths < 0 then vnMonths = 0
			
			vcBadTenant = "X"
			subtable Comms
				SetIndex xcComProbCode
				FindRecord eq, "GN0101"
				while SysError = 0 and ComProbCode = "GN0101"
					if UpperCase(ComEnteredBy) = "HOMEMOVE" then
						if ComAdditional10 = "Red" then
							vcBadTenant = "Y"
						else
							vcBadTenant = "N"
						end if
						exit while
					end if
					NextRecord
				end while
			end subtable
			
			|Report to file (detailed)...
			fileprint hnd[1], CustAccountNo, CustDateEntered, CustEndDate, vnMonths, vcPeriod, vcProperty, vcPPM, vcBadTenant
			
			if vlBadTenantVersion = true then
				sKey = Year(CustDateEntered) & Right("0" & Month(CustDateEntered), 2) & vcPPM & vcBadTenant
			else
				sKey = Year(CustDateEntered) & Right("0" & Month(CustDateEntered), 2) & vcPPM & Left(vcProperty, 1)
			end if
			ppAddArrayEntry sKey, aValue, nValue, ind
			aValue[ind][2] += 1
			for d = 3 to 102
				if vnMonths >= (d - 3) then
					aValue[ind][d] += 1
				end if
			next d
			
		end if

		if a mod 100 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
					
		NextRecord
	end while
end subtable

For i = 1 To nValue
	c+=1
	|Report to file (summary)...
	fileprint hnd[2], Mid(aValue[i][1], 1, 6), Mid(aValue[i][1], 7, 1), Mid(aValue[i][1], 8, 1), aValue[i][2], \
	aValue[i][3], aValue[i][4], aValue[i][5], aValue[i][6], aValue[i][7], aValue[i][8], aValue[i][9], aValue[i][10], aValue[i][11], aValue[i][12], \
	aValue[i][13], aValue[i][14], aValue[i][15], aValue[i][16], aValue[i][17], aValue[i][18], aValue[i][19], aValue[i][20], aValue[i][21], aValue[i][22], \
	aValue[i][23], aValue[i][24], aValue[i][25], aValue[i][26], aValue[i][27], aValue[i][28], aValue[i][29], aValue[i][30], aValue[i][31], aValue[i][32], \
	aValue[i][33], aValue[i][34], aValue[i][35], aValue[i][36], aValue[i][37], aValue[i][38], aValue[i][39], aValue[i][40], aValue[i][41], aValue[i][42], \
	aValue[i][43], aValue[i][44], aValue[i][45], aValue[i][46], aValue[i][47], aValue[i][48], aValue[i][49], aValue[i][50], aValue[i][51], aValue[i][52], \
	aValue[i][53], aValue[i][54], aValue[i][55], aValue[i][56], aValue[i][57], aValue[i][58], aValue[i][59], aValue[i][60], aValue[i][61], aValue[i][62], \
	aValue[i][63], aValue[i][64], aValue[i][65], aValue[i][66], aValue[i][67], aValue[i][68], aValue[i][69], aValue[i][70], aValue[i][71], aValue[i][72], \
	aValue[i][73], aValue[i][74], aValue[i][75], aValue[i][76], aValue[i][77], aValue[i][78], aValue[i][79], aValue[i][80], aValue[i][81], aValue[i][82], \
	aValue[i][83], aValue[i][84], aValue[i][85], aValue[i][86], aValue[i][87], aValue[i][88], aValue[i][89], aValue[i][90], aValue[i][91], aValue[i][92], \
	aValue[i][93], aValue[i][94], aValue[i][95], aValue[i][96], aValue[i][97], aValue[i][98], aValue[i][99], aValue[i][100], aValue[i][101], aValue[i][102], \
	aValue[i][3] / aValue[i][2], aValue[i][4] / aValue[i][2], aValue[i][5] / aValue[i][2], aValue[i][6] / aValue[i][2], aValue[i][7] / aValue[i][2], aValue[i][8] / aValue[i][2], aValue[i][9] / aValue[i][2], aValue[i][10] / aValue[i][2], aValue[i][11] / aValue[i][2], aValue[i][12] / aValue[i][2], \
	aValue[i][13] / aValue[i][2], aValue[i][14] / aValue[i][2], aValue[i][15] / aValue[i][2], aValue[i][16] / aValue[i][2], aValue[i][17] / aValue[i][2], aValue[i][18] / aValue[i][2], aValue[i][19] / aValue[i][2], aValue[i][20] / aValue[i][2], aValue[i][21] / aValue[i][2], aValue[i][22] / aValue[i][2], \
	aValue[i][23] / aValue[i][2], aValue[i][24] / aValue[i][2], aValue[i][25] / aValue[i][2], aValue[i][26] / aValue[i][2], aValue[i][27] / aValue[i][2], aValue[i][28] / aValue[i][2], aValue[i][29] / aValue[i][2], aValue[i][30] / aValue[i][2], aValue[i][31] / aValue[i][2], aValue[i][32] / aValue[i][2], \
	aValue[i][33] / aValue[i][2], aValue[i][34] / aValue[i][2], aValue[i][35] / aValue[i][2], aValue[i][36] / aValue[i][2], aValue[i][37] / aValue[i][2], aValue[i][38] / aValue[i][2], aValue[i][39] / aValue[i][2], aValue[i][40] / aValue[i][2], aValue[i][41] / aValue[i][2], aValue[i][42] / aValue[i][2], \
	aValue[i][43] / aValue[i][2], aValue[i][44] / aValue[i][2], aValue[i][45] / aValue[i][2], aValue[i][46] / aValue[i][2], aValue[i][47] / aValue[i][2], aValue[i][48] / aValue[i][2], aValue[i][49] / aValue[i][2], aValue[i][50] / aValue[i][2], aValue[i][51] / aValue[i][2], aValue[i][52] / aValue[i][2], \
	aValue[i][53] / aValue[i][2], aValue[i][54] / aValue[i][2], aValue[i][55] / aValue[i][2], aValue[i][56] / aValue[i][2], aValue[i][57] / aValue[i][2], aValue[i][58] / aValue[i][2], aValue[i][59] / aValue[i][2], aValue[i][60] / aValue[i][2], aValue[i][61] / aValue[i][2], aValue[i][62] / aValue[i][2], \
	aValue[i][63] / aValue[i][2], aValue[i][64] / aValue[i][2], aValue[i][65] / aValue[i][2], aValue[i][66] / aValue[i][2], aValue[i][67] / aValue[i][2], aValue[i][68] / aValue[i][2], aValue[i][69] / aValue[i][2], aValue[i][70] / aValue[i][2], aValue[i][71] / aValue[i][2], aValue[i][72] / aValue[i][2], \
	aValue[i][73] / aValue[i][2], aValue[i][74] / aValue[i][2], aValue[i][75] / aValue[i][2], aValue[i][76] / aValue[i][2], aValue[i][77] / aValue[i][2], aValue[i][78] / aValue[i][2], aValue[i][79] / aValue[i][2], aValue[i][80] / aValue[i][2], aValue[i][81] / aValue[i][2], aValue[i][82] / aValue[i][2], \
	aValue[i][83] / aValue[i][2], aValue[i][84] / aValue[i][2], aValue[i][85] / aValue[i][2], aValue[i][86] / aValue[i][2], aValue[i][87] / aValue[i][2], aValue[i][88] / aValue[i][2], aValue[i][89] / aValue[i][2], aValue[i][90] / aValue[i][2], aValue[i][91] / aValue[i][2], aValue[i][92] / aValue[i][2], \
	aValue[i][93] / aValue[i][2], aValue[i][94] / aValue[i][2], aValue[i][95] / aValue[i][2], aValue[i][96] / aValue[i][2], aValue[i][97] / aValue[i][2], aValue[i][98] / aValue[i][2], aValue[i][99] / aValue[i][2], aValue[i][100] / aValue[i][2], aValue[i][101] / aValue[i][2], aValue[i][102] / aValue[i][2]
next i

FileClose hnd[1]
FileClose hnd[2]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	16-05-2017
Last Modified:	16-05-2017
Request ID:		BIM-494
Requested by:	Damon Petta
Notes:			Method to report all live Customers & Partners with 
				their email address to file...
			
***********************************************************************|

handle hnd[2]
string vcTemp[100], vcGrp, vcMarketing
number a, b, c, d, e
string vcSysFilename[2]
logical vlUpdate, vlLocated

|*****************************************************************************************|

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

|*****************************************************************************************|

ppMethodInit

FileCloseAll
EnableInput 1,1,0
ppMessage "", 0
PrintDevice ""

vlUpdate = false

|*****************************************************************|
|Define output file...
vcSysFilename[1] = LOC & "Custs_and_Partners_" & FILEDATE & ".txt"
FileOpen vcSysFilename[1], streamcreate, hnd[1]
if SysError then
	Alert "Error opening file", vcSysFilename[1]
	exit method
end if
FilePrint  hnd[1], "Type", "Account or ID", "Name", "Group", "Salutation", "Email", "Joined on", "Marketing?"

|*****************************************************************|

|Go through all Customers and report to file...
subtable Customer
	SetIndex xgCustBilGrpAccN
	FirstRecord
	while SysError = 0
		a+=1
		if CustLiveDate <> '' and CustEndDate = '' then
			b+=1
			switch CustBillingGroup
				case 2
					vcGrp = "TML"
				case 3
					vcGrp = "UWDC"
				case 4
					vcGrp = "C4B"
				default
					vcGrp = "UNKNOWN"
			end switch
			
			if CustNoMarketing <> "" then
				vcMarketing = "NO"
			else
				vcMarketing = "YES"
			end if
			
			fileprint hnd[1], "Customer", CustAccountNo, CustName, vcGrp, CustInvTitle & " " & CustInvSurname, CustInvEmail, CustDateEntered, vcMarketing
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

|Go through all Partners and report to file...
subtable Execs
	SetIndex xgExID
	FirstRecord
	while SysError = 0
		c+=1
		if ExStartDate <> '' and ExEndDate = '' then
			d+=1
			switch ExNetwork
				case 1
					vcGrp = "TP"
				case 2
					vcGrp = "TML"
				default
					vcGrp = "UNKNOWN"
			end switch
			fileprint hnd[1], "Partner", ExID, ExName, vcGrp, ExTitle & " " & ExSurname, ExEMail, ExStartDate, "N/A"
		end if

		if c mod 1000 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileClose hnd[2]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	11-05-2017
Last Modified:	11-05-2017
Request ID:		BIM-488
Requested by:	David Baxter
Notes:			Method to report extra fields via a list of Partner IDs 
				that are in arrears with their tablet payments...
			
***********************************************************************|

handle hnd[2]
string vcTemp[100]
number a, b, c, d, e
string vcSysFilename
logical vlUpdate, vlLocated
memo s_ComDetails 

ppMethodInit

FileCloseAll
EnableInput 1,1,0
ppMessage "", 0
PrintDevice ""

vlUpdate = false

|*****************************************************************|
SysFilename = "\\It-nas001\share\Billdata\GK\Logs\Tablet_Arrears_20170511-IN.txt"
FileOpen SysFilename, streamreadonly, hnd[1]
if SysError  then
	Alert "Failed to open file", SysFilename
	exit method
end if
fileinputline hnd[1], vcTemp[1]

|*****************************************************************|

|Define output file...
vcSysFilename = "\\It-nas001\share\Billdata\GK\Logs\Tablet_Arrears_20170511-OUT.txt"
FileOpen vcSysFilename, streamcreate, hnd[2]
if SysError then
	Alert "Error opening file", vcSysFilename
	exit method
end if
FilePrint hnd[2], "ExID", "ExName", "ExStartDate", "ExEndDate", "ExStartupCost", "Status"

|*****************************************************************|

fileinputline hnd[1], vcTemp[1]

vcTemp[1] = UpperCase(vcTemp[1])

while SysError <> 4
	a+=1
	s_ComDetails = ""
	vlLocated = false
	subtable Execs
		SetIndex xgExID
		FindRecord eq, vcTemp[1]
		if SysError = 0 then
			b+=1
			if ExEndDate = '' then
				vcTemp[2] = "LIVE"
			else
				vcTemp[2] = "DEAD"
			end if
			FilePrint hnd[2], vcTemp[1], ExName, ExStartDate, ExEndDate, ExStartupCost, vcTemp[2]
		else
			c+=1
			print vcTemp[1]e
		end if
	end subtable
	
	if a mod 10 = 0 then
		ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
	end if

	|Read next line from file...
	fileinputline hnd[1], vcTemp[1]
	
end while

FileClose hnd[1]
FileClose hnd[2]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	09-05-2017
Last Modified:	09-05-2017
Request ID:		BIM-484
Requested by:	Mohamed Abdi
Notes:			Method to report all GN0001 comments entered by the 
				Sales Team as per file provided by the Energy 
				Operations team...
			
***********************************************************************|

handle hnd[2]
string vcTemp[100]
number a, b, c, d, e
string vcSysFilename
logical vlUpdate, vlLocated
memo s_ComDetails 

ppMethodInit

FileCloseAll
EnableInput 1,1,0
ppMessage "", 0
PrintDevice ""

vlUpdate = false

|*****************************************************************|
SysFilename = "\\It-nas001\share\Billdata\GK\Logs\GN0001_SalesTeam-2016.csv"
FileOpen SysFilename, streamreadonly, hnd[1]
if SysError  then
	Alert "Failed to open file", SysFilename
	exit method
end if
fileinputline hnd[1], vcTemp[1]

|*****************************************************************|

|Define output file...
vcSysFilename = "\\It-nas001\share\Billdata\GK\Logs\GN0001_SalesTeam-2016.txt"
FileOpen vcSysFilename, streamcreate, hnd[2]
if SysError then
	Alert "Error opening file", vcSysFilename
	exit method
end if
FilePrint  hnd[2], "User", "CustAccountNo", "CustName", "CustBillingGroup", "CustStatus", "CustServices", "ComProbCode", "ComEnteredBy",\
"ComDate","comTime","ComActionDate", "ComActionTime","ComStatus", "ComCLIService","ComCompleteDate","ComCompleteTime","ComCompleteBy","ComUniqueSys","ComCLIUniqueSys",\
"ComTaskTo", "ComLastChange",\
"ComAdditional1","ComAdditional2","ComAdditional3","ComAdditional4","ComAdditional5","ComAdditional6","ComAdditional7",\
"ComAdditional8","ComAdditional9","ComAdditional10", "ComDetails", \
"CustOutstanding", "CustAuddisDate", \
"CustPaymethod", "CustCCType", "CustAutoBarFlag","CustDebtAgency","CustDebtDate","CustExecID","CustDateEntered","CustEnteredBy", \
"CustAdd1","CustAdd2","CustAdd3","CustAdd4","CustCounty","CustPostCode","CustOwnOrTenant", "CustServiceLvl", "CustomerIs Exec", "Previous Partner", "CustSupportingID", "Department"

|*****************************************************************|

fileinputline hnd[1], vcTemp[1]

vcTemp[1] = UpperCase(vcTemp[1])

while SysError <> 4
	a+=1
	s_ComDetails = ""
	vlLocated = false
	subtable Comms
		SetIndex xgComEntBy_Date
		FindRecord ge, vcTemp[1], '01-01-2016'
		while SysError = 0 and ComDate >= '01-01-2016' and ComDate <= '31-12-2016' and ComEnteredBy = vcTemp[1]
			b+=1
			if ComEnteredBy = vcTemp[1] and ComProbCode = "GN0001" then
				c+=1
				
				vlLocated = true

				s_ComDetails = ComDetails

				Replace s_ComDetails, ",", ";"
				Replace s_ComDetails, Chr(34), "''"
				
				Replace s_ComDetails, Chr(13) & Chr(10), " "
				
				Remove s_ComDetails, "0123456789 abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ!£$%^&*()_+-={}[]:@~;'#<>?./|\", 12
				
				FilePrint  hnd[2], vcTemp[1], CustAccountNo, CustName, CustBillingGroup, CustStatus, "_"& CustServices, ComProbCode, ComEnteredBy, \
				ComDate,ComTime, ComActionDate,ComActionTime, ComStatus, ComCLIService,ComCompleteDate,ComCompleteTime,ComCompleteBy,ComUniqueSys,ComCLIUniqueSys,\
				ComTaskTo, ComLastChange, \
				ComAdditional1,ComAdditional2,ComAdditional3,ComAdditional4,ComAdditional5,ComAdditional6,ComAdditional7,\
				ComAdditional8,ComAdditional9,ComAdditional10 ,s_ComDetails, \
				CustOutstanding, CustAuddisDate,\
				CustPayMethod, CustCCType, CustAutoBarFlag, CustDebtAgency,CustDebtDate, CustExecID,CustDateEntered,CustEnteredBy,\
				CustAdd1,CustAdd2,CustAdd3,CustAdd4,CustCounty,CustPostCode, CustOwnOrTenant, CustServiceLvl, Lookup(ExID, CustAccountNo, xgExCustAccount), CustOriginalExec, CustSupportingID, \
				Lookup(StaffHRDept, ComEnteredBy, xgStaffLogin) 
			end if
			
			NextRecord
		end while

	end subtable
	
	if vlLocated = true then
		d+=1
	else
		print "User not found " & vcTemp[1]
	end if

	if a mod 10 = 0 then
		ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
	end if

	|Read next line from file...
	fileinputline hnd[1], vcTemp[1]
	
end while

FileClose hnd[1]
FileClose hnd[2]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	28-04-2017
Last Modified:	28-04-2017
Request ID:		FIN-624
Requested by:	Thav Andiyapan
Notes:			Method to identify and correct Customer accounts that 
				were charged for a paper bill which needs to be 
				reversed due to coding issues related to the 
				application of the paper bill charge on the 
				April 2017 bill run...
			
***********************************************************************|

handle hnd[2]
string vcTemp[100]
number a, b, c, d, e
string vcSysFilename
logical vlUpdate, vlBillFound, vlChargeFound

ppMethodInit

FileCloseAll
EnableInput 1,1,0
ppMessage "", 0
PrintDevice ""

vlUpdate = false

|*****************************************************************|
SysFilename = "\\It-nas001\share\Billdata\GK\Logs\gnpb1_20170428.csv"
FileOpen SysFilename, streamreadonly, hnd[1]
if SysError  then
	Alert "Failed to open file", SysFilename
	exit method
end if
fileinputline hnd[1], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4]

|*****************************************************************|
|*
|Define output file...
vcSysFilename = "\\It-nas001\share\Billdata\GK\Logs\gnpb1_20170428.txt"
FileOpen vcSysFilename, streamcreate, hnd[2]
if SysError then
	Alert "Error opening file", vcSysFilename
	exit method
end if
fileprint hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], "ExCustAccount", "ExEMail"
*|
|*****************************************************************|

fileinputline hnd[1], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4]

while SysError <> 4
	a+=1
	vlBillFound = false
	vlChargeFound = false
	subtable Customer
		SetIndex xgCustAccountNo
		FindRecord eq, vcTemp[1]
		if SysError = 0 then
			b+=1
			subtable Bills
				SetIndex xcBillPeriod
				FindRecord eq, "03/2017"
				if SysError = 0 then
					c+=1
					BillDebitStd -= 1.25
					if vlUpdate = true then
						ReplaceRecord
					end if
					vlBillFound = true
				end if
			end subtable
			subtable Charges
				SetIndex xcChgDate
				FindRecord eq, '08-04-2017'
				while SysError = 0 and ChgDate = '08-04-2017'
					if ChgProbCode = "GNPB1" and ChgBillNo = 0 then
						d+=1
						vlChargeFound = true
						if vlUpdate = true then
							DeleteRecord
						end if
						exit while
					end if
					NextRecord
				end while
			end subtable

			if vlBillFound = false then
				print "Bill not found: " & vcTemp[1]
			end if
			if vlChargeFound = false then
				print "Charge not found: " & vcTemp[1]
			end if
		
		else
			print "Error: account not found - " & vcTemp[1]
		end if
		|fileprint hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6]
	end subtable

	if a mod 10 = 0 then
		ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
	end if

	|Read next line from file...
	fileinputline hnd[1], vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4]
	
end while

FileClose hnd[1]
FileClose hnd[2]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	18-04-2017
Last Modified:	19-04-2017
Request ID:		xxxxx
Requested by:	Charles Wigoder
Notes:			Method to identify all Customers with a live energy 
				service that were billed in April 2017 (for March 2017 
				usage) that are either Business Club or a limited 
				company in UWDC...
			
***********************************************************************|

number a, b, c, d, e
string sFile[1], vcAccount
handle hnd[1]
logical vlLocated
string vcTemp[100]
date vdTemp[100]
number vnTemp[100]
int viReport

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*****************************************************************************************|

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

|*****************************************************************************************|

PopupSize ,,50
PopupTitle "Business Accounts HMRC Report"
AlertButtons "Both", "CustName", "CustInvAdd1", "Quit"
Alert "Please choose field to search on?"
switch SysReply
	case 1
		viReport = 1
		sFile[1] = LOC & "Business_Accounts_04-2017_Both-" & FILEDATE & ".txt"
	case 2
		viReport = 2
		sFile[1] = LOC & "Business_Accounts_04-2017_CustName-" & FILEDATE & ".txt"
	case 3
		viReport = 3
		sFile[1] = LOC & "Business_Accounts_04-2017_CustInvAdd1-" & FILEDATE & ".txt"
	default
		exit method
end switch

|*****************************************************************************************|

|sFile[1] = LOC & "Business_Accounts_04-2017_" & FILEDATE & ".txt"
FileOpen sFile[1], StreamCreate, hnd[1]
If SysError Then
	Print "Failed to open file", sFile[1]
	exit method
EndIf
fileprint hnd[1], "Category", "Company Type", "CustAccountNo", "CustName", "CustInvAdd1", "CustDateEntered", "CustLiveDate", \
"Type", "CustBillingGroup", "Ltd or Plc?", "Non 100% Domestic?", \
"Gas Live Date", "Electricity Live Date", "AQ", "EAC", \
"Gas Last Bill kwh", "Electricity Last Bill kwh", \
"Gas: Last Bill Net £", "Gas: Last Bill VAT £", \
"Electricity: Last Bill Net £", "Electricity: Last Bill VAT £", \
"Service", "Declared Date", "% Domestic", "% Business", "% Charity", \
"Service", "Declared Date", "% Domestic", "% Business", "% Charity"

|*****************************************************************************************|

subtable Customer
	SetIndex noindex
	FirstRecord
	while SysError = 0
		a+=1
		
		vlLocated = false
		vcTemp = ""
		vdTemp = ''
		vnTemp = 0
		
		vcAccount = CustAccountNo
		
		if CustLiveDate <> '' and CustEndDate = '' and Mid(CustConnServices, 10, 2) <> "00" then
			b+=1

			switch viReport
				case 1								|CustName & CustInvAdd1 records...
					if CustBillingGroup = 4 then
						vcTemp[26] = "Business Club"
					elseif (CustName contains "limited", "ltd", "plc") > 0 or (CustInvAdd1 contains "limited", "ltd", "plc") > 0 then
						vcTemp[26] = "Limited"
					elseif (CustName contains "appartments", "appts") > 0 or (CustInvAdd1 contains "appartments", "appts") > 0 then
						vcTemp[26] = "Appartments"
					elseif (CustName contains "association", "assoc") > 0 or (CustInvAdd1 contains "association", "assoc") > 0 then
						vcTemp[26] = "Association"
					elseif (CustName contains "board") > 0 or (CustInvAdd1 contains "board") > 0 then
						vcTemp[26] = "Board"
					elseif (CustName contains "cafe") > 0 or (CustInvAdd1 contains "cafe") > 0 then
						vcTemp[26] = "Cafe"
					elseif (CustName contains "centre") > 0 or (CustInvAdd1 contains "centre") > 0 then
						vcTemp[26] = "Centre"
					elseif (CustName contains "charity") > 0 or (CustInvAdd1 contains "charity") > 0 then
						vcTemp[26] = "Charity"
					elseif (CustName contains "church") > 0 or (CustInvAdd1 contains "church") > 0 then
						vcTemp[26] = "Church"
					elseif (CustName contains "company", " co") > 0 or (CustInvAdd1 contains "company", " co") > 0 then
						vcTemp[26] = "Company"
					elseif (CustName contains "contract") > 0 or (CustInvAdd1 contains "contract") > 0then
						vcTemp[26] = "Contract"
					elseif (CustName contains "design") > 0 or (CustInvAdd1 contains "design") > 0 then
						vcTemp[26] = "Design"
					elseif (CustName contains "estates") > 0 or (CustInvAdd1 contains "estates") > 0 then
						vcTemp[26] = "Estates"
					elseif (CustName contains "guest") > 0 or (CustInvAdd1 contains "guest") > 0 then
						vcTemp[26] = "Guest"
					elseif (CustName contains "holdings") > 0 or (CustInvAdd1 contains "holdings") > 0 then
						vcTemp[26] = "Holdings"
					elseif (CustName contains "hostel") > 0 or (CustInvAdd1 contains "hostel") > 0 then
						vcTemp[26] = "Hostel"
					elseif (CustName contains "hotel") > 0 or (CustInvAdd1 contains "hotel") > 0 then
						vcTemp[26] = "Hotel"
					elseif (CustName contains "investment") > 0 or (CustInvAdd1 contains "investment") > 0 then
						vcTemp[26] = "Investment"
					elseif (CustName contains "letting") > 0 or (CustInvAdd1 contains "letting") > 0 then
						vcTemp[26] = "Letting"
					elseif (CustName contains "management", "mgmt", "mgmnt") > 0 or (CustInvAdd1 contains "management", "mgmt", "mgmnt") > 0 then
						vcTemp[26] = "Management"
					elseif (CustName contains "nursery") > 0 or (CustInvAdd1 contains "nursery") > 0 then
						vcTemp[26] = "Nursery"
					elseif (CustName contains "partnership") > 0 or (CustInvAdd1 contains "partnership") > 0 then
						vcTemp[26] = "Partnership"
					elseif (CustName contains "property", "properties") > 0 or (CustInvAdd1 contains "property", "properties") > 0 then
						vcTemp[26] = "Property"
					elseif (CustName contains "residents") > 0 or (CustInvAdd1 contains "residents") > 0 then
						vcTemp[26] = "Residents"
					elseif (CustName contains "restaurant") > 0 or (CustInvAdd1 contains "restaurant") > 0 then
						vcTemp[26] = "Restaurant"
					elseif (CustName contains "school") > 0 or (CustInvAdd1 contains "school") > 0 then
						vcTemp[26] = "School"
					elseif (CustName contains "society") > 0 or (CustInvAdd1 contains "society") > 0 then
						vcTemp[26] = "Society"
					elseif (CustName contains "stores") > 0 or (CustInvAdd1 contains "stores") > 0 then
						vcTemp[26] = "Stores"
					elseif (CustName contains "studio") > 0 or (CustInvAdd1 contains "studio") > 0 then
						vcTemp[26] = "Studio"
					elseif (CustName contains "trust") > 0 or (CustInvAdd1 contains "trust") > 0 then
						vcTemp[26] = "Trust"
					elseif (CustName contains "university", "univercity") > 0 or (CustInvAdd1 contains "university", "univercity") > 0 then
						vcTemp[26] = "University"
					elseif (CustName contains "works") > 0 or (CustInvAdd1 contains "works") > 0 then
						vcTemp[26] = "Works"
					end if
				
				case 2								|CustName records...
					if CustBillingGroup = 4 then
						vcTemp[26] = "Business Club"
					elseif (CustName contains "limited", "ltd", "plc") > 0 then
						vcTemp[26] = "Limited"
					elseif (CustName contains "appartments", "appts") > 0 then
						vcTemp[26] = "Appartments"
					elseif (CustName contains "association", "assoc") > 0 then
						vcTemp[26] = "Association"
					elseif (CustName contains "board") > 0 then
						vcTemp[26] = "Board"
					elseif (CustName contains "cafe") > 0 then
						vcTemp[26] = "Cafe"
					elseif (CustName contains "centre") > 0 then
						vcTemp[26] = "Centre"
					elseif (CustName contains "charity") > 0 then
						vcTemp[26] = "Charity"
					elseif (CustName contains "church") > 0 then
						vcTemp[26] = "Church"
					elseif (CustName contains "company", " co") > 0 then
						vcTemp[26] = "Company"
					elseif (CustName contains "contract") > 0then
						vcTemp[26] = "Contract"
					elseif (CustName contains "design") > 0 then
						vcTemp[26] = "Design"
					elseif (CustName contains "estates") > 0 then
						vcTemp[26] = "Estates"
					elseif (CustName contains "guest") > 0 then
						vcTemp[26] = "Guest"
					elseif (CustName contains "holdings") > 0 then
						vcTemp[26] = "Holdings"
					elseif (CustName contains "hostel") > 0 then
						vcTemp[26] = "Hostel"
					elseif (CustName contains "hotel") > 0 then
						vcTemp[26] = "Hotel"
					elseif (CustName contains "investment") > 0 then
						vcTemp[26] = "Investment"
					elseif (CustName contains "letting") > 0 then
						vcTemp[26] = "Letting"
					elseif (CustName contains "management", "mgmt", "mgmnt") > 0 then
						vcTemp[26] = "Management"
					elseif (CustName contains "nursery") > 0 then
						vcTemp[26] = "Nursery"
					elseif (CustName contains "partnership") > 0 or (CustName contains "partnership") > 0 then
						vcTemp[26] = "Partnership"
					elseif (CustName contains "property", "properties") > 0 then
						vcTemp[26] = "Property"
					elseif (CustName contains "residents") > 0 then
						vcTemp[26] = "Residents"
					elseif (CustName contains "restaurant") > 0 then
						vcTemp[26] = "Restaurant"
					elseif (CustName contains "school") > 0 then
						vcTemp[26] = "School"
					elseif (CustName contains "society") > 0 then
						vcTemp[26] = "Society"
					elseif (CustName contains "stores") > 0 then
						vcTemp[26] = "Stores"
					elseif (CustName contains "studio") > 0 then
						vcTemp[26] = "Studio"
					elseif (CustName contains "trust") > 0 then
						vcTemp[26] = "Trust"
					elseif (CustName contains "university", "univercity") > 0 then
						vcTemp[26] = "University"
					elseif (CustName contains "works") > 0 then
						vcTemp[26] = "Works"
					end if
				
				case 3								|CustInvAdd1 records...
					if CustBillingGroup = 4 then
						vcTemp[26] = "Business Club"
					elseif (CustInvAdd1 contains "limited", "ltd", "plc") > 0 then
						vcTemp[26] = "Limited"
					elseif (CustInvAdd1 contains "appartments", "appts") > 0 then
						vcTemp[26] = "Appartments"
					elseif (CustInvAdd1 contains "association", "assoc") > 0 then
						vcTemp[26] = "Association"
					elseif (CustInvAdd1 contains "board") > 0 then
						vcTemp[26] = "Board"
					elseif (CustInvAdd1 contains "cafe") > 0 then
						vcTemp[26] = "Cafe"
					elseif (CustInvAdd1 contains "centre") > 0 then
						vcTemp[26] = "Centre"
					elseif (CustInvAdd1 contains "charity") > 0 then
						vcTemp[26] = "Charity"
					elseif (CustInvAdd1 contains "church") > 0 then
						vcTemp[26] = "Church"
					elseif (CustInvAdd1 contains "company", " co") > 0 then
						vcTemp[26] = "Company"
					elseif (CustInvAdd1 contains "contract") > 0then
						vcTemp[26] = "Contract"
					elseif (CustInvAdd1 contains "design") > 0 then
						vcTemp[26] = "Design"
					elseif (CustInvAdd1 contains "estates") > 0 then
						vcTemp[26] = "Estates"
					elseif (CustInvAdd1 contains "guest") > 0 then
						vcTemp[26] = "Guest"
					elseif (CustInvAdd1 contains "holdings") > 0 then
						vcTemp[26] = "Holdings"
					elseif (CustInvAdd1 contains "hostel") > 0 then
						vcTemp[26] = "Hostel"
					elseif (CustInvAdd1 contains "hotel") > 0 then
						vcTemp[26] = "Hotel"
					elseif (CustInvAdd1 contains "investment") > 0 then
						vcTemp[26] = "Investment"
					elseif (CustInvAdd1 contains "letting") > 0 then
						vcTemp[26] = "Letting"
					elseif (CustInvAdd1 contains "management", "mgmt", "mgmnt") > 0 then
						vcTemp[26] = "Management"
					elseif (CustInvAdd1 contains "nursery") > 0 then
						vcTemp[26] = "Nursery"
					elseif (CustName contains "partnership") > 0 or (CustInvAdd1 contains "partnership") > 0 then
						vcTemp[26] = "Partnership"
					elseif (CustInvAdd1 contains "property", "properties") > 0 then
						vcTemp[26] = "Property"
					elseif (CustInvAdd1 contains "residents") > 0 then
						vcTemp[26] = "Residents"
					elseif (CustInvAdd1 contains "restaurant") > 0 then
						vcTemp[26] = "Restaurant"
					elseif (CustInvAdd1 contains "school") > 0 then
						vcTemp[26] = "School"
					elseif (CustInvAdd1 contains "society") > 0 then
						vcTemp[26] = "Society"
					elseif (CustInvAdd1 contains "stores") > 0 then
						vcTemp[26] = "Stores"
					elseif (CustInvAdd1 contains "studio") > 0 then
						vcTemp[26] = "Studio"
					elseif (CustInvAdd1 contains "trust") > 0 then
						vcTemp[26] = "Trust"
					elseif (CustInvAdd1 contains "university", "univercity") > 0 then
						vcTemp[26] = "University"
					elseif (CustInvAdd1 contains "works") > 0 then
						vcTemp[26] = "Works"
					end if
					
			end switch
			
			
			|if (CustBillingGroup = 4) or (CustBillingGroup = 3 and ((LowerCase(CustName) contains "ltd", "plc", "limited") > 0 or \
			|(LowerCase(CustName) contains "new occupier", "mr", "mrs", "ms", "miss", "dr", "rev", "dame", "lady", "lord", "prof", "sir", "capt", "major", "the hon", "lt col") = 0)) then
				c+=1
				
				if (LowerCase(CustName) contains "ltd", "plc", "limited") > 0 then
					vcTemp[21] = "YES"
				end if
				
				subtable Bills
					SetIndex xcBillPeriod
					FindRecord eq, "03/2017"
					if SysError = 0 then
						vlLocated = true
						vcTemp[11] = BillNetGP
						vcTemp[12] = BillVATGP
						vcTemp[13] = BillNetEP
						vcTemp[14] = BillVATEP
					end if
				end subtable
				
				if vlLocated = true then
					d+=1
					subtable CLI
						|Look for Gas...
						SetIndex xcCLIServiceType
						FindRecord eq, "10"
						if SysError = 0 then
							vcTemp[15] = CLILiveDate
						end if
						|Look for Electricity...
						SetIndex xcCLIServiceType
						FindRecord eq, "11"
						if SysError = 0 then
							vcTemp[16] = CLILiveDate
						end if
					end subtable
					
					subtable Gas
						SetIndex xgGCustAccountNo
						FindRecord eq, vcAccount
						while SysError = 0 and GCustAccountNo = vcAccount
							if Left(GReference, 1) = "G" and GEndDate = '' then
								vnTemp[20] += GAQkWh
								subtable GUseDom
									SetIndex xcGUDDate
									FindRecord eq, '31-03-2017'
									while SysError = 0 and GUDDate = '31-03-2017'
										vnTemp[21] += GUDkWhUsed
										NextRecord
									end while
								end subtable
							end if
							if Left(GReference, 1) = "E" and GEndDate = '' then
								vnTemp[22] += GAQkWh
								subtable GUseDom
									SetIndex xcGUDDate
									FindRecord eq, '31-03-2017'
									while SysError = 0 and GUDDate = '31-03-2017'
										vnTemp[23] += GUDkWhUsed
										NextRecord
									end while
								end subtable
							end if
							NextRecord
						end while
					end subtable
					vcTemp[17] = vnTemp[20]
					vcTemp[18] = vnTemp[22]
					vcTemp[19] = vnTemp[21]
					vcTemp[20] = vnTemp[23]
					
					subtable Comms
						SetIndex xcComProbCode
						FindRecord eq, "GN0450"
						while SysError = 0 and ComProbCode = "GN0450"
							switch LowerCase(ComAdditional1)
								case "gas"
									vcTemp[1] = "Gas"
									vcTemp[2] = ComDate				|Date
									vnTemp[1] = ComAdditional4
									vnTemp[2] = ComAdditional5
									vnTemp[3] = ComAdditional6
									
									vcTemp[3] = vnTemp[1]		|% Domestic
									vcTemp[4] = vnTemp[2]		|% Business
									vcTemp[5] = vnTemp[3]		|% Charity
									
									if vnTemp[1] <> 100 then
										vcTemp[22] = "YES"
									end if

								case "electricty"
									vcTemp[6] = "Electricity"
									vcTemp[7] = ComDate				|Date
									vnTemp[4] = ComAdditional4
									vnTemp[5] = ComAdditional5
									vnTemp[6] = ComAdditional6

									vcTemp[8] = vnTemp[4]		|% Domestic
									vcTemp[9] = vnTemp[5]		|% Business
									vcTemp[10] = vnTemp[6]		|% Charity
									
									if vnTemp[8] <> 100 then
										vcTemp[22] = "YES"
									end if
									
							end switch
							NextRecord
						end while

						SetIndex xcComProbCode
						FindRecord eq, "GS0150"
						if SysError = 0 then
							vcTemp[1] = "Gas"
							vdTemp[1] = ComAdditional1
							if vdTemp[1] <> '' then
								vcTemp[2] = ComAdditional1		|Date
							end if
							
							vnTemp[7] = ComAdditional2
							vnTemp[8] = ComAdditional3
							vnTemp[9] = ComAdditional4
							
							vcTemp[3] = vnTemp[7]		|% Domestic
							vcTemp[4] = vnTemp[8]		|% Business
							vcTemp[5] = vnTemp[9]		|% Charity

							if vnTemp[7] <> 100 then
								vcTemp[22] = "YES"
							end if
							
						end if

						SetIndex xcComProbCode
						FindRecord eq, "PW0150"
						if SysError = 0 then
							vcTemp[6] = "Electricity"
							vdTemp[2] = ComAdditional1
							if vdTemp[2] <> '' then
								vcTemp[7] = ComAdditional1		|Date
							end if

							vnTemp[10] = ComAdditional2
							vnTemp[11] = ComAdditional3
							vnTemp[12] = ComAdditional4

							vcTemp[8] = vnTemp[10]		|% Domestic
							vcTemp[9] = vnTemp[11]		|% Business
							vcTemp[10] = vnTemp[12]		|% Charity
							
							if vnTemp[10] <> 100 then
								vcTemp[22] = "YES"
							end if
						end if
						
					end subtable
					
					switch CustBillingGroup
						case 1
							vcTemp[23] = "TP"
						case 2
							vcTemp[23] = "TML"
						case 3
							vcTemp[23] = "UWDC"
						case 4
							vcTemp[23] = "C4B"
						default
							vcTemp[23] = "ERROR"
					end switch
					
					|Assign group...
					if CustBillingGroup = 4 then
						vcTemp[24] = "1"			|C4B...
					elseif vcTemp[21] = "YES" then
						vcTemp[24] = "2"			|Limited or PLC
					elseif vcTemp[26] <> "" then
						vcTemp[24] = "3"			|"Company identifier" word located
						if (LowerCase(CustName) contains "new occupier", "mr", "mrs", "ms", "miss", "dr", "rev", "dame", "lady", "lord", "prof", "sir", "capt", "major", "the hon", "lt col") > 0 then
							|if vcTemp[22] <> "YES" then
								vcTemp[24] = "3 individual"		|Exclude as a "person" and NOT a Company
							|end if
						end if
					elseif vcTemp[22] = "YES" then
						vcTemp[24] = "4"			|Located VAT declaration of non-100% domestic
					else
						vcTemp[24] = ""
					end if
					
					if vcTemp[24] <> "" then
						e+=1
						
						if (CustServiceLvl contains ".GE2") > 0 then
							vcTemp[25] = "Double Gold"
						elseif (CustServiceLvl contains ".GE1") > 0 then
							vcTemp[25] = "Gold"
						else
							vcTemp[25] = "Value"
						end if
						
						|Send categorised records to file...
						fileprint hnd[1], vcTemp[24], vcTemp[26], CustAccountNo, CustName, CustInvAdd1, CustDateEntered, CustLiveDate, \
						vcTemp[25], vcTemp[23], vcTemp[21], vcTemp[22], \
						vcTemp[15], vcTemp[16], vcTemp[17], vcTemp[18], \
						vcTemp[19], vcTemp[20], \
						vcTemp[11], vcTemp[12], \
						vcTemp[13], vcTemp[14], \
						vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], \
						vcTemp[6], vcTemp[7], vcTemp[8], vcTemp[9], vcTemp[10]
					end if
					
				end if
				
			|end if
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	28-03-2017
Last Modified:	28-03-2017
Request ID:		ED17-23
Requested by:	Kerri Kean
Notes:			Method to change all landline advanced monthly options 
				to current month and create an output account list of 
				live Customers that will need to be notified on their 
				April 2017 bills...
			
***********************************************************************|

number a, b, c, d, e
logical vlUpdate, vlReport
string sFile[1]
handle hnd[1]

vlUpdate = false

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*****************************************************************************************|

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

|*****************************************************************************************|

sFile[1] = LOC & "Advance_to_Current_" & FILEDATE & ".txt"
FileOpen sFile[1], StreamCreate, hnd[1]
If SysError Then
	Print "Failed to open file", sFile[1]
	exit method
EndIf
fileprint hnd[1], "CustAccountNo", "CustLiveDate", "CustEndDate"


subtable Customer
	SetIndex xgCustBilGrpAccN
	FindRecord eq, 3
	while SysError = 0 and CustBillingGroup = 3
		a+=1
		vlReport = false
		subtable CLI
			SetIndex xcCLIServiceType
			FirstRecord
			while SysError = 0 and CLIServiceType = "01", "02", "03", "04", "05"
				b+=1
				switch CLIServiceType
					case "01", "05"
						subtable CLIOpts
							SetIndex xcCLIRMOptId
							FirstRecord
							while SysError = 0
								if CLIRMMonthsAdv = 1 then
									c+=1
									CLIRMMonthsAdv = 0
									if (CLIRMEndDate = '' or CLIRMEndDate > Today) and Lookup(RMMonthly, CLIRMOptID, xgRMOptID) <> 0 and CLIRMPaidUntil <> '' then
										d+=1
										vlReport = true
									end if
									if vlUpdate = true then
										ReplaceRecord
									end if
								end if
								NextRecord
							end while
						end subtable
					default
						|Do nothing...
				end switch
				NextRecord
			end while
		end subtable
		
		if vlReport = true then
			e+=1
			fileprint hnd[1], CustAccountNo, CustLiveDate, CustEndDate
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

number a, b, c, d, e
logical vlUpdate

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

vlUpdate = false

subtable Comms
	SetIndex xgComProbCode
	BlankIndex qgComUniqueSys
	FindRecord eq, "GN0945"
	while SysError = 0 and ComProbCode = "GN0945"
		a+=1
		|Mark records to file...
		if ComDate = '' then
			b+=1
			MarkIndex qgComUniqueSys
		end if

		if a mod 100 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
	
	|Now set a default date...
	SetIndex qgComUniqueSys
	FirstRecord
	while SysError = 0
		c+=1
		if ComDate = '' then
			d+=1
			ComDate = '01-01-2016'
			ComTime = '09:00:00'
			if vlUpdate = true then
				e+=1
				ReplaceRecord
			end if
		end if
		
		if c mod 100 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	24-03-2017
Last Modified:	24-03-2017
Request ID:		xxxxx
Requested by:	Gary Kaufman
Notes:			Comms test rig (replicating AUTO1.JCL)...
			
***********************************************************************|

number nCount, nCode, idx, vnaTemp[10]
string aCode[10][10]
date vdCheckDate
time vtTemp
logical vlProcessed, vlCPS
string vcCommandID, vcAccount, s_CustSrvLevel, vcSal
long ticker
number vlCustBillingGroup
memo vmAddressee, vmComDetails
string vcComUniqueSys, vcLetterID, vcProbCode, vcComCLI, vcComDetails, vcAdd[10], vcComDIP
string vcComPriority, vcComEnteredBy, vcCategory
number vnComCLIUnique, vn
date vdComActionDate, vdComDate
long PrinterID
number vnExpired

time vtCheckPoint[10]

handle hnd[1]
string sFile[1]
logical vlReport

|*****************************************************************************************|

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

|*****************************************************************************************|

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

vlReport = true

|*************************************************************************************|

if vlReport = true then
	sFile[1] = LOC & "Expired_Comms_" & FILEDATE & ".txt"
	FileOpen sFile[1], StreamCreate, hnd[1]
	If SysError Then
		Print "Failed to open file", sFile[1]
		exit method
	EndIf
	fileprint hnd[1], "CustAccountNo", "ComProbCode", \
	"ProbDescrip", "ProbJCL", "ProbDefStatus", "ProbNoProcess", "ProbSuspend", \
	"ComDate", "ComTime", \
	"ComActionDate", "ComActionTime", "ComEnteredBy", \
	"CustEndDate", "CustStatus"
end if

|*************************************************************************************|




|*****************************************************************************************|

print "Start: " & Now

vtCheckPoint[1] = Now

|*****************************************************************************************|

vdCheckDate = DmyAdd(Today, -90)

ppmessage "Scanning for Open Comments ...",0

|*****************************************************************************************|

| Added as part of task Ref: 02493 - ARC, 14-06-2006
| Stop processing of codes flagged as ProbNoProcess
Subtable ProbCode
	SetIndex xgProbCode
	FirstRecord
	While SysError = 0
		nCount +=1
		ppAddArrayEntry ProbCodeCode, aCode, nCode, idx
		aCode[idx][3] = ProbActTime
		aCode[idx][2] = ProbNoProcess
		if nCount mod 500 = 0 then
			ppMessage "Get ProbCode values ... " & nCount, 0
		end if
		NextRecord
	End While
End Subtable

|*****************************************************************************************|

vtCheckPoint[2] = Now

subtable Comms
	BlankIndex qgCommsCheck
	SetIndex xgComStatus

	|CCW - 7-4-2009 - sorting out expired and incorrect status comments.
	nCount = 0
	FindRecord eq, 2
	while ComStatus = 2 and SysError = 0
		nCount += 1
		MarkIndex qgCommsCheck			| Query index changed 14/09/2010 IBM - Task ref: 13339
		if nCount mod 500 = 0 then 
			ppMessage "Marking Comments to Check ... " & nCount, 0
		end if
		NextRecord
	end while

|*****************************************************************************************|

vtCheckPoint[3] = Now
	
	SetIndex qgCommsCheck				| Query index changed 14/09/2010 IBM - Task ref: 13339
	FirstRecord
	while SysError = 0
		vnaTemp[2] +=1
		if ComActionDate = '' then
			ComActionDate = Today
			ReplaceRecord
		end if
		if ComActionTime = '' then
			ComActionTime = Now   |Ref: 12346 was ComActionDate
			ReplaceRecord
		end if
		
		|Count expired open comments...
		if ComActionDate < vdCheckDate then
			vnaTemp[3] +=1
			
			if vlReport = true then
				vcAccount = Lookup(CustAccountNo)
				fileprint hnd[1], vcAccount, ComProbCode, \
				Lookup(ProbDescrip, ComProbCode, xgProbCode), Lookup(ProbJCL, ComProbCode, xgProbCode), Lookup(ProbDefStatus, ComProbCode, xgProbCode), Lookup(ProbNoProcess, ComProbCode, xgProbCode), Lookup(ProbSuspend, ComProbCode, xgProbCode), \
				ComDate, ComTime, \
				ComActionDate, ComActionTime, ComEnteredBy, \
				Lookup(CustEndDate, vcAccount, xgCustAccountNo), Lookup(CustStatus, vcAccount, xgCustAccountNo)
			end if
			
			switch ComProbCode
				|CCW - 17-02-2010 - task: 12285 - added SP0158 & BC0158
				case "MP0005", "SP0156", "BC0192", "GN0110", "PW0014", "SP0000", "BC0156", "SP0113", \
						"SP0158", "BC0158"
					vnExpired +=1
					ComStatus = 7
					ReplaceRecord
			end switch
		end if

|		if ProbDefStatus = 1 then - Code deleted 30/11/2012 task ref: 16602 - IBM 

		|Modified - GK - 26-03-2007 - Task Ref: 04230...
		if (vnaTemp[2] mod 500) = 0 then
			ppmessage "Scanning for Open Comments ... " & vnaTemp[1] & " records selected... " & \
			"\nOpen Comments Processed: " & vnaTemp[2] & \
			"\nExpired Open Comments: " & vnaTemp[3], 0
		end if
		
		NextRecord
	end while

|*****************************************************************************************|

vtCheckPoint[4] = Now
	
	vnatemp = 0
	BlankIndex qgCommsToDo
	SetIndex xgComStatus
	FindRecord eq, 2
	while ComStatus=2 and SysError = 0
		vnaTemp[2] +=1

		|Count expired open comments...
		if ComActionDate < vdCheckDate then
			vnaTemp[3] +=1
		end if
		|CCW - 02-03-2010 - Task:11798 - Delay comments until the time specified in the ProbCode Database
		ppAddArrayEntry ComProbCode, aCode, nCode, idx |Added as part of task Ref: 02493 - ARC, 14-06-2006
		vtTemp = aCode[idx][3]
		if ComActionTime < vtTemp then
			ComActionTime = vtTemp
			ReplaceRecord
		end if
		
		|YL-21/03/17 certain comment codes are in open-internal, but no code to process them
		if (ComProbCode = "GN0001", "GN0089", "GN0560", "GS0000", "PW0411") then
			|don't index	, they should be put into different status!!
			vnaTemp[4] +=1
		|if (ComActionDate = vdCheckDate to (Today - 1)) or ComActionDate = Today and ComActionTime < Now then
		elseif (ComActionDate = vdCheckDate to (Today - 1)) or (ComActionDate = Today and ComActionTime < Now) then
			if aCode[idx][2] = 0 then
				MarkIndex qgCommsToDo
				vnaTemp[1] += 1
			end if
		end if
		|Modified - GK - 26-03-2007 - Task Ref: 04230...
		if (vnaTemp[2] mod 500) = 0 then
			ppmessage "Scanning for Open Comments ... " & vnaTemp[1] & " records selected... " & \
			"\nOpen Comments Processed: " & vnaTemp[2] & \
			"\nExpired Open Comments: " & vnaTemp[3], 0
		end if
		
		NextRecord
	end while

|*****************************************************************************************|

vtCheckPoint[5] = Now

	SetIndex qgCommsToDo
	FirstRecord

	while SysError = 0
		vlProcessed = False
		vcCommandID = ""
		
		Block 						|	Do not remove - MM

		if (ticker mod 500) = 0 then
			ppMessage "Auto1 .... processing ... " & ticker, 0
		end if
		ticker += 1
		
		vlCustbillingGroup = CustBillingGroup
		vcAccount = CustAccountNo
		s_CustSrvLevel = CustServiceLvl
		|07/08/2012 MP Task Ref: 16147
		vcSal = CustInvTitle&" "&CustInvSurname
		|vcSal = CustContTitle&" "&CustContSurname
		| 27-10-2006 - DRB - Task Ref. 03419
		if CustBillingGroup = 2, 4 or CustCashBack = "B" then
			|Ref. 03818 - Steve Harman - 04/01/2007 - Match first line of address with the salutation
			|07/08/2012 MP Task Ref: 16174 reinstated CustInv
			vmAddressee = CustInvTitle & " " & CustInvFirstname & " " & CustInvSurname & Chr(20)
			|vmAddressee = CustContTitle & " " & CustContFirstnam & " " & CustContSurname & Chr(20)
			if CustName & Chr(20) <> vmAddressee then vmAddressee &= CustName & Chr(20)
			if CustInvAdd1 > "" then vmAddressee &= CustInvAdd1 & Chr(20)
			if CustInvAdd2 > "" then vmAddressee &= CustInvAdd2 & Chr(20)
			if CustInvAdd3 > "" then vmAddressee &= CustInvAdd3 & Chr(20)
			if CustInvAdd4 > "" then vmAddressee &= CustInvAdd4 & Chr(20)
			|07/08/2012 MP Task Ref: 16174
			If CustInvAdd1 = "" or CustInvAdd2 = "" or CustInvAdd3 = "" or CustInvAdd4 = "" Then
				if CustInvCounty > "" then vmAddressee &= CustInvCounty&Chr(20)
			End if
			if CustInvPostCode > "" then vmAddressee &= CustInvPostCode
		else
			vmAddressee = CustName & Chr(20)
			if CustInvAdd1 > "" then vmAddressee &= CustInvAdd1 & Chr(20)
			if CustInvAdd2 > "" then vmAddressee &= CustInvAdd2 & Chr(20)
			if CustInvAdd3 > "" then vmAddressee &= CustInvAdd3 & Chr(20)
			if CustInvAdd4 > "" then vmAddressee &= CustInvAdd4 & Chr(20)
			if CustInvCounty > "" then vmAddressee &= CustInvCounty & Chr(20)
			if CustInvPostCode > "" then vmAddressee &= CustInvPostCode
		end if

		vcComUniqueSys	= ComUniqueSys
		vcLetterID		= ComProbCode
		vcProbCode		= ComProbCode
		vcComCLI		= ComCLIService
		|Added - GK - 18-12-2006 - Task Ref: 03774...
		vnComCLIUnique	= ComCLIUniqueSys  
		vcComDetails	= ComDetails
		vmComDetails	= ComDetails
		vdComActionDate = ComActionDate
		vdComDate		= ComDate
		vcAdd			= ComAdditional1, ComAdditional2, ComAdditional3, ComAdditional4, ComAdditional5, ComAdditional6, ComAdditional7,\
		 				  ComAdditional8, ComAdditional9, ComAdditional10
		vcComDIP		= ComDIP	|Ref: 17764, NayeemSany, 18/09/2013 - Added, ComDIP now used to record bounceback email details
		
		|Added - GK - 10-08-2012 - Task Ref: 12182...
		vcComPriority	= ComPriority
		vcComEnteredBy	= ComEnteredBy
		
		PrinterID		= 0
		vcCategory		= ""		| No default category
		vn				= 0
		vlCPS			= 0

|*****************************************************************************************|
		
		switch ComProbCode
			|Femto disconnection by Kaustuv 
			Case "MP0972"
			
			default
				vlProcessed = False

		end switch

|*****************************************************************************************|
		
		if vlProcessed then
			| C webb 17/05/11 - wrapped lpPrintLetter in if statement
			|Ref: 17764, NayeemSany, 20/09/2013 - Added 50250 & 50252
			|02/01/2014 MP Task ref: 18375
			|*
			If Not (ComProbCode = "SP0196", "SP0197", "50250", "50252", "56000", "50230") Then
				lpPrintLetter
			else
				ppEmptyBookmarkList aBks, nBks
			End If
			*|

			ComStatus = 1
			ComCompleteBy = "SYSTEM"
			ComCompleteDate = Today
			|Added - GK - 23-03-2010 - Task Ref: 12161 - added comment complete time...
			ComCompleteTime = Now
			ReplaceRecord
			UnmarkIndex qgCommsToDo
						
			switch ComProbCode
				case "SP0000"

				default
				
			end switch								
		end if

|*****************************************************************************************|
	
		End Block
		
		|PrintDevice "None"
		
		NextRecord
	end while
end subtable

vtCheckPoint[6] = Now

ppMessage "", 0

FileClose hnd[1]
FileCloseAll

|*****************************************************************************************|

ppSendEQMail "Bill", "gkaufman@uwdc.co.uk", "", "", "Allcoms Comment numbers to process", "Open Comments to checked: " & vnaTemp[2] & \
		lwCrLf & "Expired Open Comments: " & vnaTemp[3] & " ... changed to Expired - ComStatus = 7: " & vnExpired & lwCrLf & "Comments marked to query index: " & vnaTemp[1] & \
		lwCrLf & "non-process comment codes: " & vnaTemp[4], "", ""

print "Ended: " & Now

|*****************************************************************************************|

print "Check Point 1: " & vtCheckPoint[1]
print "Check Point 2: " & vtCheckPoint[2]
print "Check Point 3: " & vtCheckPoint[3]
print "Check Point 4: " & vtCheckPoint[4]
print "Check Point 5: " & vtCheckPoint[5]
print "Check Point 6: " & vtCheckPoint[6]

|*****************************************************************************************|

Exit Method

|*****************************************************************************************|

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	14-03-2017
Last Modified:	21-03-2017
Request ID:		ED17-23
Requested by:	Charles Wigoder
Notes:			Express Day 2017 Customer notification flagging...
			
***********************************************************************|

number a, b, c, d, e, f, g
string vcTemp, vcBenefit
handle hnd[1]
string sFile[1]

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*************************************************************************************|
sFile[1] = LOC & "ED2017_Letters_" & FILEDATE & ".txt"
FileOpen sFile[1], StreamCreate, hnd[1]
If SysError Then
	Print "Failed to open file", sFile[1]
	exit method
EndIf
|fileprint hnd[1], "CustAccountNo", "Flags"
fileprint hnd[1], "CustAccountNo", \
"PS+MS", "LLU BB", "LLX BB", "CBC", "DG + NO GS", \
"BEN - GT & DG", "BEN TYPE", "AVIOS - DG + GT", "GS - DG + GT", "IS - DG + GS", \
"AVIOS - NON DG", "PAPER BILLS", "HP SERVICE", "AFTER ED2017"

|*************************************************************************************|

subtable Customer
	SetIndex xgCustBilGrpAccN
	FindRecord eq, 3
	while SysError = 0 and CustBillingGroup = 3
		a+=1
		if CustEndDate = '' then

			b+=1
			vcTemp = "NNNNNNNNNNNNNN"
			vcBenefit = ""

			|Flag account if entered after ED2017...
			if Lookup(CnxVersion, CustAccountNo, xgCnxAccountNo) >= 5630 then
				Mid(vcTemp, 14, 1) = "Y"
			else
				|Flag account is the Customer has applied for a HP or BB service since 01-03-2017...
				if (CustDateEntered >= '01-03-2017' and \
				(Mid(Lookup(CnxInitServices, CustAccountNo, xgCnxAccountNo), 1, 1) <> "0" or Mid(Lookup(CnxInitServices, CustAccountNo, xgCnxAccountNo), 5, 1) <> "0")) then
					Mid(vcTemp, 13, 1) = "Y"
				end if
			end if
			
			if Mid(vcTemp, 14, 1) <> "Y" then
				subtable CLI
					SetIndex xcCLIServiceType
					FirstRecord
					while SysError = 0
						if CLIEndDate = '' then
							|Mobile Saver and Peak Saver...
							if (CLIServiceType = "01", "05") and (CLIServiceLvl contains ".MTM.") > 0 and (CLIServiceLvl contains ".M1") > 0 then
								Mid(vcTemp, 1, 1) = "Y"
							end if
							if (CLIServiceType = "01", "05") and (CLIServiceLvl contains ".IP") = 0 then
								subtable CLIOpts
									SetIndex xcCLIRMOptId
									FirstRecord
									while SysError = 0
										if CLIRMEndDate = '' then
											|LLU Customer...
											if CLIRMOptID = "05I001" then
												Mid(vcTemp, 2, 1) = "Y"
											end if
											|LLX Customer...
											if CLIRMOptID = "05I002" then
												Mid(vcTemp, 3, 1) = "Y"
											end if
											|HP Customer...
											if Left(CLIRMOptID, 3) = "010", "050" then
												Mid(vcTemp, 13, 1) = "Y"
											end if
										end if
										NextRecord
									end while
								end subtable
							end if
						end if
						NextRecord
					end while
				end subtable
				
				|CashBack card holders...
				if Mid(CustServices, 15, 1) <> "0", "" then
					Mid(vcTemp, 4, 1) = "Y"
					|Double Gold and does NOT have a Gourmet Card...
					if (CustServiceLvl contains ".GC2.", ".GT2.") > 0 and (CustServiceLvl contains ".CGS.") = 0 then
						Mid(vcTemp, 5, 1) = "Y"
					end if
				end if
				
				|Receiving an Extra benefit...
				if (CustServiceLvl contains ".BEN") > 0 then
					Mid(vcTemp, 6, 1) = "Y"
					if (CustServiceLvl contains ".CGS.") > 0 then
						|Gourmet Society...
						vcBenefit = "a free Gourmet Society Discount Card"
						Mid(vcTemp, 7, 1) = "G"
						Mid(vcTemp, 9, 1) = "Y"
					elseif (CustServiceLvl contains ".CAV.") > 0 then
						|Avios...
						vcBenefit = "up to 2,000 free Avios each year"
						Mid(vcTemp, 7, 1) = "A"
						Mid(vcTemp, 8, 1) = "Y"
					elseif (CustServiceLvl contains ".CIS.") > 0 then
						|International Saver...
						vcBenefit = "250 minutes of free International calls"
						Mid(vcTemp, 7, 1) = "I"
						Mid(vcTemp, 10, 1) = "Y"
					elseif (CustServiceLvl contains ".CDB.") > 0 then
						|Discounted Broadband...
						vcBenefit = "a discount of £2.25 per month on your Broadband service"
						Mid(vcTemp, 7, 1) = "B"
					else
						|Error...
						switch Lookup(Ben_Type, CustAccountNo, xgBen_AccountNo)
							case "CDB"
								|Discounted Broadband...
								vcBenefit = "a discount of £2.25 per month on your Broadband service"
								Mid(vcTemp, 7, 1) = "B"
							case "CAV"
								|Avios...
								vcBenefit = "up to 2,000 free Avios each year"
								Mid(vcTemp, 7, 1) = "A"
								Mid(vcTemp, 8, 1) = "Y"
							case "CGS"
								|Gourmet Society...
								vcBenefit = "a free Gourmet Society Discount Card"
								Mid(vcTemp, 7, 1) = "G"
								Mid(vcTemp, 9, 1) = "Y"
							case "CIS"
								|International Saver...
								vcBenefit = "250 minutes of free International calls"
								Mid(vcTemp, 7, 1) = "I"
								Mid(vcTemp, 10, 1) = "Y"
							default
								|Error...
								vcBenefit = "Error!"
								Mid(vcTemp, 7, 1) = "X"
						end switch
					end if
				end if
				
				|Non-GoldTalk with Avios...
				if (CustServiceLvl contains ".BEN") = 0 and (CustServiceLvl contains ".CAV.") > 0 then
					Mid(vcTemp, 11, 1) = "Y"
				end if
				
				|Paper bills...
				if (CustBillDelivery and 8) = 8 then
				else
					Mid(vcTemp, 12, 1) = "Y"
				end if
			end if
			
			|No flags set...
			if vcTemp = "NNNNNNNNNNNNNN" then
				c+=1
			|Only paper bill notification...
			elseif vcTemp = "NNNNNNNNNNNYNN" then
				g+=1
			else
				if Mid(vcTemp, 12, 1) = "Y" then
					|Flagged as paper billing...
					d+=1
				else
					|Flagged as paperless billing...
					e+=1
				end if
				|fileprint hnd[1], CustAccountNo, vcTemp
				fileprint hnd[1], CustAccountNo, \
				Mid(vcTemp, 1, 1), Mid(vcTemp, 2, 1), Mid(vcTemp, 3, 1), Mid(vcTemp, 4, 1), Mid(vcTemp, 5, 1), \
				Mid(vcTemp, 6, 1), vcBenefit, Mid(vcTemp, 8, 1), Mid(vcTemp, 9, 1), Mid(vcTemp, 10, 1), \
				Mid(vcTemp, 11, 1), Mid(vcTemp, 12, 1), Mid(vcTemp, 13, 1), Mid(vcTemp, 14, 1)
			end if
			
			|Flagged as paper notification only and has Value energy...
			if vcTemp = "NNNNNNNNNNNYNN" and (CustServiceLvl contains ".GE0") > 0 and Mid(CustConnServices, 10, 2) <> "00" then
				f+=1
			|Flagged as email notification only and has Value energy...
			elseif vcTemp = "NNNNNNNNNNNNNN" and (CustServiceLvl contains ".GE0") > 0 and Mid(CustConnServices, 10, 2) <> "00" then
				f+=1
			end if

		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e & " ... " & f & " ... " & g, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e & " ... " & f & " ... " & g

ppMessage "", 0

*|

|========================================================================================================================

|*

Number vnValue, vnLoop
String vsValue[1][4]
number vnStart, vnLength

memo s, sList

lpGetPropertyValueList 23, vsValue, vnValue
|ArraySort vsValue, 2, 1
ArraySort vsValue, 1, 2
For vnLoop = 1 To vnValue
	|print vsValue[vnLoop][1] &","& vsValue[vnLoop][2] &","& vsValue[vnLoop][3] &","& vsValue[vnLoop][4]
	|ListAppend ExContractType, vsValue[vnLoop][2]
	|if Left(vsValue[vnLoop][1], 2) = ".W" then
	if (vsValue[vnLoop][3] contains "03") > 0 then
		sList &= "/" & vsValue[vnLoop][1] & " : " & vsValue[vnLoop][2]
	end if
Next

Repeat
      s = PickList(sList , False)
Until SysReply <> -1

|*

				|Get outgoing part of Customer postcode...
				Search vcCustPostCode, "* ", vnStart, vnLength
				vcPostCodeOut = Mid(vcCustPostCode, vnStart, (vnLength - 1))
				vcPostCodeOut = Left(vcPostCodeOut, 2)
				Remove vcPostCodeOut, "1234567890*#"


*|

Search s, "* :", vnStart, vnLength
s = Mid(s, vnStart, (vnLength - 1))
Remove s, ".:"
Alert s, SysReply


|*****************************************************************************************|
Procedure lpGetPropertyValueList Number nPropertyID, String aData[][], Number nData
	Number nActualSize, cx, cy
	
	ppClearArray aData, nData
	
	ArrayGetDimensions aData, cx, cy
	
	nActualSize	= 1000
	
	ArraySetDimensions 0, aData, nActualSize, cy
	
	SubTable PropVal
		SetIndex xgPVPropertyID
		
		FindRecord Eq, nPropertyID
		While Not SysError And nPropertyID = PVPropertyID
			nData	+= 1
			If nActualSize < nData Then
				nActualSize	+= 1000
				ArraySetDimensions 1, aData, nActualSize, cy
			EndIf
			
			aData[nData][1]	= PVUniqueID
			aData[nData][2]	= PVValue
			aData[nData][3]	= PVDescription
			aData[nData][4]	= PVAdditional
			
			
			NextRecord
		EndWhile
	EndSubTable
	ArraySetDimensions 1, aData, nData, cy
	ArraySort aData
EndProcedure

|*****************************************************************************************|

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	23-02-2017
Last Modified:	23-02-2017
Request ID:		BIM-388
Requested by:	Charles Wigoder
Notes:			Report over all Customers that are protected with TX 
				flags and show their connected services... 
			
***********************************************************************|

number a, b, c, d, e
logical vlHP, vlNGN, vlMob, vlBB, vlGas, vlElec, vlCBC
logical vlMax, vlGT, vlSEPaid
string vcPPM, vcTXFlag
handle hnd[1]
string sFile[1]
number nCore

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0


|*************************************************************************************|
sFile[1] = LOC & "TX_Flagged_Accounts_" & FILEDATE & ".txt"
FileOpen sFile[1], StreamCreate, hnd[1]
If SysError Then
	Print "Failed to open file", sFile[1]
	exit method
EndIf
fileprint hnd[1], "CustAccountNo", "CustName", "CustLiveDate", "CustEndDate", "CustServiceLvl", \
"CustDateEntered", "CustEnteredBy", \
"HP?", "NGN?", "Mob?", "BB?", "Gas?", "Elec?", "CBC?", \
"Core_Services", "ValueMax?", "GoldTalk?", "PPM?", "TX_Flag", "SEPaid?"

|*************************************************************************************|


subtable Customer
	SetIndex xgCustBilGrpAccN
	FindRecord eq, 3
	while SysError = 0 and CustBillingGroup = 3
		a+=1
		if (CustServiceLvl contains ".TX") > 0 then
			|if Mid(CustConnServices, 3, 1) <> "0" then
				b+=1
				
				|Check and count DEAD flagged accounts...
				if CustEndDate <> '' then
					c+=1
				end if
				
				vlHP = false
				vlNGN = false
				vlMob = false
				vlBB = false
				vlGas = false
				vlElec = false
				vlCBC = false
				vcPPM = "N"
				nCore = 0
				vlMax = false
				vlGT = false
				vcTXFlag = ""
				vlSEPaid = false

				if CustLiveDate <> '' and CustEndDate = '' and CustLiveDate <> CustEndDate then
					d+=1
					|Work out which services are live...
					subtable CLI
						SetIndex xcCLIServiceType
						FirstRecord
						while SysError = 0
							|Select services that went live and were live within the date range...
							if (CLIEndDate <> CLILiveDate) and CLILiveDate <> '' and CLIEndDate = '' then
								switch CLIServiceType
									case "01"
										vlHP = true
										if (CLIServiceLvl contains ".SE") > 0 then
											vlSEPaid = true
										end if
									case "02"
										vlNGN = true
									case "03"
										vlMob = true
										|Check for ValueMax...
										if (CLIServiceLvl contains ".TN.", ".TT.") > 0 and (CLIServiceLvl contains ".BB") > 0 and \
										(CLIServiceLvl contains ".ZY") = 0 then
											vlMax = true
										end if
									case "04"
										vlBB = true
									case "05"
										vlHP = true
										vlBB = true
										if (CLIServiceLvl contains ".SE") > 0 then
											vlSEPaid = true
										end if
									case "10"
										if (CLIServiceLvl contains ".UPP") > 0 then
											vcPPM = "Y"
										end if
										vlGas = true
									case "11"
										if (CLIServiceLvl contains ".UPP") > 0 then
											vcPPM = "Y"
										end if
										vlElec = true
									case "15"
										vlCBC = true
								end switch
							end if
							NextRecord
						end while
					end subtable
					
					nCore = vlHP + vlBB + vlMob + vlGas + vlElec
					
					if (CustServiceLvl contains ".GT2") > 0 then
						e+=1
						vlGT = true
					else
						vlGT = false
					end if
					
					if (CustServiceLvl contains ".TX2") > 0 then
						vcTXFlag = "TX2"
					else
						vcTXFlag = "TX1"
					end if

					fileprint hnd[1], CustAccountNo, CustName, CustLiveDate, CustEndDate, CustServiceLvl, \
					CustDateEntered, CustEnteredBy, \
					vlHP, vlNGN, vlMob, vlBB, vlGas, vlElec, vlCBC, \
					nCore, vlMax, vlGT, vcPPM, vcTXFlag, vlSEPaid
				end if
				
			|end if
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	23-02-2017
Last Modified:	09-05-2017
Request ID:		BIM-384
Requested by:	David Baxter
Notes:			Data request from KPMG for the financial audit...
			
***********************************************************************|

number a, b, c, d, e
logical vlPureSale
handle hnd[1]
string sFile[1]

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*************************************************************************************|
sFile[1] = LOC & "KPMG_Accounts_" & FILEDATE & ".txt"
FileOpen sFile[1], StreamCreate, hnd[1]
If SysError Then
	Print "Failed to open file", sFile[1]
	exit method
EndIf
fileprint hnd[1], "Account", "DateEntered"

|*************************************************************************************|

subtable Customer
	SetIndex xgCustDateEntrd
	|*
	FindRecord ge, '01-04-2016'
	while SysError = 0 and CustDateEntered <= '31-03-2017'
	*|
	FindRecord ge, '01-04-2017'
	while SysError = 0 and CustDateEntered <= '31-03-2018'
		a+=1
		if CustLiveDate <> CustEndDate and (CustBillingGroup = 3, 4) then
			b+=1
			fileprint hnd[1], CustAccountNo, CustDateEntered
			|*
			ppPureSale Today, vlPureSale
			if vlPureSale = true then
				c+=1
				fileprint hnd[1], CustAccountNo, CustDateEntered
			end if
			*|
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if

		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	10-02-2017
Last Modified:	10-02-2017
Request ID:		FIN-xxx
Requested by:	David Baxter / Nick Shoenfeld
Notes:			Credit and debit category and description wizard...
			
***********************************************************************|

string aValue[1][30]
number nValue, ind
int i

String vsPickCode
memo vmChoice, vmList

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*****************************************************************|
|Create a unique array of credit / debit categories...
subtable PickCode
	SetIndex xgPickCode
	FindRecord ge, "A_"
	while SysError = 0 and Left(PickCodeCode, 2) = "A_"
		ppAddArrayEntry PickCodePromo, aValue, nValue, ind
		aValue[ind][2] += 1
		NextRecord
	end while
end subtable
|*****************************************************************|
|Turn the credit / debit categories into a pick list...
For i = 1 To nValue
	vmList &= "/" & aValue[i][1]
Next
|*****************************************************************|
|Present the category pick list...
PopupSize ,,20
PopupTitle "Choose category"
Repeat
      vmChoice = PickList(vmList , False)
Until SysReply <> -1
|*****************************************************************|
|Present the sub-category pick list...
PopupSize ,,50
PopupTitle "Choose a credit / debit description"
PopupFlags 13
PickFields PickCodeDesc, PickCodeCode, PickSpareN1
PickCaptions "Description", "Finance Code", "VAT rate" 
PickColumnWidths 30,10,10
vsPickCode = PickRange(PickCodeCode,,xgPickCode,"A_" & Left(vmChoice, 1),"A_" & Left(vmChoice, 1) & "z")
|*****************************************************************|
|Display results...
print vsPickCode
print Lookup(PickCodeDesc, vsPickCode, xgPickCode)
print Lookup(PickSpareN1, vsPickCode, xgPickCode)
print Lookup(PickSpareC1, vsPickCode, xgPickCode)
|*****************************************************************|

*|

|========================================================================================================================

|*

number a, b, c, d, e
logical vlUpdate

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

vlUpdate = false

subtable Comms
	SetIndex xgComProbCode
	FindRecord ge, "50000", '01-12-2016'
	while SysError = 0 and ComDate >= '01-12-2016' and ComDate <= Today
		a+=1
		
		if ComAdditional10 <> "" then
			b+=1
			print ComProbCode  & "," & ComAdditional10 & "," & ComAdditional9 & "," & ComDate & "," & Lookup(CustAccountNo)
			if ComAdditional9 <> "" then
				c+=1
			end if
			ComAdditional9 = ""
			ComAdditional10 = ""
			if vlUpdate = true then
				d+=1
				ReplaceRecord
			end if
		end if
		
		if a mod 10 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e & " " & ComDate, 0
		end if
		
		NextRecord
	end while

end subtable

FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	02-02-2017
Last Modified:	14-08-2017
Request ID:		BIM-341 / BIM-614
Requested by:	Justin Bozzino
Notes:			Create a report to monitor the engagement of our 
				Home Move Customers that are "Occupier 1 Moves". 
				We will then be able to measure the success of the 
				"Chocolates" trial...
			
***********************************************************************|

number a, b, c, d, e
handle hnd[1]
string sFile[1]
string vcAccount, vcTemp[10], vcStatus
date vdDate[1]
logical vlFound
date vdGN0001, vdGN0004, vdGN0008, vdGN0009, vdPW0730, vdPW0020, vdGN0077, vdHM0012
string vcContact, vcChocs, vcProperty
number vnContactDays, vnDebt, vnLive, vnWentLive
logical vlPPM
date vdChocs
string vcAcorn_1, vcAcorn_2, vcAcorn_3, vcAcorn_4
string vcHMEnteredBy, vcHMC1Account

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*************************************************************************************|
sFile[1] = LOC & "HM0002-Engagement_" & FILEDATE & ".txt"
FileOpen sFile[1], StreamCreate, hnd[1]
If SysError Then
	Print "Failed to open file", sFile[1]
	exit method
EndIf
|FileDelimiters hnd[1],,""
fileprint hnd[1], "Account", "CustName", "CustOutstanding", "CustEnteredBy", \
"CustDateEntered", "CustLiveDate", "CustEndDate", \
"CustStatus", "CustBillingGroup", "Qty Core Services", \
"ComDate", "Contact?", "FirstContactDays", "Chocs?", "Chocs Sent", \
"GN0001?", "GN0004?", "GN0008?", "GN0009?", "PW0730?", "PW0020?", "GN0077?", "HM0012?", \
"Property", "Debt?", "DaysLive", "WentLive?", "Status", "PPM?", \
"Acorn Number", "Acorn Description", "Acorn Sub Cat 1", "Acorn Sub Cat 2", \
"HM Entered By"

|*************************************************************************************|

subtable Comms
	SetIndex xgComProbCode
	FindRecord ge, "HM0002", '01-11-2016'
	while SysError = 0 and ComProbCode = "HM0002"
		a+=1
		if ComAdditional5 = "Occupier 1 Move" and Lookup(CustDateEntered) > DmyAdd(ComDate, -30) and Lookup(CustLiveDate) <> '' and Lookup(CustEndDate) <> Lookup(CustLiveDate) then
			b+=1
			vcAccount = Lookup(CustAccountNo)
			vdDate[1] = ComDate
			vdGN0001 = ''
			vdGN0004 = ''
			vdGN0008 = ''
			vdGN0009 = ''
			vdPW0730 = ''
			vdPW0020 = ''
			vdGN0077 = ''
			vdHM0012 = ''
			vcContact = ""
			vnContactDays = 0
			vcChocs = ""
			vdChocs = ''
			vcProperty = ""
			vnDebt = 0
			vnLive = 0
			vnWentLive = 0
			vcStatus = ""
			vlPPM = false
			
			vcAcorn_1 = ""
			vcAcorn_2 = ""
			vcAcorn_3 = ""
			vcAcorn_4 = ""
			
			vcHMEnteredBy = ""
			vcHMC1Account = ComAdditional6
			
			switch UpperCase(ComAdditional10)
				case "CHOCOLATES"
					vcChocs = "CHOCOLATES"
					vdChocs  = ComAdditional9
				case "NO CHOCS"
					vcChocs = "NO CHOCS"
				default
					vcChocs = "PRE-CHOCS"
			end switch
			
			subtable Customer
				SetIndex xgCustAccountNo
				FindRecord eq, vcAccount
				if SysError = 0 then
					c+=1

					|Get property details...
					if (CustServiceLvl contains ".LRO") > 0 then
						vcProperty = "Owner"
					elseif (CustServiceLvl contains ".LRT", ".LRE", ".LRP") > 0 then
						vcProperty = "Tenant"
					elseif (CustServiceLvl contains ".LRU") > 0 then
						vcProperty = "Unknown"
					else
						vcProperty = "Not flagged"
					end if
					
					if CustOutstanding > 0 then
						vnDebt = 1
					else
						vnDebt = 0
					end if
					
					if (CustLiveDate = '' and CustEndDate = '') or (CustLiveDate = CustEndDate) then
						vnLive = 0
						vcStatus = "EMPTY"
					elseif CustEndDate = '' then
						vcStatus = "LIVE"
						vnLive = Today - CustLiveDate
						|*
						if CustLiveDate < vdDate[1] then
							vnLive = Today - vdDate[1]
						else
							vnLive = Today - CustLiveDate
						end if
						*|
					else
						vcStatus = "DEAD"
						vnLive = CustEndDate - CustLiveDate
						|*
						if CustLiveDate < vdDate[1] then
							vnLive = CustEndDate - vdDate[1]
						else
							vnLive = CustEndDate - CustLiveDate
						end if
						*|
					end if
					
					if CustLiveDate <> '' and CustLiveDate <> CustEndDate then
						vnWentLive = 1
					else
						vnWentLive = 0
					end if
					
					subtable Comms
						SetIndex xcComDateTime
						FindRecord le, vdDate[1] - 1
						while SysError = 0
							|*
							if vcAccount = "9288343" then
								print ComProbCode &","& ComDate
							end if
							*|
							switch ComProbCode
								|*
								case "50000"		|Welcome letter
									if UpperCase(ComAdditional10) = "CHOCOLATES" then
										vcChocs = "YES"
									else
										vcChocs = "NO"
									end if
								*|
								case "GN0001"		|General
									if (ComDate - vdDate[1]) < vnContactDays or vnContactDays = 0 then
										vnContactDays = (ComDate - vdDate[1])
										vdGN0001 = ComDate
									end if
								case "GN0004"		|Edit / add name
									if (ComDate - vdDate[1]) < vnContactDays or vnContactDays = 0 then
										vnContactDays = (ComDate - vdDate[1])
										vdGN0004 = ComDate
									end if
								case "GN0008"		|Edit / add contact details
									if (ComDate - vdDate[1]) < vnContactDays or vnContactDays = 0 then
										vnContactDays = (ComDate - vdDate[1])
										vdGN0008 = ComDate
									end if
								case "GN0009"		|DD set-up
									if vdGN0009 = '' then
										vdGN0009 = ComDate
										if (ComDate - vdDate[1]) < vnContactDays or vnContactDays = 0 then
											vnContactDays = (ComDate - vdDate[1])
										end if
									end if
								case "PW0730"		|Add OMR
									if (ComDate - vdDate[1]) < vnContactDays or vnContactDays = 0 then
										vnContactDays = (ComDate - vdDate[1])
										vdPW0730 = ComDate
									end if
								case "PW0020"		|Set-up Budget Plan
									if vdPW0020 = '' then
										vdPW0020 = ComDate
										if (ComDate - vdDate[1]) < vnContactDays or vnContactDays = 0 then
											vnContactDays = (ComDate - vdDate[1])
										end if
									end if
								case "GN0077", "FN0005", "GN0020"		|Take a card payment
									if (ComDate - vdDate[1]) < vnContactDays or vnContactDays = 0 then
										vnContactDays = (ComDate - vdDate[1])
										vdGN0077 = ComDate
									end if
								case "HM0012"		|Account management - update new occupier details
									if (ComDate - vdDate[1]) < vnContactDays or vnContactDays = 0 then
										vnContactDays = (ComDate - vdDate[1])
										vdHM0012 = ComDate
									end if
							end switch
							PreviousRecord
						end while
					end subtable
					
					vlPPM = false
					subtable CLI
						SetIndex xcCLIServiceType
						FindRecord ge, "10"
						while SysError = 0 and (CLIServiceType = "10", "11")
							if (CLIServiceLvl contains ".UPP") > 0 then
								vlPPM = true
							end if
							NextRecord
						end while
					end subtable
					
				end if
			end subtable
			
			if vdGN0001 <> ''  or vdGN0004 <> '' or vdGN0008 <> '' or vdGN0009 <> '' or vdPW0730 <> '' or vdPW0020 <> '' or vdGN0077 <> '' or vdHM0012 <> '' then
				d+=1
				vcContact = "YES"
			else
				e+=1
				vcContact = "NO"
			end if
			
			lpGetPropertyAcorn vcAccount, vcAcorn_1, vcAcorn_2, vcAcorn_3, vcAcorn_4
			
			if UpperCase(ComEnteredBy) = "HOMEMOVE" then
				vcHMEnteredBy = Lookup(CnxHMCallTakerC1, vcHMC1Account, xgCnxHMAccountNo)
			else
				vcHMEnteredBy = ComEnteredBy
			end if
			
			fileprint hnd[1], vcAccount, Lookup(CustName, vcAccount, xgCustAccountNo), Lookup(CustOutstanding, vcAccount, xgCustAccountNo), Lookup(CustEnteredBy, vcAccount, xgCustAccountNo), \
			Lookup(CustDateEntered, vcAccount, xgCustAccountNo), Lookup(CustLiveDate, vcAccount, xgCustAccountNo), Lookup(CustEndDate, vcAccount, xgCustAccountNo), \
			Lookup(CustStatus, vcAccount, xgCustAccountNo), Lookup(CustBillingGroup, vcAccount, xgCustAccountNo), Lookup(CustCashBack, vcAccount, xgCustAccountNo), \
			ComDate, vcContact, vnContactDays, vcChocs, vdChocs, \
			vdGN0001, vdGN0004, vdGN0008, vdGN0009, vdPW0730, vdPW0020, vdGN0077, vdHM0012, \
			vcProperty, vnDebt, vnLive, vnWentLive, vcStatus, vlPPM, \
			vcAcorn_1, vcAcorn_3, vcAcorn_2, vcAcorn_4, \
			vcHMEnteredBy

		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if

		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

|*********************************************************************************************|

procedure lpGetPropertyAcorn string sAccount, string sAcorn_1, string sAcorn_2, string sAcorn_3, string sAcorn_4

	sAcorn_1 = ""
	sAcorn_2 = ""
	sAcorn_3 = ""
	sAcorn_4 = ""
	
	subtable Customer
		SetIndex xgCustAccountNo
		FindRecord eq, sAccount
		if SysError = 0 then
			|Get Acorn Reference...			
			ppCLIServiceLvlGet CustServiceLvl, ".AR", sAcorn_1
			sAcorn_1 = Right(sAcorn_1, 2)
			sAcorn_2 = Lookup(PVDescription, MakeKey(84, sAcorn_1), xgPVPropertyID)
			sAcorn_3 = Lookup(PVValue, MakeKey(84, sAcorn_1), xgPVPropertyID)
			sAcorn_4 = Lookup(PVAdditional, MakeKey(84, sAcorn_1), xgPVPropertyID)
		end if
	end subtable

end procedure

|*********************************************************************************************|

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	01-02-2017
Last Modified:	01-02-2017
Request ID:		FIN-205
Requested by:	Danny Shinder / Owen Hillebrand
Notes:			Send to file all Ledger entries for Danny to load 
				into MS SQL...
			
***********************************************************************|

number a, b, c, d, e
handle hnd[1]
string vcAccount, vcTemp[10], vcStatus
logical vlFound

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*************************************************************************************|
FileOpen LOC & "Ledger_Dump-DBA_" & FILEDATE & ".txt", StreamCreate, hnd[1]
If SysError Then
	Print "Failed to open file", LOC & "Ledger_Dump-DBA_" & FILEDATE & ".txt"
	exit method
EndIf
|FileDelimiters hnd[1],,""
fileprint hnd[1], "SLAccountNo", "CustName", "CustOutstanding", \
"LedDate", "LedType", "LedOurRef", "LedNetGP", "LedVATGP", "LedNetEP", "LedVATEP", "LedNetTP", "LedVATTP", \
"LedVATTotal", "LedNetTotal", "LedTotal", "LedFlag", \
"CustBillingGroup", "CustStatus"

|*************************************************************************************|

subtable Ledger
	SetIndex xgLedComUniqueSy
	FirstRecord
	while SysError = 0
		a+=1
		vcAccount = Lookup(SLAccountNo)
		
		fileprint hnd[1], vcAccount, Lookup(CustName, vcAccount, xgCustAccountNo), Lookup(CustOutstanding, vcAccount, xgCustAccountNo), \
		LedDate, LedType, LedOurRef, LedNetGP, LedVATGP, LedNetEP, LedVATEP, LedNetTP, LedVATTP, \
		LedVATTotal, LedNetTotal, LedTotal, LedFlag, \
		Lookup(CustBillingGroup, vcAccount, xgCustAccountNo), Lookup(CustStatus, vcAccount, xgCustAccountNo)
		
		if a mod 1000 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if

		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	31-01-2017
Last Modified:	31-01-2017
Request ID:		BIM-xxx
Requested by:	Andrew Lindsay
Notes:			Report over all £10 sign-up IDs that have taken a 
				tablet to see their debt situation...
			
***********************************************************************|


number a, b, c, d, e
handle hnd[1]
string vcAccount, vcTemp[10], vcStatus
logical vlFound

string aValue[1][30]
number nValue, ind
int i


DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*************************************************************************************|
FileOpen LOC & "Exec_10pound_Tablets_" & FILEDATE & ".txt", StreamCreate, hnd[1]
If SysError Then
	Print "Failed to open file", LOC & "Exec_10pound_Tablets_" & FILEDATE & ".txt"
	exit method
EndIf
|FileDelimiters hnd[1],,""
filePrint hnd[1], "ExecID", "ExStartDate", "ExEndDate", "ExTabOutstanding", "PLOutstanding", \
"Status", "ExDebtAgency", "ExDebtDate"
|*************************************************************************************|


subtable Execs
	SetIndex xgExStartDate
	FindRecord ge, '01-10-2016'
	while SysError = 0 and ExStartDate <= Today
		a+=1
		if ExStartupCost = "£10 Sign-up" and ExStartDate <> '' then
			b+=1
			if ExTabletStatus = 4 then
				c+=1
				if ExEndDate <> '' then
					d+=1
				end if
				if ExEndDate = '' then
					vcStatus = "LIVE"
				else
					vcStatus = "DEAD"
				end if
				filePrint hnd[1], ExID, ExStartDate, ExEndDate, ExTabOutstanding, Lookup(plOutstanding, ExID, xgplPartnerID), \
				vcStatus, ExDebtAgency, ExDebtDate
			end if
		end if
		NextRecord
	end while

		if a mod 100 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if

	NextRecord
end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e & " ... " & nValue

ppMessage "", 0

*|

|========================================================================================================================

|*

number a, b, c, d, e

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

subtable Customer
	SetIndex xgCustBilGrpAccN
	FindRecord eq, 3
	while SysError = 0 and CustBillingGroup = 3
		a+=1
		
		if (CustBillingGroup = 3 and CustDateEntered >= '04-04-2011' and (CustServiceLvl contains ".TX") > 0) or \
		(CustBillingGroup = 4 and CustDateEntered >= '01-04-2012') \
		and CustStatus <> "D", "E" then
			b+=1
			print CustAccountNo
			exit while
		end if

		if a mod 100 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if

		NextRecord
	end while
end subtable

FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	27-01-2017
Last Modified:	27-01-2017
Request ID:		BIM-340
Requested by:	Keith Nicholson
Notes:			Report over all "Book Later" GN9100 Daffodil Customers 
				for send out a reminder mailshot...
			
***********************************************************************|


number a, b, c, d, e
handle hnd[1]
string vcAccount, vcTemp[10], vcVan
logical vlFound

string aValue[1][30]
number nValue, ind
int i


DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*************************************************************************************|
FileOpen LOC & "Daffi-Book_Later_" & FILEDATE & ".txt", StreamCreate, hnd[1]
If SysError Then
	Print "Failed to open file", LOC & "Daffi-Book_Later_" & FILEDATE & ".txt"
	exit method
EndIf
FileDelimiters hnd[1],,""
filePrint hnd[1], "UserID", "Van_Number"
|*************************************************************************************|


subtable Comms
	SetIndex xgComProbCode
	FindRecord eq, "GN9100"
	while SysError = 0 and ComProbCode = "GN9100"
		a+=1
		if (ComStatus = 1, 2) and UpperCase(ComAdditional3) = "BOOK LATER" then
			b+=1
			|*
			if ComStatus  = 2 then
				print Lookup(CustAccountNo)
			end if
			*|
			vcAccount = Lookup(CustAccountNo)
			vcVan = ComAdditional5
			vlFound = false
			subtable Customer
				SetIndex xgCustAccountNo
				FindRecord eq, vcAccount
				if SysError = 0 then
					if CustLiveDate <> '' and CustEndDate = '' and (CustServiceLvl contains ".LE2") = 0 and (CustServiceLvl contains ".GE2") > 0 and \
					CustRating = 1 and CustOutstanding <= 0 and (CustServiceLvl contains ".LRO") > 0 and (CustInvEmail <> "" and Len(CustInvEmail) >= 8) and \
					(CustPayMethod <> "C", "X") and (LowerCase(CustName) Contains "new occupier") = 0 and (CustStatus <> "Q", "B", "D") then
						c+=1
						if ((Mid(CustConnServices, 1, 1) <> "0" and Mid(CustConnServices, 4, 1) <> "0") or Mid(CustConnServices, 5, 1) <> "0") and Mid(CustConnServices, 3, 1) <> "0" and \
						(Mid(CustConnServices, 10, 1) <> "0" or Mid(CustConnServices, 11, 1) <> "0") then
							d+=1
							vlFound = true
							ppAddArrayEntry CustAccountNo, aValue, nValue, ind
							aValue[ind][2] += 1
							aValue[ind][3] = vcVan
							|fileprint hnd[1], CustAccountNo
						end if
					end if
				end if
			end subtable
		end if

		if a mod 100 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if

		NextRecord
	end while
end subtable

For i = 1 To nValue
	e+=1
	|fileprint hnd[1], aValue[i][1], aValue[i][2]
	fileprint hnd[1], "CUST" & aValue[i][1], aValue[i][3]
next i


FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e & " ... " & nValue

ppMessage "", 0

*|

|========================================================================================================================

|*

string sReturn1, sReturn2

ppGetStaffList sReturn1, sReturn2

Alert sReturn1, sReturn2

ppSendEQMail "Bill", "gary@kaufman-cook.co.uk", "", "", "Test Email", "This is a test email", "", ""

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	19-01-2017
Last Modified:	19-01-2017
Request ID:		BIM-xxx
Requested by:	Gary Kaufman
Notes:			Report over all IDs live and dead for analysis...
			
***********************************************************************|

number a, b, c, d, e
number nNewExecs, nDeadExecs, nExStartCost, ind
int i
string sTypeID, sType, aNewExecs[1][6], aDeadExecs[1][7], aExStartCost[1][10]
handle hnd[2]

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|*************************************************************************************|
FileOpen LOC & "New_IDs.txt", StreamCreate, hnd[1]
If SysError Then
	Print "Failed to open file", LOC & "New_IDs.txt"
	exit method
EndIf
filePrint hnd[1], "Key", "Period",  "Type", "Qty", \
"£10 sign-up", "£100 sign-up", "£199.75 sign-up", "Other sign-ups!?!"
|*************************************************************************************|
FileOpen LOC & "Dead_IDs.txt", StreamCreate, hnd[2]
If SysError Then
	Print "Failed to open file", LOC & "Dead_IDs.txt"
	exit method
EndIf
filePrint hnd[2], "Key", "Period",  "Type", "Qty", \
"£10 sign-up", "£100 sign-up", "£199.75 sign-up", "£50 sign-up", "Other sign-ups!?!"
|*************************************************************************************|

subtable Execs
	|*
	SetIndex xgExNetworkExID
	FindRecord eq, 1
	while SysError = 0 and ExNetwork = 1
	*|

	SetIndex xgExStartDate
	FindRecord ge, '01-01-2016'
	while SysError = 0 and ExStartDate <= Today

		a+=1
		
		if ExNetwork = 1 then
			b+=1
			|*
			ppAddArrayEntry ExStartupCost, aExStartCost, nExStartCost, ind
			aExStartCost[ind][2]	+= 1
			*|

			sTypeID	= ExTypeIRorID
			If sTypeID = "" Then
				sTypeID = "NOTYPE"
			EndIf
			
			|**************************************************************************|
			|If ExStartDate = DmyAdd(Today, -1) Then
			If ExStartDate <> '' then
				sType = Mid(ExStartDate, 7, 4) & "/" & Mid(ExStartDate, 4, 2) & sTypeID
				c+=1
				ppAddArrayEntry sType, aNewExecs, nNewExecs, ind
				aNewExecs[ind][2]	+= 1
				|Added - GK - 18-01-2017 - as per request by Andrew Lindsay...
				switch UpperCase(ExStartupCost)
					case "£10 SIGN-UP"
						aNewExecs[ind][3]	+= 1
					case "£100 SIGN-UP"
						aNewExecs[ind][4]	+= 1
					case "STANDARD"		|£199.75
						aNewExecs[ind][5]	+= 1
					default
						aNewExecs[ind][6]	+= 1
						|print "LIVE: " & ExID & " - " & ExStartupCost
				end switch
			EndIf
			|**************************************************************************|
			|Added - GK - 19-01-2017 - as per request from Wayne Coupland...
			|If ExEndDate = DmyAdd(Today, -1) Then
			If ExEndDate <> '' then
				sType = Mid(ExEndDate, 7, 4) & "/" & Mid(ExEndDate, 4, 2) & sTypeID
				d+=1
				ppAddArrayEntry sType, aDeadExecs, nDeadExecs, ind
				aDeadExecs[ind][2]	+= 1
				switch UpperCase(ExStartupCost)
					case "£10 SIGN-UP"
						aDeadExecs[ind][3]	+= 1
					case "£100 SIGN-UP"
						aDeadExecs[ind][4]	+= 1
					case "STANDARD"		|£199.75
						aDeadExecs[ind][5]	+= 1
					case "£50 SIGN-UP"
						aDeadExecs[ind][6]	+= 1
					default
						aDeadExecs[ind][7]	+= 1
						|print "DEAD: " & ExID & " - " & ExStartupCost
				end switch
			EndIf
			|**************************************************************************|
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
			
		NextRecord
	end while
end subtable

|*
If nNewExecs Then
	Print "Partners entered yesterday"
	For i = 1 to nNewExecs
		Print aNewExecs[i][1] &": "& aNewExecs[i][2]
		|Added - GK - 18-01-2017 - as per request by Andrew Lindsay...
		Print "£10 sign-up" &": "& aNewExecs[i][3]
		Print "£100 sign-up" &": "& aNewExecs[i][4]
		Print "£199.75 sign-up" &": "& aNewExecs[i][5]
		Print "Other sign-ups!?!" &": "& aNewExecs[i][6]
	Next
Else
	Print "No new Partners were entered yesterday, "& StrDate(DmyAdd(Today, -1), "%day, %nth %month %Year")
EndIf
Print "-----------------------------------------------"

|Added - GK - 19-01-2017 - as per request by Wayne Coupland...
Print ""
If nDeadExecs Then
	Print "Partners ended yesterday"
	For i = 1 to nDeadExecs
		Print aDeadExecs[i][1] &": "& aDeadExecs[i][2]
		Print "£10 sign-up" &": "& aDeadExecs[i][3]
		Print "£100 sign-up" &": "& aDeadExecs[i][4]
		Print "£199.75 sign-up" &": "& aDeadExecs[i][5]
		Print "£50 sign-up" &": "& aDeadExecs[i][6]
		Print "Other sign-ups!?!" &": "& aDeadExecs[i][7]
	Next
Else
	Print "No Partners were ended yesterday, "& StrDate(DmyAdd(Today, -1), "%day, %nth %month %Year")
EndIf
Print "-----------------------------------------------"

For i = 1 to nExStartCost
	Print aExStartCost[i][1] &": "& aExStartCost[i][2]
next
*|


For i = 1 to nNewExecs
	filePrint hnd[1], aNewExecs[i][1], Mid(aNewExecs[i][1], 1, 7),  Mid(aNewExecs[i][1], 8, 99), aNewExecs[i][2], \
	aNewExecs[i][3], aNewExecs[i][4], aNewExecs[i][5], aNewExecs[i][6]
Next

For i = 1 to nDeadExecs
	filePrint hnd[2], aDeadExecs[i][1], Mid(aDeadExecs[i][1], 1, 7),  Mid(aDeadExecs[i][1], 8, 99), aDeadExecs[i][2], \
	aDeadExecs[i][3], aDeadExecs[i][4], aDeadExecs[i][5], aDeadExecs[i][6], aDeadExecs[i][7]
Next

FileClose hnd[1]
FileClose hnd[2]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	18-01-2017
Last Modified:	18-01-2017
Request ID:		BIM-xxx
Requested by:	Andrew Lindsay
Notes:			Report over all Customers that have ValueMax and are 
				Double Gold that get the extra 2GB of data and if 
				they are using the extra data for analysis...
			
***********************************************************************|


number a, b, c, d, e, f, g
number vnDataMB
logical vlHandset, vlULData, vlMax
number vnCounter[10]
string vcTariff

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

subtable Customer
	SetIndex xgCustBilGrpAccN
	FindRecord eq, 3
	while SysError = 0 and CustBillingGroup = 3
		a+=1
		if CustLiveDate <> '' and CustEndDate = '' then
			b+=1
			if (CustServiceLvl contains ".GT2", ".GT1") > 0 then
				c+=1
				
				vlHandset = false
				vlULData = false
				vlMax = false
				vnDataMB = 0
				vcTariff = ""

				subtable CLI
					SetIndex xcCLIServiceType
					FindRecord eq, "03"
					while SysError = 0 and CLIServiceType = "03"
						|Modified - GK - 29-11-2013 - to check if Customer has a mobile handset...
						if (CLIEndDate = '' or CLIEndDate >= Today) and (CLIMinTermEnd <> '' and CLIMinTermEnd >= Today) then
							vlHandset = true
						end if
						|Check if Customer has Value Max with data (excluding Budget Control CLI numbers)...
						if (CLIEndDate = '' or CLIEndDate >= Today) and (CLIServiceLvl contains ".TN.", ".TT.") > 0 and (CLIServiceLvl contains ".BB") > 0 and \
						(CLIServiceLvl contains ".ZY") = 0 then
							vlMax = true
							|*
							if CLILiveDate <> '' and CLILiveDate <= '01-04-2014' then
								vlULData = true
							end if
							*|
							
							vcTariff = CLITariff
							
							subtable Calls
								SetIndex xcCallCombo
								FirstRecord
								while SysError = 0
									if CallDuplicate = false then
										if (CallOurBand contains "gprs") > 0 then
											vnDataMB += CallDuration / 1000
										end if
									end if
									NextRecord
								end while
							end subtable
						end if
						NextRecord
					end while
				end subtable
				
				if vlULData = true then
					d+=1
					|print CustAccountNo & "- UL"
				elseif vlMax = true then
					e+=1
				end if
				
				if vlMax = true then
					if vcTariff = "030R" then
						if vnDataMB > 2000 then
							f+=1
							|print CustAccountNo & "- > 2GB"
						end if
					elseif vcTariff = "030S" and (CustServiceLvl contains "GT2") > 0 then
						if vnDataMB > 4000 then
							f+=1
							|print CustAccountNo & "- > 4GB"
						end if
					end if
					
					|If Partner a Customer?
					if Lookup(ExID, CustAccountNo, xgExCustAccount) = CustExecID then
						g+=1
					end if
					
					if CustDateEntered >= '01-08-2016' and CustDateEntered <= '31-08-2016' then
						vnCounter[1] +=1
					elseif CustDateEntered >= '01-09-2016' and CustDateEntered <= '30-09-2016' then
						vnCounter[2] +=1
					elseif CustDateEntered >= '01-10-2016' and CustDateEntered <= '31-10-2016' then
						vnCounter[3] +=1
					elseif CustDateEntered >= '01-11-2016' and CustDateEntered <= '30-11-2016' then
						vnCounter[4] +=1
					elseif CustDateEntered >= '01-12-2016' and CustDateEntered <= '31-12-2016' then
						vnCounter[5] +=1
					end if
					
				end if

			end if
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e & " ... " & f & " ... " & g, 0
		end if

		NextRecord
	end while
end subtable

FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e & " ... " & f & " ... " & g

print "***********************************************"
print "UWDC Value Max Analysis"
print "***********************************************"
print "Total GoldTalk (GT1 / GT2) with ValueMax: " & d + e
print "Subset:"
|print "Total ValueMax 2GB: " & e
print "Total ValueMax using extra 2GB data: " & f
print "Total ValueMax Customer Partners: " & g
print "***********************************************"
print "Entered in August 2016: " & vnCounter[1]
print "Entered in September 2016: " & vnCounter[2]
print "Entered in October 2016: " & vnCounter[3]
print "Entered in November 2016: " & vnCounter[4]
print "Entered in December 2016: " & vnCounter[5]
print "***********************************************"

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	17-01-2017
Last Modified:	17-01-2017
Request ID:		BIM-xxx
Requested by:	Charles Wigoder / Andrew Lindsay
Notes:			Report over all Customers that joined in November 2017 
				where the Customer took BroadCall and report out the 
				different flavours for analysis...
			
***********************************************************************|

number a, b, c, d, e
int i
string vcAccount, vcProperty, vcTemp[10], vcCLIBCCLI[10], vcCheck, vcFibProd, vcCLINumber
logical vlPureSale
handle hnd[1]
string sFile[1]

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|Define new output file here...
sFile[1] = LOC & "BC_Types_November2016-" & FILEDATE & ".txt"
FileOpen sFile[1], StreamCreate, hnd[1]
If SysError Then
	Print "Failed to open file", sFile[1]
	exit method
EndIf
fileprint hnd[1], "CustAccountNo", "CustBillingGroup", "CustEnteredBy", "CustExecID", "CustPostCode", "Property", "Qty", \
"PureSale?", "BC_Type_1", "BC_Type_2", "BC_Type_3", "BC_Type_4", "BC_Type_5", "BC_Type_6", "Fibre Product", "CLINumber"


subtable Customer
	SetIndex xgCustDateEntrd
	FindRecord ge, '01-11-2016'
	while SysError = 0 and CustDateEntered <= '30-11-2016'
		a+=1
		ppPureSale CustDateEntered, vlPureSale
		vcAccount = CustAccountNo
		
		|Get property details...
		if (CustServiceLvl contains ".LRO") > 0 then
			vcProperty = "O"
		elseif (CustServiceLvl contains ".LRT") > 0 then
			vcProperty = "T"
		elseif (CustServiceLvl contains ".LRE") > 0 then
			vcProperty = "E"
		elseif (CustServiceLvl contains ".LRP") > 0 then
			vcProperty = "P"
		elseif (CustServiceLvl contains ".LRU") > 0 then
			vcProperty = "U"
		else
			vcProperty = "?"
		end if
		
		vcTemp = ""
		vcCLIBCCLI = ""
		vcCheck = ""
		vcFibProd  = ""
		vcCLINumber = ""
		i = 0
		
		subtable Connect
			SetIndex xgCnxAccountNo
			FindRecord eq, vcAccount
			if SysError = 0 then
				b+=1
				subtable CnxBC
					SetIndex xcCnxBCCLI
					FirstRecord
					while SysError = 0
						if CnxBCCLI <> "" and CnxBCDateEntered >= '01-11-2016' and CnxBCDateEntered <= '30-11-2016' then
							c+=1
							vcCheck = CnxBCCLI & CnxBCStatus
							if (vcCLIBCCLI contains vcCheck) = 0 then
								d+=1
								i+=1
								vcTemp[i] = CnxBCStatus
								vcCLIBCCLI[i] = CnxBCCLI & CnxBCStatus
								
								if CnxBCStatus = "F" then
									If CnxBCNGAProdCode = "NGA_DATA_1008", "NGA_DATA_0008", "NGA_DATA_0003",  "NGA_DATA_1003","FTTC_WLR_0003" Then
										vcFibProd = "Ultra"
									ElseIf CnxBCNGAProdCode = "NGA_DATA_1010", "NGA_DATA_0010", "NGA_DATA_0011", "NGA_DATA_1011","FTTC_WLR_0011" Then
										vcFibProd = "Ultra Plus"
									Else
										vcFibProd = "?????"
									End If
								elseif vcFibProd = "" then
									vcFibProd = CnxBCStatus
									vcCLINumber = CnxBCCLI
								end if
								
							end if
						end if
						NextRecord
					end while
				end subtable
			end if
		end subtable
		
		if i > 6 then
			print i &","& CustBillingGroup &","& CustAccountNo
		end if
		
		if i > 0 then
			e+=1
			fileprint hnd[1], CustAccountNo, CustBillingGroup, CustEnteredBy, CustExecID, CustPostCode, vcProperty, i, \
			vlPureSale, vcTemp[1], vcTemp[2], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], vcFibProd, vcCLINumber
		end if
		
		if a mod 100 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if

		NextRecord
	end while

end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	06-01-2017
Last Modified:	06-01-2017
Request ID:		BIM-xxx
Requested by:	Gary Kaufman
Notes:			Report over all Customers for trend analysis...
			
***********************************************************************|

number a, b, c, d, e
handle hnd[1]
string sFile[1]

string sKey, vcGender, vcJoined, vcStatus
logical vlPureSale
number vnAge
string aValue[1][30]
number nValue, ind
int i

string vcProperty, vcDeposit, vcAcorn_1, vcAcorn_2, vcAcorn_3, vcAcorn_4
number vnCreditScore

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|Define new output file here...
sFile[1] = LOC & "Customer_Trend_Analysis-" & FILEDATE & ".txt"
FileOpen sFile[1], StreamCreate, hnd[1]
If SysError Then
	Print "Failed to open file", sFile[1]
	exit method
EndIf
fileprint hnd[1], "Joined on", "PureSale?", "Gender", "Property", \
"Acorn", "Status", "CustCashBack", "Age", \
"Qty"

subtable Customer
	SetIndex xgCustBilGrpAccN
	FindRecord eq, 3
	while SysError = 0 and CustBillingGroup = 3
		a+=1

		|Get gender details of Customer...
		switch UpperCase(CustContTitle)
			case "MR", "LORD", "SIR"
				vcGender = "M"
			case "MRS", "MISS", "MS", "LADY"
				vcGender = "F"
			default
				vcGender = "U"
		end switch
		
		|Get age of Customer...
		if CustDOB <> '' then
			vnAge = Years(CustDOB, Today)
		elseif CustDOB2 <> '' then
			vnAge = Years(CustDOB2, Today)
		else
			vnAge = 0
		end if
		if vnAge < 18 or vnAge > 99 then
			vnAge = 0
		end if
		
		vcJoined = Year(CustDateEntered) & "-" & Right("0" & Month(CustDateEntered), 2)
		
		ppPureSale CustDateEntered, vlPureSale
		
		lpGetPropertyAcorn vcProperty, vnCreditScore, vcDeposit, vcAcorn_1, vcAcorn_2, vcAcorn_3, vcAcorn_4
		
		if CustLiveDate <> '' and CustEndDate = '' then
			vcStatus = "L"
		elseif CustLiveDate <> '' and CustEndDate <> '' then
			vcStatus = "D"
		else
			vcStatus = "E"
		end if

		sKey = vcJoined & vlPureSale & vcGender & vcProperty & vcAcorn_1 & vcStatus & CustCashBack & vnAge
		
		ppAddArrayEntry sKey, aValue, nValue, ind
		aValue[ind][2] += 1

		if a mod 1000 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

For i = 1 To nValue
	fileprint hnd[1], Mid(aValue[i][1], 1, 7), Mid(aValue[i][1], 8, 1), Mid(aValue[i][1], 9, 1), Mid(aValue[i][1], 10, 1), \
	Mid(aValue[i][1], 11, 1), Mid(aValue[i][1], 12, 1), Mid(aValue[i][1], 13, 1), Mid(aValue[i][1], 14, 99), \
	aValue[i][2]
next i

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0


|*********************************************************************************************|

|**********

	This is a procedure that will return the account property status, 
	the credit score, if we took a deposit, together with the stored 
	Acorn type and descriptions...

**********|

procedure lpGetPropertyAcorn string sProperty, number nCreditScore, string sDeposit, string sAcorn_1, string sAcorn_2, string sAcorn_3, string sAcorn_4 subtable Customer

	string sAccount
	
	sAccount = CustAccountNo
	
	sProperty = ""
	sAcorn_1 = ""
	sAcorn_2 = ""
	sAcorn_3 = ""
	sAcorn_4 = ""
	
	nCreditScore = Lookup(CnxCreditScore, sAccount, xgCnxAccountNo)
	
	|*
	subtable Customer
		SetIndex xgCustAccountNo
		FindRecord eq, sAccount
		if SysError = 0 then
	*|
			|Get property details...
			if (CustServiceLvl contains ".LRO") > 0 then
				sProperty = "O"
			elseif (CustServiceLvl contains ".LRT") > 0 then
				sProperty = "T"
			elseif (CustServiceLvl contains ".LRE") > 0 then
				sProperty = "E"
			elseif (CustServiceLvl contains ".LRP") > 0 then
				sProperty = "P"
			elseif (CustServiceLvl contains ".LRU") > 0 then
				sProperty = "U"
			else
				sProperty = "?"
			end if

			|Get Acorn Reference...			
			ppCLIServiceLvlGet CustServiceLvl, ".AR", sAcorn_1
			sAcorn_1 = Right(sAcorn_1, 2)
			sAcorn_2 = Lookup(PVDescription, MakeKey(84, sAcorn_1), xgPVPropertyID)
			sAcorn_3 = Lookup(PVValue, MakeKey(84, sAcorn_1), xgPVPropertyID)
			sAcorn_4 = Lookup(PVAdditional, MakeKey(84, sAcorn_1), xgPVPropertyID)
	|*
		end if
	end subtable
	*|

	sDeposit = "N"
	subtable Sledger
		SetIndex xgSLAccountNo
		FindRecord eq, sAccount
		if SysError = 0 then
			subtable Deposits
				SetIndex xcDepositDate
				FirstRecord
				if SysError = 0 then
					sDeposit = "Y"
				end if
			end subtable
		end if
	end subtable

end procedure

|*********************************************************************************************|

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	05-01-2017
Last Modified:	05-01-2017
Request ID:		BIM-xxx
Requested by:	Gary Kaufman
Notes:			Report over all Customers that are protected with TX2 
				that have a mobile in contract and could claim for 
				MPPS...
			
***********************************************************************|

number a, b, c, d, e
handle hnd[1]
string sFile[1], vcTXFlag, vcGTFlag, vcIntSaverFlag
logical vlTX2


DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0


|Define new output file here...
sFile[1] = LOC & "TX_Customer_Analysis-" & FILEDATE & ".txt"
FileOpen sFile[1], StreamCreate, hnd[1]
If SysError Then
	Print "Failed to open file", sFile[1]
	exit method
EndIf
fileprint hnd[1], "TX Flag", "CustAccountNo", "CustBillingGroup", "CustConnServices", "CustCashBack", "CustServiceLvl", \
"CustLiveDate", "CustEndDate", "GT Flag", "Mobile In Contract?", "IntSaverFlag"


subtable Customer
	SetIndex xgCustBilGrpAccN
	FindRecord eq, 3
	while SysError = 0 and CustBillingGroup = 3
		a+=1
		vcTXFlag = ""
		vcGTFlag = ""
		vlTX2 = false
		vcIntSaverFlag = ""
		if (CustServiceLvl contains ".TX") > 0 and CustLiveDate <> '' and CustEndDate  = '' then
			b+=1
			if (CustServiceLvl contains ".TX1") > 0 then
				c+=1
				vcTXFlag = "TX1"
			else
				d+=1
				vcTXFlag = "TX2"
			end if
			if (CustServiceLvl contains ".GT1") > 0 then
				e+=1
				vcGTFlag = "GT1"
			elseif (CustServiceLvl contains ".GT2") > 0 then
				vcGTFlag = "GT2"
			end if
			|Check if mobile in contract...
			if Mid(CustConnServices, 3, 1) <> "0" then
				vlTX2 = false
				subtable CLI
					SetIndex xcCLIServiceType
					FindRecord eq, "03"
					while SysError = 0 and CLIServiceType = "03"
						if CLILiveDate <> '' and CLIEndDate = '' and CLIMinTermEnd <> '' and CLIMinTermEnd > Today then
							vlTX2 = true
						end if
						NextRecord
					end while
				end subtable
			end if
			|Check if International Saver option...
			if Mid(CustConnServices, 5, 1) <> "0" or Mid(CustConnServices, 1, 1) <> "0" then
				vcIntSaverFlag = ""
				subtable CLI
					SetIndex xcCLIServiceType
					FirstRecord
					while SysError = 0
						if (CLIServiceType = "01", "05") and CLILiveDate <> '' and CLIEndDate = '' then
							if (CLIServiceLvl contains ".SE") > 0 then
								vcIntSaverFlag = "SE"
								exit while
							elseif (CLIServiceLvl contains ".SA") > 0 then
								vcIntSaverFlag = "SA"
								exit while
							end if
						end if
						NextRecord
					end while
				end subtable
			end if

			fileprint hnd[1], vcTXFlag, CustAccountNo, CustBillingGroup, CustConnServices, CustCashBack, CustServiceLvl, \
			CustLiveDate, CustEndDate, vcGTFlag, vlTX2, vcIntSaverFlag
			
		end if

		if a mod 1000 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if
		
		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	04-01-2017
Date Modified:	04-01-2017
Request ID:		BIM-xxx
Requested by:	Charles Wigoder
Notes:			This method reports on the number of accounts where 
				there is an invalid email address and the Customer 
				has selected email billing...

***********************************************************************|

number a, b, c, d, e

ppMethodInit

FileCloseAll
EnableInput 1,1,0
ppMessage "", 0
PrintDevice ""

subtable Customer
	SetIndex xgCustBilGrpAccN
	|*
	FindRecord eq, 3
	while SysError = 0 and CustBillingGroup = 3
	*|
	FirstRecord
	while SysError = 0
		a+=1
		|Paper only billing...
		if (CustBillDelivery and 8) = 8 then
			b+=1
			if CustInvEmail = "" or Len(CustInvEmail) < 8 then
				c+=1
				if CustLiveDate <> '' and CustEndDate = '' then
					d+=1
				end if
			end if
		|Email billing...
		elseif (CustBillDelivery and 1) = 1 and (CustInvEmail = "" or Len(CustInvEmail) < 8) and CustLiveDate <> '' and CustEndDate = '' then
			e+=1
		end if
		
		if a mod 1000 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if

		NextRecord
	end while
end subtable

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================

|*

|***********************************************************************

Created by:		Gary Kaufman
Date Created:	03-01-2017
Date Modified:	03-01-2017
Request ID:		BIM-323
Requested by:	Charles Wigoder
Notes:			This method reports on the number of live Execs that 
				are Customers in terms of property type...

***********************************************************************|

number a, b, c, d, e
handle hnd[1]
string sFile[1]
string vcAccount, vcLive, vcProperty, vcPropID, vcNewExec
number vnGrp, vnAge
date vdRefDate

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\logs\"

ppMethodInit

FileCloseAll
EnableInput 1,1,0
ppMessage "", 0
PrintDevice ""

|Define new output file here...
sFile[1] = LOC & "ID_Property_Analysis-" & FILEDATE & ".txt"
FileOpen sFile[1], StreamCreate, hnd[1]
If SysError Then
	Print "Failed to open file", sFile[1]
	exit method
EndIf
fileprint hnd[1], "ExID", "ExName", "ExStartDate", "AccountNo", "Grp", "Account Live?", "Property", "Age", "ExCStatus", "PropID", "Exec joined in last 3 months?"

vdRefDate ='01-11-2016'

subtable Execs
	SetIndex xgExStartDate
	FindRecord ge, '01-07-2016'
	while SysError = 0
		a+=1
		if ExNetwork = 1 and ExEndDate = '' and ExStartDate <> '' and ExStartDate >= '01-07-2016' and ExStartDate <= Today then
			b+=1
			if ExCustAccount <> "" then
				c+=1
				vcAccount = ExCustAccount
				if ExDOB <> '' then
					vnAge = Years(ExDOB, Today)
				elseif ExDOB2 <> '' then
					vnAge = Years(ExDOB2, Today)
				else
					vnAge = 0
				end if
				
				vcProperty = ""
				vcPropID = ""
				vcLive = "Not Found!"
				vnGrp = 0
				
				if ExStartDate >= DmyAdd(vdRefDate,,-3) then
					vcNewExec = "Yes"
				else
					vcNewExec = "No"
				end if

				subtable Customer
					SetIndex xgCustAccountNo
					FindRecord eq, vcAccount
					if SysError = 0 then
						vnGrp = CustBillingGroup
						if (CustServiceLvl contains ".LRO") > 0 then
							d+=1
							vcProperty = "OWNER"
							vcPropID = "O"
						elseif (CustServiceLvl contains ".LRU") > 0 then
							vcProperty = "UNKNOWN"
							vcPropID = "U"
						elseif (CustServiceLvl contains ".LRT") > 0 then
							vcProperty = "TENANT"
							vcPropID = "T"
						elseif (CustServiceLvl contains ".LRE") > 0 then
							vcProperty = "TENANT - ESTABLISHED"
							vcPropID = "T"
						elseif (CustServiceLvl contains ".LRP") > 0 then
							vcProperty = "TENANT - PARTNER"
							vcPropID = "T"
						else
							vcProperty = "ERROR!"
							vcPropID = "E"
						end if
						if CustLiveDate <> '' and CustEndDate = '' then
							e+=1
							vcLive = "Yes"
						else
							vcLive = "No"
						end if
					end if					
				end subtable
				
				fileprint hnd[1], ExID, ExName, ExStartDate, vcAccount, vnGrp, vcLive, vcProperty, vnAge, ExCStatus, vcPropID, vcNewExec
				
			end if
		end if

		if a mod 100 = 0 then
			ppMessage "Please wait ... " & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e, 0
		end if

		NextRecord
	end while
end subtable

FileClose hnd[1]
FileCloseAll

print "Total Processed: " & a
print "Total Live TP Execs: " & b
print "Total with Customer accounts: " & c
print "Total Exec Home Owners (subset): " & d
print "Total Exec Customer Accounts LIVE (subset): " & e

PopupTitle "Finished: " & a
Alert b, c, d, e

ppMessage "", 0

*|

|========================================================================================================================
