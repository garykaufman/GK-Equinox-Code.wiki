|*********************************************************************************

	ADDED - GK - 12-03-2013 - TASK REF: 16906...
	
	THIS IS A TEST RIG METHOD FOR PROCESSING SPECIFIED OPEN COMMENTS 
	ON A USER SELECTED CUSTOMER ACCOUNT TO ASSIST WITH TESTING...

*********************************************************************************|

string vcAccount, aCode[10][10], vcCommandID, vcSal
Number vnTemp[10], nCode, idx, vlCustbillingGroup, vnComCLIUnique, vn
date vdCheckDate, vdComActionDate, vdComDate, vdDate[10]
time vtTemp
logical vlProcessed, vlCPS
long ticker, PrinterID
memo vmAddressee, vmComDetails
string vcComUniqueSys, vcLetterID, vcProbCode, vcComCLI, vcComDetails, vcAdd[10]
string vcComPriority, vcComEnteredBy, vcCategory
logical vlCompleteEquip, vlVCall, vlSimOnly, vlExpressDay
string vcCliService2, vcServiceType, vcCLIRMOptID, vcNewCLIPromoCode, vcCLIPromoCode
number vnHSCost, vnHSType
string vcLRCode, vcRPC, vcHSLRCode, vcModel, vcEquipType, vsIEMI, vcOptions[8]
number a, x
date vdLR_Discount[10], vdNewDate, vdCLIMinTermEnd, vdCLILastUpgrade
logical vlLR_Discount
number vnCLIUniqueSys, vnCLIContractTerm, vnTemp3
string vsUser, vcCLIServiceLvl, vcLR_Discount
String	vaCardDetails[], s_Account
Number	vnCardOutcome, vnCardUnique, n

logical vlUpdate

logical vlOK
number nCreditAmount, nBks, nLetterID
string aBks[1][3], s_CustSrvLevel
string strCRLF, crlf

|Added - GK - 23-02-2017...
string vcEntered
number vnTemp1

|Added - GK - 08-03-2017...
string vcTemp[100], s_PeakSaverError
number vnCLILiveCheck
logical vlDisc

|*********************************************|
|Added - GK - 05-03-2018...
logical l_Found
string sOldServiceLvl, aMobInput[], sTemp
logical lDoIt, lResult
date d_CLIRMEndDate03H

string s_IMEIFields[]

logical vlSendSO, vlSendEmail

|*********************************************|

DEFINE ACCOUNT_TYPE		1
DEFINE ELEMENT_ID		2
DEFINE CARD_NUMBER		3
DEFINE CARD_START		4
DEFINE CARD_EXPIRY		5
DEFINE CARD_ISSUE		6
DEFINE CARD_CV2			7
DEFINE CARD_TYPE		8
DEFINE POSTCODE			9
DEFINE VERIFIED			10
DEFINE SOURCE			11
DEFINE VALID			12
DEFINE CARD_HOLDER		13
DEFINE CARD_HOLDER_NAME	14
DEFINE UPDATE_EXISTS	15

strCRLF = Chr(13)&Chr(10)&Chr(13)&Chr(10)
crlf 	= Chr(13)&Chr(10)

Define	SPIMAIL	"\\cypher\billdata\bill\commis\sm.exe"
EnableInput 1,2,0

ppAllcomsonly

PopupSize ,,40
PopupTitle "Commit changes?"
AlertButtons "No", "Yes"
Alert "Update BILL with changes?"
switch SysReply
	case 2
		vlUpdate = true
	default
		vlUpdate = false
end switch

PopupSize ,,40
PopupTitle "Send service order?"
AlertButtons "No", "Yes"
Alert "Send service order?"
switch SysReply
	case 2
		vlSendSO = true
	default
		vlSendSO = false
end switch

PopupSize ,,40
PopupTitle "Send emails?"
AlertButtons "No", "Yes"
Alert "Send email notifications?"
switch SysReply
	case 2
		vlSendEmail = true
	default
		vlSendEmail = false
end switch

|vcAccount = "3234465"
|vcAccount = "6218791"
|vcAccount = "7622754"

PopupSize ,,40
PopupTitle "Enter account number"
vcAccount = Input("Please enter account number for comment processing: ")
if vcAccount = "" then
	PopupSize ,,40
	PopupTitle "Error: " & vcAccount
	Alert "Account not found!!!", vcAccount
	exit method
end if

subtable Customer
	SetIndex xgCustAccountNo
	FindRecord eq, vcAccount
	if SysError = 0 then

		subtable Comms

			vntemp = 0
			BlankIndex qgCommsToDo
			SetIndex xcComDateTime
			FirstRecord
			while SysError = 0
				if ComStatus = 2 then
					vnTemp[2] +=1

					|Count expired open comments...
					if ComActionDate < vdCheckDate then
						vnTemp[3] +=1
					end if
					
					|CCW - 02-03-2010 - Task:11798 - Delay comments until the time specified in the ProbCode Database
					ppAddArrayEntry ComProbCode, aCode, nCode, idx
					vtTemp = aCode[idx][3]
					if ComActionTime < vtTemp then
						ComActionTime = vtTemp
						if vlUpdate = true then
							ReplaceRecord
						end if
					end if
					
					if (ComActionDate = vdCheckDate to (Today - 1)) or ComActionDate = Today and ComActionTime < Now then
						if aCode[idx][2] = 0 then
							MarkIndex qgCommsToDo
							vnTemp[1] += 1
						end if
					end if
				end if

				if (vnTemp[2] mod 100) = 0 then
					ppmessage "Scanning for Open Comments ... " & vnTemp[1] & " records selected... " & \
					"\nOpen Comments Processed: " & vnTemp[2] & \
					"\nExpired Open Comments: " & vnTemp[3], 0
				end if
				
				NextRecord
			end while

			SetIndex qgCommsToDo
			FirstRecord

			while SysError = 0
				vlProcessed = False
				vcCommandID = ""
				
				Block

				|if (ticker mod 500) = 0 then
					ppMessage "Auto1 .... processing ... " & ticker, 0
				|end if
				ticker += 1
				
				vlCustbillingGroup = CustBillingGroup
				vcAccount = CustAccountNo
				vcSal = CustInvTitle&" "&CustInvSurname
				if CustBillingGroup = 2, 4 or CustCashBack = "B" then
					vmAddressee = CustInvTitle & " " & CustInvFirstname & " " & CustInvSurname & Chr(20)
					|vmAddressee = CustContTitle & " " & CustContFirstnam & " " & CustContSurname & Chr(20)
					if CustName & Chr(20) <> vmAddressee then vmAddressee &= CustName & Chr(20)
					if CustInvAdd1 > "" then vmAddressee &= CustInvAdd1 & Chr(20)
					if CustInvAdd2 > "" then vmAddressee &= CustInvAdd2 & Chr(20)
					if CustInvAdd3 > "" then vmAddressee &= CustInvAdd3 & Chr(20)
					if CustInvAdd4 > "" then vmAddressee &= CustInvAdd4 & Chr(20)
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
				vnComCLIUnique	= ComCLIUniqueSys  
				vcComDetails	= ComDetails
				vmComDetails	= ComDetails
				vdComActionDate = ComActionDate
				vdComDate		= ComDate
				vcAdd			= ComAdditional1, ComAdditional2, ComAdditional3, ComAdditional4, ComAdditional5, ComAdditional6, ComAdditional7, ComAdditional8, ComAdditional9, ComAdditional10
				
				vcComPriority	= ComPriority
				vcComEnteredBy	= ComEnteredBy
				
				PrinterID		= 0
				vcCategory		= ""		| No default category
				vn				= 0
				vlCPS			= 0
				
				ppEmptyBookmarkList aBks, nBks

				switch ComProbCode


|AUTO8.JCL code...

					Case "MP0125"

					Block

						|Modified - GK - 05-12-2007 - to check for a service type "03" mobile CLI number...
						if vcComCLI <> "General" and Lookup(CLIServiceType, vcComCLI, xgCLINumber) = "03" then 
							subtable Customer
								SameRecord
								
								vlCompleteEquip = false
								
								Subtable CLI
									SetIndex xcCLINumber
									FirstRecord
									
									while SysError=0
										if CLINumber = vcComCLI and (CLIEndDate>vdComDate OR CLIEndDate = '') then 
											vcCliService2  = CLISerialNumber2
											vcAccount = CustAccountNo
											vlCompleteEquip = true
											vdDate[1] = CLILiveDate
											If CLIServiceLvl contains "X" then
												vcServiceType="Xtra"
											else
												vcServiceType="Plus"
											end if
											if vcProbCode="MP0125" then			|Upgrade Subsidised / Replacement Contract Phone...
												if vcAdd[3] = "" then 
													vlprocessed=false
													exit Block
												else
													|Added - GK - 23-01-2004...
													if vcProbCode = "MP0125" then

														|Added - GK - 20-07-2007 - Accumulate the ETF Handset Cost for calcutating actual ETF...
														If (CLIMinTermEnd > Today and CLIMinTermEnd <> '') then
															if CLITariff = "030D" then
																vlVCall = true
															else
																vlVCall = false
															end if
															if UpperCase(Left(CLISerialNumber2,3)) = "SIM" then
																vlSimOnly = true
															else
																vlSimOnly = false
															end if
															
															|GK - 21-01-2008 - Updated the accumulated ETF...
															CLIETFAmount = vcAdd[10]
															CLIETFAmount = CLIETFAmount / (1 + pwVATStdRate)
															
														end if
													
														CLILastUpgrade = Today
														CLIContractTerm = vcAdd[6]
														|Added - GK - 13-01-2005 as per request from Paul Brook.....
														|if UpperCase(Left(Lookup(PromoShortDesc, CLIPromoCode, xgPromocode),9)) = "VALUECALL" then
														if CLITariff = "0300", "030C", "030D" then
															|Send e-mail to GKaufman...
															if vlSendEmail = true then
																ppSendEQMail "Bill","GKaufman@utilitywarehouse.co.uk","","","New MP0125: Old Mobileplus or ValueCall or FreeCall CLI Upgrade applied - check line rental", vcAccount&" , "&vcComCLI&" , "&vcProbCode, "",""
															end if
														end if
													end if
													
													|Modified - GK - for Express Day 2012 changes...
													if Today < '01-04-2012' then
														|New code to use the ComAdditional field 1 as the flag for a data bundle...
														|PUBLISH:MOB-224 02-03-2018 GK - added new Mobile Tariffs for Express Day 2018...
														if CLITariff = "030E", "030J", "030K", "030L", "030M", "030N", "030R", "030S", "030T" then
															|Modified - GK - 08-06-2012 - Task Ref: 15975...
															|Modified - GK - 16-08-2012 - for Budget Control - Task Ref: 15975...
															if (UpperCase(vcAdd[1]) contains "DATA BUNDLE") > 0 then
																switch Left(CLIPromoCode, 5)
																	case "MP085", "MP089"
																		ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBF."
																		CLIActPending = 2
																		if vlCustbillingGroup = 2, 4 then
																			vcCLIRMOptID = "03B09"
																		else
																			vcCLIRMOptID = "03B08"
																		end if
																	case "MP086", "MP090"
																		ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBG."
																		CLIActPending = 2
																		if vlCustbillingGroup = 2, 4 then
																			vcCLIRMOptID = "03B0B"
																		else
																			vcCLIRMOptID = "03B0A"
																		end if
																	case "MP087", "MP091"
																		ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBH."
																		CLIActPending = 2
																		if vlCustbillingGroup = 2, 4 then
																			vcCLIRMOptID = "03B0D"
																		else
																			vcCLIRMOptID = "03B0C"
																		end if
																	case "MP088", "MP092"
																		ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBJ."
																		CLIActPending = 2
																		if vlCustbillingGroup = 2, 4 then
																			vcCLIRMOptID = "03B0F"
																		else
																			vcCLIRMOptID = "03B0E"
																		end if
																	default
																		vcCLIRMOptID = ""
																end switch
																if vcCLIRMOptID <> "" then
																	subtable CLIOpts
																		SetIndex xcCLIRMOptId
																		FindRecord eq, vcCLIRMOptID
																		if SysError = 0 and CLIRMEndDate = '' then
																			|Live entry do nothing...
																		else
																			|Add new charging option...
																			BlankRecord
																			CLIRMOptID = vcCLIRMOptID
																			CLIRMStartDate = Today
																			CLIRMEndDate = ''
																			InsertRecord
																		end if
																	end subtable
																end if
															elseif (UpperCase(vcAdd[1]) contains "300", "500") > 0 and (CLIServiceLvl contains ".BBD.") = 0 then
																ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBD."
																CLIActPending = 2
																if vlCustbillingGroup = 2, 4 then
																	vcCLIRMOptID = "03B03"
																else
																	vcCLIRMOptID = "03B01"
																end if
																subtable CLIOpts
																	SetIndex xcCLIRMOptId
																	FindRecord eq, vcCLIRMOptID
																	if SysError = 0 and CLIRMEndDate = '' then
																		|Live entry do nothing...
																	else
																		|Add new charging option...
																		BlankRecord
																		CLIRMOptID = vcCLIRMOptID
																		CLIRMStartDate = Today
																		CLIRMEndDate = ''
																		InsertRecord
																	end if
																end subtable
															|Added - GK - 14-02-2012 - Task Ref: 15577...
															elseif (UpperCase(vcAdd[1]) contains "1 GB") > 0 and (CLIServiceLvl contains ".BBE.") = 0 then
																ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBE."
																CLIActPending = 2
																if vlCustbillingGroup = 2, 4 then
																	vcCLIRMOptID = "03B07"
																else
																	vcCLIRMOptID = "03B06"
																end if
																subtable CLIOpts
																	SetIndex xcCLIRMOptId
																	FindRecord eq, vcCLIRMOptID
																	if SysError = 0 and CLIRMEndDate = '' then
																		|Live entry do nothing...
																	else
																		|Add new charging option...
																		BlankRecord
																		CLIRMOptID = vcCLIRMOptID
																		CLIRMStartDate = Today
																		CLIRMEndDate = ''
																		InsertRecord
																	end if
																end subtable
															|Added - GK - 08-06-2012 - Task Ref: 15975...
															elseif (UpperCase(vcAdd[1]) contains "2 GB") > 0 and (CLIServiceLvl contains ".BBK.") = 0 then
																ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBK."
																CLIActPending = 2
																if vlCustbillingGroup = 2, 4 then
																	vcCLIRMOptID = "03B0H"
																else
																	vcCLIRMOptID = "03B0G"
																end if
																subtable CLIOpts
																	SetIndex xcCLIRMOptId
																	FindRecord eq, vcCLIRMOptID
																	if SysError = 0 and CLIRMEndDate = '' then
																		|Live entry do nothing...
																	else
																		|Add new charging option...
																		BlankRecord
																		CLIRMOptID = vcCLIRMOptID
																		CLIRMStartDate = Today
																		CLIRMEndDate = ''
																		InsertRecord
																	end if
																end subtable
															elseif (UpperCase(vcAdd[1]) contains "BLACK") > 0 and ((CLIServiceLvl contains ".BBR.") = 0 or (CLIServiceLvl contains ".BBP.") = 0) then
																if Lookup(CustBillingGroup) = 2, 4 then
																	ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBP."
																else
																	ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBR."
																end if
																CLIActPending = 2
																if vlCustbillingGroup = 2, 4 then
																	|Modified - GK - 14-04-2011 - Task Ref: 14356...
																	if CLIPromoCode = "MP037C" then
																		vcCLIRMOptID = "03B04"
																	else
																		vcCLIRMOptID = "03B05"
																	end if
																else
																	vcCLIRMOptID = "03B02"
																end if
																subtable CLIOpts
																	SetIndex xcCLIRMOptId
																	FindRecord eq, vcCLIRMOptID
																	if SysError = 0 and CLIRMEndDate = '' then
																		|Live entry do nothing...
																	else
																		|Add new charging option...
																		BlankRecord
																		CLIRMOptID = vcCLIRMOptID
																		CLIRMStartDate = Today
																		CLIRMEndDate = ''
																		InsertRecord
																	end if
																end subtable
															end if
														end if
													end if
													
													CLILoyaltyLevel = "0"
													
													|Added - GK - 18-10-2005...
													CLILoyaltyStart = Today
													|CLILoyaltyLevel = "0"
													CLILoyaltyNxtCng = DmyAdd(CLILoyaltyStart, 0, 0, 1)
													if vcAdd[6] > 0 then CLIMinTermEnd = DmyAdd(Today, 0, vcAdd[6],)
													CLISerialNumber2 = vcAdd[3]
													
													|Set CLIFlag to show upgrade...
													Replace CLIFlag, ".UH.", "."
													CLIFlag &= ".UH."
													Replace CLIFlag, "..", "."
													
													if CLITariff <> "0301" then 
														CLIOwnership = true
													else
														CLIOwnership = false
													end if
													ReplaceRecord
													
													|if vcProbCode = "MP0125" and (CLITariff = "030C", "030D", "030E", "030F", "030G", "030H") then
													|Modified - GK - 17-10-2005...
													if vcProbCode = "MP0125" then
														|Changed - GK - 08-09-2005...
														vcNewCLIPromoCode = "NO_CHANGE"
														if CLIPromoCode <> "MP033", "MP034", "MP035", "MP036" then
															switch CLIPromoCode
																case "MP023"
																	vcNewCLIPromoCode = "MP026"
																case "MP024"
																	vcNewCLIPromoCode = "MP027"
																case "MP025"
																	vcNewCLIPromoCode = "MP028"
																	
																|Added - GK - 07-09-2007 - ClubCall - Task Ref: 04932...
																case "MP040"
																	vcNewCLIPromoCode = "MP041"
																															
															end switch
														end if
														if vcNewCLIPromoCode = "NO_CHANGE" then
															vcCLIPromoCode = CLIPromoCode
														else
															vcCLIPromoCode = vcNewCLIPromoCode
														end if
														
														|Force "Old ValueCall" to change to "New ValueCall"...
														|Modified - GK - 17-10-2005...
														|Modified - GK - 04-04-2007 - as there was no provision for the promo code MP042...
														if CLIPromoCode = "MP042", "MP029", "MP030", "MP031", "MP032", "MP036" then
															vcNewCLIPromoCode	= "MP043"
															vcCLIPromoCode		= "MP043"
														end if
																									
														s_IMEIFields = ""
														s_IMEIFields[10] = vcAccount  &" " &  vcComCLI  & "   "& vcProbCode 
														ppGetIMEIMakeModel  vcAdd[3],  s_IMEIFields
														
														|PUBLISH:MOB-224 02-03-2018 GK - added new Mobile Tariffs for Express Day 2018...
														if Lookup(CustBillingGroup) = 4 and (CLITariff <> "030R", "030S", "030T") then
															ppHSC4BDetails Lookup(CustAccountNo), CLINumber, vcCLIPromoCode, DmyAdd(Today, 0, vcAdd[6],), \
															vcAdd[6],s_IMEIFields[1], \
															s_IMEIFields[2], Left(vcAdd[3],8), \
															Today, vnHSCost, vcLRCode, vcRPC, vnHSType
														else
															|Modified - GK - 17-10-2005...
															|Modified for ValueTalk - GK - 24-09-2007 - Task Ref: 04990...
															|Modified - GK - 14-05-2010 - Task Ref: 12288...
															|PUBLISH:MOB-224 02-03-2018 GK - added new Mobile Tariffs for Express Day 2018...
															if CLITariff <> "030C", "030D", "030E", "030F", "030G", "030H", "030J", "030K", "030L", "030M", "030N", "030R", "030S", "030T" then
																vcCLIPromoCode = "MP041"
															end if
															ppHSDetails Lookup(CustAccountNo), CLINumber, vcCLIPromoCode, DmyAdd(Today, 0, vcAdd[6],), \
															vcAdd[6], s_IMEIFields[1], \
															s_IMEIFields[2], Left(vcAdd[3],8), \
															Today, vnHSCost, vcLRCode, vcRPC, vnHSType
														end if
														
														|Added - GK - 06-03-2013 - Task Ref: 16906...
														vcHSLRCode = ""
														
														
														|Ref: 18045 YL-25/10/2013	
														||ppGetIMEIMakeModel  vcAdd[3] ,  s_IMEIFields


														|Modified - GK - 23-08-2013 - to force new handset as that is now all we do...
														|if vnHSType = 3 and CLITariff = "030R" then
														|PUBLISH:22500 GK 10-12-2015 - New Mobile Tariffs for January 2016...
														|PUBLISH:MOB-224 02-03-2018 GK - added new Mobile Tariffs for Express Day 2018...
														if (CLITariff = "030R", "030S", "030T") then
															vnHSType = 3
															ppHSGetLR vcCLIPromoCode, s_IMEIFields[1], s_IMEIFields[2], 1, \
																Today, vcAdd[6], vcLRCode, vcHSLRCode, vnHSCost
														elseif Today >= '17-03-2013' or vlExpressDay = true then
															vnHSType = 3
															ppHSGetLR vcCLIPromoCode, s_IMEIFields[1],s_IMEIFields[2], 0, \
																Today, vcAdd[6], vcLRCode, vcHSLRCode, vnHSCost
														end if

														|Added - GK - 25-02-2011 - Task Ref: 14225...
														if vcAdd[6] > 0 then
															Replace CLIServiceLvl, ".OHS.", "."
															Replace CLIServiceLvl, ".OHA.", "."
															Replace CLIServiceLvl, ".OHP.", "."
															|Added - GK - 18-02-2013 - Task Ref: 16906...
															Replace CLIServiceLvl, ".OHN.", "."
															
															|Added - GK - 02-04-2013 - Mobile Phone Protection Scheme - Task Ref: 17056...
															ppCLIServiceLvlReplace CLIServiceLvl, ".OG", "."
															
															Replace CLIServiceLvl, "..", "."
															if vnHSType = 1 then
																CLIServiceLvl &= ".OHA."
																|Added - GK - 18-05-2012 - Free Smartphone offer taken...
																if (Lookup(CnxServiceLvl, vcAccount, xgCnxAccountNo) contains ".SP4.") > 0 then
																	Replace CLIServiceLvl, ".OHX.", "."
																	CLIServiceLvl &= ".OHX."
																end if
															elseif vnHSType = 2 then
																CLIServiceLvl &= ".OHP."
																|Added - GK - 18-05-2012 - Free Smartphone offer taken...
																if (Lookup(CnxServiceLvl, vcAccount, xgCnxAccountNo) contains ".SP4.") > 0 then
																	Replace CLIServiceLvl, ".OHX.", "."
																	CLIServiceLvl &= ".OHX."
																end if
															|Added - GK - 18-02-2013 - Task Ref: 16906...
															elseif vnHSType = 3 then
																CLIServiceLvl &= ".OHN."
																|Added - GK - 18-05-2012 - Free Smartphone offer taken...
																if (Lookup(CnxServiceLvl, vcAccount, xgCnxAccountNo) contains ".SP4.") > 0 then
																	Replace CLIServiceLvl, ".OHX.", "."
																	CLIServiceLvl &= ".OHX."
																end if
																
																|Added - GK - 02-04-2013 - Mobile Phone Protection Scheme - Task Ref: 17056...
																if Lookup(CustCashBack, vcAccount, xgCustAccountNo) >= 4 and vcAdd[6] = 24 then
																	CLIServiceLvl &= ".OG."
																	Replace CLIServiceLvl, "..", "."
																end if
																
															else
																CLIServiceLvl &= ".OHS."
															end if
															Replace CLIServiceLvl, "..", "."
															ReplaceRecord
															|Added - GK - 18-05-2012 - Free Smartphone offer taken - change pending flag to taken flag...
															if (vnHSType = 1, 2) and (Lookup(CnxServiceLvl, vcAccount, xgCnxAccountNo) contains ".SP4.") > 0 then
																subtable Connect
																	SetIndex xgCnxAccountNo
																	FindRecord eq, vcAccount
																	if SysError = 0 then
																		Replace CnxServiceLvl, ".SP4.", ".SP1."
																		Replace CnxServiceLvl, "..", "."
																		ReplaceRecord
																	end if
																end subtable
															end if
														end if
														
														|Added - GK - 23-03-2005...
														CLIOwnership = false
														if CLIPromoCode <> vcNewCLIPromoCode and UpperCase(Left(vcNewCLIPromoCode,2)) = "MP" then
															CLIPromoCode = vcNewCLIPromoCode
															if vcNewCLIPromoCode = "MP043" then
																CLITariff = "030G"
															end if
														end if
														CLIMobPrice = vnHSCost
														ReplaceRecord

													end if
													
													ReplaceRecord
													
													|Added - GK - 23-03-2005...
													|Modified for ValueTalk - GK - 24-09-2007 - Task Ref: 04990...
													|Modified - GK - 14-05-2010 - Task Ref: 12288...
													|PUBLISH:MOB-224 02-03-2018 GK - added new Mobile Tariffs for Express Day 2018...
													if vcProbCode = "MP0125" and (CLITariff = "030C", "030D", "030E", "030F", "030G", "030H", "030J", "030K", "030L", "030M", "030N", "030R", "030S", "030T") and vcLRCode <> "" then
														subtable CLIOpts
															SetIndex xcCLIRMOptId
															FindRecord ge, "030"
															while SysError = 0 and Left(CLIRMOptID,3) = "030"
																if Left(CLIRMOptID,4) <> "03DL" and CLIRMEndDate = '' then
																	CLIRMOptID = vcLRCode
																	ReplaceRecord
																	exit while
																end if
																NextRecord
															end while
														end subtable
														
														|Added - GK - 06-03-2013 - Task Ref: 16906...
														if vcHSLRCode <> "" then
															subtable CLIOpts
																SetIndex xcCLIRMOptId
																FindRecord ge, "03H"
																while SysError = 0 and Left(CLIRMOptID, 3) = "03H"
																	|End any existing handset records...
																	|Modified - GK - 05-09-2013...
																	if CLIRMEndDate = '' then
																		CLIRMEndDate = Today
																	end if
																	ReplaceRecord
																	NextRecord
																end while
																|Insert new handset record...
																BlankRecord
																CLIRMOptID = vcHSLRCode
																CLIRMStartDate = Today
																InsertRecord
															end subtable
														end if
														
													end if
															
													|Added - GK - 17-10-2005...
													if UpperCase(vcAdd[5]) = "YES" then
														|Modified - GK - 24-11-2006 - Task Re: 0xxxx...
														Replace CLIServiceLvl, ".OR.", "."
														CLIServiceLvl &= ".OR."
														Replace CLIServiceLvl, "..", "."
														ReplaceRecord
														|Add RPC...
														subtable CLIOpts
															SetIndex xcCLIRMOptId
															FindRecord ge, "03R"
															if SysError = 0 and Left(CLIRMOptID,3) = "03R" then
																CLIRMOptID		= vcRPC
																CLIRMStartDate	= Today
																CLIRMEndDate	= ''
																ReplaceRecord
															else
																BlankRecord
																CLIRMOptID		= vcRPC
																CLIRMStartDate	= Today
																CLIRMEndDate	= ''
																InsertRecord
															end if
														end subtable

													|Added - GK - 07-05-2013 - as not removing RPC if ComAdditional5 is set to "No"...
													elseif UpperCase(vcAdd[5]) = "NO" then
														Replace CLIServiceLvl, ".OR.", "."
														Replace CLIServiceLvl, "..", "."
														ReplaceRecord
														subtable CLIOpts
															SetIndex xcCLIRMOptId
															FindRecord ge, "03R"
															while SysError = 0 and Left(CLIRMOptID,3) = "03R"
																if CLIRMEndDate	= '' then
																	CLIRMEndDate = Today
																	ReplaceRecord
																end if
																NextRecord
															end while
														end subtable
													end if

													vlprocessed = true
												end if
											end if
											exit while
										end if
										NextRecord
									end while
								end subtable
								
								If vcProbCode = "MP0125" and UpperCase(vcAdd[9]) = "YES" and vlProcessed then
									If CustBillingGroup = 1, 3 Then
										ppAddChgTotalDownStd Today, "Upgrade Admin Charge", "", 10.00, "GN1001", ""
									ElseIf CustBillingGroup = 4 Then
										ppAddChgTotalDownStd Today, "Upgrade Admin Charge", "", 11.75, "GN1001", ""
									End If
									
								end if
							End subtable
							
							if vlprocessed then 
								|vcModel=Lookup(IMEI_Make,Left(vcAdd[3],8),xgIMEI) &" "&Lookup(IMEI_Model,Left(vcAdd[3],8),xgIMEI) 
								
								|Ref: 18045 YL-25/10/2013
								s_IMEIFields = ""	
								s_IMEIFields[10] = vcAccount  &" " &  vcComCLI  & "   "& vcProbCode 
								ppGetIMEIMakeModel  vcAdd[3] ,  s_IMEIFields
								vcModel=s_IMEIFields[1] &" "&s_IMEIFields[2]
								
								if vlCompleteEquip then 
									subtable Customer
										SetIndex xgCustAccountNo
										FindRecord EQ, vcAccount
										if SysError = 0 then
											Subtable Equip
												BlankRecord
												EquipName = "UPGRADE"
												EquipInstallDate = Today
												EquipManufacture = vcComCLI
												EquipModel = vcModel
												EquipSerialNo = vcCliService2
												vcEquipType =  vcAdd[3]
												EquipType = vcEquipType
												lwCustAccount = CustAccountNo
												lwCLINumber = vcComCLI
												|YL: what is these two line for?
												vcModel = MakeKey(s_IMEIFields[1],s_IMEIFields[2])  |MakeKey(Lookup(IMEI_Make, EquipType, xgIMEI),Lookup(IMEI_Model, EquipType, xgIMEI))
							
												ppHSCost CustAccountNo, vcComCLI, vnComCLIUnique,s_IMEIFields[1], s_IMEIFields[2], Today, EquipOriUnsubPri
												InsertRecord
											End Subtable
										end if
				 					end subtable

									|Now go and make sure that the Date to Bill has been
									|completed in Connections to stop record transferring..... (GK - 04-10-2005)
									|Task Ref: 01062
									subtable Connect
										SetIndex xgCnxAccountNo
										FindRecord eq, vcAccount
										if not SysError then
											subtable CnxMobil
												SetIndex xcCnxMobCLI
												FindRecord eq, vcComCLI
												while SysError = 0 and CnxMobCLI = vcComCLI
													if CnxMobDateToBill = '' then
														CnxMobDateToBill = Today
														ReplaceRecord
														
														if vlSendEmail = true then
															|Ref: 17951 YL:06/11/2013 checking...
															ppSendEQMail "Bill","GKaufman@utilitywarehouse.co.uk","","", "AUTO8 CnxMobil toBill set  " & vcProbCode &  "  " & vcAccount, \
																vcComCLI, "",""
														end if
													end if
													NextRecord
												end while
											end subtable
										end if
									end subtable
									
								End If							
								
								Subtable Mobiles
									LookupWrite "Stock",MobLocation,vcAdd[7],xgMobIEMI 
									vsIEMI=vcAdd[3]	
									SetIndex xgMobIEMI
									FindRecord eq, vsIEMI
									If SysError then
										subtable IMEI
											SetIndex xgIMEI
											FindRecord eq,Left(vsIEMI,8)
											If SysError then 
												if vlSendEmail = true then
													|ppSendInternal Email "Admin", "System", "Mobile Database - IEMI Failure AUTO3", vcProbCode&" "&vcAccount&" "&vcComCLI&" "&vsIEMI, ""
													| Changed 30/01/2007 IM
													ppSendInternalEQmail "SYSTEM", "GKaufman@utilitywarehouse.co.uk", "", "", "Mobile Database - IEMI Failure AUTO3", vcProbCode&" "&vcAccount&" "&vcComCLI&" "&vsIEMI, ""
													exit Block
												end if
											end if
										end subtable
									end if
									MobLocation = "Customer"
									if MobDateInStock = '' then MobDateInStock = Today
									MobCLI = vcComCLI
									MobStatus = "A"
									if MobEquipment = "" then
										MobEquipment  = "MOBILE"
									end if
									If MobAccountNumber<>vcAccount then MobAccountNumber=vcAccount
									ReplaceRecord
									Subtable MobHist
										BlankRecord
										MobHist_Code = vcProbCode
										MobHist_Date = Today
										MobHist_Account = vcAccount
										InsertRecord
									End Subtable							
									
								End Subtable				
							end if 
						end if 
					EndBlock



					case "MP0303"				|New T-Mobile to T-Mobile Migration Enquiry (in TESTING)
												|Gary Kaufman - 07-10-2005 - Task Ref: 00970...
												|GK - 22-12-2005 - deal with the Blackberry "BBP" & "BBC" CLIServiceLvl - Task Ref: 01549...
												|GK - 01-08-2008 - added code to deal with Mobile Pre-Pay - Task Ref: 06349...
												|GK - 21-05-2010 - added code to deal with the new Express Day 2010 Mobile tariffs - Task Ref: 12288...
												|GK - 23-06-2010 - added code to remove the ".RB." option if BlackBerry is selected in ComAdditional8 - Task Ref: 12799...
												|GK - 18-08-2010 - added code to check if the CLI has an end date and if so then DO NOT process - Task Ref: 13191...
												|GK - 29-09-2010 - added code to remove a SOC from the old mobile pre-pay CLI number - Task Ref: 13414...
												|GK - 07-09-2012 - added code to deal with a CLI that is receiving a "special offer" line rental discount - Task Ref: 16269...
												|YL - 11/09/2012 - added code to deal with "UGU", task ref 16278
												|GK - 06-03-2013 - made changes for the Express Day mobiles - Task Ref: 16906...
												|PUBLISH:22500 GK 10-12-2015 - New Mobile Tariffs for January 2016...
												
						|PUBLISH:BILL-609 YL-09/05/2016
						if vnComCLIUnique = 0 then	
							if vlSendEmail = true then
								ppSendEQMail "Bill","GKaufman@utilitywarehouse.co.uk","","","MP0303 unable to locate CLI", vcAccount & ", " &  vcComCLI &", MP0303 comment unable to process as the CLI could not be located." & \
									Chr(13) & Chr(10) & "CLIUniquesys is blank", "",""
							end if
							
							ComStatus = 7
							ReplaceRecord
							exit switch 
						end if

						if vcComCLI <> "General" and Lookup(CLIEndDate, vnComCLIUnique, xgCLIUniqueSys) = '' then
							
							vsUser = ComEnteredBy
							vcOptions = ""
						
							subtable Customer
								SameRecord
								subtable CLI
									vnCLIUniqueSys = vnComCLIUnique	|Capture the CLIUniqueSys and use this
									SetIndex xcCLIUniqueSys  ||18663 yl-14/03/2104 FROM xgCLIUniqueSys			|field to find the correct CLI as there
									FindRecord eq, vnCLIUniqueSys	|may be a number of dead duplicates.
									
									|PUBLISH:BILL-609 YL-09/05/2016 add error check
									if SysError then
										l_Found = false
										exit subtable
									end if
									l_Found = true
									
									vdNewDate = vcAdd[1]
									CLIEndDate = vdNewDate-1
									|Added - GK - 04-09-2008 - Task Ref: 06769...
									CLIEndReason = "M"
									|CLIActPending = "0"
									CLIActPending = ""  |YL-15/11/16 make no service order would be sent via clip													
									
									|PUBLISH 23-07-2014 MP Task Ref: 15117
									vcCLIPromoCode = CLIPromoCode
									sOldServiceLvl = CLIServiceLvl  |TT-199  YL-19/10/16
									
									vdCLIMinTermEnd = CLIMinTermEnd
									vnCLIContractTerm = CLIContractTerm
									vdCLILastUpgrade = CLILastUpgrade
									vcCLIServiceLvl = CLIServiceLvl
									if CLIMinTermEnd >= Today then
										CLIMinTermEnd = ''
										CLIContractTerm = 0
									end if							
									ReplaceRecord
									
									vcLR_Discount = ""
									vdLR_Discount = ''
									vlLR_Discount = false
									lDoIt = False        |Added for Femto 
									|PUBLISH:22248 YL-23/10/2015 03H charge need to be copied over and if no live, pick up the last one
									d_CLIRMEndDate03H = '01-01-1900'
									vcOptions[5] = ""
									
									subtable CLIOpts				|Set end date on all existing options
										SetIndex xcCLIRMOptId
										FirstRecord
										while SysError = 0																								
											if Left(CLIRMOptID, 3) = "03H" then
												if d_CLIRMEndDate03H = '01-01-1900' then |first entry
													vcOptions[5] = CLIRMOptID
													d_CLIRMEndDate03H = CLIRMEndDate 										
												elseif CLIRMEndDate = '' then
													vcOptions[5] = CLIRMOptID
													d_CLIRMEndDate03H = CLIRMEndDate 
												elseif d_CLIRMEndDate03H <> '' and  d_CLIRMEndDate03H < CLIRMEndDate then
													vcOptions[5] = CLIRMOptID
													d_CLIRMEndDate03H = CLIRMEndDate 										
												end if										
											end if
																				
											if CLIRMEndDate = '' then CLIRMEndDate = vdNewDate-1
											
											|Added - GK - 07-09-2012 - Capture special line rental discount option - Task Ref: 16269...
											|Modified - GK - 23-10-2012 - do not transfer over a "long term / permanent" discount...
											|PUBLISH:MOB-224 02-03-2018 GK - added new Mobile Tariffs for Express Day 2018...
											if (Lookup(PromoTariff, vcAdd[2], xgPromocode) = "030R", "030S", "030T") and \
											Left(CLIRMOptID, 3) = "03X" and CLIRMEndDate >= (vdNewDate-1) and (CLIRMOptID <> "03X02") then
												vlLR_Discount = true
												vcLR_Discount = CLIRMOptID
												vdLR_Discount[1] = CLIRMEndDate
											end if
											
											|Femto by Kaustuv 08/02/2017
											If Left(CLIRMOptID, 3) = "03F" then
												lDoIt = True
											End If
											
											ReplaceRecord
											NextRecord	
										end while
									end subtable
									
									InsertRecord true				|Insert Duplicate CLI
																							
									ppuniquesys CLIUniqueSys		|Setup Unique CLI Sys Number						
									vnCLIUniqueSys = CLIUniqueSys
									CLIEndDate = ''							
									CLIEndReason = ""
									CLILiveDate = vdNewDate
									CLILoyaltyStart = ''
									CLIPromoCode = vcAdd[2]
									CLIFreeTexts = Lookup(PromoFreeTexts,vcAdd[2],xgPromocode)
									if vcCLIServiceLvl contains ".BB" then
										CLIServiceLvl = ".RB."
									else
										CLIServiceLvl = ""
									end if
									if vcCLIServiceLvl contains ".OV." then
										CLIServiceLvl &= ".OV."
									end if
																
									|Added - GK - 03-06-2011...
									if (vcCLIServiceLvl contains ".OHS") > 0 then
										CLIServiceLvl &= ".OHS."
									elseif (vcCLIServiceLvl contains ".OHA") > 0 then
										CLIServiceLvl &= ".OHA."
									elseif (vcCLIServiceLvl contains ".OHP") > 0 then
										CLIServiceLvl &= ".OHP."
									|Added - GK - 18-02-2013 - Task Ref: 16906...
									elseif (vcCLIServiceLvl contains ".OHN") > 0 then
										CLIServiceLvl &= ".OHN."
										
										|Added - GK - 02-04-2013 - Mobile Phone Protection Scheme - Task Ref: 17056...
										if (vcCLIServiceLvl contains ".OG.") > 0 then
											CLIServiceLvl &= ".OG."
											Replace CLIServiceLvl, "..", "."
										end if

									end if
									
									if (vcCLIServiceLvl contains ".3GI.") > 0 then CLIServiceLvl &= ".3GI."
									if (vcCLIServiceLvl contains ".4GI.") > 0 then CLIServiceLvl &= ".4GI."
									If (vcCLIServiceLvl contains ".OFC.") > 0 then CLIServiceLvl &= ".OFC."
									
									Replace CLIServiceLvl, "..", "."

									|Added - GK - 21-12-2009 - Task Ref: 11561 - check if the "old" CLI was on Mobile Pre-Pay and if so then remove the "unbars"...
									if CLITariff <> "030P" then
										if vcCLIServiceLvl contains ".UI." then
											CLIServiceLvl &= ".UI."
										end if
										if vcCLIServiceLvl contains ".UR." then
											CLIServiceLvl &= ".UR."
										end if
										if vcCLIServiceLvl contains ".UA." then
											CLIServiceLvl &= ".UA."
										end if
									|If old tariff was Mobile Pre-Pay then set the CLICreditLimit up...
									elseif CLITariff = "030P" then
										if CLICreditLimit = 0 then
											if Lookup(CustLiveDate) <= DmyAdd(Today,-90) then
												CLICreditLimit = 42.55
											else
												CLICreditLimit = 86.99
											end if
										end if
									end if
									
									CLIServiceLvl &= ".NT."
									CLILoyaltyLevel = vcAdd[9]
									CLILoyaltyNxtCng = ''
									CLILastUpgrade = vdCLILastUpgrade
									vnTemp3 = vcAdd[7]
									if vnTemp3 <> 0 then
										if vnTemp3 <> vnCLIContractTerm then
											CLIMinTermEnd = DmyAdd(Today,,vnTemp3)
											CLIContractTerm = vcAdd[7]
										else
											CLIMinTermEnd = vdCLIMinTermEnd
											CLIContractTerm = vnCLIContractTerm
										end if
									else
										|PUBLISH 08-09-2014 GK - bug fixed so that the contract details are not cleared down on new CLI - Task Ref: 19397...
										CLIMinTermEnd = vdCLIMinTermEnd
										CLIContractTerm = vnCLIContractTerm
									end if
									
									|Added - GK - 07-09-2012 - deal with line rental special offer - Task Ref: 16269...
									Replace CLIServiceLvl, ".OLD.", "."
									Replace CLIServiceLvl, "..", "."
									if vcLR_Discount <> "" and vlLR_Discount = true then
										CLIServiceLvl &= ".OLD."
										Replace CLIServiceLvl, "..", "."
									end if

									|Set the Tariff Change Flag...
									switch Lookup(PromoTariff,vcAdd[2],xgPromocode)
										|Added - GK - 08-03-2013 - as there was NO provision for Mobile Broadband - Task Ref: 16906...
										case "030Q"			|Mobile Broadband
											Replace CLIServiceLvl, ".DL1.", "."
											Replace CLIServiceLvl, ".DL3.", "."
											Replace CLIServiceLvl, "..", "."
											switch vcAdd[2]
												case "MP074", "MP075", "MP076", "MP074C", "MP083C"
													CLIServiceLvl &= ".DL1."
												case "MP077", "MP078", "MP079", "MP077C", "MP084C"
													|Modified - GK - 28-08-2013...
													|CLIServiceLvl &= ".DL1."
													CLIServiceLvl &= ".DL3."
											end switch
										
										case "030P"			|Added - GK - 31-07-2008 - Task Ref: 06349...
											|Mobile Pre-Pay
											Replace CLIFlag, ".TP.", "."
											CLIFlag &= ".TP."
											Replace CLIServiceLvl, ".ZY.", "."
											Replace CLIServiceLvl, ".ZZ.", "."
											CLIServiceLvl &= ".ZZ."
											|Added - GK - 21-12-2009 - Task Ref: 11561...
											Replace CLIServiceLvl, ".UI.", "."
											Replace CLIServiceLvl, ".UR.", "."
											CLIServiceLvl &= ".UI."
											CLIServiceLvl &= ".UR."
											CLILoyaltyLevel = ""
											CLIMinTermEnd = ''
											CLIContractTerm = 0
											CLICreditLimit = 0
											CLICallControl = 0
											
										case "030E"
											|Added - GK - 20-04-2011...
											if vcAdd[2] = "MP082C" then
		 										CLISubTariff = "111111"
											else
												CLISubTariff = "222222"
											end if
											Replace CLIFlag, ".TO.", "."
											CLIFlag &= ".TO."
											if vcAdd[2] = "MP038C" then
												Replace CLIServiceLvl, ".RB.", "."
												Replace CLIServiceLvl, ".BBP.", "."
												CLIServiceLvl &= ".BBP."
											elseif vcAdd[2] = "MP039C" then
												Replace CLIServiceLvl, ".RB.", "."
												Replace CLIServiceLvl, ".BBC.", "."
												CLIServiceLvl &= ".BBC."
											end if
										case "030F"
											Replace CLIFlag, ".TC.", "."
											CLIFlag &= ".TC."
										case "030G"
											Replace CLIFlag, ".TV.", "."
											CLIFlag &= ".TV."
											|Added - GK - 30-01-2006...
											if vcAdd[2] = "MP044" then
												|Added - GK - 31-01-2006 - Task Ref: 01720...
												Replace CLIServiceLvl, ".RB.", "."
												Replace CLIServiceLvl, ".BBR.", "."
												CLIServiceLvl &= ".BBR."
											end if
										|Added for ValueTalk - GK - 24-09-2007 - Task Ref: 04990...
										case "030H"
											Replace CLIFlag, ".TT.", "."
											CLIFlag &= ".TT."
											Replace CLIServiceLvl, ".V1.", "."
											Replace CLIServiceLvl, ".V2.", "."
											Replace CLIServiceLvl, ".V3.", "."
											switch vcAdd[2]
												case "MP047", "MP048"
													CLIServiceLvl &= ".V1."
												case "MP049", "MP050"
													CLIServiceLvl &= ".V2."
												case "MP051", "MP052"
													CLIServiceLvl &= ".V3."
											end switch

										|Added for Express Day 2010 new mobile tariffs - GK - 06-05-2010 - Task Ref: 12288...
										case "030J"				|Flex 300...
											Replace CLIFlag, ".TF.", "."
											CLIFlag &= ".TF."
											Replace CLIServiceLvl, ".ZY.", "."
											Replace CLIServiceLvl, ".ZZ.", "."
										case "030K"				|Flex 600...
											Replace CLIFlag, ".TF.", "."
											CLIFlag &= ".TF."
											Replace CLIServiceLvl, ".ZY.", "."
											Replace CLIServiceLvl, ".ZZ.", "."
										case "030L"				|Flex 1000...
											Replace CLIFlag, ".TF.", "."
											CLIFlag &= ".TF."
											Replace CLIServiceLvl, ".ZY.", "."
											Replace CLIServiceLvl, ".ZZ.", "."
										case "030M"				|ClubMobile...
											Replace CLIFlag, ".TM.", "."
											CLIFlag &= ".TM."
											Replace CLIServiceLvl, ".ZY.", "."
											Replace CLIServiceLvl, ".ZZ.", "."
										case "030N"				|FreeText...
											Replace CLIFlag, ".TS.", "."
											CLIFlag &= ".TS."
											Replace CLIServiceLvl, ".ZY.", "."
											Replace CLIServiceLvl, ".ZZ.", "."
										|Added - GK - 09-12-2010 - added new Value Tariff - Task Ref: 13837...
										|PUBLISH:22500 GK 10-12-2015 - New Mobile Tariffs for January 2016...
										|PUBLISH:MOB-224 02-03-2018 GK - added new Mobile Tariffs for Express Day 2018...
										case "030R", "030S", "030T"
											Replace CLIFlag, ".TW.", "."
											CLIFlag &= ".TW."
											Replace CLIServiceLvl, ".ZY.", "."
											Replace CLIServiceLvl, ".ZZ.", "."

											|Added - GK - 03-05-2011 - Set the CLIServiceLvl codes for minute bundles here - Task Ref: 14509...
											|Modified - GK - 02-03-2012 - Business Club Value Mobiles - Task Ref: 15640...
											|Modified - GK - 16-08-2012 - for Budget Control - Task Ref: 15975...
											if Left(CLIPromoCode, 5) = "MP068", "MP071" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TG."
												CLISubTariff = "333333"
											elseif Left(CLIPromoCode, 5) = "MP069", "MP072" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TH."
												CLISubTariff = "444444"
											elseif Left(CLIPromoCode, 5) = "MP070", "MP073" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TJ."
												CLISubTariff = "555555"
											|Added - GK - 08-06-2012 - Task Ref: 15975...
											elseif Left(CLIPromoCode, 5) = "MP085", "MP089" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TK."
												CLISubTariff = "222222"
											elseif Left(CLIPromoCode, 5) = "MP086", "MP090" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TL."
												CLISubTariff = "333333"
											elseif Left(CLIPromoCode, 5) = "MP087", "MP091" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TM."
												CLISubTariff = "444444"
											elseif Left(CLIPromoCode, 5) = "MP088", "MP092" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TN."
												CLISubTariff = "555555"
												
											|PUBLISH:22500 GK 10-12-2015 - New Mobile Tariffs for January 2016...
											elseif Left(CLIPromoCode, 5) = "MP093", "MP098" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TP."
												if vcAdd[8] <> "BLACKBERRY" then
													ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBL."
												end if
												CLISubTariff = "111111"
											elseif Left(CLIPromoCode, 5) = "MP094", "MP099" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TQ."
												if vcAdd[8] <> "BLACKBERRY" then
													ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBH."
												end if
												CLISubTariff = "222222"
											elseif Left(CLIPromoCode, 5) = "MP095", "MP100" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TR."
												if vcAdd[8] <> "BLACKBERRY" then
													ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBJ."
												end if
												CLISubTariff = "333333"
											elseif Left(CLIPromoCode, 5) = "MP096", "MP101" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TS."
												if vcAdd[8] <> "BLACKBERRY" then
													ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBM."
												end if
												CLISubTariff = "444444"
											elseif Left(CLIPromoCode, 5) = "MP097", "MP102" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TT."
												if vcAdd[8] <> "BLACKBERRY" then
													ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBN."
												end if
												CLISubTariff = "555555"
											
											|PUBLISH:MOB-224 02-03-2018 GK - added new Mobile Tariffs for Express Day 2018...
											elseif Left(CLIPromoCode, 5) = "MP103", "MP108" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TU."
												if vcAdd[8] <> "BLACKBERRY" then
													ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBU."
												end if
												CLISubTariff = "111111"
											elseif Left(CLIPromoCode, 5) = "MP104", "MP109" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TV."
												if vcAdd[8] <> "BLACKBERRY" then
													ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBV."
												end if
												CLISubTariff = "222222"
											elseif Left(CLIPromoCode, 5) = "MP105", "MP110" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TW."
												if vcAdd[8] <> "BLACKBERRY" then
													ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBW."
												end if
												CLISubTariff = "333333"
											elseif Left(CLIPromoCode, 5) = "MP106", "MP111" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TX."
												if vcAdd[8] <> "BLACKBERRY" then
													ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBX."
												end if
												CLISubTariff = "444444"
											elseif Left(CLIPromoCode, 5) = "MP107", "MP112" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TY."
												if vcAdd[8] <> "BLACKBERRY" then
													ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBY."
												end if
												CLISubTariff = "555555"
												
											end if
									end switch
									Replace CLIServiceLvl, "..", "."
									Replace CLIFlag, "..", "."
									|Modified - GK - 18-08-2010 - optimise repeated code from above - Task Ref: 12288...
									|Modified - GK - 01-03-2011 - Value Budget Control - Task Ref: 14222...
									|Modified - GK - 16-08-2012 - for Budget Control - Task Ref: 15975...
									|PUBLISH:MOB-224 02-03-2018 GK - added new Mobile Tariffs for Express Day 2018...
									switch vcAdd[2]
										case "MP055", "MP057", "MP059", "MP061", "MP063", "MP071", "MP072", "MP073", "MP089", "MP089C", "MP090", "MP090C", "MP091", "MP091C", "MP092", "MP092C", \
										"MP098", "MP098C", "MP099", "MP099C", "MP100", "MP100C", "MP101", "MP101C", "MP102", "MP102C", \
										"MP108", "MP108C", "MP109", "MP109C", "MP110", "MP110C", "MP111", "MP111C", "MP112", "MP112C"
											Replace CLIServiceLvl, ".ZY.", "."
											CLIServiceLvl &= ".ZY."
											
											|Ref: 17934 YL-21/10/2013 added unique check if (CLIServiceLvl contains ".U?.") =0, since it also sets at earlier stage for CLITariff
											
											|Added - GK - 21-12-2009 - Task Ref: 11561...
											if vcCLIServiceLvl contains ".UI." then
												if (CLIServiceLvl contains ".UI.") =0 then CLIServiceLvl &= ".UI."
											end if
											if vcCLIServiceLvl contains ".UR." then
												if (CLIServiceLvl contains ".UR.") =0 then CLIServiceLvl &= ".UR."
											end if
											if vcCLIServiceLvl contains ".UA." then
												if (CLIServiceLvl contains ".UA.") =0 then CLIServiceLvl &= ".UA."
											end if
											CLICreditLimit = 0
											CLICallControl = 0
											
									end switch							
									Replace CLIServiceLvl, "..", "."
									Replace CLIServiceLvl, "..", "."
									Replace CLIServiceLvl, "..", "."
									
									ReplaceRecord
									vdDate[1] = vcAdd[1]
																
									vcCLIServiceLvl = CLIServiceLvl
									if (sOldServiceLvl contains ".ZY.") > 0 then
										ppCLIServiceLvlReplace vcCLIServiceLvl, ".ZY.", ".ZY."
									end if
									
									if (sOldServiceLvl  contains ".RGT") > 0 then
										ppCLIServiceLvlReplace vcCLIServiceLvl, ".RGT.", ".RGT."
									end if
									
									
									if vlSendSO = true then
										aMobInput = lwLiveApp, "PlanChg", vcAccount, CLISerialNumber1, vcComCLI,"","","","","","",vcAdd[2], "",vcCLIPromoCode, false, vcCLIServiceLvl, sOldServiceLvl, 0
										ppMobServiceOrder aMobInput,sTemp, lResult
										if Not lResult then								
											if vlSendEmail = true then
												ppSendEQMail "Bill", "GKaufman@utilitywarehouse.co.uk", "", "", "SQL Mobile Plan Chg Error", \
													"Account no: " & vcAccount & ", CLI: " & CLINumber & Chr(13) & "SIM No: " & CLISerialNumber1 & Chr(13) & \
													"Promo CodeOld: " & vcCLIPromoCode & "Promo CodeNew: " & vcAdd[2] & Chr(13) & Chr(10) & "error code: " & sTemp &Chr(13) & Chr(10) & SysParamName,  "", ""
											end if
										end if
									end if
															
									vcCLIServiceLvl = ""
									
									|Added - GK - 07-09-2012 - deal with line rental special offer - Task Ref: 16269...
									if vcLR_Discount <> "" and vlLR_Discount = true then
										subtable CLIOpts
											BlankRecord
											CLIRMOptID = vcLR_Discount
											CLIRMStartDate = vdNewDate
											CLIRMEndDate = vdLR_Discount[1]
											InsertRecord
										end subtable
									end if
									
									
									|femto charge by Kaustuv 08/02/2017							
									if lDoIt = True then
										Subtable CLIOpts
											SetIndex xcCLIRMOptId
											BlankRecord
											If vlCustbillingGroup = 3 then
												CLIRMOptID = "03F01"
												CLIRMStartDate = vdNewDate
												CLIRMEndDate = ''
												InsertRecord
											Else
												CLIRMOptID = "03F02"
												CLIRMStartDate = vdNewDate
												CLIRMEndDate = ''
												InsertRecord
											End If
										End Subtable
									End If
																
									CLITariff = Lookup(PromoTariff,vcAdd[2],xgPromocode)				|Lookup the tariff
									CLIServiceType = "03"												|Set the CLI Service type
									CLICarrierTariff = Lookup(Promo_NetTariff,vcAdd[2],xgPromocode)		|Lookup the network tariff
									CLIOwnership = false

									ReplaceRecord														
									vcOptions[1] = vcAdd[3]								|Add RPC
									
									|Added - GK - 14-03-2013 - to deal with pending MP0303 comment codes - Task Ref: 16906...
									|PUBLISH:MOB-224 02-03-2018 GK - added new Mobile Tariffs for Express Day 2018...
									if Lookup(PromoTariff, vcAdd[2], xgPromocode)  = "030R", "030S", "030T" then
										if Left(vcAdd[10], 4) <> "030E" then
											|Get new version of monthly charging code...
											ppConvertValueLRCode vcAdd[10], "", vcAdd[10]
											|Modified - GK - 04-04-2013 - bug located as this next line was missing...
											vcOptions[2] = vcAdd[10]
										else
											vcOptions[2] = vcAdd[10]							|Add Monthly Line Rental
										end if
									else
										vcOptions[2] = vcAdd[10]								|Add Monthly Line Rental
									end if
									
									|Get Loyalty Level...
									switch vcAdd[9]
										case "8"
											vcOptions[3] = "03DL8"						|Loyalty Level 8
										case "9"
											vcOptions[3] = "03DL9"						|Loyalty Level 9
										default
											vcOptions[3] = ""							|No Loyalty Level
									end switch
									
									|Added - GK - 06-05-2010 - Express Day 2010 Data Bundles - Task Ref: 12288...
									if vcAdd[8] <> "", "NONE" then
									
										|Modified - GK - 02-03-2012 - Business Club Value Mobiles - Task Ref: 15640...
										|Modified - GK - 08-06-2012 - Task Ref: 15975...
										|Modified - GK - 16-08-2012 - for Budget Control - Task Ref: 15975...
										if vcAdd[8] = "DATA BUNDLE" then
											switch Left(CLIPromoCode, 5)
												case "MP085", "MP089"
													ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBF."
													if vlCustbillingGroup <> 2, 4 then
														vcOptions[4] = "03B08"
													else
														vcOptions[4] = "03B09"
													end if
												case "MP086", "MP090"
													ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBG."
													if vlCustbillingGroup <> 2, 4 then
														vcOptions[4] = "03B0A"
													else
														vcOptions[4] = "03B0B"
													end if
												case "MP087", "MP091"
													ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBH."
													if vlCustbillingGroup <> 2, 4 then
														vcOptions[4] = "03B0C"
													else
														vcOptions[4] = "03B0D"
													end if
												case "MP088", "MP092"
													ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBJ."
													if vlCustbillingGroup <> 2, 4 then
														vcOptions[4] = "03B0E"
													else
														vcOptions[4] = "03B0F"
													end if
												default
													vcOptions[4] = ""
											end switch
										elseif vcAdd[8] = "BLACKBERRY" then
											|Added - GK - 23-06-2010 - remove the previously set ".RB." option - Task Ref: 12799...
											if (vcCLIServiceLvl contains ".BBR", ".BBP", ".BBC") > 0 then
												|Already has BlackBerry...
												ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", "."
											elseif (vcCLIServiceLvl contains ".BB") > 0 then
												|Used to have Data...
												ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", ".RB."
											elseif (vcCLIServiceLvl contains ".BB") = 0 then
												|Did not previously have BlackBerry or Data...
												ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", "."
											end if
											ReplaceRecord
											if vlCustbillingGroup <> 2, 4 then
												vcOptions[4] = "03B02"						|Add BlackBerry Bundle Option - Residential
											else
												vcOptions[4] = "03B05"						|Add BlackBerry Bundle Option - Business
											end if
										elseif vcAdd[8] = "300 MB", "500 MB" then
											|Added - GK - 23-06-2010 - remove the previously set ".RB." option - Task Ref: 12799...
											if (vcCLIServiceLvl contains ".BBR", ".BBP", ".BBC") > 0 then
												|Used to have BlackBerry...
												ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", ".RB."
											elseif (vcCLIServiceLvl contains ".BB") > 0 then
												|Already has Data...
												ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", "."
											elseif (vcCLIServiceLvl contains ".BB") = 0 then
												|Did not previously have BlackBerry or Data...
												ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", "."
											end if
											ReplaceRecord
											if vlCustbillingGroup <> 2, 4 then
												vcOptions[4] = "03B01"						|Add 500 MB Data Bundle Option - Residential
											else
												vcOptions[4] = "03B03"						|Add 500 MB Data Bundle Option - Business
											end if
										|Added - GK - 14-02-2012 - Task Ref: 15577...
										elseif vcAdd[8] = "1 GB" then
											|Added - GK - 23-06-2010 - remove the previously set ".RB." option - Task Ref: 12799...
											if (vcCLIServiceLvl contains ".BBR", ".BBP", ".BBC") > 0 then
												|Used to have BlackBerry...
												ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", ".RB."
											elseif (vcCLIServiceLvl contains ".BB") > 0 then
												|Already has Data...
												ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", "."
											elseif (vcCLIServiceLvl contains ".BB") = 0 then
												|Did not previously have BlackBerry or Data...
												ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", "."
											end if
											ReplaceRecord
											if vlCustbillingGroup <> 2, 4 then
												vcOptions[4] = "03B06"						|Add 1 GB Data Bundle Option - Residential
											else
												vcOptions[4] = "03B07"						|Add 1 GB Data Bundle Option - Business
											end if
										|Added - GK - 08-06-2012 - Task Ref: 15975...
										elseif vcAdd[8] = "2 GB" then
											|Added - GK - 23-06-2010 - remove the previously set ".RB." option - Task Ref: 12799...
											if (vcCLIServiceLvl contains ".BBR", ".BBP", ".BBC") > 0 then
												|Used to have BlackBerry...
												ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", ".RB."
											elseif (vcCLIServiceLvl contains ".BB") > 0 then
												|Already has Data...
												ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", "."
											elseif (vcCLIServiceLvl contains ".BB") = 0 then
												|Did not previously have BlackBerry or Data...
												ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", "."
											end if
											ReplaceRecord
											if vlCustbillingGroup <> 2, 4 then
												vcOptions[4] = "03B0G"						|Add 2 GB Data Bundle Option - Residential
											else
												vcOptions[4] = "03B0H"						|Add 2 GB Data Bundle Option - Business
											end if

										else
											vcOptions[4] = ""
										end if
									else
										vcOptions[4] = ""
									end if

									|Added - GK - 26-10-2008...
									|Modified - GK - 01-03-2011 - Value Budget Control - Task Ref: 14222...
									|Modified - GK - 16-08-2012 - for Budget Control - Task Ref: 15975...
									|PUBLISH:22500 GK 15-12-2015 - New Mobile Tariffs for January 2016...
									|PUBLISH:MOB-224 02-03-2018 GK - added new Mobile Tariffs for Express Day 2018...
									if CLITariff = "030P" or (Left(CLIPromoCode, 5) = "MP055", "MP057", "MP059", "MP061", "MP063", "MP071", "MP072", "MP073", "MP089", "MP090", "MP091", "MP092", \
									"MP098", "MP099", "MP100", "MP101", "MP102", \
									"MP108", "MP109", "MP110", "MP111", "MP112") then
										vlProcessed = 1
										|Added - GK - 13-11-2008 - Task ref: 06349...
										if vcAdd[5] <> "", "0", "0.00" then
											subtable Customer
												SameRecord
												subtable Comms
													BlankRecord
													ComProbCode = "MP1000"
													ComDate = Today
													ComTime = Now
													ComActionTime = Now
													ComActionDate = Today
													ComStatus = 2
													ComAdditional1 = vcAdd[5]
													ComAdditional2 = "Account"
													ComAdditional9 = ""
													ComAdditional10 = ""
													ComEnteredBy = "!" & vsUser
													ComCLIService = vcComCLI
													ComCLIUniqueSys = vnCLIUniqueSys
													
													|Modified - GK - 01-03-2011 - Value Budget Control - Task Ref: 14222...
													|Modified - GK - 16-08-2012 - for Budget Control - Task Ref: 15975...
													|PUBLISH:MOB-224 02-03-2018 GK - added new Mobile Tariffs for Express Day 2018...
													if Left(vcAdd[2], 5) = ("MP055", "MP057", "MP059", "MP061", "MP063", "MP071", "MP072", "MP073", "MP089", "MP090", "MP091", "MP092", \
													"MP098", "MP099", "MP100", "MP101", "MP102", \
													"MP108", "MP109", "MP110", "MP111", "MP112") then
														ComDetails = "Added as part of a mobile tariff change request to: " & Lookup(PromoDescrip, vcAdd[2], xgPromocode)
													else
														ComDetails = "Added as part of a mobile tariff change request to ValuePay"
													end if
													InsertRecord
												end subtable
											end subtable
										end if
									
									end if

									|AR-07-10-2011-TaskRef. 14887-Retrieve the card details from the customer table
									SubTable Customer
										SetIndex xgCustAccountNo
										FindRecord EQ, vcAccount
										If SysError = 0 And CustCCType = 4, 5 Then
											vaCardDetails[CARD_NUMBER] = CustCCNumber
											vaCardDetails[CARD_START] = CustCCStartDate
											vaCardDetails[CARD_EXPIRY] = CustCCEndDate
											vaCardDetails[CARD_ISSUE] = CustCCIssue
											vaCardDetails[POSTCODE] = CustInvPostCode
											If CustCCType = 4 Then
												vaCardDetails[CARD_TYPE] = "C"
											Else
												vaCardDetails[CARD_TYPE] = "D"
											End If
										End If
									End Subtable

									|Populate the rest of the array
									vaCardDetails[ELEMENT_ID] = vcAccount
									vaCardDetails[ACCOUNT_TYPE] = "C"
									vaCardDetails[CARD_CV2] = ""
									vaCardDetails[VERIFIED] = "0"
									vaCardDetails[SOURCE] = "MPPNEW"
									vaCardDetails[VALID] = "1"
									vaCardDetails[CARD_HOLDER] = "1"
									vaCardDetails[CARD_HOLDER_NAME] = ""
									vaCardDetails[UPDATE_EXISTS] = "0"

									|Now add these details to the CredCard table
									ppCCAddCard vaCardDetails, vnCardoutcome, vnCardUnique

									|Added - GK - 04-11-2008 - Task Ref: 06349...
									subtable MobPrePa
										SetIndex xgMPPCLIUniqueSy
										FindRecord eq, vnCLIUniqueSys
										if SysError then
											BlankRecord
											MPPCLIUniqueSys = vnCLIUniqueSys
											MPPCLI = Lookup(CLINumber, vnCLIUniqueSys, xgCLIUniqueSys)
											MPPSIM = Lookup(CLISerialNumber1, vnCLIUniqueSys, xgCLIUniqueSys)
											|Added a new field to the MP0303 enquiry code for the security pin...
											MPPTopupPIN = vcAdd[4]
											MPPAccountNo = vcAccount
											MPPLiveDate = Lookup(CLILiveDate, vnCLIUniqueSys, xgCLIUniqueSys)
											MPPEndDate = Lookup(CLIEndDate, vnCLIUniqueSys, xgCLIUniqueSys)
											MPPDebitNo = vaCardDetails[CARD_NUMBER]
											MPPDebitStart = vaCardDetails[CARD_START]
											MPPDebitExpiry = vaCardDetails[CARD_EXPIRY]
											MPPDebitIssue = vaCardDetails[CARD_ISSUE]
											MPPCCUnique = vnCardUnique
											InsertRecord
										else
											MPPCLIUniqueSys = vnCLIUniqueSys
											MPPCLI = Lookup(CLINumber, vnCLIUniqueSys, xgCLIUniqueSys)
											MPPSIM = Lookup(CLISerialNumber1, vnCLIUniqueSys, xgCLIUniqueSys)
											MPPAccountNo = vcAccount
											MPPLiveDate = Lookup(CLILiveDate, vnCLIUniqueSys, xgCLIUniqueSys)
											MPPEndDate = Lookup(CLIEndDate, vnCLIUniqueSys, xgCLIUniqueSys)								
											MPPDebitNo = vaCardDetails[CARD_NUMBER]
											MPPDebitStart = vaCardDetails[CARD_START]
											MPPDebitExpiry = vaCardDetails[CARD_EXPIRY]
											MPPDebitIssue = vaCardDetails[CARD_ISSUE]
											MPPCCUnique = vnCardUnique
											if MPPTopupPIN <> vcAdd[4] then
												MPPTopupPIN = vcAdd[4]
											end if
											ReplaceRecord
										end if
									end subtable
									
									|Ticked options are stored in the vsOptions array
									|Lookup the Promotion Code to get the CLIRMOptID(s)
									|Lookup the RMOptions table to get the description, comments, etc 
									|Now insert the new record(s) into the CLIOpt table.
									
									SetIndex xgCLIUniqueSys					|Again locate the correct CLI using the
									FindRecord eq, vnCLIUniqueSys			|CLIUniqueSys field and insert the Options
									for a = 1 to 5
										if vcOptions[a] <> "" then
										
											vcCLIServiceLvl = CLIServiceLvl
										
											subtable CLIOpts
												switch Left(vcOptions[a],3)
													case "03R"
														Replace vcCLIServiceLvl, ".OR.", "."
														vcCLIServiceLvl &= ".OR."
													|Added - GK - 06-05-2010 - Express Day 2010 Bundles - Task Ref: 12288...
													case "03B"
														ppCLIServiceLvlReplace CLIServiceLvl, ".BB", "."
														if vcOptions[4] = "03B01", "03B03" then
															vcCLIServiceLvl &= ".BBD."
														|Added - GK - 14-02-2012 - Task Ref: 15577...
														elseif vcOptions[4] = "03B06", "03B07" then
															vcCLIServiceLvl &= ".BBE."
														elseif vcOptions[4] = "03B02" then
															vcCLIServiceLvl &= ".BBR."
														elseif vcOptions[4] = "03B05" then
															vcCLIServiceLvl &= ".BBP."
														|Modified - GK - 08-06-2012 - Task Ref: 15975...
														elseif vcOptions[4] = "03B08", "03B09" then
															vcCLIServiceLvl &= ".BBF."
														elseif vcOptions[4] = "03B0A", "03B0B" then
															vcCLIServiceLvl &= ".BBG."
														elseif vcOptions[4] = "03B0C", "03B0D" then
															vcCLIServiceLvl &= ".BBH."
														elseif vcOptions[4] = "03B0E", "03B0F" then
															vcCLIServiceLvl &= ".BBJ."
														elseif vcOptions[4] = "03B0G", "03B0H" then
															vcCLIServiceLvl &= ".BBK."
														end if
												end switch

												Replace vcCLIServiceLvl, "..", "."
												
												FindRecord eq, vcOptions[a]
												if SysError <> 0 then
													BlankRecord
													CLIRMOptID = vcOptions[a]
													CLIRMSetup = Lookup(RMSetup, CLIRMOptID, xgRMOptID)
													CLIRMMonthly = Lookup(RMMonthly, CLIRMOptID, xgRMOptID)
													CLIRMStartDate = CLILiveDate
													CLIRMEndDate = CLIEndDate
													if CLIRMEndDate > '' and CLIRMEndDate < CLIRMStartDate then
														CLIRMEndDate = CLIRMStartDate
													end if
													CLIRMMonthsAdv = Lookup(RMMonthsAdv, CLIRMOptID, xgRMOptID)
													
													|ref: 18663 YL-14/04/2014  not to charge handset , 17/04/14 to pbrook, 26/10/15 added d_CLIRMEndDate03H   <> '' 
													|if a=5 And Left(CLIRMOptID,3) = "03H" And  d_CLIRMEndDate03H < CLIRMStartDate  And d_CLIRMEndDate03H  <> '' then  |<> ''  then  |PUBLISH:22248 YL-23/10/2015 
													if a=5 And Left(CLIRMOptID,3) = "03H" And  d_CLIRMEndDate03H  <> '' then  |PUBLISH:22248 YL-26/10/2015  reversed back													
														if d_CLIRMEndDate03H  > Today then
															if vlSendEmail = true then
																ppSendEQMail "Bill", "GKaufman@utilitywarehouse.co.uk","","","AUTO8 " & vcProbCode  & " Task 18663/22248 charge update " & vcAccount, vnCLIUniqueSys	& Chr(13) & Chr(10) & \
																	"CLIRMEndDate 03H = " & d_CLIRMEndDate03H & Chr(13) & Chr(10) & \
																	"CLIRMEndDate = " & CLIRMEndDate & Chr(13) & Chr(10) & vcComCLI &"   "& CLIRMOptID ,"",""
															end if
														end if
																								
														
														CLIRMEndDate = CLIRMStartDate 
														CLIRMPaidUntil = CLIRMStartDate 
																										 
													end if
													
													InsertRecord
												else
													CLIRMSetup = Lookup(RMSetup, CLIRMOptID, xgRMOptID)
													CLIRMMonthly = Lookup(RMMonthly, CLIRMOptID, xgRMOptID)
													CLIRMStartDate = CLILiveDate
													CLIRMEndDate = CLIEndDate
													if CLIRMEndDate > '' and CLIRMEndDate < CLIRMStartDate then
														CLIRMEndDate = CLIRMStartDate
													end if
													CLIRMMonthsAdv = Lookup(RMMonthsAdv, CLIRMOptID, xgRMOptID)
													ReplaceRecord
												end if
												vlProcessed = 1
											end subtable
											CLIServiceLvl = vcCLIServiceLvl
											
											Replace CLIServiceLvl, ".RG","."
											
											ReplaceRecord
										end if
									next a
								end subtable |CLI
								if vlProcessed then
								
									|ppSendEQMail "Bill","GKaufman@utilitywarehouse.co.uk","","","MP0303: Pre-Pay, ValueTalk, ValueCall or ClubCall Change of Tariff - check line rental", vcAccount&" , "&vcComCLI&" , "&vcProbCode&" , "&vcAdd[2]&" , "&vcAdd[3], "",""
									
									if UpperCase(vcAdd[6]) <> "NO" then
										|Changed - CCW - 28-11-2008 - Task Ref: 07319...
										|ppAddChgTotalDownStd Today, "Administration Charge", vcComCLI, 15.00, vcProbCode
										|Changed - GK - 10-06-2010...
										|PUBLISH:FIN-660 10-07-2017 GK - added extra parameter to facilitate the Finance SAP code...
										ppAddChgTotalDownStd Today, "Administration Charge", vcComCLI, 10.00, vcProbCode, ""
									end if
								end if
							end subtable  |Customer
							
							|PUBLISH:BILL-609 YL-09/05/2016
							if l_found = false then	
								if vlSendEmail = true then
									ppSendEQMail "Bill","GKaufman@utilitywarehouse.co.uk","","","MP0303 unable to locate CLI", vcAccount & ", " &  vcComCLI &", MP0303 comment unable to process as the CLI could not be located.", "",""						
								end if
								ComStatus = 7
								ReplaceRecord
								exit switch 
							end if
						
							|Now go and make sure that the Date to Bill has been
							|completed in Connections to stop record transferring..... (GK - 10-07-2003)
							subtable Connect
								SetIndex xgCnxAccountNo
								FindRecord eq, vcAccount
								if not SysError then
									subtable CnxMobil
										SetIndex xcCnxMobCLI
										FindRecord eq, vcComCLI
										while SysError = 0 and CnxMobCLI = vcComCLI
											if CnxMobDateToBill = '' then
												CnxMobDateToBill = Today
												ReplaceRecord
											end if
											NextRecord
										end while
									end subtable
								end if
							end subtable
											
						|Added - GK - 18-08-2010 - Task Ref: 13191...
						elseif Lookup(CLIEndDate, vnComCLIUnique, xgCLIUniqueSys) <> '' then
							ComStatus = 7
							ReplaceRecord
							if vlSendEmail = true then
								ppSendEQMail "Bill", "GKaufman@utilitywarehouse.co.uk","","","MP0303 - Tariff Change request cancelled as CLI has since been ended: " & s_Account & "(" & vcCOMCLI & ")", "","","" 
							end if
						end if						|End of if vcComCLI <> "General" then
						| end of "MP0303"
						
						|TA FIN-466 RLAH - Setup fraud roaming limits
						if vlprocessed = true then
							subtable Fraud
								SetIndex xgFrdCLI
								FindRecord eq, vcComCLI
								if SysError = 0 then
									FrdNewCall = (FrdNewCall or 4)
									ReplaceRecord
								end if
							end subtable
						end if	





					|*
					|PUBLISH: ED17-68 07-03-2017 - GK - reworking of the benefits screen for Express Day 2017...
					case "SP0199", "BC0199"				|Downgrade existing telephony service...
						vlprocessed = false
						if vcComCLI <> "General" then
							vcTemp = ""
							vlDisc = false

							if UpperCase(vcAdd[1]) = "YES" then
								|Off Peak Saver selected...
								if Left(ComProbCode, 2) = "BC" then
									vcTemp[1] = "05M04"
								else
									vcTemp[1] = "01M04"
								end if
								vcTemp[2] = ".M4."
							elseif UpperCase(vcAdd[2]) = "YES" then
								|Peak Saver selected...
								if Left(ComProbCode, 2) = "BC" then
									vcTemp[1] = "05M05"
								else
									vcTemp[1] = "01M05"
								end if
								vcTemp[2] = ".M5."
							else
								|No UK Call Saver options selected...
								vcTemp[1] = ""
								vcTemp[2] = ""
							end if
							if UpperCase(vcAdd[3]) = "YES" then
								if Left(ComProbCode, 2) = "BC" then
									vcTemp[3] = "05ME3"
								else
									vcTemp[3] = "01ME3"
								end if
								vcTemp[4] = ".SB."
							else
								|No International Boost selected...
								vcTemp[3] = ""
								vcTemp[4] = ""
							end if

							vdDate[1] = DmyAdd(vdComActionDate,,1)
							vdDate[1] = Dmy(28, vdDate[1], vdDate[1])
							
							if vcAdd[8] = "" then
								|Pass 1...
								vdDate[1] = DmyAdd(vdComActionDate,,1)
								vdDate[1] = Dmy(28, vdDate[1], vdDate[1])

								vdDate[1] =  Dmy(31, ComDate , ComDate )   | as long as it is after billing run , 31 will pick up end of month even for 28 or 39.
								ComActionDate = vdDate[1]
								ComActionTime = '09:00:00'
								ComAdditional8 = "PROCESSED"
								ReplaceRecord
								vlprocessed = false
							else
								|Pass 2...
								s_PeakSaverError = ""
								subtable Customer
									SameRecord
									subtable CLI																			
										if vnComCLIUnique <> 0 then
											SetIndex xcCLIUniqueSys
											FindRecord eq, vnComCLIUnique
										else
											SetIndex xcCLINumber
											FindRecord eq, vcComCLI
										end if
										if SysError = 0 then
											vnCLILiveCheck = 0
											if CLIEndDate <> '' then
												SetIndex xcCLINumber
												FindRecord eq, vcComCLI
												while SysError  = 0 and CLINumber = vcComCLI
													if CLIEndDate = '' And CLILiveDate <> '' then
														vnComCLIUnique = CLIUniqueSys
														vnCLILiveCheck +=1
													end if
													NextRecord
												end while
												
												if vnCLILiveCheck = 0 then
													ppSendEQMail "Bill", "gkaufman@utilitywarehouse.co.uk", "","","Downgrade CLI error " & vcAccount, \
														vcComCLI & ", " & vnComCLIUnique & Chr(13) & Chr(10) & "Unable to downgrade as a live CLI could not be located","",""
													s_PeakSaverError = Today &  ": Unable to downgrade CLI as a live CLI could not be located"
													vlProcessed = false 
													exit subtable
												elseif vnCLILiveCheck > 1 then
													ppSendEQMail "Bill", "gkaufman@utilitywarehouse.co.uk", "","","Downgrade error " & vcAccount, \
														vcComCLI & ", " & vnComCLIUnique & Chr(13) & Chr(10) & "Unable to downgrade CLI as more than one live CLI located","",""
													s_PeakSaverError = Today &  ": Unable to downgrade CLI as more than one live CLI located"
													vlProcessed = false 
													exit subtable
												end if
											end if
											
											|Reset record cursor...
											SetIndex xcCLIUniqueSys
											FindRecord eq, vnComCLIUnique

											|Remove "old" Peak Saver...
											Replace CLIServiceLvl, ".M0.", "."
											Replace CLIServiceLvl, ".M1.", "."
											Replace CLIServiceLvl, ".M2.", "."
											Replace CLIServiceLvl, ".M3.", "."
											Replace CLIServiceLvl, ".M1P.", "."
											Replace CLIServiceLvl, ".M2P.", "."
											Replace CLIServiceLvl, ".M3P.", "."
											Replace CLIServiceLvl, ".M1S.", "."
											Replace CLIServiceLvl, ".M2S.", "."
											Replace CLIServiceLvl, ".M3S.", "."
											
											|Remove Mobile Saver...
											Replace CLIServiceLvl, ".MTM.", "."

											|Remove "old" International Saver...
											Replace CLIServiceLvl, ".SE.", "."
											Replace CLIServiceLvl, ".SA.", "."

											|Clear down all discount codes...
											if (CLIServiceLvl contains ".OX") > 0 then
												vlDisc = true
												ppCLIServiceLvlReplace CLIServiceLvl, ".OX", "."
												Replace CLIServiceLvl, "..", "."
											end if
											
											|Clear down all new codes...
											Replace CLIServiceLvl, ".NW.", "."
											Replace CLIServiceLvl, ".M4.", "."
											Replace CLIServiceLvl, ".M5.", "."
											Replace CLIServiceLvl, ".SB.", "."
											
											Replace CLIServiceLvl, "..", "."
											
											|Flag CLI as being on new tariff...
											CLIServiceLvl &= ".NW."
											Replace CLIServiceLvl, "..", "."
											
											|Apply UK Call Saver option (if applicable)...
											if vcTemp[1] <> "" then
												CLIServiceLvl &= vcTemp[2]
												Replace CLIServiceLvl, "..", "."
											end if
											|Apply International Boost option (if applicable)...
											if vcTemp[3] <> "" then
												CLIServiceLvl &= vcTemp[4]
												Replace CLIServiceLvl, "..", "."
											end if
											
											|*
											ppCLIServiceLvlReplace CLIServiceLvl, ".M5.", "."
											*|

											Replace CLIServiceLvl, "..", "."
											ReplaceRecord
											
											|Establish "new" telephony line rental code...
											if CLIServiceType = "01" then
												if (CLIServiceLvl contains ".WL.") > 0 then
													vcTemp[5] = "010WM"
												else
													vcTemp[5] = "010WB"
												end if
											else
												vcTemp[5] = "050WB"
											end if
											
											subtable CLIOpts
												SetIndex xcCLIRMOptId
												FirstRecord
												while SysError = 0
													if CLIRMStartDate <> '' and CLIRMEndDate = '' then
														|End all "old" monthly rental options...
														if (CLIRMOptID = "010WA", "010WL", "01XAAL", "050WA") and CLIRMEndDate = '' then
															|End existing "old" line rental option...
															CLIRMEndDate = Dmy(31, vdComActionDate, vdComActionDate)
															ReplaceRecord
														end if
														if (CLIRMOptID = "01M01", "01M0C", "05M01") and CLIRMEndDate = '' then
															|End existing "old" Peak Saver option...
															CLIRMEndDate = Dmy(31, vdComActionDate, vdComActionDate)
															ReplaceRecord
														end if
														if (CLIRMOptID = "01ME2", "05ME2") and CLIRMEndDate = '' then
															|End existing "old" Economy Saver option...
															CLIRMEndDate = Dmy(31, vdComActionDate, vdComActionDate)
															ReplaceRecord
														end if
														if Mid(CLIRMOptID, 3, 4) = "M0TM" and CLIRMEndDate = '' then
															|End existing Mobile Saver option...
															CLIRMEndDate = Dmy(31, vdComActionDate, vdComActionDate)
															ReplaceRecord
														end if
														if Mid(CLIRMOptID, 3, 1) = "D" and CLIRMEndDate = '' then
															|End existing discount option...
															CLIRMEndDate = Dmy(31, vdComActionDate, vdComActionDate)
															ReplaceRecord
														end if
														if CLIRMOptID = "05I001" and CLIRMEndDate = '' then
															|Change standard LLU Broadband charge from £9 to £9.99 option...
															CLIRMOptID = "05I010"
															CLIRMMonthly = Lookup(RMMonthly, "05I010", xgRMOptID)
															ReplaceRecord
														end if
													end if
													NextRecord
												end while
												
												|Now add "new" line rental...
												BlankRecord
												CLIRMOptID = vcTemp[5]
												CLIRMStartDate = Dmy(1,vdComActionDate,vdComActionDate)
												CLIRMStartDate =DmyAdd(CLIRMStartDate ,,1)
												CLIRMSetup = Lookup(RMSetup, CLIRMOptID, xgRMOptID)
												CLIRMMonthly = Lookup(RMMonthly, CLIRMOptID, xgRMOptID)
												CLIRMMonthsAdv = Lookup(RMMonthsAdv, CLIRMOptID, xgRMOptID)
												CLIRMEndDate = ''
												InsertRecord
												|Now add "new" UK Call Saver option (if applicable)...
												if vcTemp[1] <> "" then
													BlankRecord
													CLIRMOptID = vcTemp[1]
													CLIRMStartDate = Dmy(1,vdComActionDate,vdComActionDate)
													CLIRMStartDate =DmyAdd(CLIRMStartDate ,,1)
													CLIRMSetup = Lookup(RMSetup, CLIRMOptID, xgRMOptID)
													CLIRMMonthly = Lookup(RMMonthly, CLIRMOptID, xgRMOptID)
													CLIRMMonthsAdv = Lookup(RMMonthsAdv, CLIRMOptID, xgRMOptID)
													CLIRMEndDate = ''
													InsertRecord
												end if
												|Now add "new" International Boost option (if applicable)...
												if vcTemp[3] <> "" then
													BlankRecord
													CLIRMOptID = vcTemp[3]
													CLIRMStartDate = Dmy(1,vdComActionDate,vdComActionDate)
													CLIRMStartDate =DmyAdd(CLIRMStartDate ,,1)
													CLIRMSetup = Lookup(RMSetup, CLIRMOptID, xgRMOptID)
													CLIRMMonthly = Lookup(RMMonthly, CLIRMOptID, xgRMOptID)
													CLIRMMonthsAdv = Lookup(RMMonthsAdv, CLIRMOptID, xgRMOptID)
													CLIRMEndDate = ''
													InsertRecord
												end if
												vlProcessed = true
											end subtable
										else
											|Error: CLI cannot be found!...
											vlProcessed = false
											ppSendEQMail "Bill", "gkaufman@utilitywarehouse.co.uk", "","","Downgrade CLI error " & vcAccount, \
											vcComCLI & ", " & vnComCLIUnique & Chr(13) & Chr(10) & "Unable to locate the selected CLI for downgrade!","",""
										end if
									end subtable
								end subtable
								
								|Added - GK - 09-03-2017...
								if vlProcessed = true and vlDisc = true then
									ppUpdateBenefitED17 "ADD", vnComCLIUnique, DmyAdd(Dmy(1,vdComActionDate,vdComActionDate),,1), ""
								end if
								
							end if
						else
							|CLI number NOT present in comment code!...
							vlProcessed = false
						end if
						| end of case "SP0199", "BC0199"
				*|

			|*
			Case "GN0008"		|Edit Contact/Fax Number/E-Mail
				|Modified - GK - 29-03-2010 - as not processing comments...
				|if vcadd <> "" then
					Subtable Customer
						SameRecord
						if vcadd[1] <> "" then CustPhone = vcAdd[1]
						if vcadd[2] <> "" then CustFax = vcAdd[2]

						|PUBLISH: xxxxx 22-02-2017 - GK - allow for a blank email address...
						|if vcadd[3] <> "" then CustEmail = vcAdd[3]
						if vcadd[3] <> "" then
							if vcadd[3] = "DELETE" then
								CustEmail = ""
							else
								CustEmail = vcAdd[3]
							end if
						end if
						if vcadd[4] <> "" then CustInvPhone = vcAdd[4]
						if vcadd[5] <> "" then CustInvFax = vcAdd[5]

						|PUBLISH: xxxxx 22-02-2017 - GK - allow for a blank email address...
						|if vcadd[6] <> "" then CustInvEmail = vcAdd[6]
						if vcadd[6] <> "" then
							if vcadd[6] = "DELETE" then
								CustInvEmail = ""
								if (CustBillDelivery and 8) = 8 then
									|CustBillDelivery -= 8
									CustBillDelivery = 0
								end if
							else
								CustInvEmail = vcAdd[6]
							end if
						end if
						if vcadd[7] <> "" then CustMobile = vcAdd[7]
						|Added - GK - 11-11-2009 - Task Ref: 11649...
						if vcadd[8] <> "" then CustInvMobile = vcAdd[8]
						if vcadd[9] <> "" then CustDOB = vcAdd[9]
						if vcadd[10] <> "" then CustDOB2 = vcAdd[10]
						if vlUpdate = true then
							ReplaceRecord
						end if
					end subtable
						
					|Added - GK - 16-03-2010 - Task Ref: 12277...
					vdDate[1] = Today
					vcEntered = ComEnteredBy
					if Lookup(PVValue, MakeKey(53, vcAccount), xgPVPropertyID) <> '' then
						LookupWrite vdDate[1], PVValue, MakeKey(53, vcAccount), xgPVPropertyID
						LookupWrite vcEntered, PVDescription, MakeKey(53, vcAccount), xgPVPropertyID
						|Added - GK - 21-01-2013 - Task Ref: 16751...
						LookupWrite "U", PVAdditional, MakeKey(53, vcAccount), xgPVPropertyID
					else
						subtable PropVal
							SetIndex xgPVUniqueSys
							LastRecord
							vnTemp1 = PVUniqueSys + 1
							if vnTemp1 <> 0 then
								BlankRecord
								PVPropertyID = "53"
								PVUniqueSys = vnTemp1
								PVUniqueID = vcAccount
								PVValue = vdDate[1]
								PVDescription = vcEntered
								|Added - GK - 21-01-2013 - Task Ref: 16751...
								PVAdditional = "U"
								if vlUpdate = true then
									InsertRecord
								end if
							end if
						end subtable
					end if
					vlProcessed=1
				|end if
				*|

				
					|*
					
					case "GN0740"				|Added - GK - 04-11-2013 - Bill Protector - Task Ref: 17932...
						|if pwStopReadings = false and pwSuspendGroup = false then
							if UpperCase(vcAdd[4]) <> "YES", "SKIP" then
								|Part 1:  forward date the comment...
								vlOK = true
								vdDate[1] = DmyAdd(vdComActionDate,,1)
								vdDate[1] = Dmy(28, vdDate[1], vdDate[1])
								if (UpperCase(vcAdd[1]) = "LAUNCH CANCEL", "ADD NEW") then
									ComAdditional4 = "SKIP"
									if (UpperCase(vcAdd[1]) = "LAUNCH CANCEL") then
										vdDate[1] = Today
									end if
								else
									ComAdditional4 = "YES"
								end if
								ComStatus = 2
								ComActionDate = vdDate[1]
								ComActionTime = '09:00:00'
								ReplaceRecord
								vlprocessed = false
								
								if (UpperCase(vcAdd[1]) <> "LAUNCH CANCEL", "ADD NEW") then
									|Send letter to Customer...
									PrinterID = 0
									vlOK = false
									switch UpperCase(vcAdd[2])
										case "0"
											|Cancel...
											vcLetterID="GN0740_cancel"
											vlOK = true
										case "11", "12", "13", "14", "15"
											|"CHANGE" or "ADD" Bill Protector Cover via Benefits Screen...
											if UpperCase(vcAdd[1]) = "CHANGE" then
												vcLetterID="GN0740_change"
												vlOK = true
											elseif UpperCase(vcAdd[1]) = "ADD" then
												vcLetterID="GN0740_add"
												vlOK = true
											end if
										default
											|Error! - send email...
											ppSendEQMail "Bill","gkaufman@utilitywarehouse.co.uk","","","auto8 " & vcProbCode & " (Part 1) invalid Bill Protector level: " & vcAdd[2] & " on " & vcAccount,"","",""
									end switch
									if vlOK = true then
										lpLoadHeaders
										|Add bookmarks here...
										switch UpperCase(vcAdd[2])
											case "0"
												lpprint "Date1", vcAdd[5]
											case "11"
												lpprint "Value", "£10,000"
												lpprint "Date1", vcAdd[5]
												lpprint "Fee", "£2.00"
												lpprint "Month", MonthName(DmyAdd(vcAdd[5],,-1))
											case "12"
												lpprint "Value", "£30,000"
												lpprint "Date1", vcAdd[5]
												lpprint "Fee", "£3.00"
												lpprint "Month", MonthName(DmyAdd(vcAdd[5],,-1))
											case "13"
												lpprint "Value", "£50,000"
												lpprint "Date1", vcAdd[5]
												lpprint "Fee", "£5.00"
												lpprint "Month", MonthName(DmyAdd(vcAdd[5],,-1))
											case "14"
												lpprint "Value", "£75,000"
												lpprint "Date1", vcAdd[5]
												lpprint "Fee", "£7.00"
												lpprint "Month", MonthName(DmyAdd(vcAdd[5],,-1))
											case "15"
												lpprint "Value", "£100,000"
												lpprint "Date1", vcAdd[5]
												lpprint "Fee", "£9.00"
												lpprint "Month", MonthName(DmyAdd(vcAdd[5],,-1))
										end switch
										lpPrintLetter
									end if
								end if
							else
								|Part 2: update BILL...
								subtable Customer
									SameRecord
									vlOK = false
									if CustBillingGroup = 1, 3 and CustEndDate = '' then
										if UpperCase(vcAdd[1]) = "LAUNCH CANCEL" then
											|SPECIAL: Cancelled before first Customer bill...	
											CustClubUpgrade = vcAdd[5]
											CustClubLevel = 0
											CustProtectFee = 0
											vlOK = true
										else
											|Part 2 of process...
											CustClubUpgrade = vcAdd[5]
											nCreditAmount = CustProtectFee
											switch UpperCase(vcAdd[2])
												case 0			|Cancelled cover
													CustClubLevel = 0
													CustProtectFee = 0.00
													vlOK = true
												case "11"		|10k cover
													CustClubLevel = 11
													CustProtectFee = 2.00
													vlOK = true
												case "12"		|30k cover
													CustClubLevel = 12
													CustProtectFee = 3.00
													vlOK = true
												case "13"		|50k cover
													CustClubLevel = 13
													CustProtectFee = 5.00
													vlOK = true
												case "14"		|75k cover
													CustClubLevel = 14
													CustProtectFee = 7.00
													vlOK = true
												case "15"		|100k cover
													CustClubLevel = 15
													CustProtectFee = 9.00
													vlOK = true
												default
													|Error! - send email alert...
													ppSendEQMail "Bill","gkaufman@utilitywarehouse.co.uk","","","auto8 " & vcProbCode & " (Part 2) invalid Bill Protector level: " & vcAdd[2] & " on " & vcAccount,"","",""
											end switch
										end if
										if vlOK = true then
											ReplaceRecord
											vlProcessed = 1
											if UpperCase(vcAdd[1]) = "CANCEL" and nCreditAmount <> 0 then
												|Add credit for Bill Protector to Customer's account...
												ppAddChgNettNoVAT Today, "Bill Protector Refund", "", nCreditAmount, "GN0740"
											end if
										end if
									end if
								end subtable
							end if
							if vlOK = false then
								|Issue located so cancel comment...
								ComStatus = 7
								ComCompleteBy = "System"
								ComCompleteDate = Today
								ComCompleteTime = Now
								ComDetails &= Chr(13) & "Comment cancelled as the selected Bill Protector option is not available to this Customer."
								ReplaceRecord
							end if
						|end if


					|	IF THERE ARE ANY QUERIES WITH THIS CODE THEN PLEASE CONTACT GARY KAUFMAN !!!
					
					case "MP0240"		|Modified - GK - 13-02-2012 - for Express Day 2012 - Task Ref: 15577...
					
						|************************************************
						
						This method has been changed so that it now 
						creates a new CLI. This is due to issues 
						surrounding the billing of data.
						For example, if the Customer removes their data
						bundle from their existing CLI service, when we 
						get the data files in the following month there 
						is no record that the CLI used to have a data 
						bundle associated so the Customer is charged 
						when they have already paid for the data bundle 
						the previous month in advance.
						
						************************************************|

						subtable Customer
							SameRecord
							vcCLIRMOptID = ""
							subtable CLI
								SetIndex xcCLIUniqueSys
								FindRecord eq, vnComCLIUnique
								if SysError = 0 and CLIEndDate = '' then
									CLIEndReason = "M"
									CLIActPending = "0"
									|*
									if CLILiveDate >= Today then
										vdDate[1] = CLILiveDate
									else
										vdDate[1] = Today -1
									end if
									*|
									if CLILiveDate >= vdComActionDate then
										vdDate[1] = CLILiveDate
									else
										vdDate[1] = vdComActionDate
									end if
									CLIEndDate = DmyAdd(vdDate[1],-1,,)
									if vlUpdate = true then
										ReplaceRecord
									end if
									a = 0
									vcOptions = ""
									vdLR_Discount = ''
									vlLR_Discount = false
									subtable CLIOpts				|Set end date on all existing options
										SetIndex xcCLIRMOptId
										FirstRecord
										while SysError = 0
											|Capture Live options here...
											if CLIRMEndDate = '' and CLIRMOptID <> "" then
												|Capture non-data and non-call bundles here...
												if Left(CLIRMOptID, 3) <> "03B", "03T" then
													a+=1
													vcOptions[a] = CLIRMOptID
												|Capture existing live call bundle...
												elseif vlCustbillingGroup = 4 and vcAdd[6] = "" and vcAdd[8] = "" and Left(CLIRMOptID, 3) = "03T" then
													a+=1
													vcOptions[a] = CLIRMOptID
												|Capture existing live data bundle...
												elseif vlCustbillingGroup = 4 and vcAdd[7] = "" and vcAdd[9] = "" and Left(CLIRMOptID, 3) = "03B" then
													a+=1
													vcOptions[a] = CLIRMOptID
												end if
												CLIRMEndDate = DmyAdd(vdDate[1],-1,,)
												if vlUpdate = true then
													ReplaceRecord
												end if

											|Added - GK - 07-09-2012 - deal with line rental discount offer - Task Ref: 16269...
											elseif CLIRMEndDate >= vdDate[1] and Left(CLIRMOptID, 3) = "03X" and (CLIRMOptID <> "03X02") then
												a+=1
												vcOptions[a] = CLIRMOptID
												vdLR_Discount[1] = CLIRMEndDate
												vlLR_Discount = true
											end if
											NextRecord	
										end while
									end subtable
									
									if vlUpdate = true then
										InsertRecord true				|Insert Duplicate CLI
									end if
								
									ppuniquesys CLIUniqueSys		|Setup Unique CLI Sys Number
									vnCLIUniqueSys = CLIUniqueSys
									CLIEndDate = ''
									CLILiveDate = vdDate[1]
									CLIEndReason = ""
								
									|Ref: 16278 YL-11/09/2012 just remove UGU
									if vlCustbillingGroup <> 2 and  (CLIServiceLvl contains ".RGT.") >0  then
										Replace CLIServiceLvl, ".RGT.","."
									end if
									
									if vlUpdate = true then
										ReplaceRecord
									end if

									| Added - GK - 15-03-2012 - Ensure Mobile Prepay table is updated with new CLIUniqueSys - Task Ref: 15680...
									| New UniqueSys required else SQLDATA.JCL will not export record making IVR and Online topups fail for the number
									Subtable MobPrePa
										SetIndex xgMPPCLI
										FindRecord EQ, vcComCLI
										if SysError = 0 then
											MPPCLIUniqueSys = vnCLIUniqueSys	| New CLI's CLIUniqueSys
											MPPSIM = Lookup(CLISerialNumber1, vnCLIUniqueSys, xgCLIUniqueSys)
											MPPLiveDate = Lookup(CLILiveDate, vnCLIUniqueSys, xgCLIUniqueSys)
											MPPEndDate = Lookup(CLIEndDate, vnCLIUniqueSys, xgCLIUniqueSys)
											
											|MPPTopupPIN = "?????"
											if vlUpdate = true then
												ReplaceRecord
											end if
										else
											|Insert new record into MobPrePay table...
											BlankRecord
											MPPCLIUniqueSys = vnCLIUniqueSys
											MPPCLI = Lookup(CLINumber, vnCLIUniqueSys, xgCLIUniqueSys)
											MPPSIM = Lookup(CLISerialNumber1, vnCLIUniqueSys, xgCLIUniqueSys)
											|MPPTopupPIN = "?????"
											MPPAccountNo = vcAccount
											MPPLiveDate = Lookup(CLILiveDate, vnCLIUniqueSys, xgCLIUniqueSys)
											MPPEndDate = Lookup(CLIEndDate, vnCLIUniqueSys, xgCLIUniqueSys)
											|*
											MPPDebitNo = vaCardDetails[CARD_NUMBER]
											MPPDebitStart = vaCardDetails[CARD_START]
											MPPDebitExpiry = vaCardDetails[CARD_EXPIRY]
											MPPDebitIssue = vaCardDetails[CARD_ISSUE]
											MPPCCUnique = vnCardUnique
											*|
											if vlUpdate = true then
												InsertRecord
											end if
										end if
									end subtable
									
									if a > 0 then
										subtable CLIOpts
											for x = 1 to a
												BlankRecord
												CLIRMOptID = vcOptions[x]
												CLIRMStartDate = vdDate[1]
												|Added - GK - 07-09-2012 - deal with line rental discount offer - Task Ref: 16269...
												if vlLR_Discount = true then
													if Left(vcOptions[x], 3) = "03X" and vdLR_Discount[1] <> '' then
														CLIRMEndDate = vdLR_Discount[1]
													end if
												end if
												if vlUpdate = true then
													InsertRecord
												end if
											next x
										end subtable
									end if
									
									|Added - GK - 23-10-2012 - deal with line rental special offer - Task Ref: 16269...
									Replace CLIServiceLvl, ".OLD.", "."
									Replace CLIServiceLvl, "..", "."
									if vlLR_Discount = true then
										CLIServiceLvl &= ".OLD."
										Replace CLIServiceLvl, "..", "."
									end if

									|Modified - GK - 13-02-2012 - Task Ref: 15577...
									|Modified - GK - 08-06-2012 - Task Ref: 15975...
									if vcAdd[1] <> "" and vcAdd[2] <> "" then
										|Residential...

										|Added - GK - 23-06-2010 - remove the previously set ".RB." option - Task Ref: 12799...
										if (CLIServiceLvl contains ".BB") = 0 then
											|Does not already have a BlackBerry or Data Bundle...
											ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", "."
										elseif (CLIServiceLvl contains ".BBR", ".BBP", ".BBC") > 0 and UpperCase(vcAdd[2]) = "BLACKBERRY" and (UpperCase(vcAdd[1]) = "ADD", "CHANGE") then
											|Already has BlackBerry and adding BlackBerry...
											ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", "."
										elseif (CLIServiceLvl contains ".BBR", ".BBP", ".BBC") = 0 and UpperCase(vcAdd[2]) = "BLACKBERRY" and (UpperCase(vcAdd[1]) = "ADD", "CHANGE") then
											|Does not have BlackBerry but adding BlackBerry...
											ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", ".RB."
										elseif (CLIServiceLvl contains ".BBD", ".BBE", ".BBF", ".BBG", ".BBH", ".BBJ", ".BBK") > 0 and (UpperCase(vcAdd[2]) = "500 MB DATA BUNDLE", "DATA BUNDLE") and (UpperCase(vcAdd[1]) = "ADD", "CHANGE") then
											|Already has Data and adding Data...
											ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", "."
										elseif (CLIServiceLvl contains ".BBE") > 0 and UpperCase(vcAdd[2]) = "1 GB DATA BUNDLE" and (UpperCase(vcAdd[1]) = "ADD", "CHANGE") then
											|Already has Data and adding Data...
											ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", "."
										elseif (CLIServiceLvl contains ".BBK") > 0 and UpperCase(vcAdd[2]) = "2 GB DATA BUNDLE" and (UpperCase(vcAdd[1]) = "ADD", "CHANGE") then
											|Already has Data and adding Data...
											ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", "."
										elseif (CLIServiceLvl contains ".BBD", ".BBE", ".BBF", ".BBG", ".BBH", ".BBJ", ".BBK") = 0 and (UpperCase(vcAdd[2]) = "500 MB DATA BUNDLE", "DATA BUNDLE") and (UpperCase(vcAdd[1]) = "ADD", "CHANGE") then
											|Does not have Data but adding Data...
											ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", ".RB."
										elseif (CLIServiceLvl contains ".BBE") = 0 and UpperCase(vcAdd[2]) = "1 GB DATA BUNDLE" and (UpperCase(vcAdd[1]) = "ADD", "CHANGE") then
											|Does not have Data but adding Data...
											ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", ".RB."
										elseif (CLIServiceLvl contains ".BBK") = 0 and UpperCase(vcAdd[2]) = "2 GB DATA BUNDLE" and (UpperCase(vcAdd[1]) = "ADD", "CHANGE") then
											|Does not have Data but adding Data...
											ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", ".RB."
										elseif UpperCase(vcAdd[1]) = "REMOVE" then
											|Removing existing bundle...
											ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", ".RB."
										end if
										if vlUpdate = true then
											ReplaceRecord
										end if

										ppCLIServiceLvlReplace CLIServiceLvl, ".BB", "."
										switch UpperCase(vcAdd[1])
											case "ADD"
												if UpperCase(vcAdd[2]) = "500 MB DATA BUNDLE", "DATA BUNDLE" then
													|Added - GK - 08-06-2012 - Task Ref: 15975...
													|Modified - GK - 16-08-2012 - for Budget Control - Task Ref: 15975...
													if Left(CLIPromoCode, 5) = "MP085", "MP089" then
														ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBF."
														if vlCustbillingGroup = 1, 3 then
															vcCLIRMOptID = "03B08"
														else
															vcCLIRMOptID = "03B09"
														end if
													elseif Left(CLIPromoCode, 5) = "MP086", "MP090" then
														ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBG."
														if vlCustbillingGroup = 1, 3 then
															vcCLIRMOptID = "03B0A"
														else
															vcCLIRMOptID = "03B0B"
														end if
													elseif Left(CLIPromoCode, 5) = "MP087", "MP091" then
														ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBH."
														if vlCustbillingGroup = 1, 3 then
															vcCLIRMOptID = "03B0C"
														else
															vcCLIRMOptID = "03B0D"
														end if
													elseif Left(CLIPromoCode, 5) = "MP088", "MP092" then
														ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBJ."
														if vlCustbillingGroup = 1, 3 then
															vcCLIRMOptID = "03B0E"
														else
															vcCLIRMOptID = "03B0F"
														end if
													else
														ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBD."
														if vlCustbillingGroup = 1, 3 then
															vcCLIRMOptID = "03B01"
														else
															vcCLIRMOptID = "03B03"
														end if
													end if
												elseif UpperCase(vcAdd[2]) = "1 GB DATA BUNDLE" then
													ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBE."
													if vlCustbillingGroup = 1, 3 then
														vcCLIRMOptID = "03B06"
													else
														vcCLIRMOptID = "03B07"
													end if
												|Added - GK - 08-06-2012 - Task Ref: 15975...
												elseif UpperCase(vcAdd[2]) = "2 GB DATA BUNDLE" then
													ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBK."
													if vlCustbillingGroup = 1, 3 then
														vcCLIRMOptID = "03B0G"
													else
														vcCLIRMOptID = "03B0H"
													end if
												elseif UpperCase(vcAdd[2]) = "BLACKBERRY" then
													if vlCustbillingGroup = 1, 3 then
														vcCLIRMOptID = "03B02"
														ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBR."
													else
														ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBR."
														vcCLIRMOptID = "03B05"
													end if
													Replace CLIServiceLvl, "..", "."
												end if
												if vcCLIRMOptID <> "" then
													if vlUpdate = true then
														ReplaceRecord
													end if
												end if
												
												if vcCLIRMOptID <> "" then
													subtable CLIOpts
														SetIndex xcCLIRMOptId
														FindRecord eq, vcCLIRMOptID
														if SysError = 0 and CLIRMEndDate = '' then
															|Live entry - do nothing...
														else
															|Add new charging option...
															BlankRecord
															CLIRMOptID = vcCLIRMOptID
															CLIRMStartDate = vdDate[1]
															CLIRMEndDate = ''
															if vlUpdate = true then
																InsertRecord
															end if
															vlProcessed = true
														end if
													end subtable
												end if

											case "CHANGE"
												if UpperCase(vcAdd[2]) = "500 MB DATA BUNDLE", "DATA BUNDLE" then
													|Added - GK - 08-06-2012 - Task Ref: 15975...
													|Modified - GK - 16-08-2012 - for Budget Control - Task Ref: 15975...
													if Left(CLIPromoCode, 5) = "MP085", "MP089" then
														ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBF."
														if vlCustbillingGroup = 1, 3 then
															vcCLIRMOptID = "03B08"
														else
															vcCLIRMOptID = "03B09"
														end if
													elseif Left(CLIPromoCode, 5) = "MP086", "MP090" then
														ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBG."
														if vlCustbillingGroup = 1, 3 then
															vcCLIRMOptID = "03B0A"
														else
															vcCLIRMOptID = "03B0B"
														end if
													elseif Left(CLIPromoCode, 5) = "MP087", "MP091" then
														ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBH."
														if vlCustbillingGroup = 1, 3 then
															vcCLIRMOptID = "03B0C"
														else
															vcCLIRMOptID = "03B0D"
														end if
													elseif Left(CLIPromoCode, 5) = "MP088", "MP092" then
														ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBJ."
														if vlCustbillingGroup = 1, 3 then
															vcCLIRMOptID = "03B0E"
														else
															vcCLIRMOptID = "03B0F"
														end if
													else
														ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBD."
														if vlCustbillingGroup = 1, 3 then
															vcCLIRMOptID = "03B01"
														else
															vcCLIRMOptID = "03B03"
														end if
													end if
												elseif UpperCase(vcAdd[2]) = "1 GB BUNDLE", "1 GB DATA BUNDLE" then
													ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBE."
													if vlCustbillingGroup = 1, 3 then
														vcCLIRMOptID = "03B06"
													else
														vcCLIRMOptID = "03B07"
													end if
												|Added - GK - 08-06-2012 - Task Ref: 15975...
												elseif UpperCase(vcAdd[2]) = "2 GB BUNDLE", "2 GB DATA BUNDLE" then
													ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBK."
													if vlCustbillingGroup = 1, 3 then
														vcCLIRMOptID = "03B0G"
													else
														vcCLIRMOptID = "03B0H"
													end if
												elseif UpperCase(vcAdd[2]) = "BLACKBERRY" then
													if vlCustbillingGroup = 1, 3 then
														vcCLIRMOptID = "03B02"
														ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBR."
													else
														vcCLIRMOptID = "03B05"
														ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBP."
													end if
												end if
												if vcCLIRMOptID <> "" then
													if vlUpdate = true then
														ReplaceRecord
													end if
												end if
												if vcCLIRMOptID <> "" then
													subtable CLIOpts
														SetIndex xcCLIRMOptId
														FindRecord eq, vcCLIRMOptID
														if SysError = 0 and CLIRMEndDate = '' then
															|Live entry - do nothing...
														else
															|End all existing data options and then add new option...
															FindRecord ge, "03B"
															while SysError = 0 and Left(CLIRMOptID, 3) = "03B"
																if CLIRMEndDate = '' then
																	CLIRMEndDate = vdDate[1]
																	ReplaceRecord
																end if
																NextRecord
															end while
															|Add new charging option...
															BlankRecord
															CLIRMOptID = vcCLIRMOptID
															CLIRMStartDate = vdDate[1]
															CLIRMEndDate = ''
															if vlUpdate = true then
																InsertRecord
															end if
															vlProcessed = true
														end if
													end subtable
												end if

											case "REMOVE"
												if UpperCase(vcAdd[2]) = "500 MB DATA BUNDLE", "DATA BUNDLE" then
													|Added - GK - 08-06-2012 - Task Ref: 15975...
													|Modified - GK - 16-08-2012 - for Budget Control - Task Ref: 15975...
													if Left(CLIPromoCode, 5) = "MP085", "MP089" then
														if vlCustbillingGroup = 1, 3 then
															vcCLIRMOptID = "03B08"
														else
															vcCLIRMOptID = "03B09"
														end if
													elseif Left(CLIPromoCode, 5) = "MP086", "MP090" then
														if vlCustbillingGroup = 1, 3 then
															vcCLIRMOptID = "03B0A"
														else
															vcCLIRMOptID = "03B0B"
														end if
													elseif Left(CLIPromoCode, 5) = "MP087", "MP091" then
														if vlCustbillingGroup = 1, 3 then
															vcCLIRMOptID = "03B0C"
														else
															vcCLIRMOptID = "03B0D"
														end if
													elseif Left(CLIPromoCode, 5) = "MP088", "MP092" then
														if vlCustbillingGroup = 1, 3 then
															vcCLIRMOptID = "03B0E"
														else
															vcCLIRMOptID = "03B0F"
														end if
													else
														if vlCustbillingGroup = 1, 3 then
															vcCLIRMOptID = "03B01"
														else
															vcCLIRMOptID = "03B03"
														end if
													end if
												elseif UpperCase(vcAdd[2]) = "1 GB BUNDLE", "1 GB DATA BUNDLE" then
													if vlCustbillingGroup = 1, 3 then
														vcCLIRMOptID = "03B06"
													else
														vcCLIRMOptID = "03B07"
													end if
												|Added - GK - 08-06-2012 - Task Ref: 15975...
												elseif UpperCase(vcAdd[2]) = "2 GB BUNDLE", "2 GB DATA BUNDLE" then
													if vlCustbillingGroup = 1, 3 then
														vcCLIRMOptID = "03B0G"
													else
														vcCLIRMOptID = "03B0H"
													end if
												elseif UpperCase(vcAdd[2]) = "BLACKBERRY" then
													if vlCustbillingGroup = 1, 3 then
														vcCLIRMOptID = "03B02"
													else
														vcCLIRMOptID = "03B05"
													end if
												end if
												if vcCLIRMOptID <> "" then
													if vlUpdate = true then
														ReplaceRecord
													end if
												end if
												if vcCLIRMOptID <> "" then
													subtable CLIOpts
														SetIndex xcCLIRMOptId
														FindRecord eq, vcCLIRMOptID
														if SysError = 0 and CLIRMEndDate = '' then
															|End existing live data option...
															CLIRMEndDate = vdDate[1]
															if vlUpdate = true then
																ReplaceRecord
															end	if
															vlProcessed = true
														else
															|No Live entry - do nothing...
															vlProcessed = true
														end if
													end subtable
												end if
										end switch

									elseif vlCustbillingGroup = 4 then
										|Business...

										|Added - GK - 23-06-2010 - remove the previously set ".RB." option - Task Ref: 12799...
										if (CLIServiceLvl contains ".BB") = 0 then
											|Does not already have a BlackBerry or Data Bundle...
											ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", "."
										elseif (CLIServiceLvl contains ".BBR", ".BBP", ".BBC") > 0 and UpperCase(vcAdd[7]) = "OFFICE BLACKBERRY" then
											|Already has BlackBerry and adding BlackBerry...
											ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", "."
										elseif (CLIServiceLvl contains ".BBR", ".BBP", ".BBC") = 0 and UpperCase(vcAdd[7]) = "OFFICE BLACKBERRY" then
											|Does not have BlackBerry but adding BlackBerry...
											ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", ".RB."
										elseif (CLIServiceLvl contains ".BBD") > 0 and UpperCase(vcAdd[7]) = "OFFICE DATA BUNDLE" then
											|Already has Data and adding Data...
											ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", "."
										elseif (CLIServiceLvl contains ".BBD") = 0 and UpperCase(vcAdd[7]) = "OFFICE DATA BUNDLE" then
											|Does not have Data but adding Data...
											ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", ".RB."
										elseif UpperCase(vcAdd[9]) = "OFFICE BLACKBERRY", "OFFICE DATA BUNDLE" then
											|Removing existing bundle...
											ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", ".RB."
										end if
										if vlUpdate = true then
											ReplaceRecord
										end if
									
										if vcAdd[7] <> "" and vcAdd[9] <> "" then
											|Data Bundle change...
											ppCLIServiceLvlReplace CLIServiceLvl, ".BB.", "."

											if UpperCase(vcAdd[7]) = "OFFICE DATA BUNDLE" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".BB.", ".BBD."
												vcCLIRMOptID = "03B03"
											elseif UpperCase(vcAdd[7]) = "OFFICE BLACKBERRY" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".BB.", ".BBP."
												|Modified - GK - 14-04-2011 - Task Ref: 14356...
												if CLIPromoCode = "MP037C" then
													vcCLIRMOptID = "03B04"
												else
													vcCLIRMOptID = "03B05"
												end if
											end if
											if vcCLIRMOptID <> "" then
												if vlUpdate = true then
													ReplaceRecord
												end if
											end if
											if vcCLIRMOptID <> "" then
												subtable CLIOpts
													SetIndex xcCLIRMOptId
													FindRecord eq, vcCLIRMOptID
													if SysError = 0 and CLIRMEndDate = '' then
														|Live entry - do nothing...
													else
														|End all existing data options and then add new option...
														FindRecord ge, "03B"
														while SysError = 0 and Left(CLIRMOptID, 3) = "03B"
															if CLIRMEndDate = '' then
																CLIRMEndDate = vdDate[1]
																if vlUpdate = true then
																	ReplaceRecord
																end if
															end if
															NextRecord
														end while
														|Add new charging option...
														BlankRecord
														CLIRMOptID = vcCLIRMOptID
														CLIRMStartDate = vdDate[1]
														CLIRMEndDate = ''
														if vlUpdate = true then
															InsertRecord
														end if
														vlProcessed = true
													end if
												end subtable
											end if

										elseif vcAdd[7] <> "" and vcAdd[9] = "" then
											|Data Bundle add...

											ppCLIServiceLvlReplace CLIServiceLvl, ".BB.", "."

											if UpperCase(vcAdd[7]) = "OFFICE DATA BUNDLE" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".BB.", ".BBD."
												vcCLIRMOptID = "03B03"
											elseif UpperCase(vcAdd[7]) = "OFFICE BLACKBERRY" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".BB.", ".BBP."
												|Modified - GK - 14-04-2011 - Task Ref: 14356...
												if CLIPromoCode = "MP037C" then
													vcCLIRMOptID = "03B04"
												else
													vcCLIRMOptID = "03B05"
												end if
											end if
											if vcCLIRMOptID <> "" then
												if vlUpdate = true then
													ReplaceRecord
												end if
											end if
											if vcCLIRMOptID <> "" then
												subtable CLIOpts
													SetIndex xcCLIRMOptId
													FindRecord eq, vcCLIRMOptID
													if SysError = 0 and CLIRMEndDate = '' then
														|Live entry - do nothing...
													else
														|Add new charging option...
														BlankRecord
														CLIRMOptID = vcCLIRMOptID
														CLIRMStartDate = vdDate[1]
														CLIRMEndDate = ''
														if vlUpdate = true then
															InsertRecord
														end if
														vlProcessed = true
													end if
												end subtable
											end if
											
										elseif vcAdd[7] = "" and vcAdd[9] <> "" then
											|Data Bundle remove...
											
											ppCLIServiceLvlReplace CLIServiceLvl, ".BB.", "."

											if UpperCase(vcAdd[9]) = "OFFICE DATA BUNDLE" then
												vcCLIRMOptID = "03B03"
											elseif UpperCase(vcAdd[9]) = "OFFICE BLACKBERRY" then
												Replace CLIServiceLvl, "..", "."
												|Modified - GK - 14-04-2011 - Task Ref: 14356...
												if CLIPromoCode = "MP037C" then
													vcCLIRMOptID = "03B04"
												else
													vcCLIRMOptID = "03B05"
												end if
											end if
											if vcCLIRMOptID <> "" then
												if vlUpdate = true then
													ReplaceRecord
												end if
											end if
											if vcCLIRMOptID <> "" then
												subtable CLIOpts
													SetIndex xcCLIRMOptId
													FindRecord eq, vcCLIRMOptID
													if SysError = 0 and CLIRMEndDate = '' then
														|End existing live data option...
														CLIRMEndDate = vdDate[1]
														if vlUpdate = true then
															ReplaceRecord
														end if
														vlProcessed = true
													else
														|No Live entry - do nothing...
														vlProcessed = true
													end if
												end subtable
											end if
										end if

										if vcAdd[6] <> "" and vcAdd[8] <> "" then
											|Call Bolt-on change...

											ppCLIServiceLvlReplace CLIServiceLvl, ".T", "."

											if (UpperCase(vcAdd[6]) contains "FLEX300") > 0 then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TC."
												vcCLIRMOptID = "03T01"
											elseif (UpperCase(vcAdd[6]) contains "FLEX600") > 0 then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TD."
												vcCLIRMOptID = "03T02"
											elseif (UpperCase(vcAdd[6]) contains "FLEX1000") > 0 then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TE."
												vcCLIRMOptID = "03T03"
											elseif (UpperCase(vcAdd[6]) contains "CLUBMOBILE") > 0 then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TF."
												vcCLIRMOptID = "03T04"
											|Added - GK - 09-12-2010 - Task Ref: 13859...
											elseif (UpperCase(vcAdd[6]) contains "VALUE500") > 0 then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TG."
												vcCLIRMOptID = "03T05"
											elseif (UpperCase(vcAdd[6]) contains "VALUE800") > 0 then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TH."
												vcCLIRMOptID = "03T06"
											elseif (UpperCase(vcAdd[6]) contains "VALUEMAX") > 0 then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TJ."
												vcCLIRMOptID = "03T07"
											end if
											if vcCLIRMOptID <> "" then
												if vlUpdate = true then
													ReplaceRecord
												end if
											end if
											if vcCLIRMOptID <> "" then
												subtable CLIOpts
													SetIndex xcCLIRMOptId
													FindRecord eq, vcCLIRMOptID
													if SysError = 0 and CLIRMEndDate = '' then
														|Live entry - do nothing...
													else
														|End all existing data options and then add new option...
														FindRecord ge, "03T"
														while SysError = 0 and Left(CLIRMOptID, 3) = "03T"
															if CLIRMEndDate = '' then
																CLIRMEndDate = vdDate[1]
																if vlUpdate = true then
																	ReplaceRecord
																end if
															end if
															NextRecord
														end while
														|Add new charging option...
														BlankRecord
														CLIRMOptID = vcCLIRMOptID
														CLIRMStartDate = vdDate[1]
														CLIRMEndDate = ''
														if vlUpdate = true then
															InsertRecord
														end if
														vlProcessed = true
													end if
												end subtable
											end if
											
										elseif vcAdd[6] <> "" and vcAdd[8] = "" then
											|Call Bolt-on add...
											ppCLIServiceLvlReplace CLIServiceLvl, ".T", "."

											if (UpperCase(vcAdd[6]) contains "FLEX300") > 0 then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TC."
												vcCLIRMOptID = "03T01"
											elseif (UpperCase(vcAdd[6]) contains "FLEX600") > 0 then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TD."
												vcCLIRMOptID = "03T02"
											elseif (UpperCase(vcAdd[6]) contains "FLEX1000") > 0 then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TE."
												vcCLIRMOptID = "03T03"
											elseif (UpperCase(vcAdd[6]) contains "CLUBMOBILE") > 0 then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TF."
												vcCLIRMOptID = "03T04"
											|Added - GK - 09-12-2010 - Task Ref: 13859...
											elseif (UpperCase(vcAdd[6]) contains "VALUE500") > 0 then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TG."
												vcCLIRMOptID = "03T05"
											elseif (UpperCase(vcAdd[6]) contains "VALUE800") > 0 then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TH."
												vcCLIRMOptID = "03T06"
											elseif (UpperCase(vcAdd[6]) contains "VALUEMAX") > 0 then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TJ."
												vcCLIRMOptID = "03T07"
											end if
											if vcCLIRMOptID <> "" then
												if vlUpdate = true then
													ReplaceRecord
												end if
											end if
											if vcCLIRMOptID <> "" then
												subtable CLIOpts
													SetIndex xcCLIRMOptId
													FindRecord eq, vcCLIRMOptID
													if SysError = 0 and CLIRMEndDate = '' then
														|Live entry - do nothing...
													else
														|Add new charging option...
														BlankRecord
														CLIRMOptID = vcCLIRMOptID
														CLIRMStartDate = vdDate[1]
														CLIRMEndDate = ''
														if vlUpdate = true then
															InsertRecord
														end if
														vlProcessed = true
													end if
												end subtable
											end if

										elseif vcAdd[6] = "" and vcAdd[8] <> "" then
											|Call Bolt-on remove...
											ppCLIServiceLvlReplace CLIServiceLvl, ".T", "."

											if (UpperCase(vcAdd[8]) contains "FLEX300") > 0 then
												vcCLIRMOptID = "03T01"
											elseif (UpperCase(vcAdd[8]) contains "FLEX600") > 0 then
												vcCLIRMOptID = "03T02"
											elseif (UpperCase(vcAdd[8]) contains "FLEX1000") > 0 then
												vcCLIRMOptID = "03T03"
											elseif (UpperCase(vcAdd[8]) contains "CLUBMOBILE") > 0 then
												vcCLIRMOptID = "03T04"
											|Added - GK - 09-12-2010 - Task Ref: 13859...
											elseif (UpperCase(vcAdd[8]) contains "VALUE500") > 0 then
												vcCLIRMOptID = "03T05"
											elseif (UpperCase(vcAdd[8]) contains "VALUE800") > 0 then
												vcCLIRMOptID = "03T06"
											elseif (UpperCase(vcAdd[8]) contains "VALUEMAX") > 0 then
												vcCLIRMOptID = "03T07"
											end if
											if vcCLIRMOptID <> "" then
												if vlUpdate = true then
													ReplaceRecord
												end if
											end if
											if vcCLIRMOptID <> "" then
												subtable CLIOpts
													SetIndex xcCLIRMOptId
													FindRecord eq, vcCLIRMOptID
													if SysError = 0 and CLIRMEndDate = '' then
														|End existing live data option...
														CLIRMEndDate = vdDate[1]
														if vlUpdate = true then
															ReplaceRecord
														end if
														vlProcessed = true
													else
														|No Live entry - do nothing...
														vlProcessed = true
													end if
												end subtable
											end if
										end if

										|If OK then apply an admin charge...
										if vlProcessed = true then
											subtable Customer
												SameRecord
												|PUBLISH:FIN-660 23-05-2017 GK - added extra parameter to facilitate the Finance SAP code...
												ppAddChgNettUpStd Today, "Mobile Add-on Administration Charge", vcComCLI, 10.00, vcProbCode, ""
											end subtable
										end if
									end if

									|*
										GK - Send a service order to T-Mobile (regardless) as per conversation
										with Clifford to make sure that they are on the correct profile...
									*|
									if vlProcessed = true then
										CLIActPending = 2
										if vlUpdate = true then
											ReplaceRecord
										end if
									end if
								else
									|Added - GK - 28-01-2013 - to monitor DEAD CLI's...
									vlProcessed = false
									|*
									|Added - GK - 28-01-2013 - to monitor DEAD CLI's...
									if CLIEndDate <> '' then
										ppSendEQMail "Bill","GKaufman@utilitywarehouse.co.uk","","","MP0240: Bundle Change on DEAD CLI", vcAccount&" , "&vcComCLI&" , "&vcProbCode&" , "&vcAdd[1]&" , "&vcAdd[2]&" , "&vnComCLIUnique, "",""
									end if
									*|
								end if
							end subtable
						end subtable
						


					case "MP0303"				|New T-Mobile to T-Mobile Migration Enquiry (in TESTING)
												|Gary Kaufman - 07-10-2005 - Task Ref: 00970...
												|GK - 22-12-2005 - deal with the Blackberry "BBP" & "BBC" CLIServiceLvl - Task Ref: 01549...
												|GK - 01-08-2008 - added code to deal with Mobile Pre-Pay - Task Ref: 06349...
												|GK - 21-05-2010 - added code to deal with the new Express Day 2010 Mobile tariffs - Task Ref: 12288...
												|GK - 23-06-2010 - added code to remove the ".RB." option if BlackBerry is selected in ComAdditional8 - Task Ref: 12799...
												|GK - 18-08-2010 - added code to check if the CLI has an end date and if so then DO NOT process - Task Ref: 13191...
												|GK - 29-09-2010 - added code to remove a SOC from the old mobile pre-pay CLI number - Task Ref: 13414...
												|GK - 07-09-2012 - added code to deal with a CLI that is receiving a "special offer" line rental discount - Task Ref: 16269...
												|YL - 11/09/2012 - added code to deal with "UGU", task ref 16278
												|GK - 06-03-2013 - made changes for the Express Day mobiles - Task Ref: 16906...
												
												
						|if vcComCLI <> "General" then
						if vcComCLI <> "General" and Lookup(CLIEndDate, vnComCLIUnique, xgCLIUniqueSys) = '' then
							
							vsUser = ComEnteredBy
							
							vcOptions = ""
						
							subtable Customer
								SameRecord
								subtable CLI
									vnCLIUniqueSys = vnComCLIUnique	|Capture the CLIUniqueSys and use this
									SetIndex xgCLIUniqueSys			|field to find the correct CLI as there
									FindRecord eq, vnCLIUniqueSys	|may be a number of dead duplicates.
									vdNewDate = vcAdd[1]
									CLIEndDate = vdNewDate-1
									|Added - GK - 04-09-2008 - Task Ref: 06769...
									CLIEndReason = "M"
									CLIActPending = "0"
									
									vdCLIMinTermEnd = CLIMinTermEnd
									vnCLIContractTerm = CLIContractTerm
									vdCLILastUpgrade = CLILastUpgrade
									vcCLIServiceLvl = CLIServiceLvl
									if CLIMinTermEnd >= Today then
										CLIMinTermEnd = ''
										CLIContractTerm = 0
									end if
									|CLILastUpgrade = ''
									if vlUpdate = true then
										ReplaceRecord
									end if

									|Added - GK - 29-09-2010 - Task Ref: 13414...
									if (CLIServiceLvl contains ".Z") > 0 then
										print "Sent to CLIPS (testing!!!)"
										|ppSendToCLIPS "SOCOFF", CLINumber, CLIServiceType, CLIServiceLvl, CLITariff, CLICarrierTariff, " SIM=|" & CLISerialNumber1 & "| ANum1=|" & CLIANumber2 & "| ANum2=|" & CLIANumber3 & "|"
									end if
									
									vcLR_Discount = ""
									vdLR_Discount = ''
									vlLR_Discount = false
									
									subtable CLIOpts				|Set end date on all existing options
										SetIndex xcCLIRMOptId
										FirstRecord
										while SysError = 0

											|Added - GK - 06-03-2013 - Task Ref: 16906...
											if Left(CLIRMOptID, 3) = "03H" and (CLIRMEndDate = '' or CLIRMEndDate > vdNewDate) then
												vcOptions[5] = CLIRMOptID
											end if
											
											if CLIRMEndDate = '' then CLIRMEndDate = vdNewDate-1
											
											|Added - GK - 07-09-2012 - Capture special line rental discount option - Task Ref: 16269...
											|Modified - GK - 23-10-2012 - do not transfer over a "long term / permanent" discount...
											if (Lookup(PromoTariff, vcAdd[2], xgPromocode) = "030R") and \
											Left(CLIRMOptID, 3) = "03X" and CLIRMEndDate >= (vdNewDate-1) and (CLIRMOptID <> "03X02") then
												vlLR_Discount = true
												vcLR_Discount = CLIRMOptID
												vdLR_Discount[1] = CLIRMEndDate
											end if
											
											if vlUpdate = true then
												ReplaceRecord
											end if
											NextRecord	
										end while
									end subtable
									
									if vlUpdate = true then
										InsertRecord true				|Insert Duplicate CLI
									end if
									
									|vcAdd[1]  = Start Date
									|vcAdd[2]  = New CLIPromoCode
									|vcAdd[3]  = Options (RPC)
									|vcAdd[4]  = Mobile Security Pin (04-11-2008 - GK - as per task ref: 06349)
									|vcAdd[5]  = ValuePay Top-Up (13-11-2008 - GK - as per task ref: 06349)
									|vcAdd[6]  = Admin Fee - YES or NO
									|vcAdd[7]  = Contract Term in Months
									
									|vcAdd[8]  = Data Bundle = "NONE", "BLACKBERRY", "300 MB"        - used to be CLIUniqueSys (on original "old" CLI number)
									
									|vcAdd[9]  = New Loyalty Level
									|vcAdd[10] = Line Rental Code for new mobile service taken
									
															
									ppuniquesys CLIUniqueSys		|Setup Unique CLI Sys Number
									vnCLIUniqueSys = CLIUniqueSys
									CLIEndDate = ''
									|Added - GK - 04-09-2008 - Task Ref: 06769...
									CLIEndReason = ""
									CLILiveDate = vdNewDate
									|CLILoyaltyStart = vdNewDate
									CLILoyaltyStart = ''
									CLIPromoCode = vcAdd[2]
									CLIFreeTexts = Lookup(PromoFreeTexts,vcAdd[2],xgPromocode)
									|Re-apply existing CLIServiceLvl...
									|GK - 21-02-2007 - Added option for "removing" Blackberry - Task Ref: 03919...
									if vcCLIServiceLvl contains ".BB" then
										CLIServiceLvl = ".RB."
									else
										CLIServiceLvl = ""
									end if
									if vcCLIServiceLvl contains ".OV." then
										CLIServiceLvl &= ".OV."
									end if
									
									|Added - GK - 03-06-2011...
									if (vcCLIServiceLvl contains ".OHS") > 0 then
										CLIServiceLvl &= ".OHS."
									elseif (vcCLIServiceLvl contains ".OHA") > 0 then
										CLIServiceLvl &= ".OHA."
									elseif (vcCLIServiceLvl contains ".OHP") > 0 then
										CLIServiceLvl &= ".OHP."
									|Added - GK - 18-02-2013 - Task Ref: 16906...
									elseif (vcCLIServiceLvl contains ".OHN") > 0 then
										CLIServiceLvl &= ".OHN."
									end if
									Replace CLIServiceLvl, "..", "."

									|*
									if vcCLIServiceLvl contains ".UI." then
										CLIServiceLvl &= ".UI."
									end if
									if vcCLIServiceLvl contains ".UR." then
										CLIServiceLvl &= ".UR."
									end if
									if vcCLIServiceLvl contains ".UA." then
										CLIServiceLvl &= ".UA."
									end if
									*|
									
									|Added - GK - 21-12-2009 - Task Ref: 11561 - check if the "old" CLI was on Mobile Pre-Pay and if so then remove the "unbars"...
									if CLITariff <> "030P" then
										if vcCLIServiceLvl contains ".UI." then
											CLIServiceLvl &= ".UI."
										end if
										if vcCLIServiceLvl contains ".UR." then
											CLIServiceLvl &= ".UR."
										end if
										if vcCLIServiceLvl contains ".UA." then
											CLIServiceLvl &= ".UA."
										end if
									|If old tariff was Mobile Pre-Pay then set the CLICreditLimit up...
									elseif CLITariff = "030P" then
										if CLICreditLimit = 0 then
											if Lookup(CustLiveDate) <= DmyAdd(Today,-90) then
												CLICreditLimit = 42.55
											else
												CLICreditLimit = 86.99
											end if
										end if
									end if
									
									CLIServiceLvl &= ".NT."
									CLILoyaltyLevel = vcAdd[9]
									CLILoyaltyNxtCng = ''
									CLILastUpgrade = vdCLILastUpgrade
									|*
									if vcAdd[7] <> 0 then
										CLIMinTermEnd = DmyAdd(vdNewDate,,vcAdd[7],)
										CLIContractTerm = vcAdd[7]
									end if
									*|
									|Modified - GK - 08-09-2008 - Task Ref: 06282...
									|Modified - GK - 16-03-2011 - Task Ref: 14223...
									vnTemp3 = vcAdd[7]
									if vnTemp3 <> 0 then
										if vnTemp3 <> vnCLIContractTerm then
											CLIMinTermEnd = DmyAdd(Today,,vnTemp3)
											CLIContractTerm = vcAdd[7]
										else
											CLIMinTermEnd = vdCLIMinTermEnd
											CLIContractTerm = vnCLIContractTerm
										end if
									end if
									
									|Added - GK - 07-09-2012 - deal with line rental special offer - Task Ref: 16269...
									Replace CLIServiceLvl, ".OLD.", "."
									Replace CLIServiceLvl, "..", "."
									if vcLR_Discount <> "" and vlLR_Discount = true then
										CLIServiceLvl &= ".OLD."
										Replace CLIServiceLvl, "..", "."
									end if

									|Set the Tariff Change Flag...
									switch Lookup(PromoTariff,vcAdd[2],xgPromocode)
										|Added - GK - 08-03-2013 - as there wwas NO provision for Mobile Broadband - Task Ref: 16906...
										case "030Q"			|Mobile Broadband
											Replace CLIServiceLvl, ".DL1.", "."
											Replace CLIServiceLvl, ".DL3.", "."
											Replace CLIServiceLvl, "..", "."
											switch vcAdd[2]
												case "MP074", "MP075", "MP076", "MP074C", "MP083C"
													CLIServiceLvl &= ".DL1."
												case "MP077", "MP078", "MP079", "MP077C", "MP084C"
													CLIServiceLvl &= ".DL1."
											end switch
										
										case "030P"			|Added - GK - 31-07-2008 - Task Ref: 06349...
											|Mobile Pre-Pay
											Replace CLIFlag, ".TP.", "."
											CLIFlag &= ".TP."
											Replace CLIServiceLvl, ".ZY.", "."
											Replace CLIServiceLvl, ".ZZ.", "."
											CLIServiceLvl &= ".ZZ."
											|Added - GK - 21-12-2009 - Task Ref: 11561...
											Replace CLIServiceLvl, ".UI.", "."
											Replace CLIServiceLvl, ".UR.", "."
											CLIServiceLvl &= ".UI."
											CLIServiceLvl &= ".UR."
											CLILoyaltyLevel = ""
											CLIMinTermEnd = ''
											CLIContractTerm = 0
											CLICreditLimit = 0
											CLICallControl = 0
											
										case "030E"
											|Added - GK - 20-04-2011...
											if vcAdd[2] = "MP082C" then
		 										CLISubTariff = "111111"
											else
												CLISubTariff = "222222"
											end if
											Replace CLIFlag, ".TO.", "."
											CLIFlag &= ".TO."
											if vcAdd[2] = "MP038C" then
												Replace CLIServiceLvl, ".RB.", "."
												Replace CLIServiceLvl, ".BBP.", "."
												CLIServiceLvl &= ".BBP."
											elseif vcAdd[2] = "MP039C" then
												Replace CLIServiceLvl, ".RB.", "."
												Replace CLIServiceLvl, ".BBC.", "."
												CLIServiceLvl &= ".BBC."
											end if
										case "030F"
											Replace CLIFlag, ".TC.", "."
											CLIFlag &= ".TC."
										case "030G"
											Replace CLIFlag, ".TV.", "."
											CLIFlag &= ".TV."
											|Added - GK - 30-01-2006...
											if vcAdd[2] = "MP044" then
												|Added - GK - 31-01-2006 - Task Ref: 01720...
												Replace CLIServiceLvl, ".RB.", "."
												Replace CLIServiceLvl, ".BBR.", "."
												CLIServiceLvl &= ".BBR."
											end if
										|Added for ValueTalk - GK - 24-09-2007 - Task Ref: 04990...
										case "030H"
											Replace CLIFlag, ".TT.", "."
											CLIFlag &= ".TT."
											Replace CLIServiceLvl, ".V1.", "."
											Replace CLIServiceLvl, ".V2.", "."
											Replace CLIServiceLvl, ".V3.", "."
											switch vcAdd[2]
												case "MP047", "MP048"
													CLIServiceLvl &= ".V1."
												case "MP049", "MP050"
													CLIServiceLvl &= ".V2."
												case "MP051", "MP052"
													CLIServiceLvl &= ".V3."
											end switch

										|Added for Express Day 2010 new mobile tariffs - GK - 06-05-2010 - Task Ref: 12288...
										case "030J"				|Flex 300...
											Replace CLIFlag, ".TF.", "."
											CLIFlag &= ".TF."
											Replace CLIServiceLvl, ".ZY.", "."
											Replace CLIServiceLvl, ".ZZ.", "."
										case "030K"				|Flex 600...
											Replace CLIFlag, ".TF.", "."
											CLIFlag &= ".TF."
											Replace CLIServiceLvl, ".ZY.", "."
											Replace CLIServiceLvl, ".ZZ.", "."
										case "030L"				|Flex 1000...
											Replace CLIFlag, ".TF.", "."
											CLIFlag &= ".TF."
											Replace CLIServiceLvl, ".ZY.", "."
											Replace CLIServiceLvl, ".ZZ.", "."
										case "030M"				|ClubMobile...
											Replace CLIFlag, ".TM.", "."
											CLIFlag &= ".TM."
											Replace CLIServiceLvl, ".ZY.", "."
											Replace CLIServiceLvl, ".ZZ.", "."
										case "030N"				|FreeText...
											Replace CLIFlag, ".TS.", "."
											CLIFlag &= ".TS."
											Replace CLIServiceLvl, ".ZY.", "."
											Replace CLIServiceLvl, ".ZZ.", "."
										|Added - GK - 09-12-2010 - added new Value Tariff - Task Ref: 13837...
										case "030R"
											Replace CLIFlag, ".TW.", "."
											CLIFlag &= ".TW."
											Replace CLIServiceLvl, ".ZY.", "."
											Replace CLIServiceLvl, ".ZZ.", "."

											|Added - GK - 03-05-2011 - Set the CLIServiceLvl codes for minute bundles here - Task Ref: 14509...
											|Modified - GK - 02-03-2012 - Business Club Value Mobiles - Task Ref: 15640...
											|Modified - GK - 16-08-2012 - for Budget Control - Task Ref: 15975...
											if Left(CLIPromoCode, 5) = "MP068", "MP071" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TG."
												CLISubTariff = "333111"
											elseif Left(CLIPromoCode, 5) = "MP069", "MP072" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TH."
												CLISubTariff = "444111"
											elseif Left(CLIPromoCode, 5) = "MP070", "MP073" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TJ."
												CLISubTariff = "555111"
											|Added - GK - 08-06-2012 - Task Ref: 15975...
											elseif Left(CLIPromoCode, 5) = "MP085", "MP089" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TK."
												CLISubTariff = "222111"
											elseif Left(CLIPromoCode, 5) = "MP086", "MP090" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TL."
												CLISubTariff = "333111"
											elseif Left(CLIPromoCode, 5) = "MP087", "MP091" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TM."
												CLISubTariff = "444111"
											elseif Left(CLIPromoCode, 5) = "MP088", "MP092" then
												ppCLIServiceLvlReplace CLIServiceLvl, ".T", ".TN."
												CLISubTariff = "555111"
											end if
									end switch
									Replace CLIServiceLvl, "..", "."
									Replace CLIFlag, "..", "."
									|Modified - GK - 18-08-2010 - optimise repeated code from above - Task Ref: 12288...
									|Modified - GK - 01-03-2011 - Value Budget Control - Task Ref: 14222...
									|Modified - GK - 16-08-2012 - for Budget Control - Task Ref: 15975...
									switch vcAdd[2]
										case "MP055", "MP057", "MP059", "MP061", "MP063", "MP071", "MP072", "MP073", "MP089", "MP089C", "MP090", "MP090C", "MP091", "MP091C", "MP092", "MP092C"
											Replace CLIServiceLvl, ".ZY.", "."
											CLIServiceLvl &= ".ZY."
											|Added - GK - 21-12-2009 - Task Ref: 11561...
											if vcCLIServiceLvl contains ".UI." then
												CLIServiceLvl &= ".UI."
											end if
											if vcCLIServiceLvl contains ".UR." then
												CLIServiceLvl &= ".UR."
											end if
											if vcCLIServiceLvl contains ".UA." then
												CLIServiceLvl &= ".UA."
											end if
											CLICreditLimit = 0
											CLICallControl = 0
											|*
											|Removed - GK - 21-09-2010...
											Replace CLIServiceLvl, ".UI.", "."
											Replace CLIServiceLvl, ".UR.", "."
											CLIServiceLvl &= ".UI."
											CLIServiceLvl &= ".UR."
											CLILoyaltyLevel = ""
											CLIMinTermEnd = ''
											CLIContractTerm = 0
											*|
									end switch
									Replace CLIServiceLvl, "..", "."
									Replace CLIServiceLvl, "..", "."
									Replace CLIServiceLvl, "..", "."
									
									if vlUpdate = true then
										ReplaceRecord
									end if
									vdDate[1] = vcAdd[1]
									vcCLIServiceLvl = ""
									
									|Added - GK - 07-09-2012 - deal with line rental special offer - Task Ref: 16269...
									if vcLR_Discount <> "" and vlLR_Discount = true then
										subtable CLIOpts
											BlankRecord
											CLIRMOptID = vcLR_Discount
											CLIRMStartDate = vdNewDate
											CLIRMEndDate = vdLR_Discount[1]
											if vlUpdate = true then
												InsertRecord
											end if
										end subtable
									end if


									if vlCustbillingGroup <> 2 then
									
										|2 x letters per new tariff
										
										|GK - 26-11-2004...
										|Modified - GK - 27-03-2006 - letters were the wrong way around - i.e SIM vs Handset...
										switch vcAdd[2]
											case "MP040"
												vcLetterID = "MP0303_CC_SIM"
											case "MP041"
												vcLetterID = "MP0303_CC"
											case "MP042"
												vcLetterID = "MP0303_VC_SIM"
											case "MP043"
												vcLetterID = "MP0303_VC"

											|Added for ValueTalk - GK - 24-09-2007 - Task Ref: 04990...
											case "MP047"
												vcLetterID = "MP0303_VT_1_SIM"
											case "MP048"
												vcLetterID = "MP0303_VT_1"
											case "MP049"
												vcLetterID = "MP0303_VT_2_SIM"
											case "MP050"
												vcLetterID = "MP0303_VT_2"
											case "MP051"
												vcLetterID = "MP0303_VT_3_SIM"
											case "MP052"
												vcLetterID = "MP0303_VT_3"
											
											|Added - GK - 27-03-2006 - Task Ref: 02128...
											case "MP044", "MP038C", "MP039C"
												if UpperCase(Left(CLISerialNumber2, 3)) = "SIM" or vcAdd[7] = "0" then
													vcLetterID = "MP0303_BB_SIM"
												else
													vcLetterID = "MP0303_BB"
												end if
											|Modified - GK - 09-12-2010 - added new Value Tariff - Task Ref: 13837...
											|Modified - GK - 01-03-2011 - Value Budget Control - Task Ref: 14222...
											|Modified - GK - 02-03-2012 - Business Club Value Mobiles - Task Ref: 15640...
											|Modified - GK - 08-06-2012 - Task Ref: 15975...
											|Modified - GK - 16-08-2012 - for Budget Control - Task Ref: 15975...
											case "MP053", "MP054", "MP055", "MP056", "MP057", "MP058", "MP059", "MP060", "MP061", "MP062", "MP063", "MP068", "MP069", "MP070", "MP068C", "MP069C", "MP070C", "MP071", "MP072", "MP073", \
											"MP085", "MP085C", "MP086", "MP086C", "MP087", "MP087C", "MP088", "MP088C", "MP089", "MP089C", "MP090", "MP090C", "MP091", "MP091C", "MP092", "MP092C"
												vcLetterID = "MP0303_" & vcAdd[2]
										end switch
										
										|*
										printerID = 1
										lpLoadHeaders
										lpprint "CliNumber", vcComCLI
										lpprint "date1", StrDate(vdDate[1], "%0d %0m %Year")
										lpprint "date2", StrDate(vdDate[1], "%0d %0m %Year")
										lpprint "date3", StrDate(vdDate[1], "%0d %0m %Year")
										lpprint "date4", StrDate(vdDate[1], "%0d %0m %Year")

										|Number of months...
										lpprint "Number", vcAdd[7]
										
										if UpperCase(vcAdd[6]) = "YES" then
											lpprint "Adminfee", ".  The £10.00 administration charge for changing tariff will be included on your next monthly invoice." 
										else
											lpprint "Adminfee", "."
										end if
										lpPrintLetter
										*|
									end if
									
									CLITariff = Lookup(PromoTariff,vcAdd[2],xgPromocode)				|Lookup the tariff
									CLIServiceType = "03"												|Set the CLI Service type
									CLICarrierTariff = Lookup(Promo_NetTariff,vcAdd[2],xgPromocode)		|Lookup the network tariff
									CLIOwnership = false
									CLIActPending = "3"
									if vlUpdate = true then
										ReplaceRecord
									end if
									|vcOptions = ""
									vcOptions[1] = vcAdd[3]								|Add RPC
									vcOptions[2] = vcAdd[10]							|Add Monthly Line Rental
									
									|Get Loyalty Level...
									switch vcAdd[9]
										case "8"
											vcOptions[3] = "03DL8"						|Loyalty Level 8
										case "9"
											vcOptions[3] = "03DL9"						|Loyalty Level 9
										default
											vcOptions[3] = ""							|No Loyalty Level
									end switch
									
									|Added - GK - 06-05-2010 - Express Day 2010 Data Bundles - Task Ref: 12288...
									if vcAdd[8] <> "", "NONE" then
									
										|Modified - GK - 02-03-2012 - Business Club Value Mobiles - Task Ref: 15640...
										|Modified - GK - 08-06-2012 - Task Ref: 15975...
										|Modified - GK - 16-08-2012 - for Budget Control - Task Ref: 15975...
										if vcAdd[8] = "DATA BUNDLE" then
											switch Left(CLIPromoCode, 5)
												case "MP085", "MP089"
													ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBF."
													if vlCustbillingGroup <> 2, 4 then
														vcOptions[4] = "03B08"
													else
														vcOptions[4] = "03B09"
													end if
												case "MP086", "MP090"
													ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBG."
													if vlCustbillingGroup <> 2, 4 then
														vcOptions[4] = "03B0A"
													else
														vcOptions[4] = "03B0B"
													end if
												case "MP087", "MP091"
													ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBH."
													if vlCustbillingGroup <> 2, 4 then
														vcOptions[4] = "03B0C"
													else
														vcOptions[4] = "03B0D"
													end if
												case "MP088", "MP092"
													ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBJ."
													if vlCustbillingGroup <> 2, 4 then
														vcOptions[4] = "03B0E"
													else
														vcOptions[4] = "03B0F"
													end if
												default
													vcOptions[4] = ""
											end switch
										elseif vcAdd[8] = "BLACKBERRY" then
											|Added - GK - 23-06-2010 - remove the previously set ".RB." option - Task Ref: 12799...
											if (vcCLIServiceLvl contains ".BBR", ".BBP", ".BBC") > 0 then
												|Already has BlackBerry...
												ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", "."
											elseif (vcCLIServiceLvl contains ".BB") > 0 then
												|Used to have Data...
												ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", ".RB."
											elseif (vcCLIServiceLvl contains ".BB") = 0 then
												|Did not previously have BlackBerry or Data...
												ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", "."
											end if
											if vlUpdate = true then
												ReplaceRecord
											end if
											if vlCustbillingGroup <> 2, 4 then
												vcOptions[4] = "03B02"						|Add BlackBerry Bundle Option - Residential
											else
												vcOptions[4] = "03B05"						|Add BlackBerry Bundle Option - Business
											end if
										elseif vcAdd[8] = "300 MB", "500 MB" then
											|Added - GK - 23-06-2010 - remove the previously set ".RB." option - Task Ref: 12799...
											if (vcCLIServiceLvl contains ".BBR", ".BBP", ".BBC") > 0 then
												|Used to have BlackBerry...
												ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", ".RB."
											elseif (vcCLIServiceLvl contains ".BB") > 0 then
												|Already has Data...
												ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", "."
											elseif (vcCLIServiceLvl contains ".BB") = 0 then
												|Did not previously have BlackBerry or Data...
												ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", "."
											end if
											if vlUpdate = true then
												ReplaceRecord
											end if
											if vlCustbillingGroup <> 2, 4 then
												vcOptions[4] = "03B01"						|Add 500 MB Data Bundle Option - Residential
											else
												vcOptions[4] = "03B03"						|Add 500 MB Data Bundle Option - Business
											end if
										|Added - GK - 14-02-2012 - Task Ref: 15577...
										elseif vcAdd[8] = "1 GB" then
											|Added - GK - 23-06-2010 - remove the previously set ".RB." option - Task Ref: 12799...
											if (vcCLIServiceLvl contains ".BBR", ".BBP", ".BBC") > 0 then
												|Used to have BlackBerry...
												ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", ".RB."
											elseif (vcCLIServiceLvl contains ".BB") > 0 then
												|Already has Data...
												ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", "."
											elseif (vcCLIServiceLvl contains ".BB") = 0 then
												|Did not previously have BlackBerry or Data...
												ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", "."
											end if
											if vlUpdate = true then
												ReplaceRecord
											end if
											if vlCustbillingGroup <> 2, 4 then
												vcOptions[4] = "03B06"						|Add 1 GB Data Bundle Option - Residential
											else
												vcOptions[4] = "03B07"						|Add 1 GB Data Bundle Option - Business
											end if
										|Added - GK - 08-06-2012 - Task Ref: 15975...
										elseif vcAdd[8] = "2 GB" then
											|Added - GK - 23-06-2010 - remove the previously set ".RB." option - Task Ref: 12799...
											if (vcCLIServiceLvl contains ".BBR", ".BBP", ".BBC") > 0 then
												|Used to have BlackBerry...
												ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", ".RB."
											elseif (vcCLIServiceLvl contains ".BB") > 0 then
												|Already has Data...
												ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", "."
											elseif (vcCLIServiceLvl contains ".BB") = 0 then
												|Did not previously have BlackBerry or Data...
												ppCLIServiceLvlReplace CLIServiceLvl, ".RB.", "."
											end if
											if vlUpdate = true then
												ReplaceRecord
											end if
											if vlCustbillingGroup <> 2, 4 then
												vcOptions[4] = "03B0G"						|Add 2 GB Data Bundle Option - Residential
											else
												vcOptions[4] = "03B0H"						|Add 2 GB Data Bundle Option - Business
											end if

										else
											vcOptions[4] = ""
										end if
									else
										vcOptions[4] = ""
									end if

									|Added - GK - 26-10-2008...
									|Modified - GK - 01-03-2011 - Value Budget Control - Task Ref: 14222...
									|Modified - GK - 16-08-2012 - for Budget Control - Task Ref: 15975...
									if CLITariff = "030P" or (Left(CLIPromoCode, 5) = "MP055", "MP057", "MP059", "MP061", "MP063", "MP071", "MP072", "MP073", "MP089", "MP090", "MP091", "MP092") then
										vlProcessed = 1
										|Added - GK - 13-11-2008 - Task ref: 06349...
										if vcAdd[5] <> "", "0", "0.00" then
											subtable Customer
												SameRecord
												subtable Comms
													BlankRecord
													ComProbCode = "MP1000"
													ComDate = Today
													ComTime = Now
													ComActionTime = Now
													ComActionDate = Today
													ComStatus = 2
													ComAdditional1 = vcAdd[5]
													ComAdditional2 = "Account"
													ComAdditional9 = ""
													ComAdditional10 = ""
													ComEnteredBy = "!" & vsUser
													ComCLIService = vcComCLI
													ComCLIUniqueSys = vnCLIUniqueSys
													
													|Modified - GK - 01-03-2011 - Value Budget Control - Task Ref: 14222...
													|Modified - GK - 16-08-2012 - for Budget Control - Task Ref: 15975...
													if Left(vcAdd[2], 5) = "MP055", "MP057", "MP059", "MP061", "MP063", "MP071", "MP072", "MP073", "MP089", "MP090", "MP091", "MP092" then
														ComDetails = "Added as part of a mobile tariff change request to: " & Lookup(PromoDescrip, vcAdd[2], xgPromocode)
													else
														ComDetails = "Added as part of a mobile tariff change request to ValuePay"
													end if
													if vlUpdate = true then
														InsertRecord
													end if
												end subtable
											end subtable
										end if
									
										|*
										|Added - GK - 27-10-2008...
										subtable MobPrePa
											SetIndex xgMPPCLIUniqueSy
											FindRecord eq, vnCLIUniqueSys
											if SysError then
												BlankRecord
												MPPCLIUniqueSys = vnCLIUniqueSys
												MPPCLI = Lookup(CLINumber, vnCLIUniqueSys, xgCLIUniqueSys)
												MPPTopupPIN = "1234"
												MPPAccountNo = vcAccount
												MPPLiveDate = Lookup(CLILiveDate, vnCLIUniqueSys, xgCLIUniqueSys)
												MPPDebitNo = Lookup(CustCCNumber, vcAccount, xgCustAccountNo)
												MPPDebitStart = Lookup(CustCCStartDate, vcAccount, xgCustAccountNo)
												MPPDebitExpiry = Lookup(CustCCEndDate, vcAccount, xgCustAccountNo)
												MPPDebitIssue = Lookup(CustCCIssue, vcAccount, xgCustAccountNo)
												if vlUpdate = true then
													InsertRecord
												end if
											else
												MPPCLIUniqueSys = vnCLIUniqueSys
												MPPCLI = Lookup(CLINumber, vnCLIUniqueSys, xgCLIUniqueSys)
												MPPAccountNo = vcAccount
												MPPLiveDate = Lookup(CLILiveDate, vnCLIUniqueSys, xgCLIUniqueSys)
												MPPDebitNo = Lookup(CustCCNumber, vcAccount, xgCustAccountNo)
												MPPDebitStart = Lookup(CustCCStartDate, vcAccount, xgCustAccountNo)
												MPPDebitExpiry = Lookup(CustCCEndDate, vcAccount, xgCustAccountNo)
												MPPDebitIssue = Lookup(CustCCIssue, vcAccount, xgCustAccountNo)
												if vlUpdate = true then
													ReplaceRecord
												end if
											end if
										end subtable
										*|

									end if

									|AR-07-10-2011-TaskRef. 14887-Retrieve the card details from the customer table
									SubTable Customer
										SetIndex xgCustAccountNo
										FindRecord EQ, vcAccount
										If SysError = 0 And CustCCType = 4, 5 Then
											vaCardDetails[CARD_NUMBER] = CustCCNumber
											vaCardDetails[CARD_START] = CustCCStartDate
											vaCardDetails[CARD_EXPIRY] = CustCCEndDate
											vaCardDetails[CARD_ISSUE] = CustCCIssue
											vaCardDetails[POSTCODE] = CustInvPostCode
											If CustCCType = 4 Then
												vaCardDetails[CARD_TYPE] = "C"
											Else
												vaCardDetails[CARD_TYPE] = "D"
											End If
										End If
									End Subtable

									|Populate the rest of the array
									vaCardDetails[ELEMENT_ID] = vcAccount
									vaCardDetails[ACCOUNT_TYPE] = "C"
									vaCardDetails[CARD_CV2] = ""
									vaCardDetails[VERIFIED] = "0"
									vaCardDetails[SOURCE] = "MPPNEW"
									vaCardDetails[VALID] = "1"
									vaCardDetails[CARD_HOLDER] = "1"
									vaCardDetails[CARD_HOLDER_NAME] = ""
									vaCardDetails[UPDATE_EXISTS] = "0"

									|Now add these details to the CredCard table
									ppCCAddCard vaCardDetails, vnCardoutcome, vnCardUnique

									|Added - GK - 04-11-2008 - Task Ref: 06349...
									subtable MobPrePa
										SetIndex xgMPPCLIUniqueSy
										FindRecord eq, vnCLIUniqueSys
										if SysError then
											BlankRecord
											MPPCLIUniqueSys = vnCLIUniqueSys
											MPPCLI = Lookup(CLINumber, vnCLIUniqueSys, xgCLIUniqueSys)
											MPPSIM = Lookup(CLISerialNumber1, vnCLIUniqueSys, xgCLIUniqueSys)
											|Added a new field to the MP0303 enquiry code for the security pin...
											MPPTopupPIN = vcAdd[4]
											MPPAccountNo = vcAccount
											MPPLiveDate = Lookup(CLILiveDate, vnCLIUniqueSys, xgCLIUniqueSys)
											MPPEndDate = Lookup(CLIEndDate, vnCLIUniqueSys, xgCLIUniqueSys)
											|*
											MPPDebitNo = Lookup(CustCCNumber, vcAccount, xgCustAccountNo)
											MPPDebitStart = Lookup(CustCCStartDate, vcAccount, xgCustAccountNo)
											MPPDebitExpiry = Lookup(CustCCEndDate, vcAccount, xgCustAccountNo)
											MPPDebitIssue = Lookup(CustCCIssue, vcAccount, xgCustAccountNo)
											*|
											MPPDebitNo = vaCardDetails[CARD_NUMBER]
											MPPDebitStart = vaCardDetails[CARD_START]
											MPPDebitExpiry = vaCardDetails[CARD_EXPIRY]
											MPPDebitIssue = vaCardDetails[CARD_ISSUE]
											MPPCCUnique = vnCardUnique
											if vlUpdate = true then
												InsertRecord
											end if
										else
											MPPCLIUniqueSys = vnCLIUniqueSys
											MPPCLI = Lookup(CLINumber, vnCLIUniqueSys, xgCLIUniqueSys)
											MPPSIM = Lookup(CLISerialNumber1, vnCLIUniqueSys, xgCLIUniqueSys)
											MPPAccountNo = vcAccount
											MPPLiveDate = Lookup(CLILiveDate, vnCLIUniqueSys, xgCLIUniqueSys)
											MPPEndDate = Lookup(CLIEndDate, vnCLIUniqueSys, xgCLIUniqueSys)
											|*
											MPPDebitNo = Lookup(CustCCNumber, vcAccount, xgCustAccountNo)
											MPPDebitStart = Lookup(CustCCStartDate, vcAccount, xgCustAccountNo)
											MPPDebitExpiry = Lookup(CustCCEndDate, vcAccount, xgCustAccountNo)
											MPPDebitIssue = Lookup(CustCCIssue, vcAccount, xgCustAccountNo)
											*|
											MPPDebitNo = vaCardDetails[CARD_NUMBER]
											MPPDebitStart = vaCardDetails[CARD_START]
											MPPDebitExpiry = vaCardDetails[CARD_EXPIRY]
											MPPDebitIssue = vaCardDetails[CARD_ISSUE]
											MPPCCUnique = vnCardUnique
											if MPPTopupPIN <> vcAdd[4] then
												MPPTopupPIN = vcAdd[4]
											end if
											if vlUpdate = true then
												ReplaceRecord
											end if
										end if
									end subtable
									
									|Ticked options are stored in the vsOptions array
									|Lookup the Promotion Code to get the CLIRMOptID(s)
									|Lookup the RMOptions table to get the description, comments, etc 
									|Now insert the new record(s) into the CLIOpt table.
									
									SetIndex xgCLIUniqueSys					|Again locate the correct CLI using the
									FindRecord eq, vnCLIUniqueSys			|CLIUniqueSys field and insert the Options
									for a = 1 to 5
										if vcOptions[a] <> "" then
										
											vcCLIServiceLvl = CLIServiceLvl
										
											subtable CLIOpts
												switch Left(vcOptions[a],3)
													case "03R"
														Replace vcCLIServiceLvl, ".OR.", "."
														vcCLIServiceLvl &= ".OR."
													|Added - GK - 06-05-2010 - Express Day 2010 Bundles - Task Ref: 12288...
													case "03B"
														ppCLIServiceLvlReplace CLIServiceLvl, ".BB", "."
														if vcOptions[4] = "03B01", "03B03" then
															vcCLIServiceLvl &= ".BBD."
														|Added - GK - 14-02-2012 - Task Ref: 15577...
														elseif vcOptions[4] = "03B06", "03B07" then
															vcCLIServiceLvl &= ".BBE."
														elseif vcOptions[4] = "03B02" then
															vcCLIServiceLvl &= ".BBR."
														elseif vcOptions[4] = "03B05" then
															vcCLIServiceLvl &= ".BBP."
														|Modified - GK - 08-06-2012 - Task Ref: 15975...
														elseif vcOptions[4] = "03B08", "03B09" then
															vcCLIServiceLvl &= ".BBF."
														elseif vcOptions[4] = "03B0A", "03B0B" then
															vcCLIServiceLvl &= ".BBG."
														elseif vcOptions[4] = "03B0C", "03B0D" then
															vcCLIServiceLvl &= ".BBH."
														elseif vcOptions[4] = "03B0E", "03B0F" then
															vcCLIServiceLvl &= ".BBJ."
														elseif vcOptions[4] = "03B0G", "03B0H" then
															vcCLIServiceLvl &= ".BBK."
														end if
												end switch

												Replace vcCLIServiceLvl, "..", "."
												
												FindRecord eq, vcOptions[a]
												if SysError <> 0 then
													BlankRecord
													CLIRMOptID = vcOptions[a]
													CLIRMSetup = Lookup(RMSetup, CLIRMOptID, xgRMOptID)
													CLIRMMonthly = Lookup(RMMonthly, CLIRMOptID, xgRMOptID)
													CLIRMSpareN1 = Lookup(RMFreeMins, CLIRMOptID, xgRMOptID)
													CLIRMStartDate = CLILiveDate
													CLIRMEndDate = CLIEndDate
													if CLIRMEndDate > '' and CLIRMEndDate < CLIRMStartDate then
														CLIRMEndDate = CLIRMStartDate
													end if
													CLIRMMonthsAdv = Lookup(RMMonthsAdv, CLIRMOptID, xgRMOptID)
													|*
													|Added code for TML Mobile Discount Bands - GK - 28-11-2003...
													if (Left(vcOptions[a],3) = "030") and (Left(vcOptions[a],4) <> "03DL") and \
													(vcTemp[1] = "2","3","4") and (vlCustbillingGroup = 2) then
														switch vcTemp[1]
															case "2"	|5%
																CLIRMMonthly = RMMonthlyCharge * 0.95 
															case "3"	|7.5%
																CLIRMMonthly = RMMonthlyCharge * 0.925 
															case "4"	|10%
																CLIRMMonthly = RMMonthlyCharge * 0.90 
														end switch
														CLIRMDiscBand = vcTemp[1]
														CLIRMSpecialDeal = true
													end if
													*|
													if vlUpdate = true then
														InsertRecord
													end if
												else
													CLIRMSetup = Lookup(RMSetup, CLIRMOptID, xgRMOptID)
													CLIRMMonthly = Lookup(RMMonthly, CLIRMOptID, xgRMOptID)
													CLIRMSpareN1 = Lookup(RMFreeMins, CLIRMOptID, xgRMOptID)
													CLIRMStartDate = CLILiveDate
													CLIRMEndDate = CLIEndDate
													if CLIRMEndDate > '' and CLIRMEndDate < CLIRMStartDate then
														CLIRMEndDate = CLIRMStartDate
													end if
													CLIRMMonthsAdv = Lookup(RMMonthsAdv, CLIRMOptID, xgRMOptID)
													|*
													|Added code for TML Mobile Discount Bands - GK - 28-11-2003...
													if (Left(vcOptions[a],3) = "X") and (vcTemp[1] = "2","3","4") and (vlCustbillingGroup = 2) then
														switch vcTemp[1]
															case "2"	|5%
																CLIRMMonthly = RMMonthlyCharge * 0.95 
															case "3"	|7.5%
																CLIRMMonthly = RMMonthlyCharge * 0.925 
															case "4"	|10%
																CLIRMMonthly = RMMonthlyCharge * 0.90 
														end switch
														CLIRMDiscBand = vcTemp[1]
														CLIRMSpecialDeal = true
													end if
													*|
													if vlUpdate = true then
														ReplaceRecord
													end if
												end if
												vlProcessed = 1
											end subtable
											CLIServiceLvl = vcCLIServiceLvl
											
											|Ref: 16278 YL-11/09/2012 just remove UGU
											if vlCustbillingGroup <> 2 and  (CLIServiceLvl contains ".RGT.") >0  then
												Replace CLIServiceLvl, ".RGT.","."
											end if
											
											if vlUpdate = true then
												ReplaceRecord
											end if
										end if
									next a
								end subtable
								if vlProcessed then
								
									|ppSendEQMail "Bill","GKaufman@utilitywarehouse.co.uk","","","MP0303: Pre-Pay, ValueTalk, ValueCall or ClubCall Change of Tariff - check line rental", vcAccount&" , "&vcComCLI&" , "&vcProbCode&" , "&vcAdd[2]&" , "&vcAdd[3], "",""
									
									if UpperCase(vcAdd[6]) <> "NO" then
										|Changed - CCW - 28-11-2008 - Task Ref: 07319...
										|ppAddChgTotalDownStd Today, "Administration Charge", vcComCLI, 15.00, vcProbCode
										|Changed - GK - 10-06-2010...
										ppAddChgTotalDownStd Today, "Administration Charge", vcComCLI, 10.00, vcProbCode
									end if
								end if
							end subtable
						
							|Now go and make sure that the Date to Bill has been
							|completed in Connections to stop record transferring..... (GK - 10-07-2003)
							subtable Connect
								SetIndex xgCnxAccountNo
								FindRecord eq, vcAccount
								if not SysError then
									subtable CnxMobil
										SetIndex xcCnxMobCLI
										FindRecord eq, vcComCLI
										while SysError = 0 and CnxMobCLI = vcComCLI
											if CnxMobDateToBill = '' then
												CnxMobDateToBill = Today
												if vlUpdate = true then
													ReplaceRecord
												end if
											end if
											NextRecord
										end while
									end subtable
								end if
							end subtable
						|Added - GK - 18-08-2010 - Task Ref: 13191...
						elseif Lookup(CLIEndDate, vnComCLIUnique, xgCLIUniqueSys) <> '' then
							ComStatus = 7
							if vlUpdate = true then
								ReplaceRecord
							end if
							print "Sent email to data centre as issue with MP0303 - testing!!!"
							|ppSendEQMail "Bill", "datacentre@utilitywarehouse.co.uk","","","MP0303 - Tariff Change request cancelled as CLI has since been ended: " & s_Account & "(" & vcCOMCLI & ")", "","","" 
						end if						|End of if vcComCLI <> "General" then


			|Added - GK - 04-04-2012 - for Express Day 2012 changes - Task Ref: 15638...
			
			|	IF THERE ARE ANY QUERIES WITH THIS CODE THEN PLEASE CONTACT GARY KAUFMAN !!!
			
			Case "MP0125"

			Block

				|Modified - GK - 05-12-2007 - to check for a service type "03" mobile CLI number...
				if vcComCLI <> "General" and Lookup(CLIServiceType, vcComCLI, xgCLINumber) = "03" then 
					subtable Customer
						SameRecord
						
						vlCompleteEquip = false
						
						Subtable CLI
							SetIndex xcCLINumber
							FirstRecord
							
							while SysError=0
								if CLINumber = vcComCLI and (CLIEndDate>vdComDate OR CLIEndDate = '') then 
									vcCliService2  = CLISerialNumber2
									vcAccount = CustAccountNo
									vlCompleteEquip = true
									vdDate[1] = CLILiveDate
									If CLIServiceLvl contains "X" then
										vcServiceType="Xtra"
									else
										vcServiceType="Plus"
									end if
									if vcProbCode="MP0125" then			|Upgrade Subsidised / Replacement Contract Phone...
										if vcAdd[3] = "" then 
											vlprocessed=false
											exit Block
										else
											|Added - GK - 23-01-2004...
											if vcProbCode = "MP0125" then

												|Added - GK - 20-07-2007 - Accumulate the ETF Handset Cost for calcutating actual ETF...
												If (CLIMinTermEnd > Today and CLIMinTermEnd <> '') then
													if CLITariff = "030D" then
														vlVCall = true
													else
														vlVCall = false
													end if
													if UpperCase(Left(CLISerialNumber2,3)) = "SIM" then
														vlSimOnly = true
													else
														vlSimOnly = false
													end if
													
													|GK - 21-01-2008 - Updated the accumulated ETF...
													CLIETFAmount = vcAdd[10]
													CLIETFAmount = CLIETFAmount / (1 + pwVATStdRate)
													
												end if
											
												CLILastUpgrade = Today
												CLIContractTerm = vcAdd[6]
												|Added - GK - 13-01-2005 as per request from Paul Brook.....
												|if UpperCase(Left(Lookup(PromoShortDesc, CLIPromoCode, xgPromocode),9)) = "VALUECALL" then
												if CLITariff = "0300", "030C", "030D" then
													|Send e-mail to GKaufman...
													ppSendEQMail "Bill","GKaufman@utilitywarehouse.co.uk","","","New MP0125: Old Mobileplus or ValueCall or FreeCall CLI Upgrade applied - check line rental", vcAccount&" , "&vcComCLI&" , "&vcProbCode, "",""
												end if
											end if
											
											|Modified - GK - for Express Day 2012 changes...
											if Today < '01-04-2012' then
												|New code to use the ComAdditional field 1 as the flag for a data bundle...
												if CLITariff = "030E", "030J", "030K", "030L", "030M", "030N", "030R" then
													|Modified - GK - 08-06-2012 - Task Ref: 15975...
													|Modified - GK - 16-08-2012 - for Budget Control - Task Ref: 15975...
													if (UpperCase(vcAdd[1]) contains "DATA BUNDLE") > 0 then
														switch Left(CLIPromoCode, 5)
															case "MP085", "MP089"
																ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBF."
																CLIActPending = 2
																if vlCustbillingGroup = 2, 4 then
																	vcCLIRMOptID = "03B09"
																else
																	vcCLIRMOptID = "03B08"
																end if
															case "MP086", "MP090"
																ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBG."
																CLIActPending = 2
																if vlCustbillingGroup = 2, 4 then
																	vcCLIRMOptID = "03B0B"
																else
																	vcCLIRMOptID = "03B0A"
																end if
															case "MP087", "MP091"
																ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBH."
																CLIActPending = 2
																if vlCustbillingGroup = 2, 4 then
																	vcCLIRMOptID = "03B0D"
																else
																	vcCLIRMOptID = "03B0C"
																end if
															case "MP088", "MP092"
																ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBJ."
																CLIActPending = 2
																if vlCustbillingGroup = 2, 4 then
																	vcCLIRMOptID = "03B0F"
																else
																	vcCLIRMOptID = "03B0E"
																end if
															default
																vcCLIRMOptID = ""
														end switch
														if vcCLIRMOptID <> "" then
															subtable CLIOpts
																SetIndex xcCLIRMOptId
																FindRecord eq, vcCLIRMOptID
																if SysError = 0 and CLIRMEndDate = '' then
																	|Live entry do nothing...
																else
																	|Add new charging option...
																	BlankRecord
																	CLIRMOptID = vcCLIRMOptID
																	CLIRMStartDate = Today
																	CLIRMEndDate = ''
																	if vlUpdate = true then
																		InsertRecord
																	end if
																end if
															end subtable
														end if
													elseif (UpperCase(vcAdd[1]) contains "300", "500") > 0 and (CLIServiceLvl contains ".BBD.") = 0 then
														ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBD."
														CLIActPending = 2
														if vlCustbillingGroup = 2, 4 then
															vcCLIRMOptID = "03B03"
														else
															vcCLIRMOptID = "03B01"
														end if
														subtable CLIOpts
															SetIndex xcCLIRMOptId
															FindRecord eq, vcCLIRMOptID
															if SysError = 0 and CLIRMEndDate = '' then
																|Live entry do nothing...
															else
																|Add new charging option...
																BlankRecord
																CLIRMOptID = vcCLIRMOptID
																CLIRMStartDate = Today
																CLIRMEndDate = ''
																if vlUpdate = true then
																	InsertRecord
																end if
															end if
														end subtable
													|Added - GK - 14-02-2012 - Task Ref: 15577...
													elseif (UpperCase(vcAdd[1]) contains "1 GB") > 0 and (CLIServiceLvl contains ".BBE.") = 0 then
														ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBE."
														CLIActPending = 2
														if vlCustbillingGroup = 2, 4 then
															vcCLIRMOptID = "03B07"
														else
															vcCLIRMOptID = "03B06"
														end if
														subtable CLIOpts
															SetIndex xcCLIRMOptId
															FindRecord eq, vcCLIRMOptID
															if SysError = 0 and CLIRMEndDate = '' then
																|Live entry do nothing...
															else
																|Add new charging option...
																BlankRecord
																CLIRMOptID = vcCLIRMOptID
																CLIRMStartDate = Today
																CLIRMEndDate = ''
																if vlUpdate = true then
																	InsertRecord
																end if
															end if
														end subtable
													|Added - GK - 08-06-2012 - Task Ref: 15975...
													elseif (UpperCase(vcAdd[1]) contains "2 GB") > 0 and (CLIServiceLvl contains ".BBK.") = 0 then
														ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBK."
														CLIActPending = 2
														if vlCustbillingGroup = 2, 4 then
															vcCLIRMOptID = "03B0H"
														else
															vcCLIRMOptID = "03B0G"
														end if
														subtable CLIOpts
															SetIndex xcCLIRMOptId
															FindRecord eq, vcCLIRMOptID
															if SysError = 0 and CLIRMEndDate = '' then
																|Live entry do nothing...
															else
																|Add new charging option...
																BlankRecord
																CLIRMOptID = vcCLIRMOptID
																CLIRMStartDate = Today
																CLIRMEndDate = ''
																if vlUpdate = true then
																	InsertRecord
																end if
															end if
														end subtable
													elseif (UpperCase(vcAdd[1]) contains "BLACK") > 0 and ((CLIServiceLvl contains ".BBR.") = 0 or (CLIServiceLvl contains ".BBP.") = 0) then
														if Lookup(CustBillingGroup) = 2, 4 then
															ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBP."
														else
															ppCLIServiceLvlReplace CLIServiceLvl, ".BB", ".BBR."
														end if
														CLIActPending = 2
														if vlCustbillingGroup = 2, 4 then
															|Modified - GK - 14-04-2011 - Task Ref: 14356...
															if CLIPromoCode = "MP037C" then
																vcCLIRMOptID = "03B04"
															else
																vcCLIRMOptID = "03B05"
															end if
														else
															vcCLIRMOptID = "03B02"
														end if
														subtable CLIOpts
															SetIndex xcCLIRMOptId
															FindRecord eq, vcCLIRMOptID
															if SysError = 0 and CLIRMEndDate = '' then
																|Live entry do nothing...
															else
																|Add new charging option...
																BlankRecord
																CLIRMOptID = vcCLIRMOptID
																CLIRMStartDate = Today
																CLIRMEndDate = ''
																if vlUpdate = true then
																	InsertRecord
																end if
															end if
														end subtable
													end if
												end if
											end if
											
											CLILoyaltyLevel = "0"

											
											|Added - GK - 18-10-2005...
											CLILoyaltyStart = Today
											|CLILoyaltyLevel = "0"
											CLILoyaltyNxtCng = DmyAdd(CLILoyaltyStart, 0, 0, 1)
											if vcAdd[6] > 0 then CLIMinTermEnd = DmyAdd(Today, 0, vcAdd[6],)
											CLISerialNumber2 = vcAdd[3]
											
											|Set CLIFlag to show upgrade...
											Replace CLIFlag, ".UH.", "."
											CLIFlag &= ".UH."
											Replace CLIFlag, "..", "."
											
											if CLITariff <> "0301" then 
												CLIOwnership = true
											else
												CLIOwnership = false
											end if
											if vlUpdate = true then
												ReplaceRecord
											end if
											
											|if vcProbCode = "MP0125" and (CLITariff = "030C", "030D", "030E", "030F", "030G", "030H") then
											|Modified - GK - 17-10-2005...
											if vcProbCode = "MP0125" then
												|Changed - GK - 08-09-2005...
												vcNewCLIPromoCode = "NO_CHANGE"
												if CLIPromoCode <> "MP033", "MP034", "MP035", "MP036" then
													switch CLIPromoCode
														case "MP023"
															vcNewCLIPromoCode = "MP026"
														case "MP024"
															vcNewCLIPromoCode = "MP027"
														case "MP025"
															vcNewCLIPromoCode = "MP028"
															
														|Added - GK - 07-09-2007 - ClubCall - Task Ref: 04932...
														case "MP040"
															vcNewCLIPromoCode = "MP041"
															
														|*
														case "MP029"
															switch CLIContractTerm
																case 1, 12
																	vcNewCLIPromoCode = "MP030"
																case 2, 24
																	vcNewCLIPromoCode = "MP031"
																case 3, 36
																	vcNewCLIPromoCode = "MP032"
															end switch
														*|
													end switch
												end if
												if vcNewCLIPromoCode = "NO_CHANGE" then
													vcCLIPromoCode = CLIPromoCode
												else
													vcCLIPromoCode = vcNewCLIPromoCode
												end if
												
												|Force "Old ValueCall" to change to "New ValueCall"...
												|Modified - GK - 17-10-2005...
												|Modified - GK - 04-04-2007 - as there was no provision for the promo code MP042...
												if CLIPromoCode = "MP042", "MP029", "MP030", "MP031", "MP032", "MP036" then
													vcNewCLIPromoCode	= "MP043"
													vcCLIPromoCode		= "MP043"
												end if
												
												|*
												ppHSDetails Lookup(CustAccountNo), CLINumber, CLIPromoCode, CLIMinTermEnd, \
												CLIContractTerm, Lookup(IMEI_Make, Left(CLISerialNumber2,8), xgIMEI), \
												Lookup(IMEI_Model, Left(CLISerialNumber2,8), xgIMEI), Left(CLISerialNumber2,8), \
												Today, vnHSCost, vcLRCode, vcRPC
												*|
												
												|Added - GK - 27-07-2005 - Task Ref: 00423...
												|Modified - GK - 02-03-2012 - Business Club Value Mobiles - Task Ref: 15640...
												if Lookup(CustBillingGroup) = 4 and CLITariff <> "030R" then
													ppHSC4BDetails Lookup(CustAccountNo), CLINumber, vcCLIPromoCode, DmyAdd(Today, 0, vcAdd[6],), \
													vcAdd[6], Lookup(IMEI_Make, Left(vcAdd[3],8), xgIMEI), \
													Lookup(IMEI_Model, Left(vcAdd[3],8), xgIMEI), Left(vcAdd[3],8), \
													Today, vnHSCost, vcLRCode, vcRPC, vnHSType
												else
													|Modified - GK - 17-10-2005...
													|Modified for ValueTalk - GK - 24-09-2007 - Task Ref: 04990...
													|Modified - GK - 14-05-2010 - Task Ref: 12288...
													if CLITariff <> "030C", "030D", "030E", "030F", "030G", "030H", "030J", "030K", "030L", "030M", "030N", "030R" then
														vcCLIPromoCode = "MP041"
													end if
													ppHSDetails Lookup(CustAccountNo), CLINumber, vcCLIPromoCode, DmyAdd(Today, 0, vcAdd[6],), \
													vcAdd[6], Lookup(IMEI_Make, Left(vcAdd[3],8), xgIMEI), \
													Lookup(IMEI_Model, Left(vcAdd[3],8), xgIMEI), Left(vcAdd[3],8), \
													Today, vnHSCost, vcLRCode, vcRPC, vnHSType
												end if

												|Added - GK - 06-03-2013 - Task Ref: 16906...
												vcHSLRCode = ""
												
												|Modified - GK - 23-08-2013 - to force new handset as that is now all we do...
												if vnHSType = 3 and CLITariff = "030R" then
												|if CLITariff = "030R" then
													|vnHSType = 3
													ppHSGetLR vcCLIPromoCode, Lookup(IMEI_Make, Left(vcAdd[3],8), xgIMEI), Lookup(IMEI_Model, Left(vcAdd[3],8), xgIMEI), 1, \
														Today, vcAdd[6], vcLRCode, vcHSLRCode, vnHSCost
												elseif Today >= '17-03-2013' or vlExpressDay = true then
													ppHSGetLR vcCLIPromoCode, Lookup(IMEI_Make, Left(vcAdd[3],8), xgIMEI), Lookup(IMEI_Model, Left(vcAdd[3],8), xgIMEI), 0, \
														Today, vcAdd[6], vcLRCode, vcHSLRCode, vnHSCost
												end if

												|Added - GK - 25-02-2011 - Task Ref: 14225...
												if vcAdd[6] > 0 then
													Replace CLIServiceLvl, ".OHS.", "."
													Replace CLIServiceLvl, ".OHA.", "."
													Replace CLIServiceLvl, ".OHP.", "."
													|Added - GK - 18-02-2013 - Task Ref: 16906...
													Replace CLIServiceLvl, ".OHN.", "."
													
													|Added - GK - 02-04-2013 - Mobile Phone Protection Scheme - Task Ref: 17056...
													ppCLIServiceLvlReplace CLIServiceLvl, ".OG", "."
													
													Replace CLIServiceLvl, "..", "."
													if vnHSType = 1 then
														CLIServiceLvl &= ".OHA."
														|Added - GK - 18-05-2012 - Free Smartphone offer taken...
														if (Lookup(CnxServiceLvl, vcAccount, xgCnxAccountNo) contains ".SP4.") > 0 then
															Replace CLIServiceLvl, ".OHX.", "."
															CLIServiceLvl &= ".OHX."
														end if
													elseif vnHSType = 2 then
														CLIServiceLvl &= ".OHP."
														|Added - GK - 18-05-2012 - Free Smartphone offer taken...
														if (Lookup(CnxServiceLvl, vcAccount, xgCnxAccountNo) contains ".SP4.") > 0 then
															Replace CLIServiceLvl, ".OHX.", "."
															CLIServiceLvl &= ".OHX."
														end if
													|Added - GK - 18-02-2013 - Task Ref: 16906...
													elseif vnHSType = 3 then
														CLIServiceLvl &= ".OHN."
														|Added - GK - 18-05-2012 - Free Smartphone offer taken...
														if (Lookup(CnxServiceLvl, vcAccount, xgCnxAccountNo) contains ".SP4.") > 0 then
															Replace CLIServiceLvl, ".OHX.", "."
															CLIServiceLvl &= ".OHX."
														end if
														
														|Added - GK - 02-04-2013 - Mobile Phone Protection Scheme - Task Ref: 17056...
														if Lookup(CustCashBack, vcAccount, xgCustAccountNo) >= 4 and vcAdd[6] = 24 then
															CLIServiceLvl &= ".OG."
															Replace CLIServiceLvl, "..", "."
														end if
														
													else
														CLIServiceLvl &= ".OHS."
													end if
													Replace CLIServiceLvl, "..", "."
													if vlUpdate = true then
														ReplaceRecord
													end if
													|Added - GK - 18-05-2012 - Free Smartphone offer taken - change pending flag to taken flag...
													if (vnHSType = 1, 2) and (Lookup(CnxServiceLvl, vcAccount, xgCnxAccountNo) contains ".SP4.") > 0 then
														subtable Connect
															SetIndex xgCnxAccountNo
															FindRecord eq, vcAccount
															if SysError = 0 then
																Replace CnxServiceLvl, ".SP4.", ".SP1."
																Replace CnxServiceLvl, "..", "."
																if vlUpdate = true then
																	ReplaceRecord
																end if
															end if
														end subtable
													end if
												end if
												
												|Added - GK - 23-03-2005...
												CLIOwnership = false
												if CLIPromoCode <> vcNewCLIPromoCode and UpperCase(Left(vcNewCLIPromoCode,2)) = "MP" then
													CLIPromoCode = vcNewCLIPromoCode
													if vcNewCLIPromoCode = "MP043" then
														CLITariff = "030G"
													end if
												end if
												CLIMobPrice = vnHSCost
												if vlUpdate = true then
													ReplaceRecord
												end if

												|Added - GK - 11-03-2005...
												|ppSendEQMail "Bill","GKaufman@utilitywarehouse.co.uk","","","MP0125: ValueCall or FreeCall CLI Upgrade applied - check line rental", vcAccount&" , "&vcComCLI&" , "&vcProbCode &","& vnHSCost &","& vcLRCode &","& vcRPC &","& vcNewCLIPromoCode, "",""
												|ppSendEQMail "Bill","PBrook@utilitywarehouse.co.uk","","","MP0125: ValueCall or FreeCall CLI Upgrade applied - check line rental", vcAccount&" , "&vcComCLI&" , "&vcProbCode &","& vnHSCost &","& vcLRCode &","& vcRPC &","& vcNewCLIPromoCode, "",""
												
											end if
											
											if vlUpdate = true then
												ReplaceRecord
											end if
											
											|Added - GK - 23-03-2005...
											|Modified for ValueTalk - GK - 24-09-2007 - Task Ref: 04990...
											|Modified - GK - 14-05-2010 - Task Ref: 12288...
											if vcProbCode = "MP0125" and (CLITariff = "030C", "030D", "030E", "030F", "030G", "030H", "030J", "030K", "030L", "030M", "030N", "030R") and vcLRCode <> "" then
												subtable CLIOpts
													SetIndex xcCLIRMOptId
													FindRecord ge, "030"
													while SysError = 0 and Left(CLIRMOptID,3) = "030"
														if Left(CLIRMOptID,4) <> "03DL" and CLIRMEndDate = '' then
															CLIRMOptID = vcLRCode
															if vlUpdate = true then
																ReplaceRecord
															end if
															exit while
														end if
														NextRecord
													end while
												end subtable
												
												|Added - GK - 06-03-2013 - Task Ref: 16906...
												if vcHSLRCode <> "" then
													subtable CLIOpts
														SetIndex xcCLIRMOptId
														FindRecord ge, "03H"
														while SysError = 0 and Left(CLIRMOptID, 3) = "03H"
															|End any existing handset records...
															if CLIRMEndDate = '' then
																CLIRMEndDate = Today
															end if
															if vlUpdate = true then
																ReplaceRecord
															end if
															NextRecord
														end while
														|Insert new handset record...
														BlankRecord
														CLIRMOptID = vcHSLRCode
														CLIRMStartDate = Today
														if vlUpdate = true then
															InsertRecord
														end if
													end subtable
												end if
												
												|*
												|****************************************************************
												|Modified - GK - 14-03-2013 - as there is a bug with above 
												|if the MP0303 is back dated to the begining of the previous 
												|month and then Servcie Admin process the handset on the 
												|following day... - to be discussed further before going live!!!
												****************************************************************|
												if vcHSLRCode <> "" then
													subtable CLIOpts
														SetIndex xcCLIRMOptId
														FindRecord eq, vcHSLRCode
														if syserror = 0 then
															|Handset code already exists so update the start date...
															CLIRMStartDate = Today
															if vlUpdate = true then
																ReplaceRecord
															end if
														else
															|Insert new handset record...
															BlankRecord
															CLIRMOptID = vcHSLRCode
															CLIRMStartDate = Today
															if vlUpdate = true then
																InsertRecord
															end if
														end if
													end subtable
												end if
												*|
												
											end if
													
											|Added - GK - 17-10-2005...
											if UpperCase(vcAdd[5]) = "YES" then
												|Modified - GK - 24-11-2006 - Task Re: 0xxxx...
												Replace CLIServiceLvl, ".OR.", "."
												CLIServiceLvl &= ".OR."
												Replace CLIServiceLvl, "..", "."
												if vlUpdate = true then
													ReplaceRecord
												end if
												|Add RPC...
												subtable CLIOpts
													SetIndex xcCLIRMOptId
													FindRecord ge, "03R"
													if SysError = 0 and Left(CLIRMOptID,3) = "03R" then
														CLIRMOptID		= vcRPC
														CLIRMStartDate	= Today
														CLIRMEndDate	= ''
														if vlUpdate = true then
															ReplaceRecord
														end if
													else
														BlankRecord
														CLIRMOptID		= vcRPC
														CLIRMStartDate	= Today
														CLIRMEndDate	= ''
														if vlUpdate = true then
															InsertRecord
														end if
													end if
												end subtable

											|Added - GK - 07-05-2013 - as not removing RPC if ComAdditional5 is set to "No"...
											elseif UpperCase(vcAdd[5]) = "NO" then
												Replace CLIServiceLvl, ".OR.", "."
												Replace CLIServiceLvl, "..", "."
												if vlUpdate = true then
													ReplaceRecord
												end if
												subtable CLIOpts
													SetIndex xcCLIRMOptId
													FindRecord ge, "03R"
													while SysError = 0 and Left(CLIRMOptID,3) = "03R"
														if CLIRMEndDate	= '' then
															CLIRMEndDate = Today
															if vlUpdate = true then
																ReplaceRecord
															end if
														end if
														NextRecord
													end while
												end subtable
											end if

											vlprocessed = true
										end if
									end if
									exit while
								end if
								NextRecord
							end while
						end subtable
						
						If vcProbCode = "MP0125" and UpperCase(vcAdd[9]) = "YES" and vlProcessed then
							|Changed - CCW - 28-11-2008 - Task Ref: 07319...
							|ppAddChgTotalDownStd Today, "Upgrade Admin Charge", "", 15.00, "GN0015"
							|Modified - GK - 02-03-2009 - Task Ref: 10367...
							|ppAddChgTotalDownStd Today, "Upgrade Admin Charge", "", 15.00, "GN1001"
							|Modified - MP - 07-05-2010 - Task Ref: 12575...
							If CustBillingGroup = 1, 3 Then
								if vlUpdate = true then
									ppAddChgTotalDownStd Today, "Upgrade Admin Charge", "", 10.00, "GN1001"
								end if
							ElseIf CustBillingGroup = 4 Then
								if vlUpdate = true then
									ppAddChgTotalDownStd Today, "Upgrade Admin Charge", "", 11.75, "GN1001"
								end if
							End If
							
							|Added - GK - 04-05-2010 - currently pending as we may reduce the fee to £10 inc VAT...
							|ppAddChgTotalDownStd Today, "Upgrade Admin Charge", "", 10.00, "GN1001"
							
						end if
					End subtable
					
					if vlprocessed then 
						vcModel=Lookup(IMEI_Make,Left(vcAdd[3],8),xgIMEI) &" "&Lookup(IMEI_Model,Left(vcAdd[3],8),xgIMEI) 
						if vlCompleteEquip then 
							subtable Customer
								SetIndex xgCustAccountNo
								FindRecord EQ, vcAccount
								if SysError = 0 then
									Subtable Equip
										BlankRecord
										EquipName = "UPGRADE"
										EquipInstallDate = Today
										EquipManufacture = vcComCLI
										EquipModel = vcModel
										EquipSerialNo = vcCliService2
										vcEquipType =  vcAdd[3]
										EquipType = vcEquipType
										|Added - GK- 21-05-2004 as requested by Derek Stiles...
										|EquipOriUnsubPri = Lookup(IMEI_MP_None, Left(vcEquipType,8), xgIMEI)
										
										|MM - Removed 06/12/04 and replaced with .... 
										lwCustAccount = CustAccountNo
										lwCLINumber = vcComCLI
										vcModel = MakeKey(Lookup(IMEI_Make, EquipType, xgIMEI),Lookup(IMEI_Model, EquipType, xgIMEI))
										
										
										|*
											Modified by AES 05/01/05
											
											ppHSCost vcModel, Today, EquipOriUnsubPri
										*|
										ppHSCost CustAccountNo, vcComCLI, vnComCLIUnique, Lookup(IMEI_Make, EquipType, xgIMEI), Lookup(IMEI_Model, EquipType, xgIMEI), Today, EquipOriUnsubPri
										
										if vlUpdate = true then
											InsertRecord
										end if
										
									End Subtable
								end if
		 					end subtable

							|Now go and make sure that the Date to Bill has been
							|completed in Connections to stop record transferring..... (GK - 04-10-2005)
							|Task Ref: 01062
							subtable Connect
								SetIndex xgCnxAccountNo
								FindRecord eq, vcAccount
								if not SysError then
									subtable CnxMobil
										SetIndex xcCnxMobCLI
										FindRecord eq, vcComCLI
										while SysError = 0 and CnxMobCLI = vcComCLI
											if CnxMobDateToBill = '' then
												CnxMobDateToBill = Today
												if vlUpdate = true then
													ReplaceRecord
												end if
											end if
											NextRecord
										end while
									end subtable
								end if
							end subtable
							
						End If							
						
						Subtable Mobiles
							LookupWrite "Stock",MobLocation,vcAdd[7],xgMobIEMI 
							vsIEMI=vcAdd[3]	
							SetIndex xgMobIEMI
							FindRecord eq, vsIEMI
							If SysError then
								subtable IMEI
									SetIndex xgIMEI
									FindRecord eq,Left(vsIEMI,8)
									If SysError then 
										|ppSendInternal Email "Admin", "System", "Mobile Database - IEMI Failure AUTO3", vcProbCode&" "&vcAccount&" "&vcComCLI&" "&vsIEMI, ""
										| Changed 30/01/2007 IM
										|ppSendInternalEQmail "SYSTEM", "Admin", "", "", "Mobile Database - IEMI Failure AUTO3", vcProbCode&" "&vcAccount&" "&vcComCLI&" "&vsIEMI, ""
										exit Block
									end if
								end subtable
							end if
							MobLocation = "Customer"
							if MobDateInStock = '' then MobDateInStock = Today
							MobCLI = vcComCLI
							MobStatus = "A"
							if MobEquipment = "" then
								MobEquipment  = "MOBILE"
							end if
							If MobAccountNumber<>vcAccount then MobAccountNumber=vcAccount
							if vlUpdate = true then
								ReplaceRecord
							end if
							Subtable MobHist
								BlankRecord
								MobHist_Code = vcProbCode
								MobHist_Date = Today
								MobHist_Account = vcAccount
								if vlUpdate = true then
									InsertRecord
								end if
							End Subtable							
							
						End Subtable				
					end if 
				end if 
			EndBlock
			
			*|

			Default
				vlProcessed = False

		End Switch
				
				if vlProcessed then
					|lpPrintLetter
					
					n+=1

					ComStatus = 1
					ComCompleteBy = "SYSTEM"
					ComCompleteDate = Today
					ComCompleteTime = Now
					if vlUpdate = true then
						ReplaceRecord
					end if
					UnmarkIndex qgCommsToDo
				end if
				
				End Block		
				
				PrintDevice "None"
				NextRecord
			end while
		End Subtable
	else
		PopupSize ,,40
		PopupTitle "Error: " & vcAccount
		Alert "Account not found!!!", vcAccount
		exit method
	end if
end subtable

PopupTitle "Comment Processing Finished"
Alert "Total Processed: " & ticker, "Total Completed: " & n

ppMessage "", 0
FileCloseAll
exit method

|----------------------------------------------------------------------------------------------------------------------------------------

Procedure lpLoadHeaders
	
	ppEmptyBookmarkList aBks, nBks
	
	ppAddBookmark aBks, nBks, "1101", "Salu", vcSal
	ppAddBookmark aBks, nBks, "1102", "Account Name", Lookup(CustName, vcaccount, xgCustAccountNo)
	ppAddBookmark aBks, nBks, "1201", "Name", vmAddressee
	ppAddBookmark aBks, nBks, "1300", "Code", vcProbCode
	ppAddBookmark aBks, nBks, "1500", "Account", vcAccount
	ppAddBookmark aBks, nBks, "1501", "OutputGroup", vlCustbillingGroup
	ppAddBookMark aBks, nBks, "1800", "CustLevel", s_CustSrvLevel
End Procedure

|----------------------------------------------------------------------------------------------------------------------------------------

Procedure lpPrint String vcLineID, String vcLineValue
	
	ppAddBookmark aBks, nBks, "2000", vcLineID, vcLineValue
End Procedure

|----------------------------------------------------------------------------------------------------------------------------------------

Procedure lpPrintLetter
	
	If nBks Then
		if vlCustBillingGroup = 2 then
			ppSpoolCustomerLetter vcAccount, vcProbCode, vcLetterID & "TML", PrinterID + 100, aBks, nBks, nLetterID
		Elseif vlCustBillingGroup = 4 then
			ppSpoolCustomerLetter vcAccount, vcProbCode, vcLetterID & "BUS", 31, aBks, nBks, nLetterID
		Else
			ppSpoolCustomerLetter vcAccount, vcProbCode, vcLetterID, PrinterID, aBks, nBks, nLetterID
		EndIf
		ppEmptyBookmarkList aBks, nBks
	EndIf
	
EndProcedure

|----------------------------------------------------------------------------------------------------------------------------------------
