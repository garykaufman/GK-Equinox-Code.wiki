|***********************************************************************

Created by:		Gary Kaufman
Date Created:	15-09-2016
Last Modified:	24-01-2017
Request ID:		FIN-205
Requested by:	Owen Hillebrand
Notes:			Aged debtor analysis...
			
***********************************************************************|

number a, b, c, d, e, f
handle hnd[5]
string vcTemp[10], vcAccount[36], sFile[5], vcBank[2]
number vnTemp[10][10], vnRatio
date vdDate
logical vlLive
number vnStartTime
string sTimeTaken
int i

|*
	NOTE:
	Position 1 = Group [GP / EP / TP]
	Position 2 = Type [Net / VAT]
	Position 3 = Type [Cum Net / Cum VAT]
*|

number vnCredInv[3][2][2]
number vnCashSplit[3][2][2]

string vcMatchStatus[3][4]
number vnMonths[3][2]
string vcPeriod[3][2]
string vcPeriodSummary[19][2]
number vnPeriodSummary[3][19][2]

string vcActionPot[3][2]

number vnPayPot

logical vlAged[3]
logical vlDebug, vlSummaryReport, vlDetailedReport, vlHeader, vlIncludeAll
string vcAccountsToProcesss
string vcAccountStart, vcAccountEnd

|Added - GK - 21-11-2016...
string vcAgeAction[3][2]
logical vlCreditBalance[3][2]
number vnCreditBalance[3][2]
date vdCreditDate[3][2]

|Added - GK - 30-11-2016
number vnDifference(2)

|Added - GK - 21-12-2016...
number vnPennyAllocation, z
string vcPennyAllocation, vcPennyPeriod

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "C:\Temp\"
|DEFINE LOC "\\it-nas001\share\billdata\OHillebr\"

DEFINE REFPERIOD 90

|***********************************************************************|
|Define array variables to assist with understanding code...
DEFINE GPGROUP 1
DEFINE EPGROUP 2
DEFINE TPGROUP 3
DEFINE NET 1
DEFINE VAT 2
DEFINE TOT 1
DEFINE BALANCE 1
DEFINE TOTAL 2

DEFINE GPGROUP_INV_BUCK 1
DEFINE EPGROUP_INV_BUCK 2
DEFINE TPGROUP_INV_BUCK 3

DEFINE PAYPOT 4

DEFINE GPGROUP_CR_BUCK 5
DEFINE EPGROUP_CR_BUCK 6
DEFINE TPGROUP_CR_BUCK 7

DEFINE MATCH_NET_CRINV 1
DEFINE MATCH_VAT_CRINV 2
DEFINE MATCH_NET_CASH 3
DEFINE MATCH_VAT_CASH 4

|***********************************************************************|

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0

|********************************************************************************************|

|vcAccount = "7400613"
|vcAccount = "6917055"
|vcAccount = "6906548"


|Load up sample accounts...
|*
vcAccount = "3540500", "7587200", "6850061", "7511593", "4590063", "7400613", "3579854", "3505897", "3036225", "3031844", "3046883", "3070988", "3055044", "3079652", "3335733", "6934730", \
"3083046", "3514083", "3532058", "3357024", "3421402", "3339854", "3090835", "3181943", "3306784", "3331367", "3366993", "3423833", "3429656", "3683542", "5175508", "3355329", "5875702", \
"6691589", "6906548", "6917055"
*|

vcAccount = "3540500", "7587200", "6850061", "7511593", "4590063", "7400613", "3579854", "3505897", "3036225", "3031844", "3046883", "3070988", \
"3055044", "3079652", "3335733", "6934730", "3083046", "3514083", "3532058", "3357024", "3421402", "3339854", "3090835", "3181943", \
"3306784", "3331367", "3366993", "3423833", "3429656", "3683542", "5175508", "3355329", "5875702", "6691589", "6906548", "6917055"

|********************************************************************************************|

PopupTitle "Please choose option"
AlertButtons "No", "Yes"
Alert "Debug mode?"
switch SysReply
	case 2
		vlDebug = true
	default
		vlDebug = false
end switch

vlIncludeAll = true

vlSummaryReport = false
vlDetailedReport = false
vlHeader = false

vcAccountsToProcesss = ""

|********************************************************************************************|

PopupTitle "Aged Debt Analysis"
AlertButtons "All Records", "Single\nAccount", "Accounts\nfrom file", "Quit"
Alert "Please choose which accounts to process"
switch SysReply
	case 1
		vcAccountsToProcesss = "ALL"
	case 2
		vcAccountsToProcesss = "SINGLE"
	case 3
		vcAccountsToProcesss = "FILE"
	default
		exit method
end switch

|********************************************************************************************|

PopupTitle "Aged Debt Analysis"
AlertButtons "Summary", "Detail and\nSummary", "Quit",,,(vcAccountsToProcesss = "ALL") * 2
Alert "Please choose report type"
switch SysReply
	case 1
		vlSummaryReport = true
	case 2
		vlSummaryReport = true
		vlDetailedReport = true
	default
		exit method
end switch

|********************************************************************************************|

switch vcAccountsToProcesss

	case "ALL"
		vcAccountStart  = "0000000"
		vcAccountEnd = "9999999"

	case "SINGLE"
		PopupSize ,,20
		PopupTitle "Enter Account Number"
		vcAccountStart = Input("Enter account number: ", true)
		vcAccountEnd  = vcAccountStart
		if SysReply then
			exit method
		else
			if Lookup(SLAccountNo, vcAccountStart, xgSLAccountNo) = "" then
				PopupTitle "Error"
				Alert "Unable to locate account number " & vcAccountStart & " in the SLedger table"
				exit method
			end if
		end if

	case "FILE"
		ChooseFile "*.TXT", sFile[5]
		if SysReply = 0 or sFile[5] = ""  then
			exit method
		else
			FileOpen sFile[5], StreamReadOnly, hnd[5]
			If SysError Then
				Print "Failed to open file", sFile[5]
				exit method
			EndIf
			fileinputline hnd[5], vcAccountStart
		end if

	default
		exit method

end switch

|********************************************************************************************|


|for i = 1 to 36

|Capture start time...
vnStartTime = Timer

|Read records from file...
if vcAccountsToProcesss = "FILE" then

	while SysError <> 4
		if Lookup(SLAccountNo, vcAccountStart, xgSLAccountNo) <> "" then
			subtable Sledger
				SetIndex xgSLAccountNo
				FindRecord ge, vcAccountStart
				while SysError = 0 and SLAccountNo <= vcAccountStart
				
					|if vcAccount[i] <> "" then
					
					|Only report on LIVE records...
					|if Lookup(CustEndDate, SLAccountNo, xgCustAccountNo) = '' then
					|Modified - GK - 12-12-2016...
					|if 1 = 1 then
					if SLOnLedger <> 0 then

						if vlDetailedReport = true then
							|Define new output files here...
							|********************************************************************************************|

							sFile[1] = LOC & "LedgerAll-" & SLAccountNo & "-" & FILEDATE & ".txt"
							FileOpen sFile[1], StreamCreate, hnd[1]
							If SysError Then
								Print "Failed to open file", sFile[1]
								exit method
							EndIf
							fileprint hnd[1], "SLAccountNo", "CustName", "SLOutstanding", \
							"LedUniqueSys", "LedDate", "LedTime", "LedPostedDate", "LedType", "LedProbCode", \
							"LedNetTP", "LedVATTP", "LedNetGP", "LedVATGP", "LedNetEP", "LedVATEP", \
							"LedVATTotal", "LedNetTotal", "LedTotal", \
							"LedUserID", "LedOurRef", "LedCustRef", "LedBillNo", "LedComUniqueSys", \
							"LedWriteOffDate", "LedWriteOffNetTP", "LedWriteOffVATTP", \
							"LedWriteOffNetGP", "LedWriteOffVATGP", "LedWriteOffNetEP", "LedWriteOffVATEP", \
							"LedFlag", "LedToOS"

							|********************************************************************************************|

							sFile[2] = LOC & "LedgerAge-" & SLAccountNo & "-" & FILEDATE & ".txt"
							FileOpen sFile[2], StreamCreate, hnd[2]
							If SysError Then
								Print "Failed to open file", sFile[2]
								exit method
							EndIf
							fileprint hnd[2], "SLAccountNo", "CustName", "SLOutstanding", \
							"LedDate", "LedType", "LedOurRef", \
							"LedNetGP", "LedVATGP", "LedNetEP", "LedVATEP", \
							"LedNetTP", "LedVATTP", \
							"LedVATTotal", "LedNetTotal", "LedTotal", \
							"LedFlag", "LedToOS", \
							"GP Net Category", "GP VAT Category", \
							"EP Net Category", "EP VAT Category", \
							"TP Net Category", "TP VAT Category"

							|********************************************************************************************|

							sFile[3] = LOC & "LedgerAgePass2-" & SLAccountNo & "-" & FILEDATE & ".txt"
							FileOpen sFile[3], StreamCreate, hnd[3]
							If SysError Then
								Print "Failed to open file", sFile[3]
								exit method
							EndIf
							fileprint hnd[3], "SLAccountNo", "CustName", "SLOutstanding", \
							"LedDate", "LedType", "LedOurRef", \
							"LedNetGP", "LedVATGP", "LedNetEP", "LedVATEP", \
							"LedNetTP", "LedVATTP", \
							"LedVATTotal", "LedNetTotal", "LedTotal", \
							"LedFlag", "LedToOS", "Pay Pot", \
							"GP Category - Net", "GP Category - VAT", "EP Category - Net", "EP Category - VAT", "TP Category - Net", "TP Category - VAT", \
							"GPCredInv-CumOSNet", "GPCredInv-NetBucket", "GPCreditInvMatchNet", "GPCredInv-CumOSVAT", "GPCredInv-VATBucket", "GPCreditInvMatchVAT", \
							"EPCredInv-CumOSNet", "EPCredInv-NetBucket", "EPCreditInvMatchNet", "EPCredInv-CumOSVAT", "EPCredInv-VATBucket", "EPCreditInvMatchVAT", \
							"TPCredInv-CumOSNet", "TPCredInv-NetBucket", "TPCreditInvMatchNet", "TPCredInv-CumOSVAT", "TPCredInv-VATBucket", "TPCreditInvMatchVAT", \
							"GPCash-CumOSNet", "GPCash-NetBucket", "GPCashMatchNet", "GPCash-CumOSVAT", "GPCash-VATBucket", "GPCashMatchVAT", \
							"GP-Net_Aged_Month", "GP-Net_Aged_Period", "GP-VAT_Aged_Month", "GP-VAT_Aged_Period", \
							"EPCash-CumOSNet", "EPCash-NetBucket", "EPCashMatchNet", "EPCash-CumOSVAT", "EPCash-VATBucket", "EPCashMatchVAT", \
							"EP-Net_Aged_Month", "EP-Net_Aged_Period", "EP-VAT_Aged_Month", "EP-VAT_Aged_Period", \
							"TPCash-CumOSNet", "TPCash-NetBucket", "TPCashMatchNet", "TPCash-CumOSVAT", "TPCash-VATBucket", "TPCashMatchVAT", \
							"TP-Net_Aged_Month", "TP-Net_Aged_Period", "TP-VAT_Aged_Month", "TP-VAT_Aged_Period"

							|********************************************************************************************|
						end if

						if vlSummaryReport = true then
							sFile[4] = LOC & "LedgerAgeSummary-" & FILEDATE & ".txt"
							
							FileOpen sFile[4], StreamReadOnly, hnd[4]
							if SysError then
								vlHeader = true
							else
								vlHeader = false
							end if
							FileClose hnd[4]
							FileOpen sFile[4], StreamAppend, hnd[4]
							If SysError Then
								Print "Failed to open file", sFile[4]
								exit method
							EndIf
							
							if vlHeader = true then

								|*
								fileprint hnd[4], "Account", "Grp", \
								"Net M0", "VAT M0", \
								"Net M1", "VAT M1", \
								"Net M2", "VAT M2", \
								"Net M3", "VAT M3", \
								"Net M4", "VAT M4", \
								"Net M5", "VAT M5", \
								"Net M6", "VAT M6", \
								"Net M7", "VAT M7", \
								"Net M8", "VAT M8", \
								"Net M9", "VAT M9", \
								"Net M10", "VAT M10", \
								"Net M11", "VAT M11", \
								"Net M12", "VAT M12", \
								"Net P1A", "VAT P1A", \
								"Net P1B", "VAT P1B", \
								"Net P2A", "VAT P2A", \
								"Net P2B", "VAT P2B", \
								"Net P3A", "VAT P3A", \
								"Net P3B", "VAT P3B"
								*|

								fileprint hnd[4], "Account", "O/S £", "Grp", "Status", \
								"GP Net M0", "GP VAT M0", \
								"GP Net M1", "GP VAT M1", \
								"GP Net M2", "GP VAT M2", \
								"GP Net M3", "GP VAT M3", \
								"GP Net M4", "GP VAT M4", \
								"GP Net M5", "GP VAT M5", \
								"GP Net M6", "GP VAT M6", \
								"GP Net M7", "GP VAT M7", \
								"GP Net M8", "GP VAT M8", \
								"GP Net M9", "GP VAT M9", \
								"GP Net M10", "GP VAT M10", \
								"GP Net M11", "GP VAT M11", \
								"GP Net M12", "GP VAT M12", \
								"GP Net P1A", "GP VAT P1A", \
								"GP Net P1B", "GP VAT P1B", \
								"GP Net P2A", "GP VAT P2A", \
								"GP Net P2B", "GP VAT P2B", \
								"GP Net P3A", "GP VAT P3A", \
								"GP Net P3B", "GP VAT P3B", \
								"EP Net M0", "EP VAT M0", \
								"EP Net M1", "EP VAT M1", \
								"EP Net M2", "EP VAT M2", \
								"EP Net M3", "EP VAT M3", \
								"EP Net M4", "EP VAT M4", \
								"EP Net M5", "EP VAT M5", \
								"EP Net M6", "EP VAT M6", \
								"EP Net M7", "EP VAT M7", \
								"EP Net M8", "EP VAT M8", \
								"EP Net M9", "EP VAT M9", \
								"EP Net M10", "EP VAT M10", \
								"EP Net M11", "EP VAT M11", \
								"EP Net M12", "EP VAT M12", \
								"EP Net P1A", "EP VAT P1A", \
								"EP Net P1B", "EP VAT P1B", \
								"EP Net P2A", "EP VAT P2A", \
								"EP Net P2B", "EP VAT P2B", \
								"EP Net P3A", "EP VAT P3A", \
								"EP Net P3B", "EP VAT P3B", \
								"TP Net M0", "TP VAT M0", \
								"TP Net M1", "TP VAT M1", \
								"TP Net M2", "TP VAT M2", \
								"TP Net M3", "TP VAT M3", \
								"TP Net M4", "TP VAT M4", \
								"TP Net M5", "TP VAT M5", \
								"TP Net M6", "TP VAT M6", \
								"TP Net M7", "TP VAT M7", \
								"TP Net M8", "TP VAT M8", \
								"TP Net M9", "TP VAT M9", \
								"TP Net M10", "TP VAT M10", \
								"TP Net M11", "TP VAT M11", \
								"TP Net M12", "TP VAT M12", \
								"TP Net P1A", "TP VAT P1A", \
								"TP Net P1B", "TP VAT P1B", \
								"TP Net P2A", "TP VAT P2A", \
								"TP Net P2B", "TP VAT P2B", \
								"TP Net P3A", "TP VAT P3A", \
								"TP Net P3B", "TP VAT P3B", \
								"Difference", \
								"PennyPeriod", "PennyAllocation"
								
							end if

							|********************************************************************************************|
						end if

						lpCreateOutput SLAccountNo

						FileClose hnd[1]
						FileClose hnd[2]
						FileClose hnd[3]
						FileClose hnd[4]
						
					end if

					NextRecord
				end while
			end subtable
		end if
		
		fileinputline hnd[5], vcAccountStart
		
	end while
	FileClose hnd[5]
	FileCloseAll

else

	|Single or ALL accounts...
	subtable Sledger
		SetIndex xgSLAccountNo
		FindRecord ge, vcAccountStart
		while SysError = 0 and SLAccountNo <= vcAccountEnd
		
			|if vcAccount[i] <> "" then
			
			|Only report on LIVE records...
			|if Lookup(CustEndDate, SLAccountNo, xgCustAccountNo) = '' then
			|Modified - GK - 12-12-2016...
			|if 1 = 1 then
			if SLOnLedger <> 0 then

				if vlDetailedReport = true then
					|Define new output files here...
					|********************************************************************************************|

					sFile[1] = LOC & "LedgerAll-" & SLAccountNo & "-" & FILEDATE & ".txt"
					FileOpen sFile[1], StreamCreate, hnd[1]
					If SysError Then
						Print "Failed to open file", sFile[1]
						exit method
					EndIf
					fileprint hnd[1], "SLAccountNo", "CustName", "SLOutstanding", \
					"LedUniqueSys", "LedDate", "LedTime", "LedPostedDate", "LedType", "LedProbCode", \
					"LedNetTP", "LedVATTP", "LedNetGP", "LedVATGP", "LedNetEP", "LedVATEP", \
					"LedVATTotal", "LedNetTotal", "LedTotal", \
					"LedUserID", "LedOurRef", "LedCustRef", "LedBillNo", "LedComUniqueSys", \
					"LedWriteOffDate", "LedWriteOffNetTP", "LedWriteOffVATTP", \
					"LedWriteOffNetGP", "LedWriteOffVATGP", "LedWriteOffNetEP", "LedWriteOffVATEP", \
					"LedFlag", "LedToOS"

					|********************************************************************************************|

					sFile[2] = LOC & "LedgerAge-" & SLAccountNo & "-" & FILEDATE & ".txt"
					FileOpen sFile[2], StreamCreate, hnd[2]
					If SysError Then
						Print "Failed to open file", sFile[2]
						exit method
					EndIf
					fileprint hnd[2], "SLAccountNo", "CustName", "SLOutstanding", \
					"LedDate", "LedType", "LedOurRef", \
					"LedNetGP", "LedVATGP", "LedNetEP", "LedVATEP", \
					"LedNetTP", "LedVATTP", \
					"LedVATTotal", "LedNetTotal", "LedTotal", \
					"LedFlag", "LedToOS", \
					"GP Net Category", "GP VAT Category", \
					"EP Net Category", "EP VAT Category", \
					"TP Net Category", "TP VAT Category"

					|********************************************************************************************|

					sFile[3] = LOC & "LedgerAgePass2-" & SLAccountNo & "-" & FILEDATE & ".txt"
					FileOpen sFile[3], StreamCreate, hnd[3]
					If SysError Then
						Print "Failed to open file", sFile[3]
						exit method
					EndIf
					fileprint hnd[3], "SLAccountNo", "CustName", "SLOutstanding", \
					"LedDate", "LedType", "LedOurRef", \
					"LedNetGP", "LedVATGP", "LedNetEP", "LedVATEP", \
					"LedNetTP", "LedVATTP", \
					"LedVATTotal", "LedNetTotal", "LedTotal", \
					"LedFlag", "LedToOS", "Pay Pot", \
					"GP Category - Net", "GP Category - VAT", "EP Category - Net", "EP Category - VAT", "TP Category - Net", "TP Category - VAT", \
					"GPCredInv-CumOSNet", "GPCredInv-NetBucket", "GPCreditInvMatchNet", "GPCredInv-CumOSVAT", "GPCredInv-VATBucket", "GPCreditInvMatchVAT", \
					"EPCredInv-CumOSNet", "EPCredInv-NetBucket", "EPCreditInvMatchNet", "EPCredInv-CumOSVAT", "EPCredInv-VATBucket", "EPCreditInvMatchVAT", \
					"TPCredInv-CumOSNet", "TPCredInv-NetBucket", "TPCreditInvMatchNet", "TPCredInv-CumOSVAT", "TPCredInv-VATBucket", "TPCreditInvMatchVAT", \
					"GPCash-CumOSNet", "GPCash-NetBucket", "GPCashMatchNet", "GPCash-CumOSVAT", "GPCash-VATBucket", "GPCashMatchVAT", \
					"GP-Net_Aged_Month", "GP-Net_Aged_Period", "GP-VAT_Aged_Month", "GP-VAT_Aged_Period", \
					"EPCash-CumOSNet", "EPCash-NetBucket", "EPCashMatchNet", "EPCash-CumOSVAT", "EPCash-VATBucket", "EPCashMatchVAT", \
					"EP-Net_Aged_Month", "EP-Net_Aged_Period", "EP-VAT_Aged_Month", "EP-VAT_Aged_Period", \
					"TPCash-CumOSNet", "TPCash-NetBucket", "TPCashMatchNet", "TPCash-CumOSVAT", "TPCash-VATBucket", "TPCashMatchVAT", \
					"TP-Net_Aged_Month", "TP-Net_Aged_Period", "TP-VAT_Aged_Month", "TP-VAT_Aged_Period"

					|********************************************************************************************|
				end if

				if vlSummaryReport = true then
					sFile[4] = LOC & "LedgerAgeSummary-" & FILEDATE & ".txt"
					
					FileOpen sFile[4], StreamReadOnly, hnd[4]
					if SysError then
						vlHeader = true
					else
						vlHeader = false
					end if
					FileClose hnd[4]
					FileOpen sFile[4], StreamAppend, hnd[4]
					If SysError Then
						Print "Failed to open file", sFile[4]
						exit method
					EndIf
					
					if vlHeader = true then

						|*
						fileprint hnd[4], "Account", "Grp", \
						"Net M0", "VAT M0", \
						"Net M1", "VAT M1", \
						"Net M2", "VAT M2", \
						"Net M3", "VAT M3", \
						"Net M4", "VAT M4", \
						"Net M5", "VAT M5", \
						"Net M6", "VAT M6", \
						"Net M7", "VAT M7", \
						"Net M8", "VAT M8", \
						"Net M9", "VAT M9", \
						"Net M10", "VAT M10", \
						"Net M11", "VAT M11", \
						"Net M12", "VAT M12", \
						"Net P1A", "VAT P1A", \
						"Net P1B", "VAT P1B", \
						"Net P2A", "VAT P2A", \
						"Net P2B", "VAT P2B", \
						"Net P3A", "VAT P3A", \
						"Net P3B", "VAT P3B"
						*|

						fileprint hnd[4], "Account", "OnLedger O/S £", "Grp", "Status", "OnPrePay £", \
						"GP Net M0", "GP VAT M0", \
						"GP Net M1", "GP VAT M1", \
						"GP Net M2", "GP VAT M2", \
						"GP Net M3", "GP VAT M3", \
						"GP Net M4", "GP VAT M4", \
						"GP Net M5", "GP VAT M5", \
						"GP Net M6", "GP VAT M6", \
						"GP Net M7", "GP VAT M7", \
						"GP Net M8", "GP VAT M8", \
						"GP Net M9", "GP VAT M9", \
						"GP Net M10", "GP VAT M10", \
						"GP Net M11", "GP VAT M11", \
						"GP Net M12", "GP VAT M12", \
						"GP Net P1A", "GP VAT P1A", \
						"GP Net P1B", "GP VAT P1B", \
						"GP Net P2A", "GP VAT P2A", \
						"GP Net P2B", "GP VAT P2B", \
						"GP Net P3A", "GP VAT P3A", \
						"GP Net P3B", "GP VAT P3B", \
						"EP Net M0", "EP VAT M0", \
						"EP Net M1", "EP VAT M1", \
						"EP Net M2", "EP VAT M2", \
						"EP Net M3", "EP VAT M3", \
						"EP Net M4", "EP VAT M4", \
						"EP Net M5", "EP VAT M5", \
						"EP Net M6", "EP VAT M6", \
						"EP Net M7", "EP VAT M7", \
						"EP Net M8", "EP VAT M8", \
						"EP Net M9", "EP VAT M9", \
						"EP Net M10", "EP VAT M10", \
						"EP Net M11", "EP VAT M11", \
						"EP Net M12", "EP VAT M12", \
						"EP Net P1A", "EP VAT P1A", \
						"EP Net P1B", "EP VAT P1B", \
						"EP Net P2A", "EP VAT P2A", \
						"EP Net P2B", "EP VAT P2B", \
						"EP Net P3A", "EP VAT P3A", \
						"EP Net P3B", "EP VAT P3B", \
						"TP Net M0", "TP VAT M0", \
						"TP Net M1", "TP VAT M1", \
						"TP Net M2", "TP VAT M2", \
						"TP Net M3", "TP VAT M3", \
						"TP Net M4", "TP VAT M4", \
						"TP Net M5", "TP VAT M5", \
						"TP Net M6", "TP VAT M6", \
						"TP Net M7", "TP VAT M7", \
						"TP Net M8", "TP VAT M8", \
						"TP Net M9", "TP VAT M9", \
						"TP Net M10", "TP VAT M10", \
						"TP Net M11", "TP VAT M11", \
						"TP Net M12", "TP VAT M12", \
						"TP Net P1A", "TP VAT P1A", \
						"TP Net P1B", "TP VAT P1B", \
						"TP Net P2A", "TP VAT P2A", \
						"TP Net P2B", "TP VAT P2B", \
						"TP Net P3A", "TP VAT P3A", \
						"TP Net P3B", "TP VAT P3B", \
						"Difference", \
						"PennyPeriod", "PennyAllocation"
						
					end if

					|********************************************************************************************|
				end if

				lpCreateOutput SLAccountNo

				FileClose hnd[1]
				FileClose hnd[2]
				FileClose hnd[3]
				FileClose hnd[4]
				FileCloseAll
				
			end if


			NextRecord
		end while
	end subtable

end if



|Get the time taken to process...
ppTimeSince vnStartTime, sTimeTaken

PopupTitle "Finished: " & a
Alert b, c, d, e & " ... " & f

print sTimeTaken

ppMessage "", 0





|********************************************************************************************|

procedure lpCreateOutput string sAccount

	|Added - GK - 21-11-2016...
	vlCreditBalance = false
	vnCreditBalance = 0
	vdCreditDate = ''
	vcAgeAction = ""

	subtable Sledger
		SetIndex xgSLAccountNo
		FindRecord eq, sAccount
		while SysError = 0 and SLAccountNo = sAccount
			a+=1
			vcTemp = ""
			vnTemp = 0
			vnRatio = 0
			
			vcTemp[1] = SLAccountNo
			vcTemp[2] = Lookup(CustName, SLAccountNo, xgCustAccountNo)
			|vcTemp[3] = SLOutstanding
			vcTemp[3] = SLOnLedger
			switch Lookup(CustBillingGroup, SLAccountNo, xgCustAccountNo)
				case 1
					vcTemp[4] = "TP"
				case 2
					vcTemp[4] = "TML"
				case 3
					vcTemp[4] = "UWDC"
				case 4
					vcTemp[4] = "C4B"
				default
					vcTemp[4] = "UNKNOWN"
			end switch
			if Lookup(CustEndDate, SLAccountNo, xgCustAccountNo) <> '' then
				vcTemp[5] = "DEAD"
			else
				vcTemp[5] = "LIVE"
			end if
			
			vcTemp[6] = SLOnPrepay

			vnMonths = 0
			vcPeriod = ""
			
			vcActionPot = ""
			vnPayPot = 0
			
			vnPeriodSummary = 0

			vlAged = 0
			
			subtable Ledger
				SetIndex xcLedDate
				LastRecord
				while SysError = 0
					b+=1
					
					if vlDetailedReport = true then
						fileprint hnd[1], vcTemp[1], vcTemp[2], vcTemp[3], \
						LedUniqueSys, LedDate, LedTime, LedPostedDate, LedType, LedProbCode, \
						LedNetTP, LedVATTP, LedNetGP, LedVATGP, LedNetEP, LedVATEP, \
						LedVATTotal, LedNetTotal, LedTotal, \
						LedUserID, LedOurRef, LedCustRef, LedBillNo, LedComUniqueSys, \
						LedWriteOffDate, LedWriteOffNetTP, LedWriteOffVATTP, \
						LedWriteOffNetGP, LedWriteOffVATGP, LedWriteOffNetEP, LedWriteOffVATEP, \
						LedFlag, LedToOS
					end if
					
					if LedFlag = '' then
						c+=1

						|*
						1) LedType = "PAY", "PP" = "PAY"
						2) LedType = "CR" and LedVatGP (EP or TP) = 0.00 = "PAY"
						3) LedVatGP (EP or TP) < 0 = "Cr INV"
						4) LedVatGP (EP or TP) >= 0 = "Not Pay"
						*| 
						
						|**********************************************************************|

						|Modified - GK - 05-12-2016...
						|if (LedType = "PAY", "PP") or \
						if ((LedType = "PAY", "PP") and LedTotal < 0) or \
						(LedType = "CR" and LedVATGP = 0 and LedVATEP = 0 and LedVATTP = 0) or \
						(LedType = "INV" and LedNetTP < 0 and LedVATGP = 0 and LedVATEP = 0 and LedVATTP = 0 and LedTotal < 0) then		|Added this line 24-01-2017...
							vcActionPot[GPGROUP][NET] = "PAY"
							vcActionPot[EPGROUP][NET] = "PAY"
							vcActionPot[TPGROUP][NET] = "PAY"
							vcActionPot[GPGROUP][VAT] = "PAY"
							vcActionPot[EPGROUP][VAT] = "PAY"
							vcActionPot[TPGROUP][VAT] = "PAY"
							
							|Store the total of Led item into Pay Pot...
							vnPayPot += LedTotal
							vnTemp[PAYPOT][TOT] += LedTotal
						else
							if LedNetGP < 0 then
								vcActionPot[GPGROUP][NET] = "Cr Inv"
								vnTemp[GPGROUP_CR_BUCK][NET] += LedNetGP
								|Modified - GK - 21-11-2016...
								vdCreditDate[GPGROUP][NET] = LedDate
							elseif LedNetGP >= 0 then
								vcActionPot[GPGROUP][NET] = "Not Pay"
								vnTemp[GPGROUP_INV_BUCK][NET] += LedNetGP
							end if
							if LedVATGP < 0 then
								vcActionPot[GPGROUP][VAT] = "Cr Inv"
								vnTemp[GPGROUP_CR_BUCK][VAT] += LedVATGP
								|Modified - GK - 21-11-2016...
								vdCreditDate[GPGROUP][VAT] = LedDate
							elseif LedVATGP >= 0 then
								vcActionPot[GPGROUP][VAT] = "Not Pay"
								vnTemp[GPGROUP_INV_BUCK][VAT] += LedVATGP
							end if
							if LedNetEP < 0 then
								vcActionPot[EPGROUP][NET] = "Cr Inv"
								vnTemp[EPGROUP_CR_BUCK][NET] += LedNetEP
								|Modified - GK - 21-11-2016...
								vdCreditDate[EPGROUP][NET] = LedDate
							elseif LedNetEP >= 0 then
								vcActionPot[EPGROUP][NET] = "Not Pay"
								vnTemp[EPGROUP_INV_BUCK][NET] += LedNetEP
							end if
							if LedVATEP < 0 then
								vcActionPot[EPGROUP][VAT] = "Cr Inv"
								vnTemp[EPGROUP_CR_BUCK][VAT] += LedVATEP
								|Modified - GK - 21-11-2016...
								vdCreditDate[EPGROUP][VAT] = LedDate
							elseif LedVATEP >= 0 then
								vcActionPot[EPGROUP][VAT] = "Not Pay"
								vnTemp[EPGROUP_INV_BUCK][VAT] += LedVATEP
							end if
							if LedNetTP < 0 then
								vcActionPot[TPGROUP][NET] = "Cr Inv"
								vnTemp[TPGROUP_CR_BUCK][NET] += LedNetTP
								|Modified - GK - 21-11-2016...
								vdCreditDate[TPGROUP][NET] = LedDate
							elseif LedNetTP >= 0 then
								vcActionPot[TPGROUP][NET] = "Not Pay"
								vnTemp[TPGROUP_INV_BUCK][NET] += LedNetTP
							end if
							if LedVATTP < 0 then
								vcActionPot[TPGROUP][VAT] = "Cr Inv"
								vnTemp[TPGROUP_CR_BUCK][VAT] += LedVATTP
								|Modified - GK - 21-11-2016...
								vdCreditDate[TPGROUP][VAT] = LedDate
							elseif LedVATTP >= 0 then
								vcActionPot[TPGROUP][VAT] = "Not Pay"
								vnTemp[TPGROUP_INV_BUCK][VAT] += LedVATTP
							end if
						end if

						|**********************************************************************|

						if vlDetailedReport = true then
							|Output record to file...
							fileprint hnd[2], vcTemp[1], vcTemp[2], vcTemp[3], \
							LedDate, LedType, LedOurRef, \
							LedNetGP, LedVATGP, LedNetEP, LedVATEP, \
							LedNetTP, LedVATTP, \
							LedVATTotal, LedNetTotal, LedTotal, \
							LedFlag, LedToOS, \
							vcActionPot[GPGROUP][NET], vcActionPot[GPGROUP][VAT], \
							vcActionPot[EPGROUP][NET], vcActionPot[EPGROUP][VAT], \
							vcActionPot[TPGROUP][NET], vcActionPot[TPGROUP][VAT]
						end if
					end if
					
					PreviousRecord
				end while
			end subtable

			|********************************************************************************************|
			|Populate the credit invoice buckets...
			|Net GP...
			vnCredInv[GPGROUP][NET][BALANCE] = vnTemp[GPGROUP_CR_BUCK][NET]
			vnCredInv[GPGROUP][NET][TOTAL] = vnTemp[GPGROUP_CR_BUCK][NET]
			|VAT GP...
			vnCredInv[GPGROUP][VAT][BALANCE] = vnTemp[GPGROUP_CR_BUCK][VAT]
			vnCredInv[GPGROUP][VAT][TOTAL] = vnTemp[GPGROUP_CR_BUCK][VAT]
			|Net EP...
			vnCredInv[EPGROUP][NET][BALANCE] = vnTemp[EPGROUP_CR_BUCK][NET]
			vnCredInv[EPGROUP][NET][TOTAL] = vnTemp[EPGROUP_CR_BUCK][NET]
			|VAT EP...
			vnCredInv[EPGROUP][VAT][BALANCE] = vnTemp[EPGROUP_CR_BUCK][VAT]
			vnCredInv[EPGROUP][VAT][TOTAL] = vnTemp[EPGROUP_CR_BUCK][VAT]
			|Net TP...
			vnCredInv[TPGROUP][NET][BALANCE] = vnTemp[TPGROUP_CR_BUCK][NET]
			vnCredInv[TPGROUP][NET][TOTAL] = vnTemp[TPGROUP_CR_BUCK][NET]
			|VAT TP...
			vnCredInv[TPGROUP][VAT][BALANCE] = vnTemp[TPGROUP_CR_BUCK][VAT]
			vnCredInv[TPGROUP][VAT][TOTAL] = vnTemp[TPGROUP_CR_BUCK][VAT]
			
			|Ratio is add all of the NET and VAT for INV + CR INV....
			|*
			vnRatio = (vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_INV_BUCK][NET] + vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[TPGROUP_INV_BUCK][NET] + vnTemp[TPGROUP_INV_BUCK][VAT]) + \
			(vnTemp[GPGROUP_CR_BUCK][NET] + vnTemp[GPGROUP_CR_BUCK][VAT] + vnTemp[EPGROUP_CR_BUCK][NET] + vnTemp[EPGROUP_CR_BUCK][VAT] + vnTemp[TPGROUP_CR_BUCK][NET] + vnTemp[TPGROUP_CR_BUCK][VAT])
			*|

			vnRatio = 0
			if vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_CR_BUCK][NET] > 0 then
				vnRatio += vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_CR_BUCK][NET]
			end if
			if vnTemp[GPGROUP_INV_BUCK][VAT] + vnTemp[GPGROUP_CR_BUCK][VAT] > 0 then
				vnRatio += vnTemp[GPGROUP_INV_BUCK][VAT] + vnTemp[GPGROUP_CR_BUCK][VAT]
			end if
			if vnTemp[EPGROUP_INV_BUCK][NET] + vnTemp[EPGROUP_CR_BUCK][NET] > 0 then
				vnRatio += vnTemp[EPGROUP_INV_BUCK][NET] + vnTemp[EPGROUP_CR_BUCK][NET]
			end if
			if vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_CR_BUCK][VAT] > 0 then
				vnRatio += vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_CR_BUCK][VAT]
			end if
			if vnTemp[TPGROUP_INV_BUCK][NET] + vnTemp[TPGROUP_CR_BUCK][NET] > 0 then
				vnRatio += vnTemp[TPGROUP_INV_BUCK][NET] + vnTemp[TPGROUP_CR_BUCK][NET]
			end if
			if vnTemp[TPGROUP_INV_BUCK][VAT] + vnTemp[TPGROUP_CR_BUCK][VAT] > 0 then
				vnRatio += vnTemp[TPGROUP_INV_BUCK][VAT] + vnTemp[TPGROUP_CR_BUCK][VAT]
			end if

			if vlDebug = true then
				|********************************************************************************************|
				print "---------------------------------"
				print "Account: " & sAccount
				print "---------------------------------"		
				print "SLOutstanding: " & vcTemp[3]
				print "---------------------------------"
				print "Invoice Buckets:"
				print "LedNetGP: " & vnTemp[GPGROUP_INV_BUCK][NET]
				print "LedVATGP: " & vnTemp[GPGROUP_INV_BUCK][VAT]
				print "LedNetEP: " & vnTemp[EPGROUP_INV_BUCK][NET]
				print "LedVATEP: " & vnTemp[EPGROUP_INV_BUCK][VAT]
				print "LedNetTP: " & vnTemp[TPGROUP_INV_BUCK][NET]
				print "LedVATTP: " & vnTemp[TPGROUP_INV_BUCK][VAT]

				print "---------------------------------"
				print "Credit Invoice Buckets:"
				print "LedNetGP for CR INV: " & vnTemp[GPGROUP_CR_BUCK][NET]
				print "LedVATGP for CR INV: " & vnTemp[GPGROUP_CR_BUCK][VAT]
				print "LedNetEP for CR INV: " & vnTemp[EPGROUP_CR_BUCK][NET]
				print "LedVATEP for CR INV: " & vnTemp[EPGROUP_CR_BUCK][VAT]
				print "LedNetTP for CR INV: " & vnTemp[TPGROUP_CR_BUCK][NET]
				print "LedVATTP for CR INV: " & vnTemp[TPGROUP_CR_BUCK][VAT]
				print "---------------------------------"		
				print "Total for INV: " & vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_INV_BUCK][NET] + vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[TPGROUP_INV_BUCK][NET] + vnTemp[TPGROUP_INV_BUCK][VAT]
				print "Total for Ratio: " & (vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_INV_BUCK][NET] + vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[TPGROUP_INV_BUCK][NET] + vnTemp[TPGROUP_INV_BUCK][VAT]) + (vnTemp[GPGROUP_CR_BUCK][NET] + vnTemp[GPGROUP_CR_BUCK][VAT] + vnTemp[EPGROUP_CR_BUCK][NET] + vnTemp[EPGROUP_CR_BUCK][VAT] + vnTemp[TPGROUP_CR_BUCK][NET] + vnTemp[TPGROUP_CR_BUCK][VAT])
				
				|*
				|Ratio is add all of the NET and VAT for INV + CR INV....
				vnRatio = (vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_INV_BUCK][NET] + vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[TPGROUP_INV_BUCK][NET] + vnTemp[TPGROUP_INV_BUCK][VAT]) + \
				(vnTemp[GPGROUP_CR_BUCK][NET] + vnTemp[GPGROUP_CR_BUCK][VAT] + vnTemp[EPGROUP_CR_BUCK][NET] + vnTemp[EPGROUP_CR_BUCK][VAT] + vnTemp[TPGROUP_CR_BUCK][NET] + vnTemp[TPGROUP_CR_BUCK][VAT])
				*|
				
				print "---------------------------------"
				print "Denominator vnRatio: " & vnRatio
				print "Pay Pot: " & vnTemp[PAYPOT][TOT]
				print "---------------------------------"
				print "Ratios:"
				if vnTemp[GPGROUP_INV_BUCK][NET] = 0 then
					print "Gas Inv Net Ratio: 0.00"
				else
					if vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_CR_BUCK][NET] > 0 then
						print "Gas Inv Net Ratio: " & Str((vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_CR_BUCK][NET]) / vnRatio,,4,3)
					else
						print "Gas Inv Net Ratio: " & "Credit balance!"
					end if
				end if
				if vnTemp[GPGROUP_INV_BUCK][VAT] = 0 then
					print "Gas Inv VAT Ratio: 0.00"
				else
					if vnTemp[GPGROUP_INV_BUCK][VAT] + vnTemp[GPGROUP_CR_BUCK][VAT] > 0 then
						print "Gas Inv VAT Ratio: " & Str((vnTemp[GPGROUP_INV_BUCK][VAT] + vnTemp[GPGROUP_CR_BUCK][VAT]) / vnRatio,,4,3)
					else
						print "Gas Inv VAT Ratio: " & "Credit balance!"
					end if
				end if
				if vnTemp[EPGROUP_INV_BUCK][NET] = 0 then
					print "Elec Inv Net Ratio: 0.00"
				else
					if vnTemp[EPGROUP_INV_BUCK][NET] + vnTemp[EPGROUP_CR_BUCK][NET] > 0 then
						print "Elec Inv Net Ratio: " & Str((vnTemp[EPGROUP_INV_BUCK][NET] + vnTemp[EPGROUP_CR_BUCK][NET]) / vnRatio,,4,3)
					else
						print "Elec Inv NET Ratio: " & "Credit balance!"
					end if
				end if
				if vnTemp[EPGROUP_INV_BUCK][VAT] = 0 then
					print "Elec Inv VAT Ratio: 0.00"
				else
					if vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_CR_BUCK][VAT] > 0 then
						print "Elec Inv VAT Ratio: " & Str((vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_CR_BUCK][VAT]) / vnRatio,,4,3)
					else
						print "Elec Inv VAT Ratio: " & "Credit balance!"
					end if
				end if
				if vnTemp[TPGROUP_INV_BUCK][NET] = 0 then
					print "TP Inv Net Ratio: 0.00"
				else
					if vnTemp[TPGROUP_INV_BUCK][NET] + vnTemp[TPGROUP_CR_BUCK][NET] > 0 then
						print "TP Inv Net Ratio: " & Str((vnTemp[TPGROUP_INV_BUCK][NET] + vnTemp[TPGROUP_CR_BUCK][NET]) / vnRatio,,4,3)
					else
						print "TP Inv NET Ratio: " & "Credit balance!"
					end if
				end if
				if vnTemp[TPGROUP_INV_BUCK][VAT] = 0 then
					print "TP Inv VAT Ratio: 0.00"
				else
					if vnTemp[TPGROUP_INV_BUCK][VAT] + vnTemp[TPGROUP_CR_BUCK][VAT] > 0 then
						print "TP Inv VAT Ratio: " & Str((vnTemp[TPGROUP_INV_BUCK][VAT] + vnTemp[TPGROUP_CR_BUCK][VAT]) / vnRatio,,4,3)
					else
						print "TP Inv VAT Ratio: " & "Credit balance!"
					end if
				end if
				print "---------------------------------"
				print "Cash Bucket:"
				print "LedTotal for PAY: " & vnTemp[PAYPOT][TOT]
				print "---------------------------------"
				print "Cash Bucket Splits:"
				if vnTemp[GPGROUP_INV_BUCK][NET] = 0 or (vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_CR_BUCK][NET] < 0) then
					print "GP Net Cash Split: " & "0.00"
				else
					print "GP Net Cash Split: " & ((vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_CR_BUCK][NET]) / vnRatio) * vnTemp[PAYPOT][TOT]
				end if
				if vnTemp[GPGROUP_INV_BUCK][VAT] = 0 or (vnTemp[GPGROUP_INV_BUCK][VAT] + vnTemp[GPGROUP_CR_BUCK][VAT] < 0) then
					print "GP VAT Cash Split: " & "0.00"
				else
					print "GP VAT Cash Split: " & ((vnTemp[GPGROUP_INV_BUCK][VAT] + vnTemp[GPGROUP_CR_BUCK][VAT]) / vnRatio) * vnTemp[PAYPOT][TOT]
				end if

				if vnTemp[EPGROUP_INV_BUCK][NET] = 0 or (vnTemp[EPGROUP_INV_BUCK][NET] + vnTemp[EPGROUP_CR_BUCK][NET] < 0) then
					print "EP Net Cash Split: " & "0.00"
				else
					print "EP Net Cash Split: " & ((vnTemp[EPGROUP_INV_BUCK][NET] + vnTemp[EPGROUP_CR_BUCK][NET]) / vnRatio) * vnTemp[PAYPOT][TOT]
				end if
				
				if vnTemp[EPGROUP_INV_BUCK][VAT] = 0 or (vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_CR_BUCK][VAT] < 0) then
					print "EP VAT Cash Split: " & "0.00"
				else
					print "EP VAT Cash Split: " & ((vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_CR_BUCK][VAT]) / vnRatio) * vnTemp[PAYPOT][TOT]
				end if

				if vnTemp[TPGROUP_INV_BUCK][NET] = 0 or (vnTemp[TPGROUP_INV_BUCK][NET] + vnTemp[TPGROUP_CR_BUCK][NET] < 0) then
					print "TP Net Cash Split: " & "0.00"
				else
					print "TP Net Cash Split: " & ((vnTemp[TPGROUP_INV_BUCK][NET] + vnTemp[TPGROUP_CR_BUCK][NET]) / vnRatio) * vnTemp[PAYPOT][TOT]
				end if
				if vnTemp[TPGROUP_INV_BUCK][VAT] = 0 or (vnTemp[TPGROUP_INV_BUCK][VAT] + vnTemp[TPGROUP_CR_BUCK][VAT] < 0) then
					print "TP VAT Cash Split: " & "0.00"
				else
					print "TP VAT Cash Split: " & ((vnTemp[TPGROUP_INV_BUCK][VAT] + vnTemp[TPGROUP_CR_BUCK][VAT]) / vnRatio) * vnTemp[PAYPOT][TOT]
				end if
				
				print "---------------------------------"
				print "Cash Bucket Rounded Splits:"

				if vnTemp[GPGROUP_INV_BUCK][NET] = 0 or (vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_CR_BUCK][NET] < 0) then
					print "GP Net Cash Split: " & "0.00"
				else
					print "GP Net Cash Split: " & Str(((vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_CR_BUCK][NET]) / vnRatio) * vnTemp[PAYPOT][TOT],,2,1)
				end if
				if vnTemp[GPGROUP_INV_BUCK][VAT] = 0 or (vnTemp[GPGROUP_INV_BUCK][VAT] + vnTemp[GPGROUP_CR_BUCK][VAT] < 0) then
					print "GP VAT Cash Split: " & "0.00"
				else
					print "GP VAT Cash Split: " & Str(((vnTemp[GPGROUP_INV_BUCK][VAT] + vnTemp[GPGROUP_CR_BUCK][VAT]) / vnRatio) * vnTemp[PAYPOT][TOT],,2,1)
				end if

				if vnTemp[EPGROUP_INV_BUCK][NET] = 0 or (vnTemp[EPGROUP_INV_BUCK][NET] + vnTemp[EPGROUP_CR_BUCK][NET] < 0) then
					print "EP Net Cash Split: " & "0.00"
				else
					print "EP Net Cash Split: " & Str(((vnTemp[EPGROUP_INV_BUCK][NET] + vnTemp[EPGROUP_CR_BUCK][NET]) / vnRatio) * vnTemp[PAYPOT][TOT],,2,1)
				end if
				if vnTemp[EPGROUP_INV_BUCK][VAT] = 0 or (vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_CR_BUCK][VAT] < 0) then
					print "EP VAT Cash Split: " & "0.00"
				else
					print "EP VAT Cash Split: " & Str(((vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_CR_BUCK][VAT]) / vnRatio) * vnTemp[PAYPOT][TOT],,2,1)
				end if

				if vnTemp[TPGROUP_INV_BUCK][NET] = 0 or (vnTemp[TPGROUP_INV_BUCK][NET] + vnTemp[TPGROUP_CR_BUCK][NET] < 0) then
					print "TP Net Cash Split: " & "0.00"
				else
					print "TP Net Cash Split: " & Str(((vnTemp[TPGROUP_INV_BUCK][NET] + vnTemp[TPGROUP_CR_BUCK][NET]) / vnRatio) * vnTemp[PAYPOT][TOT],,2,1)
				end if
				if vnTemp[TPGROUP_INV_BUCK][VAT] = 0 or (vnTemp[TPGROUP_INV_BUCK][VAT] + vnTemp[TPGROUP_CR_BUCK][VAT] < 0) then
					print "TP VAT Cash Split: " & "0.00"
				else
					print "TP VAT Cash Split: " & Str(((vnTemp[TPGROUP_INV_BUCK][VAT] + vnTemp[TPGROUP_CR_BUCK][VAT]) / vnRatio) * vnTemp[PAYPOT][TOT],,2,1)
				end if
				
				print "---------------------------------"
				
				|Check for errors here (these can be a timing issues!)...
				if LedType = "WTH" and LedTotal <> 0 and LedNetTotal = 0 and LedVATTotal = 0 then
					print "WTH without VAT & NET: = " & LedTotal
				elseif LedType = "REJ" and LedTotal <> 0 and LedNetTotal = 0 and LedVATTotal = 0 then
					print "REJ without VAT & NET: = " & LedTotal
				end if
				
				print "---------------------------------"
				
				|********************************************************************************************|
			end if

			|Net GP...
			|*
			vnCashSplit[GPGROUP][NET][BALANCE] = Str(((vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_CR_BUCK][NET]) / vnRatio) * vnTemp[PAYPOT][TOT],,2,1)
			vnCashSplit[GPGROUP][NET][TOTAL] = Str(((vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_CR_BUCK][NET]) / vnRatio) * vnTemp[PAYPOT][TOT],,2,1)
			*|
			
			|*
			NOTE: above 2 x lines could were replaced with a single line as follows:
			*|
			
			vnPennyAllocation = 0
			vcPennyAllocation = ""
			vcPennyPeriod = ""
			
			|Net GP...
			if vnTemp[GPGROUP_INV_BUCK][NET] = 0 or (vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_CR_BUCK][NET] < 0) then
				vnCashSplit[GPGROUP][NET] = "0.00"
			else
				vnCashSplit[GPGROUP][NET] = Str(((vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_CR_BUCK][NET]) / vnRatio) * vnTemp[PAYPOT][TOT],,2,1)
				|Added - GK - 21-12-2016...
				if Str(((vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_CR_BUCK][NET]) / vnRatio),,2,1) > vnPennyAllocation then
					vnPennyAllocation = Str(((vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_CR_BUCK][NET]) / vnRatio),,2,1)
					vcPennyAllocation = "GPNET"
				end if
			end if
			
			|VAT GP...
			if vnTemp[GPGROUP_INV_BUCK][VAT] = 0 or (vnTemp[GPGROUP_INV_BUCK][VAT] + vnTemp[GPGROUP_CR_BUCK][VAT] < 0) then
				vnCashSplit[GPGROUP][VAT] = "0.00"
			else
				vnCashSplit[GPGROUP][VAT] = Str(((vnTemp[GPGROUP_INV_BUCK][VAT] + vnTemp[GPGROUP_CR_BUCK][VAT]) / vnRatio) * vnTemp[PAYPOT][TOT],,2,1)
				|Added - GK - 21-12-2016...
				if Str(((vnTemp[GPGROUP_INV_BUCK][VAT] + vnTemp[GPGROUP_CR_BUCK][VAT]) / vnRatio),,2,1) > vnPennyAllocation then
					vnPennyAllocation = Str(((vnTemp[GPGROUP_INV_BUCK][VAT] + vnTemp[GPGROUP_CR_BUCK][VAT]) / vnRatio),,2,1)
					vcPennyAllocation = "GPVAT"
				end if
			end if

			|Net EP...
			if vnTemp[EPGROUP_INV_BUCK][NET] = 0 or (vnTemp[EPGROUP_INV_BUCK][NET] + vnTemp[EPGROUP_CR_BUCK][NET] < 0) then
				vnCashSplit[EPGROUP][NET] = "0.00"
			else
				vnCashSplit[EPGROUP][NET] = Str(((vnTemp[EPGROUP_INV_BUCK][NET] + vnTemp[EPGROUP_CR_BUCK][NET]) / vnRatio) * vnTemp[PAYPOT][TOT],,2,1)
				|Added - GK - 21-12-2016...
				if Str(((vnTemp[EPGROUP_INV_BUCK][NET] + vnTemp[EPGROUP_CR_BUCK][NET]) / vnRatio),,2,1) > vnPennyAllocation then
					vnPennyAllocation = Str(((vnTemp[EPGROUP_INV_BUCK][NET] + vnTemp[EPGROUP_CR_BUCK][NET]) / vnRatio),,2,1)
					vcPennyAllocation = "EPNET"
				end if
			end if

			|VAT EP...
			if vnTemp[EPGROUP_INV_BUCK][VAT] = 0 or (vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_CR_BUCK][VAT] < 0) then
				vnCashSplit[EPGROUP][VAT] = "0.00"
			else
				vnCashSplit[EPGROUP][VAT] = Str(((vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_CR_BUCK][VAT]) / vnRatio) * vnTemp[PAYPOT][TOT],,2,1)
				|Added - GK - 21-12-2016...
				if Str(((vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_CR_BUCK][VAT]) / vnRatio),,2,1) > vnPennyAllocation then
					vnPennyAllocation = Str(((vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_CR_BUCK][VAT]) / vnRatio),,2,1)
					vcPennyAllocation = "EPVAT"
				end if
			end if

			|Net TP...
			if vnTemp[TPGROUP_INV_BUCK][NET] = 0 or (vnTemp[TPGROUP_INV_BUCK][NET] + vnTemp[TPGROUP_CR_BUCK][NET] < 0) then
				vnCashSplit[TPGROUP][NET] = "0.00"
			else
				vnCashSplit[TPGROUP][NET] = Str(((vnTemp[TPGROUP_INV_BUCK][NET] + vnTemp[TPGROUP_CR_BUCK][NET]) / vnRatio) * vnTemp[PAYPOT][TOT],,2,1)
				|Added - GK - 21-12-2016...
				if Str(((vnTemp[TPGROUP_INV_BUCK][NET] + vnTemp[TPGROUP_CR_BUCK][NET]) / vnRatio),,2,1) > vnPennyAllocation then
					vnPennyAllocation = Str(((vnTemp[TPGROUP_INV_BUCK][NET] + vnTemp[TPGROUP_CR_BUCK][NET]) / vnRatio),,2,1)
					vcPennyAllocation = "TPNET"
				end if
			end if

			|VAT TP...
			if vnTemp[TPGROUP_INV_BUCK][VAT] = 0 or (vnTemp[TPGROUP_INV_BUCK][VAT] + vnTemp[TPGROUP_CR_BUCK][VAT] < 0) then
				vnCashSplit[TPGROUP][VAT] = "0.00"
			else
				vnCashSplit[TPGROUP][VAT] = Str(((vnTemp[TPGROUP_INV_BUCK][VAT] + vnTemp[TPGROUP_CR_BUCK][VAT]) / vnRatio) * vnTemp[PAYPOT][TOT],,2,1)
				|Added - GK - 21-12-2016...
				if Str(((vnTemp[TPGROUP_INV_BUCK][VAT] + vnTemp[TPGROUP_CR_BUCK][VAT]) / vnRatio),,2,1) > vnPennyAllocation then
					vnPennyAllocation = Str(((vnTemp[TPGROUP_INV_BUCK][VAT] + vnTemp[TPGROUP_CR_BUCK][VAT]) / vnRatio),,2,1)
					vcPennyAllocation = "TPVAT"
				end if
			end if
			
			|********************************************************************************************|

			|*
				Important figures for second pass...
				1) Credit invoice buckets
				2) Cash Bucket Rounded Splits
				3) Take "penny" offset (if exists)
				4) Need to give a "period M flag" after buckets have been allocated for all "Not matched" and 1 x "Part matched"
			*|
			
			
			|Check if Credit Balance account...
			|SLOnLedger = total cash bucket for PAY
			if vcTemp[3] = vnTemp[PAYPOT][TOT] and \
				(vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_CR_BUCK][VAT]) >= 0 and \
				(vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_CR_BUCK][NET]) >= 0 and \
				(vnTemp[GPGROUP_INV_BUCK][VAT] + vnTemp[GPGROUP_CR_BUCK][VAT]) >= 0 and \
				(vnTemp[TPGROUP_INV_BUCK][NET] + vnTemp[TPGROUP_CR_BUCK][NET]) >= 0 and \
				(vnTemp[TPGROUP_INV_BUCK][VAT] + vnTemp[TPGROUP_CR_BUCK][VAT]) >= 0 then
				|Post to M0 on TPNet (Action 1)
				vlCreditBalance[TPGROUP][NET] = true
				vnCreditBalance[TPGROUP][NET] = vnTemp[PAYPOT][TOT]
				vcAgeAction[TPGROUP][NET] = "1"
				
				|Force the ageing into M0 or TP Group NET here (accounts with CASH ONLY)...
				vlAged[TPGROUP] = true
				vcPeriod[TPGROUP][NET] = "M0"
				vnPeriodSummary[TPGROUP][1][NET] = vnCreditBalance[TPGROUP][NET]
				
				|Debug...
				if vlDebug = true then
					print "Cash Only account (TP NET M0): " & sAccount
				end if
			
			|*	
			|Modified - GK - 12-12-2016...	
			elseif (vnTemp[EPGROUP_INV_BUCK][NET] + vnTemp[EPGROUP_CR_BUCK][NET] + \
				vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_CR_BUCK][VAT] + \
				vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_CR_BUCK][NET] + \
				vnTemp[GPGROUP_INV_BUCK][VAT] + vnTemp[GPGROUP_CR_BUCK][VAT] + \
				vnTemp[TPGROUP_INV_BUCK][NET] + vnTemp[TPGROUP_CR_BUCK][NET] + \
				vnTemp[TPGROUP_INV_BUCK][VAT] + vnTemp[TPGROUP_CR_BUCK][VAT]) <= 0 then

				|Force the ageing into M0 or TP Group NET here (accounts with CASH & NET CREDIT BALANCES)...
				vlAged[TPGROUP] = true
				vcPeriod[TPGROUP][NET] = "M0"
				vnPeriodSummary[TPGROUP][1][NET] = vnTemp[PAYPOT][TOT]
				|print "vnTemp[PAYPOT][TOT]: " & vnTemp[PAYPOT][TOT]
			*|
			else
				|if vnTemp[GPGROUP][NET] + vnTemp[GPGROUP_CR_BUCK][NET] + (((vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_CR_BUCK][NET]) / vnRatio) * vnTemp[PAYPOT][TOT]) < 0 then
				if (vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_CR_BUCK][NET] + vnCashSplit[GPGROUP][NET][BALANCE]) < 0 then
					vlCreditBalance[GPGROUP][NET] = true

					|*
					print "Here 1: " & vnTemp[GPGROUP_INV_BUCK][NET] & " - " & vnTemp[GPGROUP_CR_BUCK][NET] & " - " & vnRatio & " - " & vnTemp[PAYPOT][TOT]
					print ""
					print "vnTemp[GPGROUP_INV_BUCK][NET]: " & vnTemp[GPGROUP_INV_BUCK][NET]
					print "vnTemp[GPGROUP_CR_BUCK][NET]: " & vnTemp[GPGROUP_CR_BUCK][NET]
					print "vnCashSplit[GPGROUP][NET]: " & vnCashSplit[GPGROUP][NET][BALANCE]
					print "vnTemp[GPGROUP_CR_BUCK][NET]: " & vnTemp[GPGROUP_CR_BUCK][NET]
					print "vnRatio: " & vnRatio
					print "vnTemp[PAYPOT][TOT]: " & vnTemp[PAYPOT][TOT]
					print ""
					*|

					|Modified - GK - 01-12-2016...
					vnCreditBalance[GPGROUP][NET] = vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_CR_BUCK][NET] + vnCashSplit[GPGROUP][NET][BALANCE]
					|*
					|Added - GK - 25-11-2016...
					if vnTemp[GPGROUP_INV_BUCK][NET] = 0 then
						vnCreditBalance[GPGROUP][NET] = 0
					else
						|vnCreditBalance[GPGROUP][NET] = Str(vnTemp[GPGROUP][NET] + vnTemp[GPGROUP_CR_BUCK][NET] + (((vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_CR_BUCK][NET]) / vnRatio) * vnTemp[PAYPOT][TOT]),,2,1)
						vnCreditBalance[GPGROUP][NET] = vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_CR_BUCK][NET] + vnCashSplit[GPGROUP][NET][BALANCE]
					end if
					*|
					|print "Here 2: " & vnCreditBalance[GPGROUP][NET]
					
					if vnTemp[GPGROUP_CR_BUCK][NET] = 0 or vdCreditDate[GPGROUP][NET] = '' then
						|Age = M0...
						vlCreditBalance[GPGROUP][NET] = true
						vcAgeAction[GPGROUP][NET] = "2"
					else
						|Age = last date (i.e. most recent CRINV record) = vdCreditDate[GPGROUP][NET]...
						vlCreditBalance[GPGROUP][NET] = true
						vcAgeAction[GPGROUP][NET] = "3"
					end if
				|Not a Credit Balance account...
				else
					vlCreditBalance[GPGROUP][NET] = false
				end if
				|if vnTemp[GPGROUP][VAT] + vnTemp[GPGROUP_CR_BUCK][VAT] + (((vnTemp[GPGROUP_INV_BUCK][VAT] + vnTemp[GPGROUP_CR_BUCK][VAT]) / vnRatio) * vnTemp[PAYPOT][TOT]) < 0 then
				if (vnTemp[GPGROUP_INV_BUCK][VAT] + vnTemp[GPGROUP_CR_BUCK][VAT] + vnCashSplit[GPGROUP][VAT][BALANCE]) < 0 then
					vlCreditBalance[GPGROUP][VAT] = true
					
					|Modified - GK - 01-12-2016...
					vnCreditBalance[GPGROUP][VAT] = vnTemp[GPGROUP_INV_BUCK][VAT] + vnTemp[GPGROUP_CR_BUCK][VAT] + vnCashSplit[GPGROUP][VAT][BALANCE]
					
					|*
					|Added - GK - 25-11-2016...
					if vnTemp[GPGROUP_INV_BUCK][VAT] = 0 then
						vnCreditBalance[GPGROUP][VAT] = 0
					else
						|vnCreditBalance[GPGROUP][VAT] = Str(vnTemp[GPGROUP][VAT] + vnTemp[GPGROUP_CR_BUCK][VAT] + (((vnTemp[GPGROUP_INV_BUCK][VAT] + vnTemp[GPGROUP_CR_BUCK][VAT]) / vnRatio) * vnTemp[PAYPOT][TOT]),,2,1)
						vnCreditBalance[GPGROUP][VAT] = vnTemp[GPGROUP_INV_BUCK][VAT] + vnTemp[GPGROUP_CR_BUCK][VAT] + vnCashSplit[GPGROUP][VAT][BALANCE]
					end if
					*|
					if vnTemp[GPGROUP_CR_BUCK][VAT] = 0 or vdCreditDate[GPGROUP][VAT] = '' then
						|Age = M0...
						vlCreditBalance[GPGROUP][VAT] = true
						vcAgeAction[GPGROUP][VAT] = "2"
					else
						|Age = last date (i.e. most recent CRINV record) = vdCreditDate[GPGROUP][VAT]...
						vlCreditBalance[GPGROUP][VAT] = true
						vcAgeAction[GPGROUP][VAT] = "3"
					end if
				|Not a Credit Balance account...
				else
					vlCreditBalance[GPGROUP][VAT] = false
				end if

				|Modified - GK - 30-11-2016...
				|if vnTemp[EPGROUP_INV_BUCK][NET] + vnTemp[EPGROUP_CR_BUCK][NET] + (((vnTemp[EPGROUP_INV_BUCK][NET] + vnTemp[EPGROUP_CR_BUCK][NET]) / vnRatio) * vnTemp[PAYPOT][TOT]) < 0 then
				if (vnTemp[EPGROUP_INV_BUCK][NET] + vnTemp[EPGROUP_CR_BUCK][NET] + vnCashSplit[EPGROUP][NET][BALANCE]) < 0 then
					vlCreditBalance[EPGROUP][NET] = true
					|*
					print "Here 1: " & vnTemp[EPGROUP_INV_BUCK][NET] & " - " & vnTemp[EPGROUP_CR_BUCK][NET] & " - " & vnRatio & " - " & vnTemp[PAYPOT][TOT]
					print ""
					print "vnTemp[EPGROUP_INV_BUCK][NET]: " & vnTemp[EPGROUP_INV_BUCK][NET]
					print "vnTemp[EPGROUP_CR_BUCK][NET]: " & vnTemp[EPGROUP_CR_BUCK][NET]
					print "vnCashSplit[EPGROUP][NET]: " & vnCashSplit[EPGROUP][NET][BALANCE]
					print "vnTemp[EPGROUP_CR_BUCK][NET]: " & vnTemp[EPGROUP_CR_BUCK][NET]
					print "vnRatio: " & vnRatio
					print "vnTemp[PAYPOT][TOT]: " & vnTemp[PAYPOT][TOT]
					print ""
					*|
					
					|Modified - GK - 01-12-2016...
					vnCreditBalance[EPGROUP][NET] = vnTemp[EPGROUP_INV_BUCK][NET] + vnTemp[EPGROUP_CR_BUCK][NET] + vnCashSplit[EPGROUP][NET][BALANCE]
					|*
					|Added - GK - 25-11-2016...
					if vnTemp[EPGROUP_INV_BUCK][NET] = 0 then
						vnCreditBalance[EPGROUP][NET] = 0
					else
						|vnCreditBalance[EPGROUP][NET] = Str(vnTemp[EPGROUP_INV_BUCK][NET] + vnTemp[EPGROUP_CR_BUCK][NET] + (((vnTemp[EPGROUP_INV_BUCK][NET] + vnTemp[EPGROUP_CR_BUCK][NET]) / vnRatio) * vnTemp[PAYPOT][TOT]),,2,1)
						vnCreditBalance[EPGROUP][NET] = vnTemp[EPGROUP_INV_BUCK][NET] + vnTemp[EPGROUP_CR_BUCK][NET] + vnCashSplit[EPGROUP][NET][BALANCE]
					end	if
					*|
					|print "Here 2: " & vnCreditBalance[EPGROUP][NET]
					if vnTemp[EPGROUP_CR_BUCK][NET] = 0 or vdCreditDate[EPGROUP][NET] = '' then
						|Age = M0...
						vlCreditBalance[EPGROUP][NET] = true
						vcAgeAction[EPGROUP][NET] = "2"
					else
						|Age = last date (i.e. most recent CRINV record) = vdCreditDate[EPGROUP][NET]...
						vlCreditBalance[EPGROUP][NET] = true
						vcAgeAction[EPGROUP][NET] = "3"
					end if
				|Not a Credit Balance account...
				else
					vlCreditBalance[EPGROUP][NET] = false
				end if
				|if vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_CR_BUCK][VAT] + (((vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_CR_BUCK][VAT]) / vnRatio) * vnTemp[PAYPOT][TOT]) < 0 then
				if (vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_CR_BUCK][VAT] + vnCashSplit[EPGROUP][VAT][BALANCE]) < 0 then
					vlCreditBalance[EPGROUP][VAT] = true
					
					|Modified - GK - 01-12-2016...
					vnCreditBalance[EPGROUP][VAT] = vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_CR_BUCK][VAT] + vnCashSplit[EPGROUP][VAT][BALANCE]
					|*
					|Added - GK - 25-11-2016...
					if vnTemp[EPGROUP_INV_BUCK][VAT] = 0 then
						vnCreditBalance[EPGROUP][VAT] = 0
					else
						|vnCreditBalance[EPGROUP][VAT] = Str(vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_CR_BUCK][VAT] + (((vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_CR_BUCK][VAT]) / vnRatio) * vnTemp[PAYPOT][TOT]),,2,1)
						vnCreditBalance[EPGROUP][VAT] = vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_CR_BUCK][VAT] + vnCashSplit[EPGROUP][VAT][BALANCE]
					end if
					*|
					if vnTemp[EPGROUP_CR_BUCK][VAT] = 0 or vdCreditDate[EPGROUP][VAT] = '' then
						|Age = M0...
						vlCreditBalance[EPGROUP][VAT] = true
						vcAgeAction[EPGROUP][VAT] = "2"
					else
						|Age = last date (i.e. most recent CRINV record) = vdCreditDate[EPGROUP][VAT]...
						vlCreditBalance[EPGROUP][VAT] = true
						vcAgeAction[EPGROUP][VAT] = "3"
					end if
				|Not a Credit Balance account...
				else
					vlCreditBalance[EPGROUP][VAT] = false
				end if

				|if vnTemp[TPGROUP][NET] + vnTemp[TPGROUP_CR_BUCK][NET] + (((vnTemp[TPGROUP_INV_BUCK][NET] + vnTemp[TPGROUP_CR_BUCK][NET]) / vnRatio) * vnTemp[PAYPOT][TOT]) < 0 then
				if (vnTemp[TPGROUP_INV_BUCK][NET] + vnTemp[TPGROUP_CR_BUCK][NET] + vnCashSplit[TPGROUP][NET][BALANCE]) < 0 then
					vlCreditBalance[TPGROUP][NET] = true
					
					|Modified - GK - 01-12-2016...
					vnCreditBalance[TPGROUP][NET] = vnTemp[TPGROUP_INV_BUCK][NET] + vnTemp[TPGROUP_CR_BUCK][NET] + vnCashSplit[TPGROUP][NET][BALANCE]
					|*
					|Added - GK - 25-11-2016...
					if vnTemp[TPGROUP_INV_BUCK][NET] = 0 then
						vnCreditBalance[TPGROUP][NET] = 0
					else
						|vnCreditBalance[TPGROUP][NET] = Str(vnTemp[TPGROUP][NET] + vnTemp[TPGROUP_CR_BUCK][NET] + (((vnTemp[TPGROUP_INV_BUCK][NET] + vnTemp[TPGROUP_CR_BUCK][NET]) / vnRatio) * vnTemp[PAYPOT][TOT]),,2,1)
						vnCreditBalance[TPGROUP][NET] = vnTemp[TPGROUP_INV_BUCK][NET] + vnTemp[TPGROUP_CR_BUCK][NET] + vnCashSplit[TPGROUP][NET][BALANCE]
					end if
					*|
					if vnTemp[TPGROUP_CR_BUCK][NET] = 0 or vdCreditDate[TPGROUP][NET] = '' then
						|Age = M0...
						vlCreditBalance[TPGROUP][NET] = true
						vcAgeAction[TPGROUP][NET] = "2"
					else
						|Age = last date (i.e. most recent CRINV record) = vdCreditDate[TPGROUP][NET]...
						vlCreditBalance[TPGROUP][NET] = true
						vcAgeAction[TPGROUP][NET] = "3"
					end if
				|Not a Credit Balance account...
				else
					vlCreditBalance[TPGROUP][NET] = false
				end if
				|if vnTemp[TPGROUP][VAT] + vnTemp[TPGROUP_CR_BUCK][VAT] + (((vnTemp[TPGROUP_INV_BUCK][VAT] + vnTemp[TPGROUP_CR_BUCK][VAT]) / vnRatio) * vnTemp[PAYPOT][TOT]) < 0 then
				if (vnTemp[TPGROUP_INV_BUCK][VAT] + vnTemp[TPGROUP_CR_BUCK][VAT] + vnCashSplit[TPGROUP][VAT][BALANCE]) < 0 then
					vlCreditBalance[TPGROUP][VAT] = true
					
					|Modified - GK - 01-12-2016...
					vnCreditBalance[TPGROUP][VAT] = vnTemp[TPGROUP_INV_BUCK][VAT] + vnTemp[TPGROUP_CR_BUCK][VAT] + vnCashSplit[TPGROUP][VAT][BALANCE]
					
					|*
					|Added - GK - 25-11-2016...
					if vnTemp[TPGROUP_INV_BUCK][VAT] = 0 then
						vnCreditBalance[TPGROUP][VAT] = 0
					else
						|vnCreditBalance[TPGROUP][VAT] = Str(vnTemp[TPGROUP][VAT] + vnTemp[TPGROUP_CR_BUCK][VAT] + (((vnTemp[TPGROUP_INV_BUCK][VAT] + vnTemp[TPGROUP_CR_BUCK][VAT]) / vnRatio) * vnTemp[PAYPOT][TOT]),,2,1)
						vnCreditBalance[TPGROUP][VAT] = vnTemp[TPGROUP_INV_BUCK][VAT] + vnTemp[TPGROUP_CR_BUCK][VAT] + vnCashSplit[TPGROUP][VAT][BALANCE]
					end if
					*|
					if vnTemp[TPGROUP_CR_BUCK][VAT] = 0 or vdCreditDate[TPGROUP][VAT] = '' then
						|Age = M0...
						vlCreditBalance[TPGROUP][VAT] = true
						vcAgeAction[TPGROUP][VAT] = "2"
					else
						|Age = last date (i.e. most recent CRINV record) = vdCreditDate[TPGROUP][VAT]...
						vlCreditBalance[TPGROUP][VAT] = true
						vcAgeAction[TPGROUP][VAT] = "3"
					end if
				|Not a Credit Balance account...
				else
					vlCreditBalance[TPGROUP][VAT] = false
				end if

			end if

			|Second pass...
			subtable Ledger
				SetIndex xcLedDate
				LastRecord
				while SysError = 0
					b+=1
					
					|Only processed entries that are NOT settled...
					if LedFlag = '' then

						|*
						|Added - GK - 18-11-2016...
						if vcAccountStart = "3540500" then
							print "LedNetGP: " & LedNetGP & ":" & vcActionPot[GPGROUP][NET]
							print "LedNetEP: " & LedNetEP & ":" & vcActionPot[EPGROUP][NET]
							print "LedNetTP: " & LedNetTP & ":" & vcActionPot[TPGROUP][NET]
						end if
						*|


						|********************************************************************************************|
						
						|*
						1) LedType = "PAY", "PP" = "PAY"
						2) LedType = "CR" and LedVatGP (EP or TP) = 0.00 = "PAY"
						3) LedVatGP (EP or TP) < 0 = "Cr INV"
						4) LedVatGP (EP or TP) >= 0 = "Not Pay"
						*| 
						
						|**********************************************************************|

						|Modified - GK - 05-12-2016...
						|if (LedType = "PAY", "PP") or \
						if ((LedType = "PAY", "PP") and LedTotal < 0) or \
						(LedType = "CR" and LedVATGP = 0 and LedVATEP = 0 and LedVATTP = 0) then
							vcActionPot[GPGROUP][NET] = "PAY"
							vcActionPot[EPGROUP][NET] = "PAY"
							vcActionPot[TPGROUP][NET] = "PAY"
							vcActionPot[GPGROUP][VAT] = "PAY"
							vcActionPot[EPGROUP][VAT] = "PAY"
							vcActionPot[TPGROUP][VAT] = "PAY"
						else
							if LedNetGP < 0 then
								vcActionPot[GPGROUP][NET] = "Cr Inv"
							elseif LedNetGP >= 0 then
								vcActionPot[GPGROUP][NET] = "Not Pay"
							end if
							if LedVATGP < 0 then
								vcActionPot[GPGROUP][VAT] = "Cr Inv"
							elseif LedVATGP >= 0 then
								vcActionPot[GPGROUP][VAT] = "Not Pay"
							end if
							if LedNetEP < 0 then
								vcActionPot[EPGROUP][NET] = "Cr Inv"
							elseif LedNetEP >= 0 then
								vcActionPot[EPGROUP][NET] = "Not Pay"
							end if
							if LedVATEP < 0 then
								vcActionPot[EPGROUP][VAT] = "Cr Inv"
							elseif LedVATEP >= 0 then
								vcActionPot[EPGROUP][VAT] = "Not Pay"
							end if
							if LedNetTP < 0 then
								vcActionPot[TPGROUP][NET] = "Cr Inv"
							elseif LedNetTP >= 0 then
								vcActionPot[TPGROUP][NET] = "Not Pay"
							end if
							if LedVATTP < 0 then
								vcActionPot[TPGROUP][VAT] = "Cr Inv"
							elseif LedVATTP >= 0 then
								vcActionPot[TPGROUP][VAT] = "Not Pay"
							end if
						end if

						|**********************************************************************|
						
						|if (LedType <> "PAY", "PP") then
						if 1 = 1 then
						
							|Modified - GK - 30-11-2016...
							|vcMatchStatus = "Not Matched"
							vcMatchStatus = "Nothing to Match"
							
							vcPeriodSummary = ""
							vcPeriod = ""
							
							|START WITH THE CREDIT INVOICE BUCKET...
							|********************************************************************************************|
							|Cummulate Credit Invoices...
							|Deal with GP...
							if vcActionPot[GPGROUP][NET] = "Not Pay" then
								if LedNetGP = 0 then
									vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Nothing to Match"
								elseif LedNetGP > 0 and vnCredInv[GPGROUP][NET][BALANCE] < 0 then
									vnCredInv[GPGROUP][NET][BALANCE] += LedNetGP
									if vnCredInv[GPGROUP][NET][BALANCE] > 0 then
										vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Part Matched"
									else
										vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Matched"
									end if
								else
									vnCredInv[GPGROUP][NET][BALANCE] += LedNetGP
									vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Not Matched"
								end if
							end if
							if vcActionPot[GPGROUP][VAT] = "Not Pay" then
								if LedVATGP = 0 then
									vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Nothing to Match"
								elseif LedVATGP > 0 and vnCredInv[GPGROUP][VAT][BALANCE] < 0 then
									vnCredInv[GPGROUP][VAT][BALANCE] += LedVATGP
									if vnCredInv[GPGROUP][VAT][BALANCE] > 0 then
										vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Part Matched"
									else
										vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Matched"
									end if
								else
									vnCredInv[GPGROUP][VAT][BALANCE] += LedVATGP
									vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Not Matched"
								end if
							end if
							|Deal with EP...
							if vcActionPot[EPGROUP][NET] = "Not Pay" then
								if LedNetEP = 0 then
									vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Nothing to Match"
								elseif LedNetEP > 0 and vnCredInv[EPGROUP][NET][BALANCE] < 0 then
									vnCredInv[EPGROUP][NET][BALANCE] += LedNetEP
									if vnCredInv[EPGROUP][NET][BALANCE] > 0 then
										vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Part Matched"
									else
										vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Matched"
									end if
								else
									vnCredInv[EPGROUP][NET][BALANCE] += LedNetEP
									vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Not Matched"
								end if
							end if
							if vcActionPot[EPGROUP][VAT] = "Not Pay" then
								if LedVATEP = 0 then
									vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Nothing to Match"
								elseif LedVATEP > 0 and vnCredInv[EPGROUP][VAT][BALANCE] < 0 then
									vnCredInv[EPGROUP][VAT][BALANCE] += LedVATEP
									if vnCredInv[EPGROUP][VAT][BALANCE] > 0 then
										vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Part Matched"
									else
										vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Matched"
									end if
								else
									vnCredInv[EPGROUP][VAT][BALANCE] += LedVATEP
									vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Not Matched"
								end if
							end if
							|Deal with TP...
							if vcActionPot[TPGROUP][NET] = "Not Pay" then
								if LedNetTP = 0 then
									vcMatchStatus[TPGROUP][MATCH_NET_CRINV] = "Nothing to Match"
								elseif LedNetTP > 0 and vnCredInv[TPGROUP][NET][BALANCE] < 0 then
									vnCredInv[TPGROUP][NET][BALANCE] += LedNetTP
									if vnCredInv[TPGROUP][NET][BALANCE] > 0 then
										vcMatchStatus[TPGROUP][MATCH_NET_CRINV] = "Part Matched"
									else
										vcMatchStatus[TPGROUP][MATCH_NET_CRINV] = "Matched"
									end if
								else
									vnCredInv[TPGROUP][NET][BALANCE] += LedNetTP
									vcMatchStatus[TPGROUP][MATCH_NET_CRINV] = "Not Matched"
								end if
							end if
							if vcActionPot[TPGROUP][VAT] = "Not Pay" then
								if LedVATTP = 0 then
									vcMatchStatus[TPGROUP][MATCH_VAT_CRINV] = "Nothing to Match"
								elseif LedVATTP > 0 and vnCredInv[TPGROUP][VAT][BALANCE] < 0 then
									vnCredInv[TPGROUP][VAT][BALANCE] += LedVATTP
									if vnCredInv[TPGROUP][VAT][BALANCE] > 0 then
										vcMatchStatus[TPGROUP][MATCH_VAT_CRINV] = "Part Matched"
									else
										vcMatchStatus[TPGROUP][MATCH_VAT_CRINV] = "Matched"
									end if
								else
									vnCredInv[TPGROUP][VAT][BALANCE] += LedVATTP
									vcMatchStatus[TPGROUP][MATCH_VAT_CRINV] = "Not Matched"
								end if
							end if

							|NOW DEAL WITH THE CASH BUCKET...
							|********************************************************************************************|
							|CASH: Net GP...
							if vcActionPot[GPGROUP][NET] = "Not Pay" or vlCreditBalance[GPGROUP][NET] = true then
								if LedNetGP = 0 then
									vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Nothing to Match"
								elseif LedNetGP > 0 and vnCashSplit[GPGROUP][NET][BALANCE] < 0 then
									if vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Part Matched" then
										vnCashSplit[GPGROUP][NET][BALANCE] += (vnCredInv[GPGROUP][NET][BALANCE])
										if vnCashSplit[GPGROUP][NET][BALANCE] > 0 then
											vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Part Matched"
										else
											vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Matched"
										end if
									else
										if vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Not Matched" then
											vnCashSplit[GPGROUP][NET][BALANCE] += LedNetGP
											vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Not Matched"
										end if
										if vnCashSplit[GPGROUP][NET][BALANCE] > 0 then
											vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Part Matched"
										else
											vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Matched"
										end if
									end if
								elseif LedNetGP > 0 and vnCredInv[GPGROUP][NET][BALANCE] > 0 then
									vnCashSplit[GPGROUP][NET][BALANCE] += LedNetGP
									vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Not Matched"
									|print "Here 2: " & vnCredInv[GPGROUP][NET][BALANCE]
									|print "Here 3: " & vnCashSplit[GPGROUP][NET][BALANCE]
								end if
								|if (vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Matched" or vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Matched") or LedNetGP = 0 then
								if (vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Matched" or vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Matched") or LedNetGP = 0 or vlCreditBalance[GPGROUP][NET] = true then
									|Do not age...
									vnMonths[GPGROUP][NET] = 0
									
									|Added - GK - 21-11-2016...
									|Deal with Credit balances here...
									if vlCreditBalance[GPGROUP][NET] = true then
										vlAged[GPGROUP] = true
										|If Action is "2" then post to Group NET M0...
										if vcAgeAction[GPGROUP][NET] = "2" then
											vcPeriod[GPGROUP][NET] = "M0"
											vnPeriodSummary[GPGROUP][1][NET] = vnCreditBalance[GPGROUP][NET]
										|If Action is "3" then post to Group NET relevant aged period...
										elseif vcAgeAction[GPGROUP][NET] = "3" then
											vnMonths[GPGROUP][NET] = Months(Dmy(1, vdCreditDate[GPGROUP][NET], vdCreditDate[GPGROUP][NET]), Dmy(1, Today, Today))
											switch vnMonths[GPGROUP][NET]
												case 0 to 12
													vcPeriod[GPGROUP][NET] = "M" & vnMonths[GPGROUP][NET]
													|Get correct amount for ageing - i.e. either the balance or the NET amount...
													vnPeriodSummary[GPGROUP][Months(Dmy(1, vdCreditDate[GPGROUP][NET], vdCreditDate[GPGROUP][NET]), Dmy(1, Today, Today)) + 1][NET] = vnCreditBalance[GPGROUP][NET]
												case 13 to 60
													if vdCreditDate[GPGROUP][NET] < '01-02-2014' then
														vcPeriod[GPGROUP][NET] = "P" & "1B"
														vnPeriodSummary[GPGROUP][15][NET] = vnCreditBalance[GPGROUP][NET]
													else
														vcPeriod[GPGROUP][NET] = "P" & "1A"
														vnPeriodSummary[GPGROUP][14][NET] = vnCreditBalance[GPGROUP][NET]
													end if
												case 61 to 72
													if vdCreditDate[GPGROUP][NET] < '01-02-2014' then
														vcPeriod[GPGROUP][NET] = "P" & "2B"
														vnPeriodSummary[GPGROUP][17][NET] = vnCreditBalance[GPGROUP][NET]
													else
														vcPeriod[GPGROUP][NET] = "P" & "2A"
														vnPeriodSummary[GPGROUP][16][NET] = vnCreditBalance[GPGROUP][NET]
													end if
												case > 72
													if vdCreditDate[GPGROUP][NET] < '01-02-2014' then
														vcPeriod[GPGROUP][NET] = "P" & "3B"
														vnPeriodSummary[GPGROUP][19][NET] = vnCreditBalance[GPGROUP][NET]
													else
														vcPeriod[GPGROUP][NET] = "P" & "3A"
														vnPeriodSummary[GPGROUP][18][NET] = vnCreditBalance[GPGROUP][NET]
													end if
												default
													vcPeriod[GPGROUP][NET] = ""
											end switch
										|If Action is "1" then post to GP NET M0...
										else
											vcPeriod[GPGROUP][NET] = "M0"
											vnPeriodSummary[GPGROUP][1][NET] = vnCreditBalance[GPGROUP][NET]
										end if
									end if
								|Modified - GK - 01-12-2016...
								|else
								elseif vlCreditBalance[GPGROUP][NET] = false then 
									vlAged[GPGROUP] = true
									vnMonths[GPGROUP][NET] = Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today))
									switch vnMonths[GPGROUP][NET]
										case 0 to 12
											vcPeriod[GPGROUP][NET] = "M" & vnMonths[GPGROUP][NET]
											|Get correct amount for ageing - i.e. either the balance or the NET amount...
											if vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Not Matched" and vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Not Matched" then
												vnPeriodSummary[GPGROUP][Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today)) + 1][NET] += LedNetGP
											elseif vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Not Matched" then
												vnPeriodSummary[GPGROUP][Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today)) + 1][NET] += vnCredInv[GPGROUP][NET][BALANCE]
											elseif vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Part Matched" then
												|vnPeriodSummary[GPGROUP][Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today)) + 1][NET] += vnCredInv[GPGROUP][NET][BALANCE]
												vnPeriodSummary[GPGROUP][Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today)) + 1][NET] += vnCashSplit[GPGROUP][NET][BALANCE]
											else
												vnPeriodSummary[GPGROUP][Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today)) + 1][NET] += vnCashSplit[GPGROUP][NET][BALANCE]
											end if
										case 13 to 60
											if LedDate < '01-02-2014' then
												vcPeriod[GPGROUP][NET] = "P" & "1B"
												|Get correct amount for ageing - i.e. either the balance or the NET amount...
												if vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Not Matched" and vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Not Matched" then
													vnPeriodSummary[GPGROUP][15][NET] += LedNetGP
												elseif vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Not Matched" then
													vnPeriodSummary[GPGROUP][15][NET] += vnCredInv[GPGROUP][NET][BALANCE]
												elseif vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Part Matched" then
													|vnPeriodSummary[GPGROUP][15][NET] += vnCredInv[GPGROUP][NET][BALANCE]
													vnPeriodSummary[GPGROUP][15][NET] += vnCashSplit[GPGROUP][NET][BALANCE]
												else
													vnPeriodSummary[GPGROUP][15][NET] += vnCashSplit[GPGROUP][NET][BALANCE]
												end if
											else
												vcPeriod[GPGROUP][NET] = "P" & "1A"
												|Get correct amount for ageing - i.e. either the balance or the NET amount...
												if vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Not Matched" and vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Not Matched" then
													vnPeriodSummary[GPGROUP][14][NET] += LedNetGP
												elseif vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Not Matched" then
													vnPeriodSummary[GPGROUP][14][NET] += vnCredInv[GPGROUP][NET][BALANCE]
												elseif vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Part Matched" then
													|vnPeriodSummary[GPGROUP][14][NET] += vnCredInv[GPGROUP][NET][BALANCE]
													vnPeriodSummary[GPGROUP][14][NET] += vnCashSplit[GPGROUP][NET][BALANCE]
												else
													vnPeriodSummary[GPGROUP][14][NET] += vnCashSplit[GPGROUP][NET][BALANCE]
												end if
											end if
										case 61 to 72
											if LedDate < '01-02-2014' then
												vcPeriod[GPGROUP][NET] = "P" & "2B"
												|Get correct amount for ageing - i.e. either the balance or the NET amount...
												if vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Not Matched" and vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Not Matched" then
													vnPeriodSummary[GPGROUP][17][NET] += LedNetGP
												elseif vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Not Matched" then
													vnPeriodSummary[GPGROUP][17][NET] += vnCredInv[GPGROUP][NET][BALANCE]
												elseif vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Part Matched" then
													|vnPeriodSummary[GPGROUP][17][NET] += vnCredInv[GPGROUP][NET][BALANCE]
													vnPeriodSummary[GPGROUP][17][NET] += vnCashSplit[GPGROUP][NET][BALANCE]
												else
													vnPeriodSummary[GPGROUP][17][NET] += vnCashSplit[GPGROUP][NET][BALANCE]
												end if
											else
												vcPeriod[GPGROUP][NET] = "P" & "2A"
												|Get correct amount for ageing - i.e. either the balance or the NET amount...
												if vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Not Matched" and vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Not Matched" then
													vnPeriodSummary[GPGROUP][16][NET] += LedNetGP
												elseif vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Not Matched" then
													vnPeriodSummary[GPGROUP][16][NET] += vnCredInv[GPGROUP][NET][BALANCE]
												elseif vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Part Matched" then
													|vnPeriodSummary[GPGROUP][16][NET] += vnCredInv[GPGROUP][NET][BALANCE]
													vnPeriodSummary[GPGROUP][16][NET] += vnCashSplit[GPGROUP][NET][BALANCE]
												else
													vnPeriodSummary[GPGROUP][16][NET] += vnCashSplit[GPGROUP][NET][BALANCE]
												end if
											end if
										case > 72
											if LedDate < '01-02-2014' then
												vcPeriod[GPGROUP][NET] = "P" & "3B"
												|Get correct amount for ageing - i.e. either the balance or the NET amount...
												if vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Not Matched" and vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Not Matched" then
													vnPeriodSummary[GPGROUP][19][NET] += LedNetGP
												elseif vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Not Matched" then
													vnPeriodSummary[GPGROUP][19][NET] += vnCredInv[GPGROUP][NET][BALANCE]
												elseif vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Part Matched" then
													|Modified - GK - 30-11-2016...
													|vnPeriodSummary[GPGROUP][19][NET] += vnCredInv[GPGROUP][NET][BALANCE]
													vnPeriodSummary[GPGROUP][19][NET] += vnCashSplit[GPGROUP][NET][BALANCE]
												else
													vnPeriodSummary[GPGROUP][19][NET] += vnCashSplit[GPGROUP][NET][BALANCE]
												end if
											else
												vcPeriod[GPGROUP][NET] = "P" & "3A"
												|Get correct amount for ageing - i.e. either the balance or the NET amount...
												if vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Not Matched" and vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Not Matched" then
													vnPeriodSummary[GPGROUP][18][NET] += LedNetGP
												elseif vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Not Matched" then
													vnPeriodSummary[GPGROUP][18][NET] += vnCredInv[GPGROUP][NET][BALANCE]
												elseif vcMatchStatus[GPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_NET_CASH] = "Part Matched" then
													|vnPeriodSummary[GPGROUP][18][NET] += vnCredInv[GPGROUP][NET][BALANCE]
													vnPeriodSummary[GPGROUP][18][NET] += vnCashSplit[GPGROUP][NET][BALANCE]
												else
													vnPeriodSummary[GPGROUP][18][NET] += vnCashSplit[GPGROUP][NET][BALANCE]
												end if
											end if
										default
											vcPeriod[GPGROUP][NET] = ""
									end switch
								end if
							
							end if

							|********************************************************************************************|

							|CASH: VAT GP...
							if vcActionPot[GPGROUP][VAT] = "Not Pay" or vlCreditBalance[GPGROUP][VAT] = true then
								if LedVATGP = 0 then
									vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Nothing to Match"
								elseif LedVATGP > 0 and vnCashSplit[GPGROUP][VAT][BALANCE] < 0 then
									if vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Part Matched" then
										vnCashSplit[GPGROUP][VAT][BALANCE] += (vnCredInv[GPGROUP][VAT][BALANCE])
										if vnCashSplit[GPGROUP][VAT][BALANCE] > 0 then
											vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Part Matched"
										else
											vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Matched"
										end if
									else
										if vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Not Matched" then
											vnCashSplit[GPGROUP][VAT][BALANCE] += LedVATGP
											vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Not Matched"
										end if
										if vnCashSplit[GPGROUP][VAT][BALANCE] > 0 then
											vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Part Matched"
										else
											vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Matched"
										end if
									end if
								elseif LedVATGP > 0 and vnCredInv[GPGROUP][VAT][BALANCE] > 0 then
									vnCashSplit[GPGROUP][VAT][BALANCE] += LedVATGP
									vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Not Matched"
								end if
								|if (vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Matched" or vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Matched") or LedVATGP = 0 then
								if (vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Matched" or vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Matched") or LedVATGP = 0 or vlCreditBalance[GPGROUP][VAT] = true then
									|Do not age...
									vnMonths[GPGROUP][VAT] = 0
									
									|Added - GK - 21-11-2016...
									|Deal with Credit balances here...
									if vlCreditBalance[GPGROUP][VAT] = true then
										vlAged[GPGROUP] = true
										|If Action is "2" then post to Group VAT M0...
										if vcAgeAction[GPGROUP][VAT] = "2" then
											vcPeriod[GPGROUP][VAT] = "M0"
											vnPeriodSummary[GPGROUP][1][VAT] = vnCreditBalance[GPGROUP][VAT]
										|If Action is "3" then post to Group VAT relevant aged period...
										elseif vcAgeAction[GPGROUP][VAT] = "3" then
											vnMonths[GPGROUP][VAT] = Months(Dmy(1, vdCreditDate[GPGROUP][VAT], vdCreditDate[GPGROUP][VAT]), Dmy(1, Today, Today))
											switch vnMonths[GPGROUP][VAT]
												case 0 to 12
													vcPeriod[GPGROUP][VAT] = "M" & vnMonths[GPGROUP][VAT]
													|Get correct amount for ageing - i.e. either the balance or the VAT amount...
													vnPeriodSummary[GPGROUP][Months(Dmy(1, vdCreditDate[GPGROUP][VAT], vdCreditDate[GPGROUP][VAT]), Dmy(1, Today, Today)) + 1][VAT] = vnCreditBalance[GPGROUP][VAT]
												case 13 to 60
													if vdCreditDate[GPGROUP][VAT] < '01-02-2014' then
														vcPeriod[GPGROUP][VAT] = "P" & "1B"
														vnPeriodSummary[GPGROUP][15][VAT] = vnCreditBalance[GPGROUP][VAT]
													else
														vcPeriod[GPGROUP][VAT] = "P" & "1A"
														vnPeriodSummary[GPGROUP][14][VAT] = vnCreditBalance[GPGROUP][VAT]
													end if
												case 61 to 72
													if vdCreditDate[GPGROUP][VAT] < '01-02-2014' then
														vcPeriod[GPGROUP][VAT] = "P" & "2B"
														vnPeriodSummary[GPGROUP][17][VAT] = vnCreditBalance[GPGROUP][VAT]
													else
														vcPeriod[GPGROUP][VAT] = "P" & "2A"
														vnPeriodSummary[GPGROUP][16][VAT] = vnCreditBalance[GPGROUP][VAT]
													end if
												case > 72
													if vdCreditDate[GPGROUP][VAT] < '01-02-2014' then
														vcPeriod[GPGROUP][VAT] = "P" & "3B"
														vnPeriodSummary[GPGROUP][19][VAT] = vnCreditBalance[GPGROUP][VAT]
													else
														vcPeriod[GPGROUP][VAT] = "P" & "3A"
														vnPeriodSummary[GPGROUP][18][VAT] = vnCreditBalance[GPGROUP][VAT]
													end if
												default
													vcPeriod[GPGROUP][VAT] = ""
											end switch
										|If Action is "1" then post to GP VAT M0...
										else
											vcPeriod[GPGROUP][VAT] = "M0"
											vnPeriodSummary[GPGROUP][1][VAT] = vnCreditBalance[GPGROUP][VAT]
										end if
									end if
								|Modified - GK - 01-12-2016...
								|else
								elseif vlCreditBalance[GPGROUP][VAT] = false then 
									vlAged[GPGROUP] = true
									vnMonths[GPGROUP][VAT] = Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today))
									switch vnMonths[GPGROUP][VAT]
										case 0 to 12
											vcPeriod[GPGROUP][VAT] = "M" & vnMonths[GPGROUP][VAT]
											|Get correct amount for ageing - i.e. either the balance or the VAT amount...
											if vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Not Matched" and vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Not Matched" then
												vnPeriodSummary[GPGROUP][Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today)) + 1][VAT] += LedVATGP
											elseif vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Not Matched" then
												vnPeriodSummary[GPGROUP][Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today)) + 1][VAT] += vnCredInv[GPGROUP][VAT][BALANCE]
											elseif vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Part Matched" then
												vnPeriodSummary[GPGROUP][Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today)) + 1][VAT] += vnCashSplit[GPGROUP][VAT][BALANCE]
											else
												vnPeriodSummary[GPGROUP][Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today)) + 1][VAT] += vnCashSplit[GPGROUP][VAT][BALANCE]
											end if
										case 13 to 60
											if LedDate < '01-02-2014' then
												vcPeriod[GPGROUP][VAT] = "P" & "1B"
												|Get correct amount for ageing - i.e. either the balance or the VAT amount...
												if vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Not Matched" and vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Not Matched" then
													vnPeriodSummary[GPGROUP][15][VAT] += LedVATGP
												elseif vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Not Matched" then
													vnPeriodSummary[GPGROUP][15][VAT] += vnCredInv[GPGROUP][VAT][BALANCE]
												elseif vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Part Matched" then
													vnPeriodSummary[GPGROUP][15][VAT] += vnCashSplit[GPGROUP][VAT][BALANCE]
												else
													vnPeriodSummary[GPGROUP][15][VAT] += vnCashSplit[GPGROUP][VAT][BALANCE]
												end if
											else
												vcPeriod[GPGROUP][VAT] = "P" & "1A"
												|Get correct amount for ageing - i.e. either the balance or the VAT amount...
												if vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Not Matched" and vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Not Matched" then
													vnPeriodSummary[GPGROUP][14][VAT] += LedVATGP
												elseif vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Not Matched" then
													vnPeriodSummary[GPGROUP][14][VAT] += vnCredInv[GPGROUP][VAT][BALANCE]
												elseif vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Part Matched" then
													vnPeriodSummary[GPGROUP][14][VAT] += vnCashSplit[GPGROUP][VAT][BALANCE]
												else
													vnPeriodSummary[GPGROUP][14][VAT] += vnCashSplit[GPGROUP][VAT][BALANCE]
												end if
											end if
										case 61 to 72
											if LedDate < '01-02-2014' then
												vcPeriod[GPGROUP][VAT] = "P" & "2B"
												|Get correct amount for ageing - i.e. either the balance or the VAT amount...
												if vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Not Matched" and vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Not Matched" then
													vnPeriodSummary[GPGROUP][17][VAT] += LedVATGP
												elseif vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Not Matched" then
													vnPeriodSummary[GPGROUP][17][VAT] += vnCredInv[GPGROUP][VAT][BALANCE]
												elseif vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Part Matched" then
													vnPeriodSummary[GPGROUP][17][VAT] += vnCashSplit[GPGROUP][VAT][BALANCE]
												else
													vnPeriodSummary[GPGROUP][17][VAT] += vnCashSplit[GPGROUP][VAT][BALANCE]
												end if
											else
												vcPeriod[GPGROUP][VAT] = "P" & "2A"
												|Get correct amount for ageing - i.e. either the balance or the VAT amount...
												if vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Not Matched" and vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Not Matched" then
													vnPeriodSummary[GPGROUP][16][VAT] += LedVATGP
												elseif vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Not Matched" then
													vnPeriodSummary[GPGROUP][16][VAT] += vnCredInv[GPGROUP][VAT][BALANCE]
												elseif vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Part Matched" then
													vnPeriodSummary[GPGROUP][16][VAT] += vnCashSplit[GPGROUP][VAT][BALANCE]
												else
													vnPeriodSummary[GPGROUP][16][VAT] += vnCashSplit[GPGROUP][VAT][BALANCE]
												end if
											end if
										case > 72
											if LedDate < '01-02-2014' then
												vcPeriod[GPGROUP][VAT] = "P" & "3B"
												|Get correct amount for ageing - i.e. either the balance or the VAT amount...
												if vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Not Matched" and vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Not Matched" then
													vnPeriodSummary[GPGROUP][19][VAT] += LedVATGP
												elseif vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Not Matched" then
													vnPeriodSummary[GPGROUP][19][VAT] += vnCredInv[GPGROUP][VAT][BALANCE]
												elseif vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Part Matched" then
													vnPeriodSummary[GPGROUP][19][VAT] += vnCashSplit[GPGROUP][VAT][BALANCE]
												else
													vnPeriodSummary[GPGROUP][19][VAT] += vnCashSplit[GPGROUP][VAT][BALANCE]
												end if
											else
												vcPeriod[GPGROUP][VAT] = "P" & "3A"
												|Get correct amount for ageing - i.e. either the balance or the VAT amount...
												if vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Not Matched" and vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Not Matched" then
													vnPeriodSummary[GPGROUP][18][VAT] += LedVATGP
												elseif vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Not Matched" then
													vnPeriodSummary[GPGROUP][18][VAT] += vnCredInv[GPGROUP][VAT][BALANCE]
												elseif vcMatchStatus[GPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[GPGROUP][MATCH_VAT_CASH] = "Part Matched" then
													vnPeriodSummary[GPGROUP][18][VAT] += vnCashSplit[GPGROUP][VAT][BALANCE]
												else
													vnPeriodSummary[GPGROUP][18][VAT] += vnCashSplit[GPGROUP][VAT][BALANCE]
												end if
											end if
										default
											vcPeriod[GPGROUP][VAT] = ""
									end switch
								end if
							end if

							|********************************************************************************************|

							|CASH: Net EP...
							if vcActionPot[EPGROUP][NET] = "Not Pay" or vlCreditBalance[EPGROUP][NET] = true then
								if LedNetEP = 0 then
									vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Nothing to Match"
								elseif LedNetEP > 0 and vnCashSplit[EPGROUP][NET][BALANCE] < 0 then
									if vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Part Matched" then
										vnCashSplit[EPGROUP][NET][BALANCE] += (vnCredInv[EPGROUP][NET][BALANCE])
										if vnCashSplit[EPGROUP][NET][BALANCE] > 0 then
											vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Part Matched"
										else
											vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Matched"
										end if
									else
										if vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Not Matched" then
											vnCashSplit[EPGROUP][NET][BALANCE] += LedNetEP
											vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Not Matched"
										end if
										if vnCashSplit[EPGROUP][NET][BALANCE] > 0 then
											vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Part Matched"
										else
											vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Matched"
										end if
									end if
								elseif LedNetEP > 0 and vnCredInv[EPGROUP][NET][BALANCE] > 0 then
									vnCashSplit[EPGROUP][NET][BALANCE] += LedNetEP
									vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Not Matched"
								end if
								|if (vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Matched" or vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Matched") or LedNetEP = 0 then
								if (vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Matched" or vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Matched") or LedNetEP = 0 or vlCreditBalance[EPGROUP][NET] = true then
									|Do not age...
									vnMonths[EPGROUP][NET] = 0
									
									|Added - GK - 21-11-2016...
									|Deal with Credit balances here...
									if vlCreditBalance[EPGROUP][NET] = true then
										vlAged[EPGROUP] = true
										|If Action is "2" then post to Group NET M0...
										if vcAgeAction[EPGROUP][NET] = "2" then
											vcPeriod[EPGROUP][NET] = "M0"
											vnPeriodSummary[EPGROUP][1][NET] = vnCreditBalance[EPGROUP][NET]
										|If Action is "3" then post to Group NET relevant aged period...
										elseif vcAgeAction[EPGROUP][NET] = "3" then
											vnMonths[EPGROUP][NET] = Months(Dmy(1, vdCreditDate[EPGROUP][NET], vdCreditDate[EPGROUP][NET]), Dmy(1, Today, Today))
											switch vnMonths[EPGROUP][NET]
												case 0 to 12
													vcPeriod[EPGROUP][NET] = "M" & vnMonths[EPGROUP][NET]
													|Get correct amount for ageing - i.e. either the balance or the NET amount...
													vnPeriodSummary[EPGROUP][Months(Dmy(1, vdCreditDate[EPGROUP][NET], vdCreditDate[EPGROUP][NET]), Dmy(1, Today, Today)) + 1][NET] = vnCreditBalance[EPGROUP][NET]
												case 13 to 60
													if vdCreditDate[EPGROUP][NET] < '01-02-2014' then
														vcPeriod[EPGROUP][NET] = "P" & "1B"
														vnPeriodSummary[EPGROUP][15][NET] = vnCreditBalance[EPGROUP][NET]
													else
														vcPeriod[EPGROUP][NET] = "P" & "1A"
														vnPeriodSummary[EPGROUP][14][NET] = vnCreditBalance[EPGROUP][NET]
													end if
												case 61 to 72
													if vdCreditDate[EPGROUP][NET] < '01-02-2014' then
														vcPeriod[EPGROUP][NET] = "P" & "2B"
														vnPeriodSummary[EPGROUP][17][NET] = vnCreditBalance[EPGROUP][NET]
													else
														vcPeriod[EPGROUP][NET] = "P" & "2A"
														vnPeriodSummary[EPGROUP][16][NET] = vnCreditBalance[EPGROUP][NET]
													end if
												case > 72
													if vdCreditDate[EPGROUP][NET] < '01-02-2014' then
														vcPeriod[EPGROUP][NET] = "P" & "3B"
														vnPeriodSummary[EPGROUP][19][NET] = vnCreditBalance[EPGROUP][NET]
													else
														vcPeriod[EPGROUP][NET] = "P" & "3A"
														vnPeriodSummary[EPGROUP][18][NET] = vnCreditBalance[EPGROUP][NET]
													end if
												default
													vcPeriod[EPGROUP][NET] = ""
											end switch
										|If Action is "1" then post to EP NET M0...
										else
											vcPeriod[EPGROUP][NET] = "M0"
											vnPeriodSummary[EPGROUP][1][NET] = vnCreditBalance[EPGROUP][NET]
										end if
									end if
								|Modified - GK - 01-12-2016...
								|else
								elseif vlCreditBalance[EPGROUP][NET] = false then 
									vlAged[EPGROUP] = true
									vnMonths[EPGROUP][NET] = Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today))
									switch vnMonths[EPGROUP][NET]
										case 0 to 12
											vcPeriod[EPGROUP][NET] = "M" & vnMonths[EPGROUP][NET]
											|Get correct amount for ageing - i.e. either the balance or the NET amount...
											if vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Not Matched" and vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Not Matched" then
												vnPeriodSummary[EPGROUP][Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today)) + 1][NET] += LedNetEP
											elseif vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Not Matched" then
												vnPeriodSummary[EPGROUP][Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today)) + 1][NET] += vnCredInv[EPGROUP][NET][BALANCE]
											elseif vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Part Matched" then
												vnPeriodSummary[EPGROUP][Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today)) + 1][NET] += vnCashSplit[EPGROUP][NET][BALANCE]
											else
												vnPeriodSummary[EPGROUP][Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today)) + 1][NET] += vnCashSplit[EPGROUP][NET][BALANCE]
											end if
										case 13 to 60
											if LedDate < '01-02-2014' then
												vcPeriod[EPGROUP][NET] = "P" & "1B"
												|Get correct amount for ageing - i.e. either the balance or the NET amount...
												if vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Not Matched" and vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Not Matched" then
													vnPeriodSummary[EPGROUP][15][NET] += LedNetEP
												elseif vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Not Matched" then
													vnPeriodSummary[EPGROUP][15][NET] += vnCredInv[EPGROUP][NET][BALANCE]
												elseif vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Part Matched" then
													vnPeriodSummary[EPGROUP][15][NET] += vnCashSplit[EPGROUP][NET][BALANCE]
												else
													vnPeriodSummary[EPGROUP][15][NET] += vnCashSplit[EPGROUP][NET][BALANCE]
												end if
											else
												vcPeriod[EPGROUP][NET] = "P" & "1A"
												|Get correct amount for ageing - i.e. either the balance or the NET amount...
												if vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Not Matched" and vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Not Matched" then
													vnPeriodSummary[EPGROUP][14][NET] += LedNetEP
												elseif vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Not Matched" then
													vnPeriodSummary[EPGROUP][14][NET] += vnCredInv[EPGROUP][NET][BALANCE]
												elseif vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Part Matched" then
													vnPeriodSummary[EPGROUP][14][NET] += vnCashSplit[EPGROUP][NET][BALANCE]
												else
													vnPeriodSummary[EPGROUP][14][NET] += vnCashSplit[EPGROUP][NET][BALANCE]
												end if
											end if
										case 61 to 72
											if LedDate < '01-02-2014' then
												vcPeriod[EPGROUP][NET] = "P" & "2B"
												|Get correct amount for ageing - i.e. either the balance or the NET amount...
												if vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Not Matched" and vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Not Matched" then
													vnPeriodSummary[EPGROUP][17][NET] += LedNetEP
												elseif vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Not Matched" then
													vnPeriodSummary[EPGROUP][17][NET] += vnCredInv[EPGROUP][NET][BALANCE]
												elseif vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Part Matched" then
													vnPeriodSummary[EPGROUP][17][NET] += vnCashSplit[EPGROUP][NET][BALANCE]
												else
													vnPeriodSummary[EPGROUP][17][NET] += vnCashSplit[EPGROUP][NET][BALANCE]
												end if
											else
												vcPeriod[EPGROUP][NET] = "P" & "2A"
												|Get correct amount for ageing - i.e. either the balance or the NET amount...
												if vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Not Matched" and vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Not Matched" then
													vnPeriodSummary[EPGROUP][16][NET] += LedNetEP
												elseif vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Not Matched" then
													vnPeriodSummary[EPGROUP][16][NET] += vnCredInv[EPGROUP][NET][BALANCE]
												elseif vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Part Matched" then
													vnPeriodSummary[EPGROUP][16][NET] += vnCashSplit[EPGROUP][NET][BALANCE]
												else
													vnPeriodSummary[EPGROUP][16][NET] += vnCashSplit[EPGROUP][NET][BALANCE]
												end if
											end if
										case > 72
											if LedDate < '01-02-2014' then
												vcPeriod[EPGROUP][NET] = "P" & "3B"
												|Get correct amount for ageing - i.e. either the balance or the NET amount...
												if vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Not Matched" and vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Not Matched" then
													vnPeriodSummary[EPGROUP][19][NET] += LedNetEP
													|print "Here 1: " & LedNetEP
												elseif vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Not Matched" then
													vnPeriodSummary[EPGROUP][19][NET] += vnCredInv[EPGROUP][NET][BALANCE]
													|print "Here 2"
												elseif vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Part Matched" then
													vnPeriodSummary[EPGROUP][19][NET] += vnCashSplit[EPGROUP][NET][BALANCE]
													|print "Here 3"
												else
													vnPeriodSummary[EPGROUP][19][NET] += vnCashSplit[EPGROUP][NET][BALANCE]
													|print "Here 4"
												end if
												
												|print "vnCreditBalance[EPGROUP][NET]: " & vnCreditBalance[EPGROUP][NET]
												|print "vnPeriodSummary[EPGROUP][19][NET]: " & vnPeriodSummary[EPGROUP][19][NET]
												
											else
												vcPeriod[EPGROUP][NET] = "P" & "3A"
												|Get correct amount for ageing - i.e. either the balance or the NET amount...
												if vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Not Matched" and vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Not Matched" then
													vnPeriodSummary[EPGROUP][18][NET] += LedNetEP
												elseif vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Not Matched" then
													vnPeriodSummary[EPGROUP][18][NET] += vnCredInv[EPGROUP][NET][BALANCE]
												elseif vcMatchStatus[EPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_NET_CASH] = "Part Matched" then
													vnPeriodSummary[EPGROUP][18][NET] += vnCashSplit[EPGROUP][NET][BALANCE]
												else
													vnPeriodSummary[EPGROUP][18][NET] += vnCashSplit[EPGROUP][NET][BALANCE]
												end if
											end if
										default
											vcPeriod[EPGROUP][NET] = ""
									end switch
								end if
							end if

							|********************************************************************************************|

							|CASH: VAT EP...
							if vcActionPot[EPGROUP][VAT] = "Not Pay" or vlCreditBalance[EPGROUP][VAT] = true then
								if LedVATEP = 0 then
									vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Nothing to Match"
								elseif LedVATEP > 0 and vnCashSplit[EPGROUP][VAT][BALANCE] < 0 then
									if vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Part Matched" then
										vnCashSplit[EPGROUP][VAT][BALANCE] += (vnCredInv[EPGROUP][VAT][BALANCE])
										if vnCashSplit[EPGROUP][VAT][BALANCE] > 0 then
											vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Part Matched"
										else
											vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Matched"
										end if
									else
										if vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Not Matched" then
											vnCashSplit[EPGROUP][VAT][BALANCE] += LedVATEP
											vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Not Matched"
										end if
										if vnCashSplit[EPGROUP][VAT][BALANCE] > 0 then
											vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Part Matched"
										else
											vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Matched"
										end if
									end if
								elseif LedVATEP > 0 and vnCredInv[EPGROUP][VAT][BALANCE] > 0 then
									vnCashSplit[EPGROUP][VAT][BALANCE] += LedVATEP
									vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Not Matched"
								end if
								|if (vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Matched" or vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Matched") or LedVATEP = 0 then
								if (vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Matched" or vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Matched") or LedVATEP = 0 or vlCreditBalance[EPGROUP][VAT] = true then
									|Do not age...
									vnMonths[EPGROUP][VAT] = 0
									
									|Added - GK - 21-11-2016...
									|Deal with Credit balances here...
									if vlCreditBalance[EPGROUP][VAT] = true then
										vlAged[EPGROUP] = true
										|If Action is "2" then post to Group VAT M0...
										if vcAgeAction[EPGROUP][VAT] = "2" then
											vcPeriod[EPGROUP][VAT] = "M0"
											vnPeriodSummary[EPGROUP][1][VAT] = vnCreditBalance[EPGROUP][VAT]
										|If Action is "3" then post to Group VAT relevant aged period...
										elseif vcAgeAction[EPGROUP][VAT] = "3" then
											vnMonths[EPGROUP][VAT] = Months(Dmy(1, vdCreditDate[EPGROUP][VAT], vdCreditDate[EPGROUP][VAT]), Dmy(1, Today, Today))
											switch vnMonths[EPGROUP][VAT]
												case 0 to 12
													vcPeriod[EPGROUP][VAT] = "M" & vnMonths[EPGROUP][VAT]
													|Get correct amount for ageing - i.e. either the balance or the VAT amount...
													vnPeriodSummary[EPGROUP][Months(Dmy(1, vdCreditDate[EPGROUP][VAT], vdCreditDate[EPGROUP][VAT]), Dmy(1, Today, Today)) + 1][VAT] = vnCreditBalance[EPGROUP][VAT]
												case 13 to 60
													if vdCreditDate[EPGROUP][VAT] < '01-02-2014' then
														vcPeriod[EPGROUP][VAT] = "P" & "1B"
														vnPeriodSummary[EPGROUP][15][VAT] = vnCreditBalance[EPGROUP][VAT]
													else
														vcPeriod[EPGROUP][VAT] = "P" & "1A"
														vnPeriodSummary[EPGROUP][14][VAT] = vnCreditBalance[EPGROUP][VAT]
													end if
												case 61 to 72
													if vdCreditDate[EPGROUP][VAT] < '01-02-2014' then
														vcPeriod[EPGROUP][VAT] = "P" & "2B"
														vnPeriodSummary[EPGROUP][17][VAT] = vnCreditBalance[EPGROUP][VAT]
													else
														vcPeriod[EPGROUP][VAT] = "P" & "2A"
														vnPeriodSummary[EPGROUP][16][VAT] = vnCreditBalance[EPGROUP][VAT]
													end if
												case > 72
													if vdCreditDate[EPGROUP][VAT] < '01-02-2014' then
														vcPeriod[EPGROUP][VAT] = "P" & "3B"
														vnPeriodSummary[EPGROUP][19][VAT] = vnCreditBalance[EPGROUP][VAT]
													else
														vcPeriod[EPGROUP][VAT] = "P" & "3A"
														vnPeriodSummary[EPGROUP][18][VAT] = vnCreditBalance[EPGROUP][VAT]
													end if
												default
													vcPeriod[EPGROUP][VAT] = ""
											end switch
										|If Action is "1" then post to EP VAT M0...
										else
											vcPeriod[EPGROUP][VAT] = "M0"
											vnPeriodSummary[EPGROUP][1][VAT] = vnCreditBalance[EPGROUP][VAT]
										end if
									end if
								|Modified - GK - 01-12-2016...
								|else
								elseif vlCreditBalance[EPGROUP][VAT] = false then 
									vlAged[EPGROUP] = true
									vnMonths[EPGROUP][VAT] = Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today))
									switch vnMonths[EPGROUP][VAT]
										case 0 to 12
											vcPeriod[EPGROUP][VAT] = "M" & vnMonths[EPGROUP][VAT]
											|Get correct amount for ageing - i.e. either the balance or the VAT amount...
											if vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Not Matched" and vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Not Matched" then
												vnPeriodSummary[EPGROUP][Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today)) + 1][VAT] += LedVATEP
											elseif vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Not Matched" then
												vnPeriodSummary[EPGROUP][Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today)) + 1][VAT] += vnCredInv[EPGROUP][VAT][BALANCE]
											elseif vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Part Matched" then
												vnPeriodSummary[EPGROUP][Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today)) + 1][VAT] += vnCashSplit[EPGROUP][VAT][BALANCE]
											else
												vnPeriodSummary[EPGROUP][Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today)) + 1][VAT] += vnCashSplit[EPGROUP][VAT][BALANCE]
											end if
										case 13 to 60
											if LedDate < '01-02-2014' then
												vcPeriod[EPGROUP][VAT] = "P" & "1B"
												|Get correct amount for ageing - i.e. either the balance or the VAT amount...
												if vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Not Matched" and vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Not Matched" then
													vnPeriodSummary[EPGROUP][15][VAT] += LedVATEP
												elseif vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Not Matched" then
													vnPeriodSummary[EPGROUP][15][VAT] += vnCredInv[EPGROUP][VAT][BALANCE]
												elseif vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Part Matched" then
													vnPeriodSummary[EPGROUP][15][VAT] += vnCashSplit[EPGROUP][VAT][BALANCE]
												else
													vnPeriodSummary[EPGROUP][15][VAT] += vnCashSplit[EPGROUP][VAT][BALANCE]
												end if
											else
												vcPeriod[EPGROUP][VAT] = "P" & "1A"
												|Get correct amount for ageing - i.e. either the balance or the VAT amount...
												if vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Not Matched" and vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Not Matched" then
													vnPeriodSummary[EPGROUP][14][VAT] += LedVATEP
												elseif vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Not Matched" then
													vnPeriodSummary[EPGROUP][14][VAT] += vnCredInv[EPGROUP][VAT][BALANCE]
												elseif vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Part Matched" then
													vnPeriodSummary[EPGROUP][14][VAT] += vnCashSplit[EPGROUP][VAT][BALANCE]
												else
													vnPeriodSummary[EPGROUP][14][VAT] += vnCashSplit[EPGROUP][VAT][BALANCE]
												end if
											end if
										case 61 to 72
											if LedDate < '01-02-2014' then
												vcPeriod[EPGROUP][VAT] = "P" & "2B"
												|Get correct amount for ageing - i.e. either the balance or the VAT amount...
												if vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Not Matched" and vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Not Matched" then
													vnPeriodSummary[EPGROUP][17][VAT] += LedVATEP
												elseif vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Not Matched" then
													vnPeriodSummary[EPGROUP][17][VAT] += vnCredInv[EPGROUP][VAT][BALANCE]
												elseif vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Part Matched" then
													vnPeriodSummary[EPGROUP][17][VAT] += vnCashSplit[EPGROUP][VAT][BALANCE]
												else
													vnPeriodSummary[EPGROUP][17][VAT] += vnCashSplit[EPGROUP][VAT][BALANCE]
												end if
											else
												vcPeriod[EPGROUP][VAT] = "P" & "2A"
												|Get correct amount for ageing - i.e. either the balance or the VAT amount...
												if vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Not Matched" and vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Not Matched" then
													vnPeriodSummary[EPGROUP][16][VAT] += LedVATEP
												elseif vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Not Matched" then
													vnPeriodSummary[EPGROUP][16][VAT] += vnCredInv[EPGROUP][VAT][BALANCE]
												elseif vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Part Matched" then
													vnPeriodSummary[EPGROUP][16][VAT] += vnCashSplit[EPGROUP][VAT][BALANCE]
												else
													vnPeriodSummary[EPGROUP][16][VAT] += vnCashSplit[EPGROUP][VAT][BALANCE]
												end if
											end if
										case > 72
											if LedDate < '01-02-2014' then
												vcPeriod[EPGROUP][VAT] = "P" & "3B"
												|Get correct amount for ageing - i.e. either the balance or the VAT amount...
												if vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Not Matched" and vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Not Matched" then
													vnPeriodSummary[EPGROUP][19][VAT] += LedVATEP
												elseif vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Not Matched" then
													vnPeriodSummary[EPGROUP][19][VAT] += vnCredInv[EPGROUP][VAT][BALANCE]
												elseif vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Part Matched" then
													vnPeriodSummary[EPGROUP][19][VAT] += vnCashSplit[EPGROUP][VAT][BALANCE]
												else
													vnPeriodSummary[EPGROUP][19][VAT] += vnCashSplit[EPGROUP][VAT][BALANCE]
												end if
											else
												vcPeriod[EPGROUP][VAT] = "P" & "3A"
												|Get correct amount for ageing - i.e. either the balance or the VAT amount...
												if vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Not Matched" and vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Not Matched" then
													vnPeriodSummary[EPGROUP][18][VAT] += LedVATEP
												elseif vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Not Matched" then
													vnPeriodSummary[EPGROUP][18][VAT] += vnCredInv[EPGROUP][VAT][BALANCE]
												elseif vcMatchStatus[EPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[EPGROUP][MATCH_VAT_CASH] = "Part Matched" then
													vnPeriodSummary[EPGROUP][18][VAT] += vnCashSplit[EPGROUP][VAT][BALANCE]
												else
													vnPeriodSummary[EPGROUP][18][VAT] += vnCashSplit[EPGROUP][VAT][BALANCE]
												end if
											end if
										default
											vcPeriod[EPGROUP][VAT] = ""
									end switch
								end if
							end if

							|********************************************************************************************|

							|CASH: Net TP...
							if vcActionPot[TPGROUP][NET] = "Not Pay" or vlCreditBalance[TPGROUP][NET] = true then
								if LedNetTP = 0 then
									vcMatchStatus[TPGROUP][MATCH_NET_CASH] = "Nothing to Match"
								elseif LedNetTP > 0 and vnCashSplit[TPGROUP][NET][BALANCE] < 0 then
									if vcMatchStatus[TPGROUP][MATCH_NET_CRINV] = "Part Matched" then
										vnCashSplit[TPGROUP][NET][BALANCE] += (vnCredInv[TPGROUP][NET][BALANCE])
										if vnCashSplit[TPGROUP][NET][BALANCE] > 0 then
											vcMatchStatus[TPGROUP][MATCH_NET_CASH] = "Part Matched"
										else
											vcMatchStatus[TPGROUP][MATCH_NET_CASH] = "Matched"
										end if
									else
										if vcMatchStatus[TPGROUP][MATCH_NET_CRINV] = "Not Matched" then
											vnCashSplit[TPGROUP][NET][BALANCE] += LedNetTP
											vcMatchStatus[TPGROUP][MATCH_NET_CASH] = "Not Matched"
										end if
										if vnCashSplit[TPGROUP][NET][BALANCE] > 0 then
											vcMatchStatus[TPGROUP][MATCH_NET_CASH] = "Part Matched"
										else
											vcMatchStatus[TPGROUP][MATCH_NET_CASH] = "Matched"
										end if
									end if
								elseif LedNetTP > 0 and vnCredInv[TPGROUP][NET][BALANCE] > 0 then
									vnCashSplit[TPGROUP][NET][BALANCE] += LedNetTP
									vcMatchStatus[TPGROUP][MATCH_NET_CASH] = "Not Matched"
								end if
								|if (vcMatchStatus[TPGROUP][MATCH_NET_CRINV] = "Matched" or vcMatchStatus[TPGROUP][MATCH_NET_CASH] = "Matched") or LedNetTP = 0 then
								if (vcMatchStatus[TPGROUP][MATCH_NET_CRINV] = "Matched" or vcMatchStatus[TPGROUP][MATCH_NET_CASH] = "Matched") or LedNetTP = 0 or vlCreditBalance[TPGROUP][NET] = true then
									|Do not age...
									vnMonths[TPGROUP][NET] = 0
									
									|Added - GK - 21-11-2016...
									|Deal with Credit balances here...
									if vlCreditBalance[TPGROUP][NET] = true then
										vlAged[TPGROUP] = true
										|If Action is "2" then post to Group NET M0...
										if vcAgeAction[TPGROUP][NET] = "2" then
											vcPeriod[TPGROUP][NET] = "M0"
											vnPeriodSummary[TPGROUP][1][NET] = vnCreditBalance[TPGROUP][NET]
										|If Action is "3" then post to Group NET relevant aged period...
										elseif vcAgeAction[TPGROUP][NET] = "3" then
											vnMonths[TPGROUP][NET] = Months(Dmy(1, vdCreditDate[TPGROUP][NET], vdCreditDate[TPGROUP][NET]), Dmy(1, Today, Today))
											switch vnMonths[TPGROUP][NET]
												case 0 to 12
													vcPeriod[TPGROUP][NET] = "M" & vnMonths[TPGROUP][NET]
													|Get correct amount for ageing - i.e. either the balance or the NET amount...
													vnPeriodSummary[TPGROUP][Months(Dmy(1, vdCreditDate[TPGROUP][NET], vdCreditDate[TPGROUP][NET]), Dmy(1, Today, Today)) + 1][NET] = vnCreditBalance[TPGROUP][NET]
												case 13 to 60
													vcPeriod[TPGROUP][NET] = "P" & "1A"
													|Get correct amount for ageing - i.e. either the balance or the NET amount...
													vnPeriodSummary[TPGROUP][14][NET] = vnCreditBalance[TPGROUP][NET]
												case 61 to 72
													vcPeriod[TPGROUP][NET] = "P" & "2A"
													|Get correct amount for ageing - i.e. either the balance or the NET amount...
													vnPeriodSummary[TPGROUP][16][NET] = vnCreditBalance[TPGROUP][NET]
												case > 72
													vcPeriod[TPGROUP][NET] = "P" & "3A"
													|Get correct amount for ageing - i.e. either the balance or the NET amount...
													vnPeriodSummary[TPGROUP][18][NET] = vnCreditBalance[TPGROUP][NET]
												default
													vcPeriod[TPGROUP][NET] = ""
											end switch
										|If Action is "1" then post to TP NET M0...
										else
											vcPeriod[TPGROUP][NET] = "M0"
											vnPeriodSummary[TPGROUP][1][NET] = vnCreditBalance[TPGROUP][NET]
										end if
									end if
								|Modified - GK - 01-12-2016...
								|else
								elseif vlCreditBalance[TPGROUP][NET] = false then 
									vlAged[TPGROUP] = true
									vnMonths[TPGROUP][NET] = Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today))
									switch vnMonths[TPGROUP][NET]
										case 0 to 12
											vcPeriod[TPGROUP][NET] = "M" & vnMonths[TPGROUP][NET]
											|Get correct amount for ageing - i.e. either the balance or the NET amount...
											if vcMatchStatus[TPGROUP][MATCH_NET_CRINV] = "Not Matched" and vcMatchStatus[TPGROUP][MATCH_NET_CASH] = "Not Matched" then
												vnPeriodSummary[TPGROUP][Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today)) + 1][NET] += LedNetTP
											elseif vcMatchStatus[TPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[TPGROUP][MATCH_NET_CASH] = "Not Matched" then
												vnPeriodSummary[TPGROUP][Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today)) + 1][NET] += vnCredInv[TPGROUP][NET][BALANCE]
											elseif vcMatchStatus[TPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[TPGROUP][MATCH_NET_CASH] = "Part Matched" then
												vnPeriodSummary[TPGROUP][Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today)) + 1][NET] += vnCashSplit[TPGROUP][NET][BALANCE]
											else
												vnPeriodSummary[TPGROUP][Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today)) + 1][NET] += vnCashSplit[TPGROUP][NET][BALANCE]
											end if
										case 13 to 60
											vcPeriod[TPGROUP][NET] = "P" & "1A"
											|Get correct amount for ageing - i.e. either the balance or the NET amount...
											if vcMatchStatus[TPGROUP][MATCH_NET_CRINV] = "Not Matched" and vcMatchStatus[TPGROUP][MATCH_NET_CASH] = "Not Matched" then
												vnPeriodSummary[TPGROUP][14][NET] += LedNetTP
											elseif vcMatchStatus[TPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[TPGROUP][MATCH_NET_CASH] = "Not Matched" then
												vnPeriodSummary[TPGROUP][14][NET] += vnCredInv[TPGROUP][NET][BALANCE]
											elseif vcMatchStatus[TPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[TPGROUP][MATCH_NET_CASH] = "Part Matched" then
												vnPeriodSummary[TPGROUP][14][NET] += vnCashSplit[TPGROUP][NET][BALANCE]
											else
												vnPeriodSummary[TPGROUP][14][NET] += vnCashSplit[TPGROUP][NET][BALANCE]
											end if
										case 61 to 72
											vcPeriod[TPGROUP][NET] = "P" & "2A"
											|Get correct amount for ageing - i.e. either the balance or the NET amount...
											if vcMatchStatus[TPGROUP][MATCH_NET_CRINV] = "Not Matched" and vcMatchStatus[TPGROUP][MATCH_NET_CASH] = "Not Matched" then
												vnPeriodSummary[TPGROUP][16][NET] += LedNetTP
											elseif vcMatchStatus[TPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[TPGROUP][MATCH_NET_CASH] = "Not Matched" then
												vnPeriodSummary[TPGROUP][16][NET] += vnCredInv[TPGROUP][NET][BALANCE]
											elseif vcMatchStatus[TPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[TPGROUP][MATCH_NET_CASH] = "Part Matched" then
												vnPeriodSummary[TPGROUP][16][NET] += vnCashSplit[TPGROUP][NET][BALANCE]
											else
												vnPeriodSummary[TPGROUP][16][NET] += vnCashSplit[TPGROUP][NET][BALANCE]
											end if
										case > 72
											vcPeriod[TPGROUP][NET] = "P" & "3A"
											|Get correct amount for ageing - i.e. either the balance or the NET amount...
											if vcMatchStatus[TPGROUP][MATCH_NET_CRINV] = "Not Matched" and vcMatchStatus[TPGROUP][MATCH_NET_CASH] = "Not Matched" then
												vnPeriodSummary[TPGROUP][18][NET] += LedNetTP
											elseif vcMatchStatus[TPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[TPGROUP][MATCH_NET_CASH] = "Not Matched" then
												vnPeriodSummary[TPGROUP][18][NET] += vnCredInv[TPGROUP][NET][BALANCE]
											elseif vcMatchStatus[TPGROUP][MATCH_NET_CRINV] = "Part Matched" and vcMatchStatus[TPGROUP][MATCH_NET_CASH] = "Part Matched" then
												vnPeriodSummary[TPGROUP][18][NET] += vnCashSplit[TPGROUP][NET][BALANCE]
											else
												vnPeriodSummary[TPGROUP][18][NET] += vnCashSplit[TPGROUP][NET][BALANCE]
											end if

										default
											vcPeriod[TPGROUP][NET] = ""
									end switch
								end if
							else
								|*
								|Added - GK - 18-11-2016...
								if vcAccountStart = "3540500" then
									print LedNetTP
								end if
								*|

							end if

							|********************************************************************************************|

							|CASH: VAT TP...
							|if vcActionPot[TPGROUP][VAT] = "Not Pay" then
							if vcActionPot[TPGROUP][VAT] = "Not Pay" or vlCreditBalance[TPGROUP][VAT] = true then
								if LedVATTP = 0 then
									vcMatchStatus[TPGROUP][MATCH_VAT_CASH] = "Nothing to Match"
								elseif LedVATTP > 0 and vnCashSplit[TPGROUP][VAT][BALANCE] < 0 then
									if vcMatchStatus[TPGROUP][MATCH_VAT_CRINV] = "Part Matched" then
										vnCashSplit[TPGROUP][VAT][BALANCE] += (vnCredInv[TPGROUP][VAT][BALANCE])
										if vnCashSplit[TPGROUP][VAT][BALANCE] > 0 then
											vcMatchStatus[TPGROUP][MATCH_VAT_CASH] = "Part Matched"
										else
											vcMatchStatus[TPGROUP][MATCH_VAT_CASH] = "Matched"
										end if
									else
										if vcMatchStatus[TPGROUP][MATCH_VAT_CRINV] = "Not Matched" then
											vnCashSplit[TPGROUP][VAT][BALANCE] += LedVATTP
											vcMatchStatus[TPGROUP][MATCH_VAT_CASH] = "Not Matched"
										end if
										if vnCashSplit[TPGROUP][VAT][BALANCE] > 0 then
											vcMatchStatus[TPGROUP][MATCH_VAT_CASH] = "Part Matched"
										else
											vcMatchStatus[TPGROUP][MATCH_VAT_CASH] = "Matched"
										end if
									end if
								elseif LedVATTP > 0 and vnCredInv[TPGROUP][VAT][BALANCE] > 0 then
									vnCashSplit[TPGROUP][VAT][BALANCE] += LedVATTP
									vcMatchStatus[TPGROUP][MATCH_VAT_CASH] = "Not Matched"
								end if
								|if (vcMatchStatus[TPGROUP][MATCH_VAT_CRINV] = "Matched" or vcMatchStatus[TPGROUP][MATCH_VAT_CASH] = "Matched") or LedVATTP = 0 then
								if (vcMatchStatus[TPGROUP][MATCH_VAT_CRINV] = "Matched" or vcMatchStatus[TPGROUP][MATCH_VAT_CASH] = "Matched") or LedVATTP = 0 or vlCreditBalance[TPGROUP][VAT] = true then
									|Do not age...
									vnMonths[TPGROUP][VAT] = 0
									|Added - GK - 21-11-2016...
									|Deal with Credit balances here...
									if vlCreditBalance[TPGROUP][VAT] = true then
										vlAged[TPGROUP] = true
										|If Action is "2" then post to Group VAT M0...
										if vcAgeAction[TPGROUP][VAT] = "2" then
											vcPeriod[TPGROUP][VAT] = "M0"
											vnPeriodSummary[TPGROUP][1][VAT] = vnCreditBalance[TPGROUP][VAT]
										|If Action is "3" then post to Group VAT relevant aged period...
										elseif vcAgeAction[TPGROUP][VAT] = "3" then
											vnMonths[TPGROUP][VAT] = Months(Dmy(1, vdCreditDate[TPGROUP][VAT], vdCreditDate[TPGROUP][VAT]), Dmy(1, Today, Today))
											switch vnMonths[TPGROUP][VAT]
												case 0 to 12
													vcPeriod[TPGROUP][VAT] = "M" & vnMonths[TPGROUP][VAT]
													|Get correct amount for ageing - i.e. either the balance or the VAT amount...
													vnPeriodSummary[TPGROUP][Months(Dmy(1, vdCreditDate[TPGROUP][VAT], vdCreditDate[TPGROUP][VAT]), Dmy(1, Today, Today)) + 1][VAT] = vnCreditBalance[TPGROUP][VAT]
												case 13 to 60
													vcPeriod[TPGROUP][VAT] = "P" & "1A"
													|Get correct amount for ageing - i.e. either the balance or the VAT amount...
													vnPeriodSummary[TPGROUP][14][VAT] = vnCreditBalance[TPGROUP][VAT]
												case 61 to 72
													vcPeriod[TPGROUP][VAT] = "P" & "2A"
													|Get correct amount for ageing - i.e. either the balance or the VAT amount...
													vnPeriodSummary[TPGROUP][16][VAT] = vnCreditBalance[TPGROUP][VAT]
												case > 72
													vcPeriod[TPGROUP][VAT] = "P" & "3A"
													|Get correct amount for ageing - i.e. either the balance or the VAT amount...
													vnPeriodSummary[TPGROUP][18][VAT] = vnCreditBalance[TPGROUP][VAT]
												default
													vcPeriod[TPGROUP][VAT] = ""
											end switch
										|If Action is "1" then post to TP VAT M0...
										else
											vcPeriod[TPGROUP][VAT] = "M0"
											vnPeriodSummary[TPGROUP][1][VAT] = vnCreditBalance[TPGROUP][VAT]
										end if
									end if
								|Modified - GK - 01-12-2016...
								|else
								elseif vlCreditBalance[TPGROUP][VAT] = false then 
									vlAged[TPGROUP] = true
									vnMonths[TPGROUP][VAT] = Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today))
									switch vnMonths[TPGROUP][VAT]
										case 0 to 12
											vcPeriod[TPGROUP][VAT] = "M" & vnMonths[TPGROUP][VAT]
											|Get correct amount for ageing - i.e. either the balance or the VAT amount...
											if vcMatchStatus[TPGROUP][MATCH_VAT_CRINV] = "Not Matched" and vcMatchStatus[TPGROUP][MATCH_VAT_CASH] = "Not Matched" then
												vnPeriodSummary[TPGROUP][Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today)) + 1][VAT] += LedVATTP
											elseif vcMatchStatus[TPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[TPGROUP][MATCH_VAT_CASH] = "Not Matched" then
												vnPeriodSummary[TPGROUP][Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today)) + 1][VAT] += vnCredInv[TPGROUP][VAT][BALANCE]
											elseif vcMatchStatus[TPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[TPGROUP][MATCH_VAT_CASH] = "Part Matched" then
												vnPeriodSummary[TPGROUP][Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today)) + 1][VAT] += vnCashSplit[TPGROUP][VAT][BALANCE]
											else
												vnPeriodSummary[TPGROUP][Months(Dmy(1, LedDate, LedDate), Dmy(1, Today, Today)) + 1][VAT] += vnCashSplit[TPGROUP][VAT][BALANCE]
											end if
										case 13 to 60
											vcPeriod[TPGROUP][VAT] = "P" & "1A"
											|Get correct amount for ageing - i.e. either the balance or the VAT amount...
											if vcMatchStatus[TPGROUP][MATCH_VAT_CRINV] = "Not Matched" and vcMatchStatus[TPGROUP][MATCH_VAT_CASH] = "Not Matched" then
												vnPeriodSummary[TPGROUP][14][VAT] += LedVATTP
											elseif vcMatchStatus[TPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[TPGROUP][MATCH_VAT_CASH] = "Not Matched" then
												vnPeriodSummary[TPGROUP][14][VAT] += vnCredInv[TPGROUP][VAT][BALANCE]
											elseif vcMatchStatus[TPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[TPGROUP][MATCH_VAT_CASH] = "Part Matched" then
												vnPeriodSummary[TPGROUP][14][VAT] += vnCashSplit[TPGROUP][VAT][BALANCE]
											else
												vnPeriodSummary[TPGROUP][14][VAT] += vnCashSplit[TPGROUP][VAT][BALANCE]
											end if
										case 61 to 72
											vcPeriod[TPGROUP][VAT] = "P" & "2A"
											|Get correct amount for ageing - i.e. either the balance or the VAT amount...
											if vcMatchStatus[TPGROUP][MATCH_VAT_CRINV] = "Not Matched" and vcMatchStatus[TPGROUP][MATCH_VAT_CASH] = "Not Matched" then
												vnPeriodSummary[TPGROUP][16][VAT] += LedVATTP
											elseif vcMatchStatus[TPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[TPGROUP][MATCH_VAT_CASH] = "Not Matched" then
												vnPeriodSummary[TPGROUP][16][VAT] += vnCredInv[TPGROUP][VAT][BALANCE]
											elseif vcMatchStatus[TPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[TPGROUP][MATCH_VAT_CASH] = "Part Matched" then
												vnPeriodSummary[TPGROUP][16][VAT] += vnCashSplit[TPGROUP][VAT][BALANCE]
											else
												vnPeriodSummary[TPGROUP][16][VAT] += vnCashSplit[TPGROUP][VAT][BALANCE]
											end if
										case > 72
											vcPeriod[TPGROUP][VAT] = "P" & "3A"
											|Get correct amount for ageing - i.e. either the balance or the VAT amount...
											if vcMatchStatus[TPGROUP][MATCH_VAT_CRINV] = "Not Matched" and vcMatchStatus[TPGROUP][MATCH_VAT_CASH] = "Not Matched" then
												vnPeriodSummary[TPGROUP][18][VAT] += LedVATTP
											elseif vcMatchStatus[TPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[TPGROUP][MATCH_VAT_CASH] = "Not Matched" then
												vnPeriodSummary[TPGROUP][18][VAT] += vnCredInv[TPGROUP][VAT][BALANCE]
											elseif vcMatchStatus[TPGROUP][MATCH_VAT_CRINV] = "Part Matched" and vcMatchStatus[TPGROUP][MATCH_VAT_CASH] = "Part Matched" then
												vnPeriodSummary[TPGROUP][18][VAT] += vnCashSplit[TPGROUP][VAT][BALANCE]
											else
												vnPeriodSummary[TPGROUP][18][VAT] += vnCashSplit[TPGROUP][VAT][BALANCE]
											end if

										default
											vcPeriod[TPGROUP][VAT] = ""
									end switch
								end if
							end if

							|********************************************************************************************|

							if vlDetailedReport = true then
								|Output record to file...
								fileprint hnd[3], vcTemp[1], vcTemp[2], vcTemp[3], \
								LedDate, LedType, LedOurRef, \
								LedNetGP, LedVATGP, LedNetEP, LedVATEP, \
								LedNetTP, LedVATTP, \
								LedVATTotal, LedNetTotal, LedTotal, \
								LedFlag, LedToOS, vnTemp[PAYPOT][TOT], \
								vcActionPot[GPGROUP][NET], vcActionPot[GPGROUP][VAT], vcActionPot[EPGROUP][NET], vcActionPot[EPGROUP][VAT], vcActionPot[TPGROUP][NET], vcActionPot[TPGROUP][VAT], \
								vnCredInv[GPGROUP][NET][BALANCE], vnCredInv[GPGROUP][NET][TOTAL], vcMatchStatus[GPGROUP][MATCH_NET_CRINV], vnCredInv[GPGROUP][VAT][BALANCE], vnCredInv[GPGROUP][VAT][TOTAL], vcMatchStatus[GPGROUP][MATCH_VAT_CRINV], \				|GP Net & VAT (Credit Invoices)
								vnCredInv[EPGROUP][NET][BALANCE], vnCredInv[EPGROUP][NET][TOTAL], vcMatchStatus[EPGROUP][MATCH_NET_CRINV], vnCredInv[EPGROUP][VAT][BALANCE], vnCredInv[EPGROUP][VAT][TOTAL], vcMatchStatus[EPGROUP][MATCH_VAT_CRINV], \				|EP Net & VAT (Credit Invoices)
								vnCredInv[TPGROUP][NET][BALANCE], vnCredInv[TPGROUP][NET][TOTAL], vcMatchStatus[TPGROUP][MATCH_NET_CRINV], vnCredInv[TPGROUP][VAT][BALANCE], vnCredInv[TPGROUP][VAT][TOTAL], vcMatchStatus[TPGROUP][MATCH_VAT_CRINV], \				|TP Net & VAT (Credit Invoices)
								vnCashSplit[GPGROUP][NET][BALANCE], vnCashSplit[GPGROUP][NET][TOTAL], vcMatchStatus[GPGROUP][MATCH_NET_CASH], vnCashSplit[GPGROUP][VAT][BALANCE], vnCashSplit[GPGROUP][VAT][TOTAL], vcMatchStatus[GPGROUP][MATCH_VAT_CASH], \		|GP Net & VAT (Cash)
								vnMonths[GPGROUP][NET], vcPeriod[GPGROUP][NET], vnMonths[GPGROUP][VAT], vcPeriod[GPGROUP][VAT], \
								vnCashSplit[EPGROUP][NET][BALANCE], vnCashSplit[EPGROUP][NET][TOTAL], vcMatchStatus[EPGROUP][MATCH_NET_CASH], vnCashSplit[EPGROUP][VAT][BALANCE], vnCashSplit[EPGROUP][VAT][TOTAL], vcMatchStatus[EPGROUP][MATCH_VAT_CASH], \		|EP Net & VAT (Cash)
								vnMonths[EPGROUP][NET], vcPeriod[EPGROUP][NET], vnMonths[EPGROUP][VAT], vcPeriod[EPGROUP][VAT], \
								vnCashSplit[TPGROUP][NET][BALANCE], vnCashSplit[TPGROUP][NET][TOTAL], vcMatchStatus[TPGROUP][MATCH_NET_CASH], vnCashSplit[TPGROUP][VAT][BALANCE], vnCashSplit[TPGROUP][VAT][TOTAL], vcMatchStatus[TPGROUP][MATCH_VAT_CASH], \		|TP Net & VAT (Cash)
								vnMonths[TPGROUP][NET], vcPeriod[TPGROUP][NET], vnMonths[TPGROUP][VAT], vcPeriod[TPGROUP][VAT]
							end if
						else
							vcMatchStatus = "Matched"
							
							if vlDetailedReport = true then
								|Output record to file...
								fileprint hnd[3], vcTemp[1], vcTemp[2], vcTemp[3], \
								LedDate, LedType, LedOurRef, \
								LedNetGP, LedVATGP, LedNetEP, LedVATEP, \
								LedNetTP, LedVATTP, \
								LedVATTotal, LedNetTotal, LedTotal, \
								LedFlag, LedToOS, vnTemp[PAYPOT][TOT], \
								vcActionPot[GPGROUP][NET], vcActionPot[GPGROUP][VAT], vcActionPot[EPGROUP][NET], vcActionPot[EPGROUP][VAT], vcActionPot[TPGROUP][NET], vcActionPot[TPGROUP][VAT], \
								vnCredInv[GPGROUP][NET][BALANCE], vnCredInv[GPGROUP][NET][TOTAL], vcMatchStatus[GPGROUP][MATCH_NET_CRINV], vnCredInv[GPGROUP][VAT][BALANCE], vnCredInv[GPGROUP][VAT][TOTAL], vcMatchStatus[GPGROUP][MATCH_VAT_CRINV], \				|GP Net & VAT (Credit Invoices)
								vnCredInv[EPGROUP][NET][BALANCE], vnCredInv[EPGROUP][NET][TOTAL], vcMatchStatus[EPGROUP][MATCH_NET_CRINV], vnCredInv[EPGROUP][VAT][BALANCE], vnCredInv[EPGROUP][VAT][TOTAL], vcMatchStatus[EPGROUP][MATCH_VAT_CRINV], \				|EP Net & VAT (Credit Invoices)
								vnCredInv[TPGROUP][NET][BALANCE], vnCredInv[TPGROUP][NET][TOTAL], vcMatchStatus[TPGROUP][MATCH_NET_CRINV], vnCredInv[TPGROUP][VAT][BALANCE], vnCredInv[TPGROUP][VAT][TOTAL], vcMatchStatus[TPGROUP][MATCH_VAT_CRINV], \				|TP Net & VAT (Credit Invoices)
								"", "", "", "", "", "", \
								"", "", "", "", \
								"", "", "", "", "", "", \
								"", "", "", "", \
								"", "", "", "", "", "", \
								"", "", "", ""
							end if
							
						end if

					end if
					
					PreviousRecord
				end while
			end subtable

			|*
			|Modified - GK - 12-12-2016...	
			if (vnTemp[EPGROUP_INV_BUCK][NET] + vnTemp[EPGROUP_CR_BUCK][NET] + \
				vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_CR_BUCK][VAT] + \
				vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_CR_BUCK][NET] + \
				vnTemp[GPGROUP_INV_BUCK][VAT] + vnTemp[GPGROUP_CR_BUCK][VAT] + \
				vnTemp[TPGROUP_INV_BUCK][NET] + vnTemp[TPGROUP_CR_BUCK][NET] + \
				vnTemp[TPGROUP_INV_BUCK][VAT] + vnTemp[TPGROUP_CR_BUCK][VAT]) <= 0 then

				|Force the ageing into M0 or TP Group NET here (accounts with CASH & NET CREDIT BALANCES)...
				vlAged[TPGROUP] = true
				vcPeriod[TPGROUP][NET] = "M0"
				vnPeriodSummary[TPGROUP][1][NET] = vnTemp[PAYPOT][TOT]
				|print "vnTemp[PAYPOT][TOT]: " & vnTemp[PAYPOT][TOT]
			end if
			*|
			
			|The following code is for dealing with accounts where there are no outstanding 
			|invoices on the ledger and the Customer has just been paying cash to us 
			|(e.g. a standing order) and we want to force the cash into the M0 period...
			if (vnTemp[EPGROUP_INV_BUCK][NET] + vnTemp[EPGROUP_CR_BUCK][NET] <= 0) and \
				(vnTemp[EPGROUP_INV_BUCK][VAT] + vnTemp[EPGROUP_CR_BUCK][VAT] <= 0) and \
				(vnTemp[GPGROUP_INV_BUCK][NET] + vnTemp[GPGROUP_CR_BUCK][NET] <= 0) and \
				(vnTemp[GPGROUP_INV_BUCK][VAT] + vnTemp[GPGROUP_CR_BUCK][VAT] <= 0) and \
				(vnTemp[TPGROUP_INV_BUCK][NET] + vnTemp[TPGROUP_CR_BUCK][NET] <= 0) and \
				(vnTemp[TPGROUP_INV_BUCK][VAT] + vnTemp[TPGROUP_CR_BUCK][VAT] <= 0) and \
				vnTemp[PAYPOT][TOT] <> 0 then

				f+=1
				|Force the ageing into M0 for TP Group NET here (accounts with CASH & NET CREDIT BALANCES)...
				|print "Before - vnPeriodSummary[TPGROUP][1][NET]: " & vnPeriodSummary[TPGROUP][1][NET]
				vlAged[TPGROUP] = true
				vcPeriod[TPGROUP][NET] = "M0"
				|Modified - GK - 21-12-2016...
				|vnPeriodSummary[TPGROUP][1][NET] = vnTemp[PAYPOT][TOT]
				if vnPeriodSummary[TPGROUP][1][NET] = 0, vnTemp[PAYPOT][TOT] then
					vnPeriodSummary[TPGROUP][1][NET] = vnTemp[PAYPOT][TOT]
				else
					vnPeriodSummary[TPGROUP][1][NET] += vnTemp[PAYPOT][TOT]
				end if
				|print "After - vnPeriodSummary[TPGROUP][1][NET]: " & vnPeriodSummary[TPGROUP][1][NET]
				|print "vnTemp[PAYPOT][TOT]: " & vnTemp[PAYPOT][TOT]
			end if


			|********************************************************************************************|
			|Note: For the ageing as you can not have an array value of "0" 
			|I have incremented by "1" so, Period "1" is Period "0" (i.e. "current month") 
			|and periods "P1A", "P2A" and "P3A" are "we own" 
			|and the periods "P1B", "P2B" and "P3B" are "we DO NOT own"
			|********************************************************************************************|

			vnDifference = 0
			if (vlAged[GPGROUP] = true or vlAged[EPGROUP] = true or vlAged[TPGROUP] = true) and vlSummaryReport = true then
			
				|d+=1
				
				vnDifference = SLOnLedger - \
				(vnPeriodSummary[GPGROUP][1][NET] + vnPeriodSummary[GPGROUP][1][VAT] + \
				vnPeriodSummary[GPGROUP][2][NET] + vnPeriodSummary[GPGROUP][2][VAT] + \
				vnPeriodSummary[GPGROUP][3][NET] + vnPeriodSummary[GPGROUP][3][VAT] + \
				vnPeriodSummary[GPGROUP][4][NET] + vnPeriodSummary[GPGROUP][4][VAT] + \
				vnPeriodSummary[GPGROUP][5][NET] + vnPeriodSummary[GPGROUP][5][VAT] + \
				vnPeriodSummary[GPGROUP][6][NET] + vnPeriodSummary[GPGROUP][6][VAT] + \
				vnPeriodSummary[GPGROUP][7][NET] + vnPeriodSummary[GPGROUP][7][VAT] + \
				vnPeriodSummary[GPGROUP][8][NET] + vnPeriodSummary[GPGROUP][8][VAT] + \
				vnPeriodSummary[GPGROUP][9][NET] + vnPeriodSummary[GPGROUP][9][VAT] + \
				vnPeriodSummary[GPGROUP][10][NET] + vnPeriodSummary[GPGROUP][10][VAT] + \
				vnPeriodSummary[GPGROUP][11][NET] + vnPeriodSummary[GPGROUP][11][VAT] + \
				vnPeriodSummary[GPGROUP][12][NET] + vnPeriodSummary[GPGROUP][12][VAT] + \
				vnPeriodSummary[GPGROUP][13][NET] + vnPeriodSummary[GPGROUP][13][VAT] + \
				vnPeriodSummary[GPGROUP][14][NET] + vnPeriodSummary[GPGROUP][14][VAT] + \
				vnPeriodSummary[GPGROUP][15][NET] + vnPeriodSummary[GPGROUP][15][VAT] + \
				vnPeriodSummary[GPGROUP][16][NET] + vnPeriodSummary[GPGROUP][16][VAT] + \
				vnPeriodSummary[GPGROUP][17][NET] + vnPeriodSummary[GPGROUP][17][VAT] + \
				vnPeriodSummary[GPGROUP][18][NET] + vnPeriodSummary[GPGROUP][18][VAT] + \
				vnPeriodSummary[GPGROUP][19][NET] + vnPeriodSummary[GPGROUP][19][VAT] + \
				vnPeriodSummary[EPGROUP][1][NET] + vnPeriodSummary[EPGROUP][1][VAT] + \
				vnPeriodSummary[EPGROUP][2][NET] + vnPeriodSummary[EPGROUP][2][VAT] + \
				vnPeriodSummary[EPGROUP][3][NET] + vnPeriodSummary[EPGROUP][3][VAT] + \
				vnPeriodSummary[EPGROUP][4][NET] + vnPeriodSummary[EPGROUP][4][VAT] + \
				vnPeriodSummary[EPGROUP][5][NET] + vnPeriodSummary[EPGROUP][5][VAT] + \
				vnPeriodSummary[EPGROUP][6][NET] + vnPeriodSummary[EPGROUP][6][VAT] + \
				vnPeriodSummary[EPGROUP][7][NET] + vnPeriodSummary[EPGROUP][7][VAT] + \
				vnPeriodSummary[EPGROUP][8][NET] + vnPeriodSummary[EPGROUP][8][VAT] + \
				vnPeriodSummary[EPGROUP][9][NET] + vnPeriodSummary[EPGROUP][9][VAT] + \
				vnPeriodSummary[EPGROUP][10][NET] + vnPeriodSummary[EPGROUP][10][VAT] + \
				vnPeriodSummary[EPGROUP][11][NET] + vnPeriodSummary[EPGROUP][11][VAT] + \
				vnPeriodSummary[EPGROUP][12][NET] + vnPeriodSummary[EPGROUP][12][VAT] + \
				vnPeriodSummary[EPGROUP][13][NET] + vnPeriodSummary[EPGROUP][13][VAT] + \
				vnPeriodSummary[EPGROUP][14][NET] + vnPeriodSummary[EPGROUP][14][VAT] + \
				vnPeriodSummary[EPGROUP][15][NET] + vnPeriodSummary[EPGROUP][15][VAT] + \
				vnPeriodSummary[EPGROUP][16][NET] + vnPeriodSummary[EPGROUP][16][VAT] + \
				vnPeriodSummary[EPGROUP][17][NET] + vnPeriodSummary[EPGROUP][17][VAT] + \
				vnPeriodSummary[EPGROUP][18][NET] + vnPeriodSummary[EPGROUP][18][VAT] + \
				vnPeriodSummary[EPGROUP][19][NET] + vnPeriodSummary[EPGROUP][19][VAT] + \
				vnPeriodSummary[TPGROUP][1][NET] + vnPeriodSummary[TPGROUP][1][VAT] + \
				vnPeriodSummary[TPGROUP][2][NET] + vnPeriodSummary[TPGROUP][2][VAT] + \
				vnPeriodSummary[TPGROUP][3][NET] + vnPeriodSummary[TPGROUP][3][VAT] + \
				vnPeriodSummary[TPGROUP][4][NET] + vnPeriodSummary[TPGROUP][4][VAT] + \
				vnPeriodSummary[TPGROUP][5][NET] + vnPeriodSummary[TPGROUP][5][VAT] + \
				vnPeriodSummary[TPGROUP][6][NET] + vnPeriodSummary[TPGROUP][6][VAT] + \
				vnPeriodSummary[TPGROUP][7][NET] + vnPeriodSummary[TPGROUP][7][VAT] + \
				vnPeriodSummary[TPGROUP][8][NET] + vnPeriodSummary[TPGROUP][8][VAT] + \
				vnPeriodSummary[TPGROUP][9][NET] + vnPeriodSummary[TPGROUP][9][VAT] + \
				vnPeriodSummary[TPGROUP][10][NET] + vnPeriodSummary[TPGROUP][10][VAT] + \
				vnPeriodSummary[TPGROUP][11][NET] + vnPeriodSummary[TPGROUP][11][VAT] + \
				vnPeriodSummary[TPGROUP][12][NET] + vnPeriodSummary[TPGROUP][12][VAT] + \
				vnPeriodSummary[TPGROUP][13][NET] + vnPeriodSummary[TPGROUP][13][VAT] + \
				vnPeriodSummary[TPGROUP][14][NET] + vnPeriodSummary[TPGROUP][14][VAT] + \
				vnPeriodSummary[TPGROUP][15][NET] + vnPeriodSummary[TPGROUP][15][VAT] + \
				vnPeriodSummary[TPGROUP][16][NET] + vnPeriodSummary[TPGROUP][16][VAT] + \
				vnPeriodSummary[TPGROUP][17][NET] + vnPeriodSummary[TPGROUP][17][VAT] + \
				vnPeriodSummary[TPGROUP][18][NET] + vnPeriodSummary[TPGROUP][18][VAT] + \
				vnPeriodSummary[TPGROUP][19][NET] + vnPeriodSummary[TPGROUP][19][VAT])
				
				if Abs(vnDifference) >= 0.01 or vlIncludeAll = true then
				
					d+=1
					
					if (Abs(vnDifference) = 0.01, 0.02) then
						e+=1
						|Added - GK - 21-12-2016 - Deal with the odd 1p and 2p here...
						switch vcPennyAllocation
							case  "GPNET"
								|Look for most recent period to age...
								for z = 19 to 1 step - 1
									if vnPeriodSummary[GPGROUP][z][NET] <> 0 then
										vnPeriodSummary[GPGROUP][z][NET] += vnDifference
										vcPennyPeriod = z
										exit for
									end if
								next z
								|Unable to age so post to M0...
								if vcPennyPeriod = "" then
									vnPeriodSummary[GPGROUP][1][NET] += vnDifference
									vcPennyPeriod = 0
								end if
							case  "GPVAT"
								|Look for most recent period to age...
								for z = 19 to 1 step - 1
									if vnPeriodSummary[GPGROUP][z][VAT] <> 0 then
										vnPeriodSummary[GPGROUP][z][VAT] += vnDifference
										vcPennyPeriod = z
										exit for
									end if
								next z
								|Unable to age so post to M0...
								if vcPennyPeriod = "" then
									vnPeriodSummary[GPGROUP][1][VAT] += vnDifference
									vcPennyPeriod = 0
								end if
							case  "EPNET"
								|Look for most recent period to age...
								for z = 19 to 1 step - 1
									if vnPeriodSummary[EPGROUP][z][NET] <> 0 then
										vnPeriodSummary[EPGROUP][z][NET] += vnDifference
										vcPennyPeriod = z
										exit for
									end if
								next z
								|Unable to age so post to M0...
								if vcPennyPeriod = "" then
									vnPeriodSummary[EPGROUP][1][NET] += vnDifference
									vcPennyPeriod = 0
								end if
							case  "EPVAT"
								|Look for most recent period to age...
								for z = 19 to 1 step - 1
									if vnPeriodSummary[EPGROUP][z][VAT] <> 0 then
										vnPeriodSummary[EPGROUP][z][VAT] += vnDifference
										vcPennyPeriod = z
										exit for
									end if
								next z
								|Unable to age so post to M0...
								if vcPennyPeriod = "" then
									vnPeriodSummary[EPGROUP][1][VAT] += vnDifference
									vcPennyPeriod = 0
								end if
							case  "TPNET"
								|Look for most recent period to age...
								for z = 19 to 1 step - 1
									if vnPeriodSummary[TPGROUP][z][NET] <> 0 then
										vnPeriodSummary[TPGROUP][z][NET] += vnDifference
										vcPennyPeriod = z
										exit for
									end if
								next z
								|Unable to age so post to M0...
								if vcPennyPeriod = "" then
									vnPeriodSummary[TPGROUP][1][NET] += vnDifference
									vcPennyPeriod = 0
								end if
							case  "TPVAT"
								|Look for most recent period to age...
								for z = 19 to 1 step - 1
									if vnPeriodSummary[TPGROUP][z][VAT] <> 0 then
										vnPeriodSummary[TPGROUP][z][VAT] += vnDifference
										vcPennyPeriod = z
										exit for
									end if
								next z
								|Unable to age so post to M0...
								if vcPennyPeriod = "" then
									vnPeriodSummary[TPGROUP][1][VAT] += vnDifference
									vcPennyPeriod = 0
								end if
							default
								|Post to TP Group M0...
								vnPeriodSummary[TPGROUP][1][NET] += vnDifference
								vcPennyPeriod = 0
						end switch
					end if

					fileprint hnd[4], vcTemp[1], vcTemp[3], vcTemp[4], vcTemp[5], vcTemp[6], \
					vnPeriodSummary[GPGROUP][1][NET], vnPeriodSummary[GPGROUP][1][VAT], \
					vnPeriodSummary[GPGROUP][2][NET], vnPeriodSummary[GPGROUP][2][VAT], \
					vnPeriodSummary[GPGROUP][3][NET], vnPeriodSummary[GPGROUP][3][VAT], \
					vnPeriodSummary[GPGROUP][4][NET], vnPeriodSummary[GPGROUP][4][VAT], \
					vnPeriodSummary[GPGROUP][5][NET], vnPeriodSummary[GPGROUP][5][VAT], \
					vnPeriodSummary[GPGROUP][6][NET], vnPeriodSummary[GPGROUP][6][VAT], \
					vnPeriodSummary[GPGROUP][7][NET], vnPeriodSummary[GPGROUP][7][VAT], \
					vnPeriodSummary[GPGROUP][8][NET], vnPeriodSummary[GPGROUP][8][VAT], \
					vnPeriodSummary[GPGROUP][9][NET], vnPeriodSummary[GPGROUP][9][VAT], \
					vnPeriodSummary[GPGROUP][10][NET], vnPeriodSummary[GPGROUP][10][VAT], \
					vnPeriodSummary[GPGROUP][11][NET], vnPeriodSummary[GPGROUP][11][VAT], \
					vnPeriodSummary[GPGROUP][12][NET], vnPeriodSummary[GPGROUP][12][VAT], \
					vnPeriodSummary[GPGROUP][13][NET], vnPeriodSummary[GPGROUP][13][VAT], \
					vnPeriodSummary[GPGROUP][14][NET], vnPeriodSummary[GPGROUP][14][VAT], \
					vnPeriodSummary[GPGROUP][15][NET], vnPeriodSummary[GPGROUP][15][VAT], \
					vnPeriodSummary[GPGROUP][16][NET], vnPeriodSummary[GPGROUP][16][VAT], \
					vnPeriodSummary[GPGROUP][17][NET], vnPeriodSummary[GPGROUP][17][VAT], \
					vnPeriodSummary[GPGROUP][18][NET], vnPeriodSummary[GPGROUP][18][VAT], \
					vnPeriodSummary[GPGROUP][19][NET], vnPeriodSummary[GPGROUP][19][VAT], \
					vnPeriodSummary[EPGROUP][1][NET], vnPeriodSummary[EPGROUP][1][VAT], \
					vnPeriodSummary[EPGROUP][2][NET], vnPeriodSummary[EPGROUP][2][VAT], \
					vnPeriodSummary[EPGROUP][3][NET], vnPeriodSummary[EPGROUP][3][VAT], \
					vnPeriodSummary[EPGROUP][4][NET], vnPeriodSummary[EPGROUP][4][VAT], \
					vnPeriodSummary[EPGROUP][5][NET], vnPeriodSummary[EPGROUP][5][VAT], \
					vnPeriodSummary[EPGROUP][6][NET], vnPeriodSummary[EPGROUP][6][VAT], \
					vnPeriodSummary[EPGROUP][7][NET], vnPeriodSummary[EPGROUP][7][VAT], \
					vnPeriodSummary[EPGROUP][8][NET], vnPeriodSummary[EPGROUP][8][VAT], \
					vnPeriodSummary[EPGROUP][9][NET], vnPeriodSummary[EPGROUP][9][VAT], \
					vnPeriodSummary[EPGROUP][10][NET], vnPeriodSummary[EPGROUP][10][VAT], \
					vnPeriodSummary[EPGROUP][11][NET], vnPeriodSummary[EPGROUP][11][VAT], \
					vnPeriodSummary[EPGROUP][12][NET], vnPeriodSummary[EPGROUP][12][VAT], \
					vnPeriodSummary[EPGROUP][13][NET], vnPeriodSummary[EPGROUP][13][VAT], \
					vnPeriodSummary[EPGROUP][14][NET], vnPeriodSummary[EPGROUP][14][VAT], \
					vnPeriodSummary[EPGROUP][15][NET], vnPeriodSummary[EPGROUP][15][VAT], \
					vnPeriodSummary[EPGROUP][16][NET], vnPeriodSummary[EPGROUP][16][VAT], \
					vnPeriodSummary[EPGROUP][17][NET], vnPeriodSummary[EPGROUP][17][VAT], \
					vnPeriodSummary[EPGROUP][18][NET], vnPeriodSummary[EPGROUP][18][VAT], \
					vnPeriodSummary[EPGROUP][19][NET], vnPeriodSummary[EPGROUP][19][VAT], \
					vnPeriodSummary[TPGROUP][1][NET], vnPeriodSummary[TPGROUP][1][VAT], \
					vnPeriodSummary[TPGROUP][2][NET], vnPeriodSummary[TPGROUP][2][VAT], \
					vnPeriodSummary[TPGROUP][3][NET], vnPeriodSummary[TPGROUP][3][VAT], \
					vnPeriodSummary[TPGROUP][4][NET], vnPeriodSummary[TPGROUP][4][VAT], \
					vnPeriodSummary[TPGROUP][5][NET], vnPeriodSummary[TPGROUP][5][VAT], \
					vnPeriodSummary[TPGROUP][6][NET], vnPeriodSummary[TPGROUP][6][VAT], \
					vnPeriodSummary[TPGROUP][7][NET], vnPeriodSummary[TPGROUP][7][VAT], \
					vnPeriodSummary[TPGROUP][8][NET], vnPeriodSummary[TPGROUP][8][VAT], \
					vnPeriodSummary[TPGROUP][9][NET], vnPeriodSummary[TPGROUP][9][VAT], \
					vnPeriodSummary[TPGROUP][10][NET], vnPeriodSummary[TPGROUP][10][VAT], \
					vnPeriodSummary[TPGROUP][11][NET], vnPeriodSummary[TPGROUP][11][VAT], \
					vnPeriodSummary[TPGROUP][12][NET], vnPeriodSummary[TPGROUP][12][VAT], \
					vnPeriodSummary[TPGROUP][13][NET], vnPeriodSummary[TPGROUP][13][VAT], \
					vnPeriodSummary[TPGROUP][14][NET], vnPeriodSummary[TPGROUP][14][VAT], \
					vnPeriodSummary[TPGROUP][15][NET], vnPeriodSummary[TPGROUP][15][VAT], \
					vnPeriodSummary[TPGROUP][16][NET], vnPeriodSummary[TPGROUP][16][VAT], \
					vnPeriodSummary[TPGROUP][17][NET], vnPeriodSummary[TPGROUP][17][VAT], \
					vnPeriodSummary[TPGROUP][18][NET], vnPeriodSummary[TPGROUP][18][VAT], \
					vnPeriodSummary[TPGROUP][19][NET], vnPeriodSummary[TPGROUP][19][VAT], \
					vnDifference, \
					vcPennyPeriod, vcPennyAllocation
					
				end if
			
			end if


			|*
			
			if vlAged[GPGROUP] = true then
			
				fileprint hnd[4], vcTemp[1], "GP", \
				vnPeriodSummary[GPGROUP][1][NET], vnPeriodSummary[GPGROUP][1][VAT], \
				vnPeriodSummary[GPGROUP][2][NET], vnPeriodSummary[GPGROUP][2][VAT], \
				vnPeriodSummary[GPGROUP][3][NET], vnPeriodSummary[GPGROUP][3][VAT], \
				vnPeriodSummary[GPGROUP][4][NET], vnPeriodSummary[GPGROUP][4][VAT], \
				vnPeriodSummary[GPGROUP][5][NET], vnPeriodSummary[GPGROUP][5][VAT], \
				vnPeriodSummary[GPGROUP][6][NET], vnPeriodSummary[GPGROUP][6][VAT], \
				vnPeriodSummary[GPGROUP][7][NET], vnPeriodSummary[GPGROUP][7][VAT], \
				vnPeriodSummary[GPGROUP][8][NET], vnPeriodSummary[GPGROUP][8][VAT], \
				vnPeriodSummary[GPGROUP][9][NET], vnPeriodSummary[GPGROUP][9][VAT], \
				vnPeriodSummary[GPGROUP][10][NET], vnPeriodSummary[GPGROUP][10][VAT], \
				vnPeriodSummary[GPGROUP][11][NET], vnPeriodSummary[GPGROUP][11][VAT], \
				vnPeriodSummary[GPGROUP][12][NET], vnPeriodSummary[GPGROUP][12][VAT], \
				vnPeriodSummary[GPGROUP][13][NET], vnPeriodSummary[GPGROUP][13][VAT], \
				vnPeriodSummary[GPGROUP][14][NET], vnPeriodSummary[GPGROUP][14][VAT], \
				vnPeriodSummary[GPGROUP][15][NET], vnPeriodSummary[GPGROUP][15][VAT], \
				vnPeriodSummary[GPGROUP][16][NET], vnPeriodSummary[GPGROUP][16][VAT], \
				vnPeriodSummary[GPGROUP][17][NET], vnPeriodSummary[GPGROUP][17][VAT], \
				vnPeriodSummary[GPGROUP][18][NET], vnPeriodSummary[GPGROUP][18][VAT], \
				vnPeriodSummary[GPGROUP][19][NET], vnPeriodSummary[GPGROUP][19][VAT]
				
			end if

			|********************************************************************************************|


			if vlAged[EPGROUP] = true then
			
				fileprint hnd[4], vcTemp[1], "EP", \
				vnPeriodSummary[EPGROUP][1][NET], vnPeriodSummary[EPGROUP][1][VAT], \
				vnPeriodSummary[EPGROUP][2][NET], vnPeriodSummary[EPGROUP][2][VAT], \
				vnPeriodSummary[EPGROUP][3][NET], vnPeriodSummary[EPGROUP][3][VAT], \
				vnPeriodSummary[EPGROUP][4][NET], vnPeriodSummary[EPGROUP][4][VAT], \
				vnPeriodSummary[EPGROUP][5][NET], vnPeriodSummary[EPGROUP][5][VAT], \
				vnPeriodSummary[EPGROUP][6][NET], vnPeriodSummary[EPGROUP][6][VAT], \
				vnPeriodSummary[EPGROUP][7][NET], vnPeriodSummary[EPGROUP][7][VAT], \
				vnPeriodSummary[EPGROUP][8][NET], vnPeriodSummary[EPGROUP][8][VAT], \
				vnPeriodSummary[EPGROUP][9][NET], vnPeriodSummary[EPGROUP][9][VAT], \
				vnPeriodSummary[EPGROUP][10][NET], vnPeriodSummary[EPGROUP][10][VAT], \
				vnPeriodSummary[EPGROUP][11][NET], vnPeriodSummary[EPGROUP][11][VAT], \
				vnPeriodSummary[EPGROUP][12][NET], vnPeriodSummary[EPGROUP][12][VAT], \
				vnPeriodSummary[EPGROUP][13][NET], vnPeriodSummary[EPGROUP][13][VAT], \
				vnPeriodSummary[EPGROUP][14][NET], vnPeriodSummary[EPGROUP][14][VAT], \
				vnPeriodSummary[EPGROUP][15][NET], vnPeriodSummary[EPGROUP][15][VAT], \
				vnPeriodSummary[EPGROUP][16][NET], vnPeriodSummary[EPGROUP][16][VAT], \
				vnPeriodSummary[EPGROUP][17][NET], vnPeriodSummary[EPGROUP][17][VAT], \
				vnPeriodSummary[EPGROUP][18][NET], vnPeriodSummary[EPGROUP][18][VAT], \
				vnPeriodSummary[EPGROUP][19][NET], vnPeriodSummary[EPGROUP][19][VAT]
				
			end if

			|********************************************************************************************|

			if vlAged[TPGROUP] = true then
			
				fileprint hnd[4], vcTemp[1], "TP", \
				vnPeriodSummary[TPGROUP][1][NET], vnPeriodSummary[TPGROUP][1][VAT], \
				vnPeriodSummary[TPGROUP][2][NET], vnPeriodSummary[TPGROUP][2][VAT], \
				vnPeriodSummary[TPGROUP][3][NET], vnPeriodSummary[TPGROUP][3][VAT], \
				vnPeriodSummary[TPGROUP][4][NET], vnPeriodSummary[TPGROUP][4][VAT], \
				vnPeriodSummary[TPGROUP][5][NET], vnPeriodSummary[TPGROUP][5][VAT], \
				vnPeriodSummary[TPGROUP][6][NET], vnPeriodSummary[TPGROUP][6][VAT], \
				vnPeriodSummary[TPGROUP][7][NET], vnPeriodSummary[TPGROUP][7][VAT], \
				vnPeriodSummary[TPGROUP][8][NET], vnPeriodSummary[TPGROUP][8][VAT], \
				vnPeriodSummary[TPGROUP][9][NET], vnPeriodSummary[TPGROUP][9][VAT], \
				vnPeriodSummary[TPGROUP][10][NET], vnPeriodSummary[TPGROUP][10][VAT], \
				vnPeriodSummary[TPGROUP][11][NET], vnPeriodSummary[TPGROUP][11][VAT], \
				vnPeriodSummary[TPGROUP][12][NET], vnPeriodSummary[TPGROUP][12][VAT], \
				vnPeriodSummary[TPGROUP][13][NET], vnPeriodSummary[TPGROUP][13][VAT], \
				vnPeriodSummary[TPGROUP][14][NET], vnPeriodSummary[TPGROUP][14][VAT], \
				vnPeriodSummary[TPGROUP][15][NET], vnPeriodSummary[TPGROUP][15][VAT], \
				vnPeriodSummary[TPGROUP][16][NET], vnPeriodSummary[TPGROUP][16][VAT], \
				vnPeriodSummary[TPGROUP][17][NET], vnPeriodSummary[TPGROUP][17][VAT], \
				vnPeriodSummary[TPGROUP][18][NET], vnPeriodSummary[TPGROUP][18][VAT], \
				vnPeriodSummary[TPGROUP][19][NET], vnPeriodSummary[TPGROUP][19][VAT]
				
			end if
			
			*|

			|********************************************************************************************|

			if vcAccountsToProcesss = "ALL" then
				if a mod 1000 = 0 then
					ppMessage "Please wait - Processing Ledger Items for " & sAccount & "... " & \
					"\n" & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e & " ... " & f, 0
				end if
			else
				ppMessage "Please wait - Processing Ledger Items for " & sAccount & "... " & \
				"\n" & a & " ... " & b & " ... " & c & " ... " & d & " ... " & e & " ... " & f, 0
			end if

			NextRecord
		end while

	end subtable


end procedure

|********************************************************************************************|
