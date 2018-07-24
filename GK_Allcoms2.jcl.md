|***********************************************************************************************************************************|


|***********************************************************************

Created by:		Gary Kaufman
Date Created:	05-03-2018
Date modified:	05-03-2018
Request ID:		MOB-224
Requested by:	Gary Kaufman
Notes:			2:30pm Processes : Mobiles Simulation...

***********************************************************************|

string vcAccount

DEFINE FILEDATE Right(Today,4) & Mid(Today,4,2) & Left(Today,2)
DEFINE FILETIME Left(Now, 2) & Mid(Now, 4, 2) & Mid(Now, 7, 2)

DEFINE LOC "\\It-nas001\share\billdata\gk\"

ppMethodInit

EnableInput 1,1,0
FileCloseAll
PrintDevice ""
ppMessage "", 0


|***********************************************************************************************************************************|

PopupSize ,,40
PopupTitle "Enter account number"
vcAccount = Input("Please enter account number for comment processing: ")
if vcAccount = "" then
	PopupSize ,,40
	PopupTitle "Error: " & vcAccount
	Alert "Account not found!!!", vcAccount
	exit method
end if

|***********************************************************************************************************************************|

subtable Connect
	SetIndex xgCnxAccountNo
	FindRecord eq, vcAccount
	if SysError = 0 and CnxAccountNo = vcAccount then
		subtable CnxMobil
			BlankIndex qgcnxmp2b
			SetIndex xcCnxMobCLI
			FirstRecord
			while SysError = 0
				if CnxMobDateToBill = '' and CnxMobDateOrder <> '' and UpperCase(Left(CnxMobPackageNo, 1)) <> "C" and  CnxMobDateEntrd > (Today-90) then
					MarkIndex qgcnxmp2b
				end if
				NextRecord
			end while
		end subtable
	end if
end subtable

|***********************************************************************************************************************************|

lpTransferServices "Mobile", LOC & "cnxmp2b.mrg", qgcnxmp2b, "cnxmp2b", "cnxmp2b"    |YLthis and next both use qgcnxmp2b which is from query, could be a problem in updating
|lpTransferServices "Mobile", "\\cypher\billdata\bill\dataout\cnxmp2b.mrg", qgcnxmp2b, "cnxmp2b", "cnxmp2b"    |YLthis and next both use qgcnxmp2b which is from query, could be a problem in updating

|***********************************************************************************************************************************|

	subtable CnxMobil
		SetIndex qgcnxmp2b
		FirstRecord
		while SysError = 0
			if CnxMobDateToMPC <> '' then				
				|YL-13/08/2014  this would cause a problem for porting if data upated after query index set
				if CnxMobPort And Lookup(CLIMinTermEnd, CnxMobCLI, xgCLINumber) = '' And Lookup(CLIContractTerm, CnxMobCLI, xgCLINumber) = 24 then   |(CnxMobIEMI  contains "SIMP") =0  then
					ppSendEQMail "Bill","gkaufman@utilitywarehouse.co.uk","","","ALERT porting during allcoms2 - enxMobil set DatetoBill " & CnxAccountNo &"   " & CnxMobIEMI  , \
						"CLI " & CnxMobCLI & "   IMEI " & CnxMobIEMI & " Sim " & CnxMobSIM & Chr(13) & Chr(10) & "CnxMobPort= " & CnxMobPort   &  "   Package " & CnxMobPackageNo  \
						& "  entered = " & CnxMobDateEntrd & "   order = " & CnxMobDateOrder & "  DateToBill= " & CnxMobDateToBill, "",""				
				end if
			
				CnxMobDateToBill = Today  
				ReplaceRecord
				
				
			|Ref: 18170 YL-23/01/2014 CnxMobDateToBill should be set if not porting
			|YL-20/11/2014 modified it
			elseif Not CnxMobPort  And CnxMobDateToMPC = '' then ||and CnxMobDateToBill = '' then
			
				if  CnxMobDateOrder <= Today   And CnxMobDateToBill = ''  then |PUBLISH:20337  YL-13/01/2015 
					if Lookup(CLINumber,CnxMobCLI,xgCLINumber) = CnxMobCLI then  |PUBLISH:20224 YL-22/12/2014 export and import might fail.
						CnxMobDateToBill = Today
						ReplaceRecord
					else
						ppSendEQMail "Bill","gkaufman@utilitywarehouse.co.uk","","","allcoms2 - enxMobil CLI not found " & CnxAccountNo , \
							"CLI " & CnxMobCLI & "  entered = " & CnxMobDateEntrd & "   order = " & CnxMobDateOrder, "",""					
					end if								
				else
				end if 						
			else  
			end if
			if CnxMobDatePrePay = '' then
				CnxMobDatePrePay = Today
				ReplaceRecord
			end if
			NextRecord
		end while
	end subtable

|***********************************************************************************************************************************|

Procedure lpTransferServices String sService, String sFile, Index idx, String sExport, String sImport
	
	ppMessage "Processing "& sService &" Connections ...", 0
	
	SysConfirm		= false
	
	|Modified - GK - 22-09-2008 - Task Ref: 06417 & 06349...
	if sExport <> "" then
		SetExecuteIndex Idx
		SysFilename = sFile
		Execute Export sExport
	end if
	if sImport <> "" then
		SysFilename = sFile
		Execute Import sImport
	end if
EndProcedure

|***********************************************************************************************************************************|
