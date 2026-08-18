Public Interface IPMSService
    Function newLogin(ByRef userContext As UserContext) As String
    Function reLogin(ByRef userContext As UserContext) As String
    Function reNew(ByRef userContext As UserContext) As String
    Function logOut(ByRef userContext As UserContext) As String
    Function upGrade(ByRef userContext As UserContext) As String
    Function doAuth(ByRef userContext As UserContext) As Boolean
    Function getBalaceInet(ByRef userContext As UserContext) As Long
    Function doAuthGetCred(ByRef userContext As UserContext) As String
End Interface

Public Class PMSServiceFatory
    Private Shared PMSServiceFacInst As PMSServiceFatory

    Private Sub New()

    End Sub

    Public Shared Function getInstance() As PMSServiceFatory
        If PMSServiceFacInst Is Nothing Then PMSServiceFacInst = New PMSServiceFatory
        Return PMSServiceFacInst
    End Function

    Public Function getPMSService(ByVal pmsName As PMSNAMES, ByVal pmsVersion As String) As IPMSService
        Select Case pmsName

            Case PMSNAMES.FIDELIO
                Select Case UCase(pmsVersion)

                    Case "2.1"
                        ' Return New FidelioPMS_TICV200  'FIDELIO-SMS Web, TAJ TIC 

                    Case "2.3.2"
                        Return New FidelioPMSServiceV232
                    Case "2.3.2A"
                        Return New FidelioPMSServiceV232A
                    Case "2.3.2B"
                        Return New FidelioPMSServiceV232B
                    Case "2.3.2C"
                        Return New FidelioPMSServiceV239   'FIDELIO-SMS Web IF
                    Case "2.3.2D"
                        Return New FidelioPMSServiceV232D  'First Time complementary Access
                    Case "2.3.2E"
                        Return New FidelioPMSServiceV232E  'One time only Free acces for per day, guest can choose at any time
                    Case "2.3.3"
                        Return New FidelioPMSServiceV233   'Added Bandwidth capping ,support "processtable" for double click

                    Case "2.3.3A"
                        Return New FidelioPMSServiceV233A  'Added Bandwidth capping, Not support "processtable" for double click in PMS Class"
                    Case "2.3.3A1"
                        Return New FidelioPMSServiceV233A  'Added Bandwidth capping,  (Device Limitation)
                    Case "2.3.3A2"
                        Return New FidelioPMSServiceV233A  'Added Bandwidth capping,  (MAC Limitation)

                    Case "2.3.7"
                        Return New FidelioPMSServiceV237   'Vlanbased(get the guestname from Msensesrv)
                    Case "2.3.8"
                        Return New FidelioPMSServiceV238   'Vlanbased(get the guestname from Msensesrv) and Perday amount restiction
                    Case "2.3.9"
                        Return New FidelioPMSServiceV239   'FIDELIO-SMS Web IF 
                    Case "2.3.9.1"
                        Return New FidelioPMSServiceV239   'FIDELIO-SMS Web IF with Device Limitation
                    Case "2.3.9.2"
                        Return New FidelioPMSServiceV2392  'FIDELIO-SMS Web IF with Only one device allow
                    Case "2.3.9.3"
                        Return New FidelioPMSServiceV239   'FIDELIO-SMS Web IF with, one room number allow 2 MAC(wired mac)
                    Case "2.3.9.4"
                        Return New FidelioPMSServiceV2394  'FIDELIO-SMS Web IF with, first 20 minutes Free access
                    Case "2.3.9.5"
                        Return New FidelioPMSServiceV2395  'FIDELIO-SMS Web IF with, Display the FREE Plans for Free room guest
                    Case "2.3.9.6"
                        Return New FidelioPMSServiceV2396  'FIDELIO-SMS Web IF with, Guest any time can select a free plan
                    Case "2.3.9.6.1"
                        Return New FidelioPMSServiceV2396  'FIDELIO-SMS Web IF with, Guest any time can select a free plan (Device Limitation)
                    Case "2.3.9.6.2"
                        Return New FidelioPMSServiceV2396  'FIDELIO-SMS Web IF with, Guest any time can select a free plan (MAC Limitation)

                    Case "3.0"
                        Return New FidelioPMSServiceV30  'FIDELIO-SMS Web IF with, Separate Plan Selection page (Create Secure Login)
                    Case "3.1"
                        Return New FidelioPMSServiceV30  'FIDELIO-SMS Web IF with, Separate Plan Selection page (Device Limitation)
                    Case "3.2"
                        Return New FidelioPMSServiceV30  'FIDELIO-SMS Web IF with, Separate Plan Selection page (MAC Limitation)

                    Case "4"
                        Return New FidelioPMSServiceV40  'FIDELIO-SMS Web IF with, Separate Plan Selection page (Device limitation) -TAJ Hotels
                    Case "4.1"
                        Return New FidelioPMSServiceV40  'FIDELIO-SMS Web IF with, Separate Plan Selection page (MAC limitation) 
                    Case "4.2"
                        Return New FidelioPMSServiceV40  'FIDELIO-SMS Web IF with, Separate Plan Selection page 

                    Case "5"
                        Return New FidelioPMSServiceV50  'FIDELIO-SMS Web IF with, Separate Plan Selection page (Device limitation) - Taj WellingtonMews

                    Case "6"
                        Return New FidelioPMS_006        'FIDELIO-SMS Web IF with,Taj Hotel with StandardPlan and PremiumPlan

                End Select

            Case PMSNAMES.OPERA
                Select Case UCase(pmsVersion)
                    Case "29"
                        Return New OperaPMSPN029
                    Case "29.1"
                        Return New OperaPMSPN0291   'Added Bandwidth capping
                    Case "29.2"
                        Return New OperaPMSPN0292   'Per day 2 hrs complemantary access
                    Case "29.3"
                        Return New OperaPMSPN029    'MAC limitation (It's configuration)
                    Case "29.4"
                        Return New OperaPMSPN029    'Device Limitation (It's configuration)
                    Case "30"
                        Return New OPERAPMSRPN030   'Only one parameter as "Room Number"
                    Case "31"
                        Return New OPERAPMSRLPN031  'RoomNumber and Lastname
                    Case "32"
                        Return New OPERAPMSRLPN032  'RoomNumber and Lastname with Bandwidth capping
                    Case "32.1"
                        Return New OPERAPMSRLPN032  'Added Bandwidth capping (allow 2 MAC for one room number)
                    Case "33"
                        Return New OPERAPMSRLPN032  'OPERAPMSRL, Added Bandwidhth capping and VLAN 
                    Case "34"
                        Return New OPERAPMSRLPN034  'OPERAPMSRL, One device only allow for a credentail

                    Case "4"
                        Return New OPERAPMSRLPN4  'OPERAPMSRL, Support SQL DB(TajV529) -- (PMSPackage)

                End Select

            Case PMSNAMES.UNKNOWN
                Select Case UCase(pmsVersion)
                    Case "1"
                        Return New CouponsV001
                    Case "1.1"
                        Return New CouponsV001 'Per coupon 2 MAC limit(It's configuration)

                    Case "2"
                        Return New CouponsV002 'Added Bandwidth capping
                    Case "2.1"
                        Return New CouponsV002 'Added Bandwidth capping
                    Case "2.2"
                        Return New CouponsV002 'Added Bandwidth capping

                    Case "3"
                        Return New CouponsV003 'Only one MAC for One coupon
                    Case "4"
                        Return New CouponsV004 'Multiple nomadix
                    Case "5"
                        Return New ELINACouponV001  'For Authendication (Elina)
                    Case "5.1"
                        Return New Coupon_CoovaChilliV001  'For Authendication 
                    Case "5.1.1"
                        Return New Coupon_CoovaChilliV001  'For Authendication 
                    Case "6"
                        Return New ELINACouponBILLV001 'For Add to bill, LogDetails Tables 
                    Case "6.1"
                        Return New ELINACouponBILLV001 'For Add to bill, LogDetails Tables- Device Limitation 

                    Case "7"
                        Return New FourIPNETCouponV001 '4IPNET Gateway Coupons
                    Case "7.1.1"
                        Return New FourIPNETCouponV001 '4IPNET Gateway Coupons (4IPNET Gateway) - (Device Limit)
                    Case "7.1.2"
                        Return New FourIPNETCouponV001 '4IPNET Gateway Coupons (4IPNET Gateway) - (MAC Limit)

                    Case "7.1"
                        Return New FourIPNETCouponV002 '4IPNET Gateway Coupons With Bandwidth Capping
                    Case "7.1.3"
                        Return New FourIPNETCouponV002 '4IPNET Gateway Coupons With Bandwidth Capping - (Device Limit)
                    Case "7.1.4"
                        Return New FourIPNETCouponV002 '4IPNET Gateway Coupons With Bandwidth Capping - (MAC Limit)

                    Case "7.2"
                        Return New FourIPNETCouponBillV002  'For Add to bill, LogDetails Tables (4IPNET Gateway) - (Device Limit)
                    Case "7.3"
                        Return New FourIPNETCouponBillV002 'For Add to bill, LogDetails Tables (4IPNET Gateway) - (MAC Limit)
                    Case "7.4"
                        Return New FourIPNETCouponBillV002 'For Add to bill, LogDetails Tables (4IPNET Gateway) 

                    Case "8"
                        Return New CouponsV008 'Aman Hotel Coupons

                    Case "9"
                        Return New CouponV009      ' OZone Coupons Auth (call "Radius Login")  -- SQL Server
                    Case "9.1"
                        Return New CouponV091      ' OZone Coupons Auth(Call "AddMAC") -- SQL Server
                    Case "9.2"
                        Return New CouponV092      ' OZone Coupons Auth(Call "AddMAC") -- MySQL
                    Case "9.3"
                        Return New CouponV093      ' OZone Coupons Auth(call "Radius Login") -- MySQL

                    Case "9.4.1"
                        Return New Coupon_MiADC001  'For Coupon With MiADC - MiFi AP 
                    Case "9.4.2"
                        Return New Coupon_MiADC001  'For Authendication 
                    Case "9.5.1"
                        Return New Coupon_MiADCBill001 'For Add to bill, LogDetails Tables 
                    Case "9.5.2"
                        Return New Coupon_MiADCBill001 'For Add to bill, LogDetails Tables- Device Limitation 
                End Select

            Case PMSNAMES.IDS
                Select Case UCase(pmsVersion)
                    Case "2"
                        Return New IDSPMSV200   'Added Bandwidth capping 
                    Case "2.1"
                        Return New IDSPMSV200   'Added Bandwidth capping with MAC limitation 

                    Case "2.2"
                        Return New IDSPMSV220   'Authentication (RoomNumber" and "LastName")
                    Case "2.2.1"
                        Return New IDSPMSV220   'Authentication (RoomNumber" and "LastName") (MAC limitation)
                    Case "2.2.2"
                        Return New IDSPMSV220   'Authentication (RoomNumber" and "LastName") (If Device limit Reached, Delete First MAC and add New MAC)

                    Case "2.3"
                        Return New IDSPMSV200   'Device Limitation (RN and RegCode)
                    Case "2.3.1"
                        Return New IDSPMSV200   'Device Limitation (RN and RegCode) --> [Upgrade option]

                    Case "2.4"
                        Return New IDSPMSV240   'Device Limitation (LN and RegCode) 
                    Case "2.4.1"
                        Return New IDSPMSV240   'Device Limitation (LN and RegCode) -- MAC Limitation
                    Case "2.4.2"
                        Return New IDSPMSV240   'Device Limitation (LN and RegCode) -- Device Limitation

                    Case "2.4.4"
                        Return New IDSPMSV200   'Fetch the Complemantary status from IDS PMS 
                    Case "3"
                        Return New IDSPMSV300   'Without Bandwidth capping
                    Case "4"
                        Return New IDSPMSV400   'companycode with discount and first 30 min complementary
                    Case "5"
                        Return New IDSPMSV500   'companycode with discount
                    Case "6"
                        Return New IDSPMSV600   'Added Free access(it is configuration)
                    Case "7"
                        Return New IDSPMSWith4IPNETV1 '4IPNET Gateway IDS PMS

                    Case "7.1"
                        Return New IDSPMSWith4IPNETV2 '4IPNET Gateway IDS PMS With Bandwidth capping
                    Case "7.2"
                        Return New IDSPMSWith4IPNETV2 '4IPNET Gateway IDS PMS With Bandwidth capping (Device Limit)
                    Case "7.3"
                        Return New IDSPMSWith4IPNETV2 '4IPNET Gateway IDS PMS With Bandwidth capping (MAC Limit)

                    Case "7.4"
                        Return New IDSPMSBillWith4IPNETV2 '4IPNET Gateway IDS PMS With Bandwidth capping (For Add to bill, LogDetails Tables)  (Device Limit)
                    Case "7.5"
                        Return New IDSPMSBillWith4IPNETV2 '4IPNET Gateway IDS PMS With Bandwidth capping (For Add to bill, LogDetails Tables) (MAC Limit)
                    Case "7.6"
                        Return New IDSPMSBillWith4IPNETV2 '4IPNET Gateway IDS PMS With Bandwidth capping (For Add to bill, LogDetails Tables)

                    Case "8.1.1"
                        Return New IDSPMSWithMiFiV1 'MiFi AP with IDS PMS
                    Case "8.1.2"
                        Return New IDSPMSWithMiFiV1 'MiFi AP with IDS PMS (Device Limit)
                    Case "8.1.3"
                        Return New IDSPMSWithMiFiV1 'MiFi AP with IDS PMS (MAC Limit)

                    Case "8.2.1"
                        Return New IDSPMSBillWithMiFiV1 'MiFi AP with IDS PMS (For Add to bill, LogDetails Tables)  
                    Case "8.2.2"
                        Return New IDSPMSBillWithMiFiV1 'MiFi AP with IDS PMS (For Add to bill, LogDetails Tables)  (Device Limit)
                    Case "8.2.3"
                        Return New IDSPMSBillWithMiFiV1 'MiFi AP with IDS PMS (For Add to bill, LogDetails Tables)  (MAC Limit)

                End Select

            Case PMSNAMES.CLS
                Select Case UCase(pmsVersion)
                    Case "3"
                        Return New CLSPMSV300

                End Select

            Case PMSNAMES.ELINA
                Select Case UCase(pmsVersion)
                    Case "1"
                        Return New ELINAIDSPMSV100  'For Authendication (Elina),For IDS PMS
                    Case "2"
                        Return New ELINAIDSPMSBILLV100 'For Add to bill, LogDetails Tables (Elina) For IDS PMS
                    Case "3"
                        Return New ElinaFidelioPMSV200  'For Authendication (Elina) For AMADEUS PMS
                    Case "4"
                        Return New ElinaFidelioPMSBillV200 'For Add to bill, LogDetails Tables (Elina) For AMADEUS PMS
                End Select

            Case PMSNAMES.WINHMS
                Select Case UCase(pmsVersion)
                    Case "1.0.0"
                        Return New WINHMSV1
                    Case "2.0.0"
                        Return New WINHMSV2 'Added Bandwidth capping
                    Case "2.1.1"
                        Return New WINHMSV2 'Added Bandwidth capping (Device limitation)
                    Case "2.1.2"
                        Return New WINHMSV2 'Added Bandwidth capping (MAC limitation)
                    Case "3.0.0"
                        Return New WINHMSV3 'Per day 2 hrs complemantary access And'Added Bandwidth capping
                End Select

            Case PMSNAMES.FIAS
                Select Case UCase(pmsVersion)
                    Case "1"
                        Return New FIASPMSV001 'FIAS Interface
                    Case "1.1"
                        Return New FIASPMSV001 'Device Limitation (It's configuration)
                    Case "1.2"
                        Return New FIASPMSV001 'MAC Limitation (It's configuration)
                    Case "2"
                        Return New FIASPMSV002 '1=STANDARD,2=DELUXE PLANS,3=PREMIUM PLANS (Device Limitation with First 30 min Free)
                    Case "3"
                        Return New FIASPMSV003 'Device Limitation With FreeAccess based on PCR and NonPCR(PackageCode)
                    Case "4"
                        Return New FIASPMSV004 'Per day 2 hrs complemantary access
                    Case "4.1"
                        Return New FIASPMSV004 'Same as "Version4" and added Device Limitation
                    Case "4.2"
                        Return New FIASPMSV004 'Same as "Version4" and added MAC Limitation
                    Case "5"
                        Return New FIASPMSV005 'FIAS Interface, Guest any time can select a free plan on a same day
                    Case "5.1"
                        Return New FIASPMSV005 'FIAS Interface, Guest any time can select a free plan on a same day, 'Device Limitation (It's configuration)
                    Case "5.2"
                        Return New FIASPMSV005 'FIAS Interface, Guest any time can select a free plan on a same day, 'MAC Limitation (It's configuration)
                    Case "6"
                        Return New FIASPMSV006 'FIAS Interface, Complimentary Get from guest table A0 field
                    Case "6.1"
                        Return New FIASPMSV006 'FIAS Interface, Complimentary Get from guest table A0 field 'Device Limitation (It's configuration)
                    Case "6.2"
                        Return New FIASPMSV006 'FIAS Interface, Complimentary Get from guest table A0 field 'MAC Limitation (It's configuration)
                    Case "7"
                        Return New FIASPMSV700 'FIAS Interface (Taj Hotels)
                    Case "7.1"
                        Return New FIASPMSV710 'FIAS Interface (With DOB Auth)
                    Case "7.2"
                        Return New FIASPMSV720 'FIAS Interface (RN and Reg.Code)
                    Case "8"
                        Return New FIASPMSV008 'FIAS - Multiple language
                    Case "8.1"
                        Return New FIASPMSV008 'FIAS - Multiple language Device Limit
                    Case "8.2"
                        Return New FIASPMSV008 'FIAS - Multiple language MAC Limit

                    Case "9.1.1"
                        Return New FIASPMSWithMiFiV1 'MiFi AP with MI-ADC
                    Case "9.1.2"
                        Return New FIASPMSWithMiFiV1 'MiFi AP with MI-ADC (Device Limit)
                    Case "9.1.3"
                        Return New FIASPMSWithMiFiV1 'MiFi AP with MI-ADC (MAC Limit)

                    Case "9.2.1"
                        Return New FIASPMSBillWithMiFiV1 'MiFi AP with MI-ADC (For Add to bill, LogDetails Tables)  
                    Case "9.2.2"
                        Return New FIASPMSBillWithMiFiV1 'MiFi AP with MI-ADC (For Add to bill, LogDetails Tables)  (Device Limit)
                    Case "9.2.3"
                        Return New FIASPMSBillWithMiFiV1 'MiFi AP with MI-ADC (For Add to bill, LogDetails Tables)  (MAC Limit)

                End Select

            Case PMSNAMES.AMADEUS
                Select Case UCase(pmsVersion)
                    Case "1"
                        Return New AmadeusPMSV001           'AMEDEUS Interface
                    Case "1.1"
                        Return New AmadeusPMSV001           'Device Limitation (It's configuration)
                    Case "2.1"
                        ' Return New AmadeusPMS_TICV200     'TIC Login with Device Limitation (It's configuration)
                    Case "3"
                        Return New AmadeusPMSV300           'Amadeus PMS Web IF, Taj Hotel with StandardPlan and PremiumPlan

                    Case "4.1.1"
                        Return New AMDPMSWithMiFiV1 'MiFi AP with AMADEUS PMS
                    Case "4.1.2"
                        Return New AMDPMSWithMiFiV1 'MiFi AP with AMADEUS PMS (Device Limit)
                    Case "4.1.3"
                        Return New AMDPMSWithMiFiV1 'MiFi AP with AMADEUS PMS (MAC Limit)

                    Case "4.1.4"
                        Return New AMDPMSBillWithMiFiV1 'MiFi AP with AMADEUS PMS (For Add to bill, LogDetails Tables)  
                    Case "4.1.5"
                        Return New AMDPMSBillWithMiFiV1 'MiFi AP with AMADEUS PMS (For Add to bill, LogDetails Tables)  (Device Limit)
                    Case "4.1.6"
                        Return New AMDPMSBillWithMiFiV1 'MiFi AP with AMADEUS PMS (For Add to bill, LogDetails Tables)  (MAC Limit)

                End Select

            Case PMSNAMES.ADS
                Select Case UCase(pmsVersion)
                    Case "1"
                        Return New AdsHimsV100  'Doctor and Staff Auth
                    Case "2"
                        Return New AdsHimsBillV100 'Doctor and Staff (Bill and logdetails)
                    Case "3"
                        '' Return New AdsHimsV300   'Patient Auth
                    Case "4"
                        Return New AdsHimsBillV300 'Patient (Bill, logdetails)
                    Case "5"
                        Return New ADCAuth500      ' Taj Hotels (FIDELIO PMS)
                        'Case "5.1"
                        '    Return New ADCAuth501      ' Taj Hotels (AMADEUS PMS)
                    Case "6"
                        Return New ADCAuth600      ' Ozone Payment Gatway Process (MSSQL)
                    Case "7"
                        Return New ADCAuth700      ' Ozone Payment Gatway Process (MySQL) - (XML)
                    Case "7.1"
                        Return New ADCAuth710      ' Ozone Payment Gatway Process (MySQL) -(Avil Process page)- Auth
                    Case "7.2"
                        Return New ADCBill720      ' Ozone Payment Gatway Process (MySQL) -(Avil Process page)- Bill and Logdetails

                End Select

            Case PMSNAMES.MOBILEAPP
                Select Case UCase(pmsVersion)
                    Case "1"
                        Return New MobileAPP001  'Mobile APP Integration
                    Case "2"
                        Return New MobileAPPBILLV001  'Mobile APP Integration (Bill, logdetails)
                    Case "3"
                        Return New MobileAPP002  'Mobile APP Integration (MySQL)
                    Case "4"
                        Return New MobileAPPBILLV002  'Mobile APP Integration (Bill, logdetails)  (MySQL)
                    Case "5"
                        Return New MobileAPP003  'Mobile APP Integration (SQLServer With XML)
                    Case "6"
                        Return New MobileAPP004  'Mobile APP Integration (MySQL With XML and RadiusLogin)

                End Select

        End Select
    End Function

End Class