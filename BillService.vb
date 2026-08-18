Public Enum PMSBill
    ROOM = 0
    COUPON = 1
    BC = 2
    MACCORNER = 3
    NR = 4
    PATIENT = 30
    PAYMENTGWT = 31
End Enum

Public Class BillService
    Private Shared gtBillServiceInst As BillService

    Private Sub New()
        'Nothing
    End Sub

    Public Shared Function getInstance() As BillService
        If gtBillServiceInst Is Nothing Then gtBillServiceInst = New BillService
        Return gtBillServiceInst
    End Function

    'This Function Used ITC 
    Public Function RaiseBill(ByVal userContext As UserContext, ByVal perDayLimitAmount As Double, Optional ByVal accessStatus As Integer = 0) As Long

        Dim billdate As DateTime = Now
        Dim SQL_query As String
        Dim billId, grCId, planId As String
        Dim planAmount, BillplanAmount, MACAddress, BillAccessType As String
        Dim billtype As Integer
        Dim objDbase As DbaseService
        Dim Max_Billable_Amt As Double
        Dim objPlan As New CPlan
        Dim objSysConfig As New CSysConfig

        Dim RefResultset As Odbc.OdbcDataReader

        If userContext.item("usertype") = EUSERTYPE.ROOM Then
            billtype = userContext.item("billtype")
            BillAccessType = userContext.item("accesstype")

        ElseIf userContext.item("usertype") = EUSERTYPE.COUPON Then
            billtype = PMSBill.COUPON
        End If

        grCId = userContext.item("grcid")
        planId = userContext.selectedPlanId
        MACAddress = userContext.machineId

        If userContext.item("coupontype") Then
            objPlan.getPlaninfo(planId, ECOUPONTYPE.BULKEXTRA)
        Else
            objPlan.getPlaninfo(planId)
        End If

        planAmount = objPlan.planAmount

        BillplanAmount = CalBillAmount(userContext, objPlan, objSysConfig)

        objDbase = DbaseService.getInstance

        SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount,BillAccessType,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & BillplanAmount & ",'" & BillAccessType & "',10)"
        objDbase.insertUpdateDelete(SQL_query)

        SQL_query = "Select billid from bill where (BillGrCId = " & grCId & " And billtype = " & billtype & " And BillMAC = '" & MACAddress & "' And BillTime = '" & billdate & "')"
        RefResultset = objDbase.querySelect(SQL_query)
        If RefResultset.HasRows() = True Then
            billId = RefResultset("billid")
        End If
        RefResultset.Close()
        Return billId

    End Function

    Public Function RaiseBill(ByVal userContext As UserContext, Optional ByVal accessStatus As Integer = 0) As Long

        Dim SQL_query As String


        Try

            Dim remark As String
            Dim caldiscount As Double
            Dim billdate As DateTime = Now

            Dim billId, grCId, planId As String
            Dim planAmount, MACAddress, BillAccessType, BillPostedAmount As String
            Dim billtype As Integer
            Dim objDbase As DbaseService
            Dim vlansetup As String
            Dim MaxAmountReached As Integer

            Dim objPlan As New CPlan
            Dim RefResultset As Odbc.OdbcDataReader

            If userContext.item("usertype") = EUSERTYPE.ROOM Then
                billtype = userContext.item("billtype")
            ElseIf userContext.item("usertype") = EUSERTYPE.BC Then
                billtype = PMSBill.BC
            ElseIf userContext.item("usertype") = EUSERTYPE.COUPON Then
                billtype = PMSBill.COUPON
            ElseIf userContext.item("usertype") = EUSERTYPE.MACCORNER Then
                billtype = PMSBill.MACCORNER
            ElseIf userContext.item("usertype") = EUSERTYPE.NR Then
                billtype = PMSBill.NR
            ElseIf userContext.item("usertype") = EUSERTYPE.PATIENT Then
                billtype = PMSBill.PATIENT
            ElseIf userContext.item("usertype") = EUSERTYPE.PAYMENTGWT Then
                billtype = PMSBill.PAYMENTGWT
            End If


            grCId = userContext.item("grcid")
            planId = userContext.selectedPlanId
            MACAddress = userContext.machineId
            MaxAmountReached = userContext.item("maxamountreached")
            BillAccessType = userContext.item("accesstype")

            Dim objSysConfig As New CSysConfig
            Dim IsMultiLan As String = Trim(objSysConfig.GetConfig("IsMulLanguage"))


            If userContext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                objPlan.getPlaninfo(planId, ECOUPONTYPE.BULKEXTRA)
            Else
                If objPlan.getPlaninfo(planId) = False Then

                    Dim ObjElog As LoggerService
                    ObjElog = LoggerService.gtInstance
                    ObjElog.write2LogFile("EX-getPlaninfo", Now() & " --- Planid is EMPTY --- Userid:" & userContext.userId & vbCrLf)

                    Return "-1"
                End If
            End If

            '---------- START get all the values from web.config file -------- ********* PMSName and Version get from DB
            vlansetup = ConfigurationSettings.AppSettings("VLANSetup")
            '---------- END get all the values from web.config file ---------- ********* PMSName and Version get from DB

            If userContext.pmsType = PMSNAMES.IDS And userContext.pmsVersion = "4" Then

                caldiscount = (objPlan.planAmount * userContext.item("compdiscount") / 100)

                planAmount = objPlan.planAmount - caldiscount

            ElseIf userContext.pmsType = PMSNAMES.IDS And userContext.pmsVersion = "2.4" Then

                If UCase(userContext.item("compstatus")) = "CMP" Then ' If complementary guest, bill amount as ZERO
                    planAmount = objPlan.planAmount
                    BillPostedAmount = "0"
                Else
                    planAmount = objPlan.planAmount
                    BillPostedAmount = objPlan.planAmount
                End If

            ElseIf userContext.pmsType = PMSNAMES.IDS And userContext.pmsVersion = "5" Then

                caldiscount = (objPlan.planAmount * userContext.item("compdiscount") / 100)

                planAmount = objPlan.planAmount
                BillPostedAmount = objPlan.planAmount - caldiscount

            ElseIf userContext.pmsType = PMSNAMES.FIDELIO And userContext.pmsVersion = "2.3.7" And userContext.item("usertype") = EUSERTYPE.ROOM Then
                BillPostedAmount = userContext.item("perdayamount")
                planAmount = objPlan.planAmount

            ElseIf userContext.pmsType = PMSNAMES.FIDELIO And userContext.pmsVersion = "2.3.8" And userContext.item("usertype") = EUSERTYPE.ROOM Then
                BillPostedAmount = userContext.item("perdayamount")
                planAmount = objPlan.planAmount
            Else
                planAmount = objPlan.planAmount
            End If


            objDbase = DbaseService.getInstance

            If userContext.pmsType = PMSNAMES.IDS And userContext.pmsVersion = "4" Then

                remark = userContext.item("compname") & "_" & userContext.item("compdiscount")
                If remark = "_" Then
                    remark = "NA"
                End If
                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, Remark,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ",'" & remark & "',10)"

            ElseIf userContext.pmsType = PMSNAMES.IDS And userContext.pmsVersion = "2.4" Then

                If UCase(userContext.item("compstatus")) = "CMP" Then ' If complementary guest, bill amount as ZERO
                    remark = userContext.item("compstatus")
                Else
                    remark = "NA"
                End If

                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillRemark,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & BillPostedAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", '" & remark & "',10)"

            ElseIf userContext.pmsType = PMSNAMES.IDS And userContext.pmsVersion = "2.2.1" Then

                Dim VlanId As String = userContext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If


                remark = userContext.item("companycode")
                If remark = "_" Then
                    remark = "NA"
                End If

                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillRemarks, BillVlanId,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", '" & remark & "', '" & VlanId & "',10)"
            ElseIf userContext.pmsType = PMSNAMES.IDS And userContext.pmsVersion = "5" Then

                remark = userContext.item("compname") & "_" & userContext.item("compdiscount")
                If remark = "_" Then
                    remark = "NA"
                End If

                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillAccessType, BillRemark,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & BillPostedAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", " & BillAccessType & ", '" & remark & "',10)"

            ElseIf userContext.pmsType = PMSNAMES.IDS And userContext.pmsVersion = "6" Then

                If planAmount = "0" Then
                    remark = "FREE ACCESS"
                Else
                    remark = "NA"
                End If

                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, Remark,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ",'" & remark & "',10)"


            ElseIf ((userContext.pmsType = PMSNAMES.IDS) And (userContext.pmsVersion = "2.3" Or userContext.pmsVersion = "2.2.2")) Or (userContext.pmsType = PMSNAMES.UNKNOWN And userContext.pmsVersion = "2.2") Then

                If UCase(IsMultiLan) = "YES" Then
                    SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ",'" & userContext.item("logintime") & "', '" & MACAddress & "', " & planAmount & ",10)"
                Else
                    SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ",'" & billdate & "', '" & MACAddress & "', " & planAmount & ",10)"
                End If


            ElseIf userContext.pmsType = PMSNAMES.FIAS And userContext.pmsVersion = "2" Then

                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillPlanType,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", " & userContext.item("plantype") & ",10)"

                'ElseIf userContext.pmsType = PMSNAMES.IDS And (userContext.pmsVersion = "7" Or userContext.pmsVersion = "7.1" Or userContext.pmsVersion = "7.2" Or userContext.pmsVersion = "7.3" Or userContext.pmsVersion = "7.4") Then
            ElseIf (userContext.pmsType = PMSNAMES.IDS And (userContext.pmsVersion = "7.4" Or userContext.pmsVersion = "7.5" Or userContext.pmsVersion = "7.6")) Then

                Dim VlanId As String = userContext.item("vlanid")
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                MACAddress = userContext.item("usermac")
                'MACAddress = MACAddress.Replace(":", "")
                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ",10)"

            ElseIf (userContext.pmsType = PMSNAMES.UNKNOWN And (userContext.pmsVersion = "7.1" Or userContext.pmsVersion = "7.2" Or userContext.pmsVersion = "7.3" Or userContext.pmsVersion = "7.4" Or userContext.pmsVersion = "7.5" Or userContext.pmsVersion = "7.6" Or userContext.pmsVersion = "7.1.3")) Then

                Dim VlanId As String = userContext.item("vlanid")
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                MACAddress = userContext.item("usermac")
                'MACAddress = MACAddress.Replace(":", "")
                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ",10)"

            ElseIf userContext.pmsType = PMSNAMES.FIDELIO And userContext.pmsVersion = "2.3.7" And userContext.item("usertype") = EUSERTYPE.ROOM Then

                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount,BillAccessType,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & BillPostedAmount & ", " & BillAccessType & ",10)"

            ElseIf userContext.pmsType = PMSNAMES.FIDELIO And userContext.pmsVersion = "2.3.8" And userContext.item("usertype") = EUSERTYPE.ROOM Then

                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount,BillAccessType, BillRemark,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & BillPostedAmount & ", " & BillAccessType & ", " & MaxAmountReached & ",10)"

            ElseIf userContext.pmsType = PMSNAMES.FIDELIO And userContext.pmsVersion = "2.3.8" And userContext.item("usertype") = EUSERTYPE.COUPON Then

                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount,BillAccessType, BillRemark,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", " & BillAccessType & ", " & MaxAmountReached & ",10)"

            ElseIf userContext.pmsType = PMSNAMES.OPERA And userContext.pmsVersion = "33" Then  '--------- Vlan key stored in bill tbl

                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", " & userContext.item("vlanid") & ",10)"

            ElseIf userContext.pmsType = PMSNAMES.AMADEUS And userContext.pmsVersion = "001" Then '--------- My-SQL With AMADEUS PMS 

                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillPostString,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", '" & userContext.item("billstr") & "',10)"

            ElseIf userContext.pmsType = PMSNAMES.AMADEUS And userContext.pmsVersion = "1.1" Then '--------- Taj Hotels with SQL Server

                '------------ START If LSG Plan -------------
                Dim LSGPlanId As Long = objSysConfig.GetConfig("LongStayPlanId")
                Dim NoofDays As Integer
                If planId = LSGPlanId Then
                    NoofDays = userContext.item("noofdays")
                    planAmount = userContext.item("billamount")
                End If
                '------------ END If LSG Plan -------------
                Dim VlanId As String = userContext.item("vlanid")
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                '----------- START find guest login by FN or LN --------------
                Dim ObjLog As LogInOutService
                ObjLog = LogInOutService.getInstance
                Dim LoginBy As Integer = ObjLog.FindLoginBy(userContext.roomNo, userContext.guestName)
                '----------- START find guest login by FN or LN --------------

                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BilltmpNoofDays, BillVlanId, BillLoginBy,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", " & NoofDays & ", " & VlanId & " , " & LoginBy & ",10)"


            ElseIf userContext.pmsType = PMSNAMES.ELINA Then

                '------------ START If LSG Plan -------------
                Dim LSGPlanId As Long = objSysConfig.GetConfig("LongStayPlanId")
                Dim NoofDays As Integer
                If planId = LSGPlanId Then
                    NoofDays = userContext.item("noofdays")
                    planAmount = userContext.item("billamount")
                End If
                '------------ END If LSG Plan -------------
                Dim VlanId As String = userContext.item("vlanid")
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                '----------- START find guest login by FN or LN --------------
                Dim ObjLog As LogInOutService
                ObjLog = LogInOutService.getInstance
                Dim LoginBy As Integer = ObjLog.FindLoginBy(userContext.roomNo, userContext.guestName)
                '----------- START find guest login by FN or LN --------------

                MACAddress = MACAddress.Replace("-", "")
                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BilltmpNoofDays, BillVlanId, BillLoginBy,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", " & NoofDays & ", '" & VlanId & "', " & LoginBy & ",10)"


            ElseIf (userContext.pmsType = PMSNAMES.ADS And (userContext.pmsVersion = "5" Or userContext.pmsVersion = "5.1")) Then '--------- Taj with SQL Server (ADC)

                '------------ START If LSG Plan -------------

                Dim LSGPlanId As Long = objSysConfig.GetConfig("LongStayPlanId")
                Dim NoofDays As Integer
                If planId = LSGPlanId Then
                    NoofDays = userContext.item("noofdays")
                    planAmount = userContext.item("billamount")
                End If
                '------------ END If LSG Plan -------------


                Dim VlanId As String = userContext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                Dim ExtraDevOfday As String = userContext.item("extradevofday")
                If ExtraDevOfday = "" Or ExtraDevOfday = Nothing Then
                    ExtraDevOfday = "0"
                End If

                '----------- START find guest login by FN or LN --------------
                Dim ObjLog As LogInOutService
                ObjLog = LogInOutService.getInstance
                Dim LoginBy As String = ObjLog.FindLoginBy(userContext.roomNo, userContext.guestName)

                If LoginBy = "" Or LoginBy = Nothing Then
                    LoginBy = "0"
                End If
                '----------- START find guest login by FN or LN --------------
                Dim BillSentStatus As Integer = 10
                If userContext.pmsType = PMSNAMES.ADS Then

                    If userContext.pmsVersion = "5.1" Then
                        BillSentStatus = 10 'Need to send the bill to PMS
                    Else

                        If userContext.item("errorcode") = "15" Then
                            BillSentStatus = 10 'Need to send the bill to PMS
                        Else
                            BillSentStatus = 10 'Bill sent and received acknowledgement.
                        End If
                    End If

                Else
                    BillSentStatus = 10 'Need to send the bill to PMS
                End If

                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BilltmpNoofDays, BillVlanId, BillLoginBy, BillExtraDevOfDay, BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", " & NoofDays & ", " & VlanId & " , " & LoginBy & ", " & ExtraDevOfday & ", " & BillSentStatus & ")"

            ElseIf userContext.pmsType = PMSNAMES.ADS And userContext.pmsVersion = "6" Then

                Dim VlanId As String = userContext.item("vlanid")
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                Dim SelectedPlanId As String = userContext.item("selectplanid")
                If SelectedPlanId = "" Or SelectedPlanId = Nothing Then
                    SelectedPlanId = "0"
                End If


                MACAddress = MACAddress.Replace("-", "")
                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId, BillRemarks,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", '" & VlanId & "', '" & SelectedPlanId & "',10)"


            ElseIf userContext.pmsType = PMSNAMES.ADS Then

                '------------ START If LSG Plan -------------
                Dim LSGPlanId As Long = objSysConfig.GetConfig("LongStayPlanId")
                Dim NoofDays As Integer
                If planId = LSGPlanId Then
                    NoofDays = userContext.item("noofdays")
                    planAmount = userContext.item("billamount")
                End If
                '------------ END If LSG Plan -------------
                Dim VlanId As String = userContext.item("vlanid")
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If


                '----------- START find guest login by FN or LN --------------
                Dim ObjLog As LogInOutService
                ObjLog = LogInOutService.getInstance
                Dim LoginBy As Integer = ObjLog.FindLoginBy(userContext.roomNo, userContext.guestName)
                '----------- START find guest login by FN or LN --------------

                MACAddress = MACAddress.Replace("-", "")
                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BilltmpNoofDays, BillVlanId, BillLoginBy,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", " & NoofDays & ", '" & VlanId & "', " & LoginBy & ",10)"

            ElseIf (userContext.pmsType = PMSNAMES.AMADEUS And userContext.pmsVersion = "2.1") Or (userContext.pmsType = PMSNAMES.FIDELIO And userContext.pmsVersion = "2.1") Then '--------- Taj TIC with SQL Server


                '------------ START If LSG Plan -------------

                Dim LSGPlanId As Long = objSysConfig.GetConfig("LongStayPlanId")
                Dim NoofDays As Integer
                If planId = LSGPlanId Then
                    NoofDays = userContext.item("noofdays")
                    planAmount = userContext.item("billamount")
                End If
                '------------ END If LSG Plan -------------


                Dim VlanId As String = userContext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                Dim ExtraDevOfday As String = userContext.item("extradevofday")
                If ExtraDevOfday = "" Or ExtraDevOfday = Nothing Then
                    ExtraDevOfday = "0"
                End If

                Dim IsClassHotel As String = Trim(objSysConfig.GetConfig("IsClassHotel"))
                Dim LoginBy As String = "0"

                If UCase(IsClassHotel) = "YES" Then
                    LoginBy = userContext.item("loginby")
                Else
                    '----------- START find guest login by FN or LN --------------
                    Dim ObjLog As LogInOutService
                    ObjLog = LogInOutService.getInstance
                    LoginBy = ObjLog.FindLoginBy(userContext.roomNo, userContext.guestName)

                    If LoginBy = "" Or LoginBy = Nothing Then
                        LoginBy = "0"
                    End If
                    '----------- START find guest login by FN or LN --------------
                End If


                If userContext.pmsType = PMSNAMES.FIDELIO And userContext.pmsVersion = "2.1" Then

                    Dim BillSentStatus As Integer = 10
                    If userContext.item("errorcode") = "15" Then
                        BillSentStatus = 10 'Need to send the bill to PMS
                    Else
                        BillSentStatus = 10 'Bill sent and received acknowledgement.
                    End If


                    SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BilltmpNoofDays, BillVlanId, BillLoginBy, BillExtraDevOfDay, BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", " & NoofDays & ", " & VlanId & " , " & LoginBy & ", " & ExtraDevOfday & ", " & BillSentStatus & ")"

                ElseIf UCase(IsClassHotel) = "YES" Then
                    Dim BillSentStatus As Integer = 0
                    SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BilltmpNoofDays, BillVlanId, BillLoginBy, BillExtraDevOfDay, BillSentStatus, BillPostString) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", " & NoofDays & ", " & VlanId & " , " & LoginBy & ", " & ExtraDevOfday & ", " & BillSentStatus & ", '" & userContext.item("billstring") & "')"
                Else
                    SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BilltmpNoofDays, BillVlanId, BillLoginBy, BillExtraDevOfDay,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", " & NoofDays & ", " & VlanId & " , " & LoginBy & ", " & ExtraDevOfday & ",10)"
                End If


            ElseIf ((userContext.pmsType = PMSNAMES.FIDELIO And (userContext.pmsVersion = "4" Or userContext.pmsVersion = "5" Or userContext.pmsVersion = "6")) Or (userContext.pmsType = PMSNAMES.AMADEUS And (userContext.pmsVersion = "3" Or userContext.pmsVersion = "4.1.5" Or userContext.pmsVersion = "4.1.6"))) Then '--------- Taj with SQL Server (Non-TIC)

                '------------ START If LSG Plan -------------

                Dim LSGPlanId As Long = objSysConfig.GetConfig("LongStayPlanId")
                Dim NoofDays As Integer
                If planId = LSGPlanId Then
                    NoofDays = userContext.item("noofdays")
                    planAmount = userContext.item("billamount")
                End If
                '------------ END If LSG Plan -------------


                Dim VlanId As String = userContext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                Dim ExtraDevOfday As String = userContext.item("extradevofday")
                If ExtraDevOfday = "" Or ExtraDevOfday = Nothing Then
                    ExtraDevOfday = "0"
                End If

                '----------- START find guest login by FN or LN --------------
                Dim ObjLog As LogInOutService
                ObjLog = LogInOutService.getInstance
                Dim LoginBy As String = ObjLog.FindLoginBy(userContext.roomNo, userContext.guestName)

                If LoginBy = "" Or LoginBy = Nothing Then
                    LoginBy = "0"
                End If
                '----------- START find guest login by FN or LN --------------
                Dim BillSentStatus As Integer = 10
                If userContext.pmsType = PMSNAMES.FIDELIO Then

                    If userContext.item("errorcode") = "15" Then
                        BillSentStatus = 10 'Need to send the bill to PMS
                    Else
                        BillSentStatus = 10 'Bill sent and received acknowledgement.
                    End If
                Else
                    BillSentStatus = 10 'Need to send the bill to PMS
                End If

                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BilltmpNoofDays, BillVlanId, BillLoginBy, BillExtraDevOfDay, BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", " & NoofDays & ", " & VlanId & " , " & LoginBy & ", " & ExtraDevOfday & ", " & BillSentStatus & ")"


            ElseIf (userContext.pmsType = PMSNAMES.FIAS And (userContext.pmsVersion = "7" Or userContext.pmsVersion = "7.1")) Then '--------- Taj with SQL Server (Non-TIC)


                '------------ START If LSG Plan -------------

                Dim LSGPlanId As Long = objSysConfig.GetConfig("LongStayPlanId")
                Dim NoofDays As Integer
                If planId = LSGPlanId Then
                    NoofDays = userContext.item("noofdays")
                    planAmount = userContext.item("billamount")
                End If
                '------------ END If LSG Plan -------------


                Dim VlanId As String = userContext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                Dim ExtraDevOfday As String = userContext.item("extradevofday")
                If ExtraDevOfday = "" Or ExtraDevOfday = Nothing Then
                    ExtraDevOfday = "0"
                End If

                '----------- START find guest login by FN or LN --------------
                Dim ObjLog As LogInOutService
                ObjLog = LogInOutService.getInstance
                Dim LoginBy As String = ObjLog.FindLoginBy(userContext.roomNo, userContext.guestName)

                If LoginBy = "" Or LoginBy = Nothing Then
                    LoginBy = "0"
                End If
                '----------- START find guest login by FN or LN --------------

                Dim BillSentStatus As Integer = 10
                BillSentStatus = 10 'Need to send the bill to PMS

                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BilltmpNoofDays, BillVlanId, BillLoginBy, BillExtraDevOfDay, BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", " & NoofDays & ", " & VlanId & " , " & LoginBy & ", " & ExtraDevOfday & ", " & BillSentStatus & ")"

            ElseIf (userContext.pmsType = PMSNAMES.FIAS And (userContext.pmsVersion = "9.2.1" Or userContext.pmsVersion = "9.2.2" Or userContext.pmsVersion = "9.2.3")) Then '--------- FIAS With ADC

                '------------ START If LSG Plan -------------
                Dim NoofDays As String = userContext.item("noofdays")
                Dim T_NoofDays As Integer

                If NoofDays = "" Or NoofDays = Nothing Then
                    T_NoofDays = 1
                Else
                    T_NoofDays = CInt(NoofDays)
                End If
                '------------ END If LSG Plan -------------

                Dim VlanId As String = userContext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If


                '----------- START find guest login by FN or LN --------------
                Dim ObjLog As LogInOutService
                ObjLog = LogInOutService.getInstance
                Dim LoginBy As String = ObjLog.FindLoginBy(userContext.roomNo, userContext.guestName)

                If LoginBy = "" Or LoginBy = Nothing Then
                    LoginBy = "0"
                End If
                '----------- START find guest login by FN or LN --------------

                Dim BillSentStatus As Integer = 10
                BillSentStatus = 10 'Need to send the bill to PMS

                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BilltmpNoofDays, BillVlanId, BillLoginBy, BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", " & T_NoofDays & ", " & VlanId & " , " & LoginBy & ", " & BillSentStatus & ")"

            ElseIf (userContext.pmsType = PMSNAMES.OPERA And userContext.pmsVersion = "4") Then '------ [OPERA for Non-Taj hotels SQL DB(DB name as TajV529) ]

                Dim VlanId As String = userContext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                Dim LoginBy As String = "2"

                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId, BillLoginBy) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", " & VlanId & " , " & LoginBy & ")"

            ElseIf userContext.pmsType = PMSNAMES.UNKNOWN Then '--------- SQL Server DB With Coupon Login
                Dim VlanId As String = "0"
                If userContext.pmsVersion = "5" Or userContext.pmsVersion = "5.1" Or userContext.pmsVersion = "5.1.1" Or userContext.pmsVersion = "6" Or userContext.pmsVersion = "6.1" Or userContext.pmsVersion = "9" Or userContext.pmsVersion = "9.1" Then
                    VlanId = userContext.item("vlanid")
                    If VlanId = "" Or VlanId = Nothing Then
                        VlanId = "0"
                    End If
                Else
                    VlanId = userContext.vlanid
                    If VlanId = "" Or VlanId = Nothing Then
                        VlanId = "0"
                    End If
                End If

                Dim IsSupport4IpNet As String = ConfigurationSettings.AppSettings("IsSupport4IpNet") 'This is get VLANSetup from web.config file

                If UCase(IsSupport4IpNet) = "YES" Then

                    MACAddress = userContext.item("usermac")

                    SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", '" & VlanId & "',10)"
                Else
                    If userContext.item("easylogin") = "" Or userContext.item("easylogin") = Nothing Then
                        SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", '" & VlanId & "',10)"
                    Else
                        SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId, BillViaEasyLogin) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", '" & VlanId & "', '" & userContext.item("easylogin") & "')"
                    End If
                End If

              


            ElseIf userContext.pmsType = PMSNAMES.MOBILEAPP And userContext.pmsVersion = "2" Then '--------- Mobile APP Integration
                Dim VlanId As String = "0"
                VlanId = userContext.item("vlanid")

                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If
                'For TEMP Solution Added this Variable  by Raja afater get clerance from Kannan over phone 22-May-2015
                VlanId = "nas01"

                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", '" & VlanId & "',10)"

            ElseIf userContext.pmsType = PMSNAMES.MOBILEAPP And userContext.pmsVersion = "5" Then '--------- Mobile APP Integration with XML
                Dim VlanId As String = "0"
                VlanId = userContext.item("vlanid")

                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", '" & VlanId & "',10)"


            ElseIf (userContext.pmsType = PMSNAMES.FIAS And userContext.pmsVersion = "1.2") Then '--------- FIAS with Vlan Based login

                Dim vlanid As String = userContext.item("vlanid")

                If vlanid = "" Or vlanid = Nothing Then
                    vlanid = "0"
                End If

                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", " & vlanid & ")"

            ElseIf userContext.pmsType = PMSNAMES.FIDELIO Then '--------- FIDELIO 

                Dim BillSentStatus As Integer = 10
                If userContext.item("pmsrcode") = "15" Then
                    BillSentStatus = 10 'Need to send the bill to PMS
                Else
                    BillSentStatus = 10 'Bill sent and received acknowledgement.
                End If

                Dim VlanId As String = userContext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId, BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", '" & VlanId & "', " & BillSentStatus & ")"

            ElseIf (userContext.pmsType = PMSNAMES.FIAS) And ((userContext.pmsVersion = "6") Or (userContext.pmsVersion = "6.1") Or (userContext.pmsVersion = "6.2")) Then 'Give access based on CheckIn and CheckOut Time
                Dim VlanId As String = userContext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If
                Dim IsFindGuestNoOfStay As String = Trim(objSysConfig.GetConfig("IsFindGuestNoOfStay"))


                If UCase(IsFindGuestNoOfStay) = "YES" Then
                    SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId, BilltmpNoofDays,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", '" & VlanId & "', " & userContext.item("noofdays") & ",10)"
                Else
                    SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", '" & VlanId & "',10)"
                End If

            ElseIf (userContext.pmsType = PMSNAMES.FIAS) And ((userContext.pmsVersion = "8") Or (userContext.pmsVersion = "8.1") Or (userContext.pmsVersion = "8.2")) Then 'Give access based on CheckIn and CheckOut Time (Multiple Language)
                Dim VlanId As String = userContext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If
                Dim IsFindGuestNoOfStay As String = Trim(objSysConfig.GetConfig("IsFindGuestNoOfStay"))


                If UCase(IsFindGuestNoOfStay) = "YES" And UCase(IsMultiLan) = "YES" Then
                    SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId, BilltmpNoofDays,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & userContext.item("logintime") & "', '" & MACAddress & "', " & planAmount & ", '" & VlanId & "', " & userContext.item("noofdays") & ",10)"

                ElseIf UCase(IsMultiLan) = "YES" Then
                    SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & userContext.item("logintime") & "', '" & MACAddress & "', " & planAmount & ", '" & VlanId & "',10)"

                ElseIf UCase(IsFindGuestNoOfStay) = "YES" Then
                    SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId, BilltmpNoofDays,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", '" & VlanId & "', " & userContext.item("noofdays") & ",10)"
                Else
                    SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", '" & VlanId & "',10)"
                End If

            ElseIf (userContext.pmsType = PMSNAMES.FIAS And userContext.pmsVersion = "3") Then


                Dim VlanId As String = userContext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If
                Dim IsFindGuestNoOfStay As String = Trim(objSysConfig.GetConfig("IsFindGuestNoOfStay"))

                If UCase(IsFindGuestNoOfStay) = "YES" And UCase(IsMultiLan) = "YES" Then
                    SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId, BilltmpNoofDays,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & userContext.item("logintime") & "', '" & MACAddress & "', " & planAmount & ", '" & VlanId & "', " & userContext.item("noofdays") & ",10)"

                ElseIf UCase(IsMultiLan) = "YES" Then
                    SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & userContext.item("logintime") & "', '" & MACAddress & "', " & planAmount & ", '" & VlanId & "',10)"

                ElseIf UCase(IsFindGuestNoOfStay) = "YES" Then
                    SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId, BilltmpNoofDays,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", '" & VlanId & "', " & userContext.item("noofdays") & ",10)"
                Else
                    SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", '" & VlanId & "',10)"
                End If

            ElseIf UCase(vlansetup) = "YES" Then 'Findout the VLANE or not, If it VALN stored the BillAccessType

                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount,BillAccessType,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", " & BillAccessType & ",10)"

            ElseIf (userContext.pmsType = PMSNAMES.FIAS) And ((userContext.pmsVersion = "1" Or userContext.pmsVersion = "1.1" Or userContext.pmsVersion = "1.2")) Then

                Dim VlanId As String = userContext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                Dim IsFindGuestNoOfStay As String = Trim(objSysConfig.GetConfig("IsFindGuestNoOfStay"))

                Dim Noofdays As String = ""
                If userContext.item("noofdays") = Nothing Then
                    Noofdays = "0"
                Else
                    Noofdays = userContext.item("noofdays")
                End If

                If UCase(IsFindGuestNoOfStay) = "YES" Then
                    SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId, BilltmpNoofDays,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", '" & VlanId & "', " & Noofdays & ",10)"
                Else
                    SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", '" & VlanId & "',10)"
                End If

            Else
                Dim VlanId As String = userContext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & billdate & "', '" & MACAddress & "', " & planAmount & ", '" & VlanId & "',10)"

            End If


            objDbase.insertUpdateDelete(SQL_query)

            If UCase(IsMultiLan) = "YES" Then

                SQL_query = "Select billid from bill where (BillGrCId = " & grCId & " And billtype = " & billtype & " And BillMAC = '" & MACAddress & "' And BillTime = '" & userContext.item("logintime") & "')"
            Else
                SQL_query = "Select billid from bill where (BillGrCId = " & grCId & " And billtype = " & billtype & " And BillMAC = '" & MACAddress & "' And BillTime = '" & billdate & "')"
            End If



            RefResultset = objDbase.querySelect(SQL_query)
            If RefResultset.HasRows() = True Then
                billId = RefResultset("billid")
            End If
            RefResultset.Close()
            Return billId


        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(userContext.roomNo, "Failure Query:" & SQL_query)
            Throw ex
        End Try

    End Function


    Public Function RaiseBill_MySql(ByVal userContext As UserContext, Optional ByVal accessStatus As Integer = 0) As Long


        Dim SQL_query As String = ""

        Try

            Dim billdate As DateTime = Now
            Dim T_billdate As String = ""
            T_billdate = Format(billdate, "yyyy-MM-dd HH:mm:ss")

            Dim billId As String = ""
            Dim grCId, planId As String
            Dim planAmount, MACAddress As String
            Dim billtype As Integer
            Dim objDbase As DbaseService


            Dim objPlan As New CPlan

            If userContext.item("usertype") = EUSERTYPE.ROOM Then
                billtype = userContext.item("billtype")
            ElseIf userContext.item("usertype") = EUSERTYPE.COUPON Then
                billtype = PMSBill.COUPON
            ElseIf userContext.item("usertype") = EUSERTYPE.PAYMENTGWT Then
                billtype = PMSBill.PAYMENTGWT
            End If


            grCId = userContext.item("grcid")
            planId = userContext.selectedPlanId
            MACAddress = userContext.machineId
         
            Dim objSysConfig As New CSysConfig

            If userContext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                objPlan.getPlaninfo(planId, ECOUPONTYPE.BULKEXTRA)
            Else
                If objPlan.getPlaninfo(planId) = False Then

                    Dim ObjElog As LoggerService
                    ObjElog = LoggerService.gtInstance
                    ObjElog.write2LogFile("EX-getPlaninfo", Now() & " --- Planid is EMPTY --- Userid:" & userContext.userId & vbCrLf)

                    Return "-1"
                End If
            End If

            planAmount = objPlan.planAmount

            objDbase = DbaseService.getInstance

            If userContext.pmsType = PMSNAMES.ADS Then

                Dim VlanId As String = userContext.item("vlanid")
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                Dim SelectedPlanId As String = userContext.item("selectplanid")

                If userContext.item("usertype") = EUSERTYPE.COUPON Then
                    SelectedPlanId = userContext.selectedPlanId
                End If

                If SelectedPlanId = "" Or SelectedPlanId = Nothing Then
                    SelectedPlanId = "0"
                End If


                MACAddress = MACAddress.Replace("-", "")

                If userContext.item("easylogin") = "" Or userContext.item("easylogin") = Nothing Then
                    userContext.item("easylogin") = "0"
                End If

                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId, BillRemarks, BillViaEasyLogin,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & T_billdate & "', '" & MACAddress & "', " & planAmount & ", '" & VlanId & "', '" & SelectedPlanId & "' , '" & userContext.item("easylogin") & "',10)"


            ElseIf userContext.pmsType = PMSNAMES.MOBILEAPP Then '--------- Mobile APP Integration
                Dim VlanId As String = "0"
                VlanId = userContext.item("vlanid")

                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                Dim ObjElog As LoggerService
                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(userContext.userId, Now() & " --- Vlanid :" & userContext.item("vlanid") & vbCrLf)

                'For TEMP Solution Added this Variable  by Raja afater get clerance from Kannan over phone 22-May-2015
                'VlanId = "nas01"

                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & T_billdate & "', '" & MACAddress & "', " & planAmount & ", '" & VlanId & "',10)"


            Else
                Dim VlanId As String = userContext.item("vlanid")

                VlanId = userContext.item("vlanid")
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                Dim SelectedPlanId As String = userContext.item("selectplanid")

                If userContext.item("usertype") = EUSERTYPE.COUPON Then
                    SelectedPlanId = userContext.selectedPlanId
                End If

                If SelectedPlanId = "" Or SelectedPlanId = Nothing Then
                    SelectedPlanId = "0"
                End If

                MACAddress = MACAddress.Replace("-", "")

                If userContext.item("easylogin") = "" Or userContext.item("easylogin") = Nothing Then
                    userContext.item("easylogin") = "0"
                End If

                SQL_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId,BillSentStatus) VALUES (" & grCId & ", " & planId & ", " & planAmount & ", " & billtype & ", '" & T_billdate & "', '" & MACAddress & "', " & planAmount & ", '" & VlanId & "',10)"

            End If

            billId = objDbase.insertUpdateDelete_Identity(SQL_query)

            'SQL_query = "Select billid from bill where (BillGrCId = " & grCId & " And billtype = " & billtype & " And BillMAC = '" & MACAddress & "' And BillTime = '" & T_billdate & "')"

            'billId = objDbase.scalarquery(SQL_query)

            Return billId

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(userContext.roomNo, "Failure Query:" & SQL_query)
            ObjElog.write2LogFile("Ex-RaiseBill_MySql", "Failure Query:" & SQL_query)
            Throw ex
        End Try

    End Function

    Public Function UpdateAccess(ByVal BillId As String, Optional ByVal IsGrantAccess As Integer = 0) As Boolean
        Dim SQL_query As String
        Dim objDbase As DbaseService

        objDbase = DbaseService.getInstance

        SQL_query = "Update Bill Set BillAccessGranted = " & IsGrantAccess & " Where (billid = " & BillId & ")"
        objDbase.insertUpdateDelete(SQL_query)

    End Function

    Public Function FetchPayPlanId(ByVal MobNo As String) As String
        Dim SQL_query As String

        Try

            Dim objDbase As DbaseService

            objDbase = DbaseService.getInstance

            Dim objSysConfig As New CSysConfig
            Dim Planid As Long = objSysConfig.GetConfig("PaymentGwProPlanid")

            SQL_query = "select billremarks from bill where billid=(select max(billid) from bill where billplanid = " & Planid & " and billgrcid = (select guestid from guest where guestcfa0='" & MobNo & "'))"
            Dim PayPlanid As String = objDbase.scalarquery(SQL_query)

            If PayPlanid = Nothing Or PayPlanid = "" Then
                PayPlanid = "0"
            End If

            Return PayPlanid

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-FetchPayPlanId", ex)
        End Try

    End Function


    Private Function CalBillAmount(ByRef userContext As UserContext, ByRef refplan As CPlan, ByRef refConfig As CSysConfig) As Double
        Dim tempPerDayBillableAmount As Double

        tempPerDayBillableAmount = CalPerDayBillAmount(refplan.planTime, refplan.planAmount, refConfig.GetConfig("PerDayMaxLimitAmt"), userContext.item("grcid"))
        Return CalSplGuestAmount(refplan.planTime, userContext.item("guestcompcode"), userContext.item("guestnoofstay"), tempPerDayBillableAmount, refConfig)
    End Function

    Private Function CalPerDayBillAmount(ByVal planTime As Long, ByVal planAmount As Double, ByVal perDayMaxLimit As Double, ByVal guestId As Long) As Double
        Dim Max_Billable_Amt As Double

        If planTime <= 86400 Then
            Max_Billable_Amt = perDayMaxLimit - GetBilledAmount(guestId)
            If Max_Billable_Amt < 0 Then
                Return 0
            ElseIf planAmount > Max_Billable_Amt Then
                Return Max_Billable_Amt
            Else
                Return planAmount
            End If
        Else
            Return planAmount
        End If

    End Function

    Private Function GetBilledAmount(ByVal guestId As Long) As Double
        Dim SQL_query As String
        Dim billamount As String
        Dim RefResultset As Odbc.OdbcDataReader
        Dim objDbase As DbaseService

        objDbase = DbaseService.getInstance

        SQL_query = "SELECT Sum(BillAmount) AS Amount From Bill WHERE Bill.BillGrCId = " & guestId & " AND Bill.BillTime > '" & DateAdd(DateInterval.Day, -1, Now.Date) & " 23:59' and Bill.BillType = 0"
        RefResultset = objDbase.querySelect(SQL_query)

        If RefResultset.Read() Then
            If Not IsDBNull(RefResultset("Amount")) Then
                billamount = RefResultset("Amount")
            Else
                billamount = 0
            End If
        End If
        Return billamount

    End Function

    Public Function GetOldBillAmount(ByVal Roomno As String, ByVal Guestname As String) As Double
        Dim SQL_query As String
        Dim billamount As Double = 0
        Dim RefResultset As Odbc.OdbcDataReader
        Dim objDbase As DbaseService

        objDbase = DbaseService.getInstance

        SQL_query = "SELECT Sum(BillAmount) AS Amount From Bill WHERE Bill.BillGrCId =(select guestid from guest where GuestRoomNo = '" & Roomno & "' and guestname = '" & Guestname & "') AND Bill.BillTime > '" & Now.Date & " 00:00:00 ' and Bill.BillType = 0"
        RefResultset = objDbase.querySelect(SQL_query)

        If RefResultset.Read() Then
            If Not IsDBNull(RefResultset("Amount")) Then
                billamount = Convert.ToDouble(RefResultset("Amount"))
            Else
                billamount = 0
            End If
        End If
        Return billamount

    End Function

    Public Function GetFirstLoginTime(ByVal Roomno As String, ByVal Guestname As String) As Date
        Dim SQL_query As String
        Dim FirstLoginTime As Date
        Dim RefResultset As Odbc.OdbcDataReader
        Dim objDbase As DbaseService

        objDbase = DbaseService.getInstance

        SQL_query = "SELECT billtime  From Bill WHERE Bill.BillGrCId =(select guestid from guest where GuestRoomNo = '" & Roomno & "' and guestname = '" & Guestname & "') AND Bill.BillTime > '" & Now.Date & " 00:00:00 ' and Bill.BillType = 0 order by billid"
        RefResultset = objDbase.querySelect(SQL_query)

        If RefResultset.Read() Then
            If Not IsDBNull(RefResultset("billtime")) Then
                FirstLoginTime = RefResultset("billtime")
            End If
        End If
        Return FirstLoginTime
    End Function

    Private Function CalSplGuestAmount(ByVal planTime As Long, ByVal companyCode As String, ByVal noOfStay As String, ByVal billAmount As Double, ByRef refConfig As CSysConfig) As Double
        Dim Pdays As Long

        'LSG and ITC Guest billing details
        '-----------------------------------------------------------------------
        If planTime >= 86400 Then
            Pdays = planTime / 86400
            If UCase(Mid(companyCode, 1, 3)) = "ITC" And billAmount > CDbl(refConfig.GetConfig("ITC24")) Then
                Return Pdays * refConfig.GetConfig("ITC24")
            ElseIf CInt(noOfStay) >= 7 And billAmount > CDbl(refConfig.GetConfig("LSG24")) Then
                Return Pdays * CDbl(refConfig.GetConfig("LSG24"))
            Else
                Return billAmount
            End If

        Else
            Return billAmount
        End If
        '-----------------------------------------------------------------------

    End Function

    Public Function FetchPlanid(ByVal BillId As String) As String
        Dim SQL_query As String = ""

        Try

            If BillId = "" Or BillId = Nothing Then
                Return "NA"
            End If

            Dim Planid As String
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "select BillPlanId from Bill where billid = " & BillId
            Planid = objDbase.scalarquery(SQL_query)

            Return Planid

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-CheckRTAvilOrNot_RN_MySql", ex)
            logger.write2LogFile("Ex-CheckRTAvilOrNot_RN_MySql", SQL_query)
            Return "NA"
        End Try

    End Function

End Class
