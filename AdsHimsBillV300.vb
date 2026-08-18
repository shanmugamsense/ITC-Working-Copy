Public Class AdsHimsBillV300
    Implements IPMSService


    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin

        Dim billId, loginId As String

        Dim objBill As BillService
        Dim objLogInOut As LogInOutService
        Dim objMail As MailService

        Dim ObjSysConfig As New CSysConfig

        userContext.item("serviceaccess") = SERVICETYPE.CHARGED

        userContext.item("logintime") = Now


        Dim objPlan As New CPlan
        If objPlan.getPlaninfo(userContext.selectedPlanId) = False Then
            Dim objElog As LoggerService
            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userContext.roomNo, Now() & " ------ PlanId not available in ""Plans"" table ---------" & vbCrLf)
            Return "PlanId not available"
        End If

        If userContext.selectedPlanId <= 0 Then
            Dim objElog As LoggerService
            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userContext.roomNo, Now() & " ------ PlanId Empty ---------" & vbCrLf)
            Return "PlanId Empty"
        End If

        objBill = BillService.getInstance
        billId = objBill.RaiseBill(userContext)
        userContext.item("billid") = billId

        objLogInOut = LogInOutService.getInstance
        loginId = objLogInOut.loginWithDevLimit(userContext, 1)


        objMail = MailService.getInstance
        objMail.SendAdminMail(userContext, ErrTypes.HLBPandANS)


        Return "Success"


    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin

        Dim accessGrant As Boolean
        Dim loginId As String
        Dim sql_query As String

        Dim objDbase As DbaseService
        Dim objLogInOut As LogInOutService
        Dim objMail As MailService


        userContext.item("serviceaccess") = SERVICETYPE.CHARGED

        userContext.item("logintime") = Now

        objLogInOut = LogInOutService.getInstance
        loginId = objLogInOut.loginWithDevLimit(userContext, 1)


        objMail = MailService.getInstance
        objMail.SendAdminMail(userContext, ErrTypes.HReLANS)


        'If UCase(userContext.machineId) = UCase(userContext.item("oldmac")) Then
        '    objMail.SendAdminMail(userContext, ErrTypes.ndxRReLANS)
        'Else
        '    '-- To delete old mac from nomadix , if the user logs in new laptop

        '    objMail.SendAdminMail(userContext, ErrTypes.ndxRReLMACchgS)
        'End If

        Return "Success"

    End Function

    Public Function reNew(ByRef userContext As UserContext) As String Implements IPMSService.reNew
        Return Nothing
    End Function

    Public Function doAuth(ByRef userContext As UserContext) As Boolean Implements IPMSService.doAuth
        Return Nothing
    End Function

    Public Function getBalaceInet(ByRef userContext As UserContext) As Long Implements IPMSService.getBalaceInet
        Dim SQL_query, OldMAC As String
        Dim Ctime, Itime, Otime, Etime As DateTime
        Dim Accesstime, GrCId, BillId, PlanId, Rtime As Long
        Dim AccessGranted As Boolean
        Dim Guestname As String
        Dim Ds As DataSet

        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        Dim objLogInOut As LogInOutService
        objLogInOut = LogInOutService.getInstance

        Guestname = Replace(userContext.guestName, "'", "''")  '---- Only for database operation

        Ctime = Now


        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        '-------------------- START If Device limit reached, Forece to Call NEW login ---------
        If UCase(userContext.item("devreachmsg")) = "MAXDEVREACHED" Then

            If objLogInOut.MACBasedRT_PatialName(userContext.roomNo, Guestname, userContext.machineId) = False Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login
                userContext.item("accessgrant") = Nothing
                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Call New Login " & vbCrLf)

                Return 0

            Else
                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Call Re-Login " & vbCrLf)
            End If
        End If
        '-------------------- END If Device limit reached, Forece to Call NEW login ---------


        If userContext.item("loginbycookie") = True Then

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                "WHERE ((Bill.BillType = " & PMSBill.PATIENT & ") AND (LogDetails.LoginMAC = '" & userContext.item("cookiemac") & "') AND ( Guest.GuestName like '" & Guestname & "' OR Guest.GuestName like '% " & Guestname & "'" & _
                     "OR Guest.GuestName like '% " & Guestname & " %' OR Guest.GuestName like '% " & Guestname & "%' OR Guest.GuestName like '" & Guestname & " %') " & _
                    "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (Guest.GuestRegCode = '" & userContext.item("mobno") & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

        ElseIf objLogInOut.MACBasedRT_PatialName(userContext.roomNo, Guestname, userContext.machineId) Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                "WHERE ((Bill.BillType = " & PMSBill.PATIENT & ") AND (LogDetails.LoginMAC = '" & userContext.machineId & "') AND ( Guest.GuestName like '" & Guestname & "' OR Guest.GuestName like '% " & Guestname & "'" & _
                     "OR Guest.GuestName like '% " & Guestname & " %' OR Guest.GuestName like '% " & Guestname & "%' OR Guest.GuestName like '" & Guestname & " %') " & _
                    "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (Guest.GuestRegCode = '" & userContext.item("mobno") & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

        Else

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                       "WHERE ((Bill.BillType = " & PMSBill.PATIENT & ") AND ( Guest.GuestName like '" & Guestname & "' OR Guest.GuestName like '% " & Guestname & "'" & _
                                         "OR Guest.GuestName like '% " & Guestname & " %' OR Guest.GuestName like '% " & Guestname & "%' OR Guest.GuestName like '" & Guestname & " %') " & _
                                                 "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (Guest.GuestRegCode = '" & userContext.item("mobno") & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginBillid DESC, LogDetails.LoginId DESC"
        End If

        Ds = objDbase.DsWithoutUpdate(SQL_query)

        If Ds.Tables(0).Rows.Count > 0 Then
            GrCId = Ds.Tables(0).Rows(0).Item("GuestId")

            If Not IsDBNull(Ds.Tables(0).Rows(0).Item("LogoutTime")) Then
                Otime = Ds.Tables(0).Rows(0).Item("LogoutTime")
            Else
                Otime = #1/1/1970#
            End If

            Itime = Ds.Tables(0).Rows(0).Item("LoginTime")
            Etime = Ds.Tables(0).Rows(0).Item("LoginExpTime")
            Accesstime = Ds.Tables(0).Rows(0).Item("LoginPlanTime")
            BillId = Ds.Tables(0).Rows(0).Item("LoginBillId")
            PlanId = Ds.Tables(0).Rows(0).Item("BillPlanId")
            AccessGranted = Ds.Tables(0).Rows(0).Item("LoginAccessGranted")
            OldMAC = Ds.Tables(0).Rows(0).Item("LoginMAC")


            If AccessGranted Then
                Dim commonFun As PMSCommonFun
                commonFun = PMSCommonFun.getInstance
                Rtime = commonFun.remainingTime(Ctime, Itime, Otime, Etime, Accesstime)
            Else
                Rtime = Accesstime
            End If

            If Rtime > 0 Then
                With userContext
                    .item("lastlogintime") = Itime
                    .item("expirytime") = Etime
                    .item("remainingtime") = Rtime
                    .item("billid") = BillId
                    .item("grcid") = GrCId
                    .item("accessgrant") = AccessGranted
                    .item("oldmac") = OldMAC
                    .item("planid") = PlanId
                End With
            End If

            Return Rtime
        Else
            Return 0
        End If
    End Function

    Public Function logOut(ByRef userContext As UserContext) As String Implements IPMSService.logOut
        Return Nothing
    End Function

    Public Function upGrade(ByRef userContext As UserContext) As String Implements IPMSService.upGrade
        Return Nothing
    End Function

    Public Function doAuthGetCred(ByRef userContext As UserContext) As String Implements IPMSService.doAuthGetCred

    End Function
End Class



