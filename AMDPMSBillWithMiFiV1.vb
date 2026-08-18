Imports System.Data.Odbc
Imports TekRadiusV1

Public Class AMDPMSBillWithMiFiV1
    Implements IPMSService

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin
        Dim billId As String

        Dim objBill As BillService
        Dim objLogInOut As LogInOutService

        userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

        objBill = BillService.getInstance
        billId = objBill.RaiseBill(userContext)


        If billId = "-1" Then
            Return "Failure"
        End If
        userContext.item("billid") = billId

        userContext.item("logintime") = Now

        objLogInOut = LogInOutService.getInstance

        If userContext.pmsVersion = "4.1.5" Then
            objLogInOut.loginWithDevLimit(userContext, 1)

        ElseIf userContext.pmsVersion = "4.1.6" Then
            objLogInOut.loginWithMACLimit(userContext, 1)

        Else
            objLogInOut.login(userContext, 1)
        End If

        Return "Success"


    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin

        Dim objLogInOut As LogInOutService
        Dim ObjSysConfig As New CSysConfig

        userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

        userContext.item("logintime") = Now

        objLogInOut = LogInOutService.getInstance
        If userContext.pmsVersion = "4.1.5" Then
            objLogInOut.loginWithDevLimit(userContext, 1)

        ElseIf userContext.pmsVersion = "4.1.6" Then
            objLogInOut.loginWithMACLimit(userContext, 1)

        Else
            objLogInOut.login(userContext, 1)
        End If

        Return "Success"

    End Function

    Public Function reNew(ByRef userContext As UserContext) As String Implements IPMSService.reNew
        Return Nothing
    End Function

    Public Function doAuth(ByRef userContext As UserContext) As Boolean Implements IPMSService.doAuth
        Dim sqlQuery, Guestname As String
        Dim Result As String = ""
        Dim NoofDays As Long = 0

        Dim objElog As LoggerService
        Dim objPlan As New CPlan
        Dim objDbase As DbaseService
        Dim Ds As DataSet
        Dim objSysconfig As New CSysConfig


        Guestname = Replace(userContext.guestName, "'", "''") '---- Only for database operation

        objElog = LoggerService.gtInstance

        objDbase = DbaseService.getInstance

        sqlQuery = "SELECT guestid, GuestName, GuestChkInTime, GuestExpChkOutTime FROM guest WHERE (GuestRoomNo = '" & userContext.roomNo & "') AND (GuestName = '" & Guestname & "' OR GuestFirstName = '" & Guestname & "') AND GuestStatus = 'A' order by guestid desc"

        Ds = objDbase.DsWithoutUpdate(sqlQuery)

        If Ds.Tables(0).Rows.Count > 0 Then

            userContext.item("grcid") = Ds.Tables(0).Rows(0).Item("GuestId")
            userContext.item("guestName") = Ds.Tables(0).Rows(0).Item("GuestName")

            '-------------- START Give access based on CheckInTime and CheckOutTime ---------------
            Dim IsFindGuestNoOfStay As String = Trim(objSysconfig.GetConfig("IsFindGuestNoOfStay"))
            If UCase(IsFindGuestNoOfStay) = "YES" Then

                If Not IsDBNull(Ds.Tables(0).Rows(0).Item("GuestChkInTime")) And Not IsDBNull(Ds.Tables(0).Rows(0).Item("GuestExpChkOutTime")) Then

                    If Ds.Tables(0).Rows(0).Item("GuestChkInTime") <> Nothing And Ds.Tables(0).Rows(0).Item("GuestExpChkOutTime") <> Nothing Then
                        NoofDays = DateDiff(DateInterval.Day, Ds.Tables(0).Rows(0).Item("GuestChkInTime"), Ds.Tables(0).Rows(0).Item("GuestExpChkOutTime"))

                        If userContext.item("charge") = "YES" Then
                            userContext.item("noofdays") = userContext.item("noofdays") 'Get Guest entered Days, Not DB Stay Days
                        Else

                            objElog.write2LogFile(userContext.roomNo, Now() & " ---- Number of Stay:" & NoofDays & vbCrLf)

                            If NoofDays > 0 Then
                                userContext.item("noofdays") = NoofDays
                            Else
                                userContext.item("noofdays") = "1"
                            End If
                        End If

                    Else
                        objElog.write2LogFile(userContext.roomNo, Now() & " ---- GuestChkInTime or  GuestExpChkOutTime is NULL -------------" & vbCrLf)
                        userContext.item("noofdays") = "1"
                    End If
                Else
                    objElog.write2LogFile(userContext.roomNo, Now() & " ---- GuestChkInTime or  GuestExpChkOutTime is EMPTY -------------" & vbCrLf)
                    userContext.item("noofdays") = "1"
                End If
            End If
            '-------------- END Give Access based on CheckInTime and CheckOutTime ---------------

            Result = "SUCCESS"
        Else
            Result = "FAILURE"
        End If

        objElog = LoggerService.gtInstance
        objElog.write2LogFile(userContext.roomNo, Now() & " ==== Authentication Started ==================" & vbCrLf _
                                & "--------------------  Room Number: " & userContext.roomNo & vbCrLf _
                                & "--------------------  Last Name: " & userContext.guestName & vbCrLf _
                                & "--------------------  MAC: " & userContext.machineId & vbCrLf _
                                & "--------------------  Auth. Status: " & Result & vbCrLf _
                                & Now() & " ==== Authentication Finished =================" & vbCrLf & vbCrLf)

        If UCase(Result) = "SUCCESS" Then
            Return True
        Else
            Return False
        End If

    End Function

    Public Function getBalaceInet(ByRef userContext As UserContext) As Long Implements IPMSService.getBalaceInet
        Dim SQL_query, OldMAC As String
        Dim Ctime, Itime, Otime, Etime As DateTime
        Dim Accesstime, GrCId, BillId, PlanId, Rtime As Long
        Dim AccessGranted As Boolean
        Dim Guestname As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService

        Dim objLogInOut As LogInOutService
        objLogInOut = LogInOutService.getInstance
        Guestname = Replace(userContext.guestName, "'", "''")  '---- Only for database operation

        Ctime = Now

        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        '-------------------- START If Device limit reached, Forece to Call NEW login ---------
        If UCase(userContext.item("devreachmsg")) = "MAXDEVREACHED" Then

            If objLogInOut.MACBasedRT(userContext.roomNo, Guestname, userContext.machineId) = False Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login
                userContext.item("accessgrant") = Nothing
                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Call New Login " & vbCrLf)

                Return 0

            Else
                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Call Re-Login " & vbCrLf)
            End If

        ElseIf UCase(userContext.item("devreachmsg")) = "EXTRADEVICE" Then

            If objLogInOut.MACBasedRT(userContext.roomNo, Guestname, userContext.machineId) = False Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login
                'Now get the earlier login Remaining time.
                userContext.item("accessgrant") = "1"

                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Call New Login " & vbCrLf)
                Return 0
            Else
                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Avoid New Login " & vbCrLf)
            End If
        End If
        '-------------------- END If Device limit reached, Forece to Call NEW login ---------

        objDbase = DbaseService.getInstance


        If userContext.item("upgrade") = Nothing Then 'Upgrade time no need to check the MAC based re-login

            If userContext.item("loginbycookie") = True Then
                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') AND (LogDetails.LoginMAC = '" & userContext.item("cookiemac") & "') " & _
                        "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

            ElseIf objLogInOut.MACBasedRT(userContext.roomNo, Guestname, userContext.machineId) Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                  "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') AND (LogDetails.LoginMAC = '" & userContext.machineId & "') " & _
                          "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"
            Else

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                             "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') " & _
                                                     "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginBillid DESC, LogDetails.LoginId DESC"
            End If
        Else

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                          "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') " & _
                                                  "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"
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



