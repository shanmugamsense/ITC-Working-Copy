Public Class FIASPMSV006
    Implements IPMSService

    Const PMSName As String = "FIAS"
    Const PMSVersion As String = "001"

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin


        Dim billId, loginId As String
        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults


        Dim objBill As BillService
        Dim objLogInOut As LogInOutService
        Dim objMail As MailService

        '----------------------- START Blocked Room -------------------------------------
        Dim objSysConfig As New CSysConfig
        Dim EnableRNBlock As String = Trim(objSysConfig.GetConfig("EnableRoomBlock"))

        If UCase(EnableRNBlock) = "YES" Then
            Dim ObjBlockRoom As BlockRoom
            ObjBlockRoom = BlockRoom.getInstance

            If ObjBlockRoom.IsBlocked(userContext.roomNo) Then
                Return "ROOM BLOCKED"
            End If
        End If
        '----------------------- END Blocked Room -------------------------------------

        Dim AuthStatus As Boolean
        AuthStatus = doAuth(userContext)


        '----------------------- FREE ROOM ACCESS START -------------------------------------

        If AuthStatus Then

            Dim EnableFreeAccess As String = objSysConfig.GetConfig("FreeRoomAccess")

            If UCase(EnableFreeAccess) = "TRUE" And userContext.item("guestcfa0") <> "" Then ' Check the FreeAccess Enable or Not in hotel
                Dim RNFreeAccess As New RoomFreeAccess.FreeAccess

                If RNFreeAccess.IsAvailFreeWithGuestID_ViaPlan(userContext.roomNo, userContext.item("grcid"), userContext.selectedPlanId) Then 'FreeAccess available for a guest
                    userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

                ElseIf userContext.item("charge") = "YES" Then
                    userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE
                Else
                    Return "PLAN SELECTION"
                End If

            End If
        Else
            Dim chkFreeAccess As New FreeAccess(userContext.roomNo)
            If chkFreeAccess.isFreeRoom() Then
                userContext.selectedPlanId = chkFreeAccess.freePlanId
                userContext.item("serviceaccess") = SERVICETYPE.FREE
            Else
                userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE
            End If
        End If
        '----------------------- FREE ROOM ACCESS END -------------------------------------


        If AuthStatus Then

            If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"

            Dim objPlan As New CPlan
            If objPlan.getPlaninfo(userContext.selectedPlanId) = False Then
                Dim objElog As LoggerService
                objElog = LoggerService.gtInstance
                objElog.write2LogFile(userContext.roomNo, Now() & " ------ PlanId not available in ""Plans"" table ---------" & vbCrLf)

                Return "Sorry for the inconvenience please call our Cyber Support"
            End If

            iGatewayFact = GatewayServiceFactory.getInstance
            iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
            iGatewayResult = iGateway.add(userContext)

            If UCase(iGatewayResult.gtStatus) = "OK" Then

                userContext.item("logintime") = Now

                objBill = BillService.getInstance
                billId = objBill.RaiseBill(userContext)
                userContext.item("billid") = billId

                objLogInOut = LogInOutService.getInstance

                If userContext.pmsVersion = "6.1" Then  '------- Device Limitation
                    loginId = objLogInOut.loginWithDevLimit(userContext, 1)

                ElseIf userContext.pmsVersion = "6.2" Then
                    loginId = objLogInOut.loginWithMACLimit(userContext, 1) '------- MAC Limitation

                Else
                    loginId = objLogInOut.login(userContext, 1)
                End If

                objMail = MailService.getInstance
                objMail.SendAdminMail(userContext, ErrTypes.ndxRLBPandANS)

                Return "Success"

            ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then
                Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg
            Else
                Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg
            End If
        Else
            'Guest infomation not present in database 
            Dim tmsg As String
            tmsg = "INVALID CREDENTIAL"

            '---------- ALL Failure are handled in mifilogin page ---------------
            'objLogInOut = LogInOutService.getInstance
            'objLogInOut.loginfail(userContext, "Invalid Roomno and Lastname")

            objMail = MailService.getInstance
            objMail.SendAdminMail(userContext, ErrTypes.RLF)

            Return tmsg

        End If

    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin

        Dim loginId As String

        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults

        Dim objLogInOut As LogInOutService
        Dim objMail As MailService
        Dim objSysConfig As New CSysConfig

        ' --------------------START If Guest checkout then try to Re-login, it will not happen (AllowInetAfterChkOut = "NO") ----
        Dim InetAftChkOut As String = Trim(objSysConfig.GetConfig("AllowInetAfterChkOut"))

        If UCase(InetAftChkOut) = "NO" Then
            Dim AuthStatus As Boolean
            AuthStatus = doAuth(userContext) '-- Authentication with RoomNo. and LastName

            If AuthStatus = False Then
                Return "Checkout"
            End If

        End If
        ' --------------------END If Guest checkout then try to Re-login, it will not happen (AllowInetAfterChkOut = "NO") ----


        userContext.item("serviceaccess") = SERVICETYPE.CHARGED


        Dim MacChangeOpt As String = Trim(objSysConfig.GetConfig("MACChangeOption"))


        '--------- START get Planid from plans table ---------------
        Dim objPlan As New CPlan
        Dim MaxDevLimit As String
        Dim MaxMACLimit As String
        objPlan.getPlaninfo(userContext.item("planid"), "", "")
        MaxDevLimit = objPlan.TotalConCurrentDev
        MaxMACLimit = MaxDevLimit
        '--------- END get Planid from plans table -----------------

        If userContext.pmsVersion = "6.1" Then  '------- Device Limitation

            If userContext.item("loginbycookie") = False Then

                objLogInOut = LogInOutService.getInstance
                If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                    If MaxDevLimit = "" Then MaxDevLimit = "0"

                    Dim ObjElog As LoggerService
                    ObjElog = LoggerService.gtInstance

                    objLogInOut = LogInOutService.getInstance
                    If objLogInOut.IsReachedMaxDev(userContext.item("billid"), MaxDevLimit) Then

                        ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Device Limit Reached, MAC : " & userContext.machineId & vbCrLf)
                        Return "MAXDEVREACHED"
                    Else
                        ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
                    End If
                End If
            End If


        ElseIf userContext.pmsVersion = "6.2" Then '------- MAC Limitation

            objLogInOut = LogInOutService.getInstance
            If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                If MaxMACLimit = "" Then MaxMACLimit = "0"

                Dim ObjElog As LoggerService
                ObjElog = LoggerService.gtInstance

                objLogInOut = LogInOutService.getInstance
                If objLogInOut.IsReachedMaxMAC(userContext.item("billid"), MaxMACLimit) Then

                    ObjElog.write2LogFile(userContext.roomNo, Now() & " **** MAC Limit Reached, MAC : " & userContext.machineId & vbCrLf)
                    Return "MAXMACREACHED"
                Else
                    ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
                End If
            End If
        End If

        If userContext.item("loginbycookie") = True Then
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(userContext.roomNo, Now() & " ************************ Cookie based login ************************" & vbCrLf)
        End If

        iGatewayFact = GatewayServiceFactory.getInstance
        iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
        iGatewayResult = iGateway.add(userContext)

        If UCase(iGatewayResult.gtStatus) = "OK" Then
            userContext.item("logintime") = Now

            objLogInOut = LogInOutService.getInstance

            If userContext.pmsVersion = "6.1" Then   '------- Device Limitation
                loginId = objLogInOut.loginWithDevLimit(userContext, 1)

            ElseIf userContext.pmsVersion = "6.2" Then
                loginId = objLogInOut.loginWithMACLimit(userContext, 1) '------- MAC Limitation
            Else
                loginId = objLogInOut.login(userContext, 1)
            End If

            objMail = MailService.getInstance

            If UCase(userContext.machineId) = UCase(userContext.item("oldmac")) Then
                objMail.SendAdminMail(userContext, ErrTypes.ndxRReLANS)
            Else

                '------- START MAC change option is enable or disable --------
                If UCase(MacChangeOpt) = "NO" Then
                    objMail.SendAdminMail(userContext, ErrTypes.RReLANS)
                Else
                    '-- To delete old mac from nomadix , if the user logs in new laptop
                    iGateway.delete(userContext)

                    objMail.SendAdminMail(userContext, ErrTypes.RReLMACchgS)
                End If
                '------- END MAC change option is enable or disable --------

            End If

            Return "Success"

        ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then
            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        ElseIf UCase(iGatewayResult.gtStatus) = "ERROR" Then

            userContext.item("logintime") = Now

            objLogInOut = LogInOutService.getInstance


            If userContext.pmsVersion = "6.1" Then   '------- Device Limitation
                loginId = objLogInOut.loginWithDevLimit(userContext, 0)

            ElseIf userContext.pmsVersion = "6.2" Then
                loginId = objLogInOut.loginWithMACLimit(userContext, 0) '------- MAC Limitation
            Else
                loginId = objLogInOut.login(userContext, 0)
            End If

            objMail = MailService.getInstance

            If UCase(userContext.machineId) = UCase(userContext.item("oldmac")) Then
                objMail.SendAdminMail(userContext, ErrTypes.ndxRReLF)
            Else
                objMail.SendAdminMail(userContext, ErrTypes.ndxRReLMACchgF)
            End If


            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        Else
            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        End If
    End Function

    Private Sub FetchPlanId(ByRef userCntxt As UserContext)

        Dim SQL_query As String

        Dim PlanId As Integer
        Dim objDBase As DbaseService = DbaseService.getInstance

        SQL_query = "SELECT CompPlanid FROM complimentary WHERE compcode = '" & userCntxt.item("guestcfa0") & "'"
        PlanId = objDBase.scalarquery(SQL_query)

        If PlanId <> 0 Then
            userCntxt.selectedPlanId = PlanId
        Else
            Dim objElog As LoggerService
            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userCntxt.roomNo, "PlanId Not configured in complimentary Table")
            userCntxt.selectedPlanId = "-1"
        End If

    End Sub

    Public Function doAuth(ByRef userContext As UserContext) As Boolean Implements IPMSService.doAuth

        Dim sqlQuery, Guestname As String
        Dim Result As String = ""

        Dim objSysconfig As New CSysConfig
        Dim objElog As LoggerService
        Dim objPlan As New CPlan
        Dim objDbase As DbaseService
        Dim Ds As DataSet

        Guestname = Replace(userContext.guestName, "'", "''") '---- Only for database operation

        objElog = LoggerService.gtInstance

        objDbase = DbaseService.getInstance

        Dim AuthInGuestName As String = Trim(objSysconfig.GetConfig("AuthInGuestName"))
        Dim ComplColName As String = LCase(Trim(objSysconfig.GetConfig("ComplimentaryColName")))


        If AuthInGuestName.ToUpper = "BOTH" Then
            sqlQuery = "SELECT GuestId, GuestName, GuestCFA0, GuestCFA1, GuestCFA2, GuestCFA3, GuestCFA4, GuestCFA5, GuestCFA6, GuestCFA7, GuestCFA8, GuestCFA9, GuestChkInTime, GuestExpChkOutTime FROM guest WHERE (GuestRoomNo = '" & userContext.roomNo & "') AND (GuestName = '" & Guestname & "' OR GuestFirstName = '" & Guestname & "') AND GuestStatus = 'A'"

        ElseIf AuthInGuestName.ToUpper = "FN" Then
            sqlQuery = "SELECT GuestId, GuestName, GuestCFA0, GuestCFA1, GuestCFA2, GuestCFA3, GuestCFA4, GuestCFA5, GuestCFA6, GuestCFA7, GuestCFA8, GuestCFA9, GuestChkInTime, GuestExpChkOutTime FROM guest WHERE GuestRoomNo = '" & userContext.roomNo & "' AND GuestFirstName = '" & Guestname & "' and GuestStatus = 'A'"
        Else
            sqlQuery = "SELECT GuestId, GuestName, GuestCFA0, GuestCFA1, GuestCFA2, GuestCFA3, GuestCFA4, GuestCFA5, GuestCFA6, GuestCFA7, GuestCFA8, GuestCFA9, GuestChkInTime, GuestExpChkOutTime FROM guest WHERE GuestRoomNo = '" & userContext.roomNo & "' AND GuestName = '" & Guestname & "' and GuestStatus = 'A'"
        End If


        Ds = objDbase.DsWithoutUpdate(sqlQuery)

        If Ds.Tables(0).Rows.Count > 0 Then

            userContext.item("grcid") = Ds.Tables(0).Rows(0).Item("GuestId")
            userContext.item("guestName") = Ds.Tables(0).Rows(0).Item("GuestName")

            Dim IsCompbandwidth As String = Trim(objSysconfig.GetConfig("IsCompforbandwidth"))

            If UCase(IsCompbandwidth) = "YES" Then

                If ComplColName <> "" Then

                    If IsDBNull(Ds.Tables(0).Rows(0).Item("GuestCF" & ComplColName)) Then
                        userContext.item("guestcfa0") = ""

                        objElog = LoggerService.gtInstance
                        objElog.write2LogFile(userContext.roomNo, Now() & " ---- Normal Guest --------------------" & vbCrLf)

                    ElseIf Ds.Tables(0).Rows(0).Item("GuestCF" & ComplColName) = "" Then
                        userContext.item("guestcfa0") = ""

                        objElog = LoggerService.gtInstance
                        objElog.write2LogFile(userContext.roomNo, Now() & " ---- Normal Guest --------------------" & vbCrLf)

                    Else

                        userContext.item("guestcfa0") = Ds.Tables(0).Rows(0).Item("GuestCF" & ComplColName) '-----1, 2, 24 (Hours) 

                        objElog = LoggerService.gtInstance
                        objElog.write2LogFile(userContext.roomNo, Now() & " ---- Complimentary Guest, CompCode:" & userContext.item("guestcfa0") & "--------------------" & vbCrLf)

                        If userContext.item("guestcfa0") <> "" Then
                            userContext.item("guestcfa0") = Ds.Tables(0).Rows(0).Item("GuestCFA0") ' 31/10/2015 addded
                        End If

                    End If
                Else
                    objElog = LoggerService.gtInstance
                    objElog.write2LogFile(userContext.roomNo, Now() & " ---- Complimentary Field Not configure properly --------------------" & vbCrLf)
                    userContext.item("guestcfa0") = ""
                End If

            Else
                If userContext.item("charge") = "NO" And userContext.item("logintype") = LOGINTYPE.NEWLOGIN Then

                    If ComplColName <> "" Then

                        If IsDBNull(Ds.Tables(0).Rows(0).Item("GuestCF" & ComplColName)) Then
                            userContext.item("guestcfa0") = ""

                            objElog = LoggerService.gtInstance
                            objElog.write2LogFile(userContext.roomNo, Now() & " ---- Normal Guest --------------------" & vbCrLf)

                        ElseIf Ds.Tables(0).Rows(0).Item("GuestCF" & ComplColName) = "" Then
                            userContext.item("guestcfa0") = ""

                            objElog = LoggerService.gtInstance
                            objElog.write2LogFile(userContext.roomNo, Now() & " ---- Normal Guest --------------------" & vbCrLf)

                        Else

                            userContext.item("guestcfa0") = Ds.Tables(0).Rows(0).Item("GuestCF" & ComplColName) '-----1, 2, 24 (Hours) 

                            objElog = LoggerService.gtInstance
                            objElog.write2LogFile(userContext.roomNo, Now() & " ---- Complimentary Guest, CompCode:" & userContext.item("guestcfa0") & "--------------------" & vbCrLf)

                            If userContext.item("guestcfa0") <> "" Then
                                FetchPlanId(userContext)
                            End If

                        End If
                    Else
                        objElog = LoggerService.gtInstance
                        objElog.write2LogFile(userContext.roomNo, Now() & " ---- Complimentary Field Not configure properly --------------------" & vbCrLf)
                        userContext.item("guestcfa0") = ""
                    End If

                Else
                    objElog = LoggerService.gtInstance
                    objElog.write2LogFile(userContext.roomNo, Now() & " ---- Complimentary already used --------------------" & vbCrLf)
                End If
            End If


            '-------------- START Give access based on CheckInTime and CheckOutTime ---------------
            Dim IsFindGuestNoOfStay As String = Trim(objSysconfig.GetConfig("IsFindGuestNoOfStay"))

            If UCase(IsFindGuestNoOfStay) = "YES" Then
                Dim NoofDays As Long = 0
                If Not IsDBNull(Ds.Tables(0).Rows(0).Item("GuestChkInTime")) And Not IsDBNull(Ds.Tables(0).Rows(0).Item("GuestExpChkOutTime")) Then

                    If Ds.Tables(0).Rows(0).Item("GuestChkInTime") <> Nothing And Ds.Tables(0).Rows(0).Item("GuestExpChkOutTime") <> Nothing Then
                        NoofDays = DateDiff(DateInterval.Day, Ds.Tables(0).Rows(0).Item("GuestChkInTime"), Ds.Tables(0).Rows(0).Item("GuestExpChkOutTime"))

                        objElog.write2LogFile(userContext.roomNo, Now() & " ==== Noofdays to access:" & NoofDays & vbCrLf)

                        If NoofDays > 0 Then
                            userContext.item("noofdays") = NoofDays
                        Else
                            userContext.item("noofdays") = "1"
                        End If
                    End If
                Else
                    objElog.write2LogFile(userContext.roomNo, Now() & " ==== GuestChkInTime or  GuestExpChkOutTime is EMPTY ==================" & vbCrLf)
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
                                & "--------------------  Auth. Status: " & Result & vbCrLf _
                                & "--------------------  Complimentary Code: " & userContext.item("guestcfa0") & vbCrLf _
                                & "--------------------  Plan Id: " & userContext.selectedPlanId & vbCrLf _
                                & Now() & " ==== Authentication Finished =================" & vbCrLf & vbCrLf)


        If Result.ToUpper = "SUCCESS" Then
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
        objDbase = DbaseService.getInstance

        Dim objLogInOut As LogInOutService
        objLogInOut = LogInOutService.getInstance

        Guestname = Replace(userContext.guestName, "'", "''")  '---- Only for database operation

        Ctime = Now

        Dim objSysconfig As New CSysConfig
        Dim AuthInGuestName As String = Trim(objSysconfig.GetConfig("AuthInGuestName"))

        If AuthInGuestName.ToUpper = "BOTH" Then

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                  "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') " & _
                                          "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (Guest.GuestStatus = 'A') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

        ElseIf AuthInGuestName.ToUpper = "FN" Then

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                  "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestFirstName = '" & Guestname & "') " & _
                                          "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (Guest.GuestStatus = 'A') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"
        Else

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                  "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "') " & _
                                          "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (Guest.GuestStatus = 'A') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"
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

    Public Function reNew(ByRef userContext As UserContext) As String Implements IPMSService.reNew
        Return Nothing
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



