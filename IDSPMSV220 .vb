Public Class IDSPMSV220
    Implements IPMSService

    Const PMSName As String = "IDS"
    Const PMSVersion As String = "2.0.0"

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin

        Dim billId, loginId As String
        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults
        Dim objBill As BillService
        Dim objLogInOut As LogInOutService
        Dim objMail As MailService

        '----------------------- START Blocked Room -----------------------------------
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
        AuthStatus = DoAuthenticationWithLN(userContext) '-- Authentication with RoomNo. and LastName

        '----------------------- START COMPLEMENTARY FREE ROOM ACCESS OR NOT -------------------------------------

        If AuthStatus = True Then
            Dim EnableFreeAccess As String = objSysConfig.GetConfig("FreeRoomAccess")

            If UCase(EnableFreeAccess) = "TRUE" Then ' Check the FreeAccess Enable or Not in hotel
                Dim RNFreeAccess As New RoomFreeAccess.FreeAccess

                Dim IsMultiLan As String = Trim(objSysConfig.GetConfig("IsMulLanguage"))
                Dim IsAvilFree As Boolean = False

                If UCase(IsMultiLan) = "YES" Then
                    IsAvilFree = RNFreeAccess.IsAvailFreeAccessWithGuestID_Lang(userContext.roomNo, userContext.item("grcid"))  'FreeAccess available for a guest
                Else
                    IsAvilFree = RNFreeAccess.IsAvailFreeAccessWithGuestID(userContext.roomNo, userContext.item("grcid"))  'FreeAccess available for a guest
                End If

                If IsAvilFree Then 'FreeAccess available for a guest
                    Dim FreePlanId As Long = objSysConfig.GetConfig("FreeRoomPlanId")
                    userContext.selectedPlanId = FreePlanId
                    userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

                ElseIf userContext.item("charge") = "YES" Then
                    userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE
                Else
                    Return "PLAN SELECTION"
                End If
            End If
        End If
        '----------------------- END COMPLEMENTARY FREE ROOM ACCESS OR NOT -------------------------------------


        '----------------------- FREE ROOM ACCESS START -------------------------------
        Dim chkFreeAccess As New FreeAccess(userContext.roomNo)

        If chkFreeAccess.isFreeRoom() Then
            userContext.selectedPlanId = chkFreeAccess.freePlanId
            userContext.item("serviceaccess") = SERVICETYPE.FREE

        Else
            userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

        End If
        '----------------------- FREE ROOM ACCESS END ---------------------------------


        If AuthStatus Then

            If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"

            iGatewayFact = GatewayServiceFactory.getInstance
            iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
            iGatewayResult = iGateway.add(userContext)

            If UCase(iGatewayResult.gtStatus) = "OK" Then

                userContext.item("logintime") = Now

                Dim IsMultiLan As String = Trim(objSysConfig.GetConfig("IsMulLanguage"))

                If UCase(IsMultiLan) = "YES" Then
                    Dim T_Date As String = Now.ToString("MM/dd/yyyy HH:mm:ss: fff")
                    userContext.item("logintime") = T_Date
                End If

                objBill = BillService.getInstance
                billId = objBill.RaiseBill(userContext)
                userContext.item("billid") = billId

                objLogInOut = LogInOutService.getInstance

                If userContext.pmsVersion = "2.2.1" Then     '------- MAC Limitation
                    loginId = objLogInOut.loginWithMACLimit(userContext, 1)

                ElseIf userContext.pmsVersion = "2.2.2" Then '------- Device Limitation
                    loginId = objLogInOut.loginWithDevLimit(userContext, 1)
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
            If userContext.item("errormsg") <> Nothing Or userContext.item("errormsg") <> "" Then
                userContext.item("pmsrcode") = "6"
                tmsg = userContext.item("errormsg")
            Else
                tmsg = "Invalid Roomno and Lastname , please call reception for Roomno and lastname"

                userContext.item("pmsrcode") = "6"
                userContext.item("pmsrmessage") = "Invalid Roomno and Lastname"
            End If

            objLogInOut = LogInOutService.getInstance
            objLogInOut.loginfail(userContext, tmsg)


            objMail = MailService.getInstance
            objMail.SendAdminMail(userContext, ErrTypes.RLF)

            Return tmsg

        End If

    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin

        Dim loginId As String
        Dim DeleteMAC As String = "NA"
        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults
        Dim objLogInOut As LogInOutService
        Dim objMail As MailService

        userContext.item("serviceaccess") = SERVICETYPE.CHARGED

        Dim objSysConfig As New CSysConfig
        Dim MacChangeOpt As String = Trim(objSysConfig.GetConfig("MACChangeOption"))


        ' --------------------START If Guest checkout then try to Re-login, it will not happen (AllowInetAfterChkOut = "NO") ----
        Dim InetAftChkOut As String = Trim(objSysConfig.GetConfig("AllowInetAfterChkOut"))

        If UCase(InetAftChkOut) = "NO" Then
            Dim AuthStatus As Boolean
            AuthStatus = DoAuthenticationWithLN(userContext) '-- Authentication with RoomNo. and LastName

            If AuthStatus = False Then
                Dim ObjElog As LoggerService
                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(userContext.roomNo, Now() & " ----- Guest Checkout")

                Return "Invalid Roomno and Lastname , please call reception for Roomno and lastname"
            End If

        End If


        If userContext.pmsVersion = "2.2.2" Then  '------- Device Limitation

            If userContext.item("loginbycookie") = False Then

                '--------- START get Planid from plans table ---------------
                Dim objPlan As New CPlan
                Dim MaxDevLimit As String
                objPlan.getPlaninfo(userContext.item("planid"), "", "")
                MaxDevLimit = objPlan.TotalConCurrentDev
                '--------- END get Planid from plans table -----------------

                objLogInOut = LogInOutService.getInstance
                If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                    If MaxDevLimit = "" Then MaxDevLimit = "0"

                    Dim ObjElog As LoggerService
                    ObjElog = LoggerService.gtInstance

                    objLogInOut = LogInOutService.getInstance
                    If objLogInOut.IsReachedMaxDev(userContext.item("billid"), MaxDevLimit) Then

                        ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Device Limit Reached -- MaxDevice Limit:" & MaxDevLimit & " ---- MAC : " & userContext.machineId & vbCrLf)
                        userContext.item("devreachmsg") = "MAXDEVREACHED"

                        '------------- START Delete first login MAC, Once device limit reached ---------
                        Dim DelMacLmtRec As String = Trim(objSysConfig.GetConfig("IsEnableDelMacLmtRec"))
                        If UCase(DelMacLmtRec) = "YES" Then
                            objLogInOut = LogInOutService.getInstance
                            DeleteMAC = objLogInOut.FetchFirstLoginMACForDel(userContext.item("billid"))
                        Else
                            Return "MAXDEVREACHED"
                        End If
                        '------------- END Delete first login MAC, Once device limit reached ---------

                    Else
                        ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
                    End If
                End If
            End If


        ElseIf userContext.pmsVersion = "2.2.1" Then '------- MAC Limitation

            '--------- START get Planid from plans table ---------------
            Dim objPlan As New CPlan
            Dim MaxMACLimit As String
            objPlan.getPlaninfo(userContext.item("planid"), "", "")
            MaxMACLimit = objPlan.TotalConCurrentDev
            '--------- END get Planid from plans table -----------------

            objLogInOut = LogInOutService.getInstance
            If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                If MaxMACLimit = "" Then MaxMACLimit = "0"

                Dim ObjElog As LoggerService
                ObjElog = LoggerService.gtInstance

                objLogInOut = LogInOutService.getInstance
                If objLogInOut.IsReachedMaxMAC(userContext.item("billid"), MaxMACLimit) Then

                    ObjElog.write2LogFile(userContext.roomNo, Now() & " **** MAC Limit Reached -- MaxDevice Limit:" & MaxMACLimit & " ---- MAC : " & userContext.machineId & vbCrLf)
                    userContext.item("devreachmsg") = "MAXMACREACHED"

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

            Dim IsMultiLan As String = Trim(objSysConfig.GetConfig("IsMulLanguage"))

            If UCase(IsMultiLan) = "YES" Then
                Dim T_Date As String = Now.ToString("MM/dd/yyyy HH:mm:ss: fff")
                userContext.item("logintime") = T_Date
            End If

            objLogInOut = LogInOutService.getInstance

            If userContext.pmsVersion = "2.2.1" Then      '------- MAC Limitation
                loginId = objLogInOut.loginWithMACLimit(userContext, 1)

            ElseIf userContext.pmsVersion = "2.2.2" Then  '------- Device Limitation
                loginId = objLogInOut.loginWithDevLimit(userContext, 1)
            Else
                loginId = objLogInOut.login(userContext, 1)
            End If


            objMail = MailService.getInstance

            If UCase(userContext.machineId) = UCase(userContext.item("oldmac")) Then
                objMail.SendAdminMail(userContext, ErrTypes.ndxRReLANS)
            Else

                '------- START MAC change option is enable or disable --------
                If UCase(MacChangeOpt) = "NO" Then

                    '-------------- START Here delete first login mac ---------------
                    Dim DelMacLmtRec As String = Trim(objSysConfig.GetConfig("IsEnableDelMacLmtRec"))
                    If UCase(DelMacLmtRec) = "YES" Then

                        Dim ObjElog As LoggerService

                        If DeleteMAC <> "NA" Then
                            userContext.item("oldmac") = DeleteMAC
                            iGateway.delete(userContext)
                            If UCase(iGatewayResult.gtStatus) = "OK" Then

                                '---------------- Update the Deleted MAC Status
                                objLogInOut = LogInOutService.getInstance
                                objLogInOut.UpdateDeleteStatus(DeleteMAC)

                                ObjElog = LoggerService.gtInstance
                                ObjElog.write2LogFile(userContext.roomNo, Now() & " --- Successfully Deleted -- MAC :" & DeleteMAC & vbCrLf)
                            Else

                                ObjElog = LoggerService.gtInstance
                                ObjElog.write2LogFile(userContext.roomNo, Now() & " --- Deletion Failure -- MAC :" & DeleteMAC & vbCrLf)
                            End If
                        End If
                    End If
                    '-------------- START Here delete first login mac ---------------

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

            If userContext.pmsVersion = "2.2.1" Then      '------- MAC limitation
                loginId = objLogInOut.loginWithMACLimit(userContext, 0)

            ElseIf userContext.pmsVersion = "2.2.2" Then  '------- Device Limitation
                loginId = objLogInOut.loginWithDevLimit(userContext, 0)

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

    Public Function reNew(ByRef userContext As UserContext) As String Implements IPMSService.reNew
        Return Nothing
    End Function

    ''' <summary>
    ''' Authendicate the guest credential (RoomNumber and LastName)
    ''' </summary>
    ''' <param name="userCntxt"></param>
    ''' <returns>TRUE</returns>
    ''' <remarks>FALSE</remarks>

    Private Function DoAuthenticationWithLN(ByRef userCntxt As UserContext) As Boolean

        Dim sqlQuery, Guestname As String
        Dim Result As String
        Dim objElog As LoggerService
        Dim objDbase As DbaseService
        Dim Ds As DataSet
        Dim objSysconfig As New CSysConfig
        Dim IsEnablePromoCode As String
        Dim PromoCodePlanid As String = ""

        IsEnablePromoCode = Trim(objSysconfig.GetConfig("IsEnablePromoCode"))

        Guestname = Replace(userCntxt.guestName, "'", "''") '---- Only for database operation

        objElog = LoggerService.gtInstance

        objDbase = DbaseService.getInstance

        sqlQuery = "Select guestid,GuestName from guest where GuestRoomNo = '" & userCntxt.roomNo & "' and GuestName = '" & Guestname & "' and GuestStatus = 'A'"

        Ds = objDbase.DsWithoutUpdate(sqlQuery)

        If Ds.Tables(0).Rows.Count > 0 Then
            userCntxt.item("grcid") = Ds.Tables(0).Rows(0).Item("GuestId")
            userCntxt.item("guestName") = Ds.Tables(0).Rows(0).Item("GuestName")

            Result = "SUCCESS"

            If userCntxt.item("logintype") = LOGINTYPE.NEWLOGIN Then

                If UCase(IsEnablePromoCode) = "YES" Then
                    If userCntxt.item("companycode") <> Nothing Or userCntxt.item("companycode") <> "" Then


                        If FindDiscount(userCntxt) Then
                            Result = "SUCCESS"
                        Else
                            Result = "FAILURE"
                        End If

                    Else
                        PromoCodePlanid = Trim(objSysconfig.GetConfig("PromoCodePlanid"))
                        If userCntxt.selectedPlanId = PromoCodePlanid Then

                            Result = "FAILURE"
                            userCntxt.item("errormsg") = "PROMOCODE IS EMPTY"
                            objElog.write2LogFile(userCntxt.roomNo, Now() & " ---- Promo Code is Empty" & vbCrLf)
                        Else
                            Result = "SUCCESS"
                        End If

                    End If
                Else
                    Result = "SUCCESS"
                End If
            End If
        Else
            Result = "FAILURE"
        End If


        objElog.write2LogFile(userCntxt.roomNo, Now() & " ==== Authentication Started ==================" & vbCrLf _
                                & "--------------------  Room Number: " & userCntxt.roomNo & vbCrLf _
                                & "--------------------  Last Name: " & Guestname & vbCrLf _
                                & "--------------------  MAC: " & userCntxt.machineId & vbCrLf _
                                & "--------------------  Auth. Status: " & Result & vbCrLf _
                                & Now() & " ==== Authentication Finished =================" & vbCrLf & vbCrLf)

        If Result = "SUCCESS" Then
            Return True
        Else
            Return False
        End If


    End Function

    Private Function FindDiscount(ByRef userCntxt As UserContext) As Boolean

        Dim sqlQuery As String

        Dim objSysconfig As New CSysConfig
        Dim objElog As LoggerService
        Dim objPlan As New CPlan
        Dim objDbase As DbaseService
        Dim Ds As DataSet
        Dim CompanyCode As String = ""
        Dim EndDate As Date
        Dim StartDate As Date
        objElog = LoggerService.gtInstance
        objDbase = DbaseService.getInstance

        sqlQuery = "SELECT DiscountCompanyname, DiscountCompanyCode, DiscountBandwidth, DiscountStartDate, DiscountEndDate FROM Discount WHERE DiscountCompanycode = '" & userCntxt.item("companycode") & "' AND DiscountType = 1"

        Ds = objDbase.DsWithoutUpdate(sqlQuery)

        If Ds.Tables(0).Rows.Count > 0 Then


            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userCntxt.roomNo, Now() & " ---- PromoCode is VALID" & vbCrLf)

            userCntxt.item("compname") = Ds.Tables(0).Rows(0).Item("DiscountCompanyname")
            userCntxt.item("compbandwidth") = Ds.Tables(0).Rows(0).Item("DiscountBandwidth")
            StartDate = Ds.Tables(0).Rows(0).Item("DiscountStartDate")
            EndDate = Ds.Tables(0).Rows(0).Item("DiscountEndDate")

            If StartDate <= Now() And EndDate >= Now() Then

                objElog.write2LogFile(userCntxt.roomNo, Now() & " ---- PromoCode is VALID, StartDate: " & StartDate & " -- EndDate: " & EndDate & vbCrLf)
                Return True
            Else
                userCntxt.item("errormsg") = "PROMOCODE IS EXPIRED"
                objElog.write2LogFile(userCntxt.roomNo, Now() & " ---- PromoCode is Expired, StartDate: " & StartDate & " -- EndDate: " & EndDate & vbCrLf)
                Return False
            End If

        Else
            userCntxt.item("errormsg") = "PROMOCODE INVALID"
            objElog.write2LogFile(userCntxt.roomNo, Now() & " ---- PromoCode is INVALID" & vbCrLf)
            Return False
        End If

    End Function

    Public Function doAuth(ByRef userContext As UserContext) As Boolean Implements IPMSService.doAuth
        Dim sqlQuery, Guestname As String
        Dim Result As String
        Dim objElog As LoggerService
        Dim objDbase As DbaseService
        Dim Ds As DataSet
        Dim objSysconfig As New CSysConfig
        Dim IsEnablePromoCode As String
        Dim PromoCodePlanid As String = ""

        IsEnablePromoCode = Trim(objSysconfig.GetConfig("IsEnablePromoCode"))

        Guestname = Replace(userContext.guestName, "'", "''") '---- Only for database operation

        objElog = LoggerService.gtInstance

        objDbase = DbaseService.getInstance

        sqlQuery = "Select guestid,GuestName from guest where GuestRoomNo = '" & userContext.roomNo & "' and GuestName = '" & Guestname & "' and GuestStatus = 'A'"

        Ds = objDbase.DsWithoutUpdate(sqlQuery)

        If Ds.Tables(0).Rows.Count > 0 Then
            userContext.item("grcid") = Ds.Tables(0).Rows(0).Item("GuestId")
            userContext.item("guestName") = Ds.Tables(0).Rows(0).Item("GuestName")

            Result = "SUCCESS"

        Else
            Result = "FAILURE"
        End If


        objElog.write2LogFile(userContext.roomNo, Now() & " ==== Authentication Started ==================" & vbCrLf _
                                & "--------------------  Room Number: " & userContext.roomNo & vbCrLf _
                                & "--------------------  Last Name: " & Guestname & vbCrLf _
                                & "--------------------  MAC: " & userContext.machineId & vbCrLf _
                                & "--------------------  Auth. Status: " & Result & vbCrLf _
                                & Now() & " ==== Authentication Finished =================" & vbCrLf & vbCrLf)

        If Result = "SUCCESS" Then
            Return True
        Else
            Return False
        End If

    End Function

    Public Function getBalaceInet(ByRef userContext As UserContext) As Long Implements IPMSService.getBalaceInet
        Dim SQL_query, OldMAC, CompanyCode As String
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

        Dim objSysConfig As New CSysConfig
        Dim IsMultiLan As String = Trim(objSysConfig.GetConfig("IsMulLanguage"))

        If UCase(IsMultiLan) = "YES" Then
            Dim T_Date As String = Now.ToString("MM/dd/yyyy HH:mm:ss: fff")

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance

            '-------------------- START If Device limit reached, Forece to Call NEW login ---------
            If UCase(userContext.item("devreachmsg")) = "MAXDEVREACHED" Then

                If objLogInOut.MACBasedRT_FIAS(userContext.roomNo, Guestname, userContext.machineId) = False Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login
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
                "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') AND (LogDetails.LoginMAC = '" & userContext.item("cookiemac") & "') " & _
                        "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (Guest.GuestStatus = 'A') AND (LogDetails.LoginExpTime > '" & T_Date & "')) ORDER BY  LogDetails.LoginId DESC"

            ElseIf objLogInOut.MACBasedRT_FIAS(userContext.roomNo, Guestname, userContext.machineId) Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                  "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') AND (LogDetails.LoginMAC = '" & userContext.machineId & "') " & _
                          "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (Guest.GuestStatus = 'A') AND (LogDetails.LoginExpTime > '" & T_Date & "')) ORDER BY  LogDetails.LoginId DESC"
            Else

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                             "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') " & _
                                                     "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (Guest.GuestStatus = 'A') AND (LogDetails.LoginExpTime > '" & T_Date & "')) ORDER BY  LogDetails.LoginBillid DESC, LogDetails.LoginId DESC"
            End If
        Else
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance

            '-------------------- START If Device limit reached, Forece to Call NEW login ---------
            If UCase(userContext.item("devreachmsg")) = "MAXDEVREACHED" Then

                If objLogInOut.MACBasedRT_FIAS(userContext.roomNo, Guestname, userContext.machineId) = False Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login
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
                "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') AND (LogDetails.LoginMAC = '" & userContext.item("cookiemac") & "') " & _
                        "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (Guest.GuestStatus = 'A') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

            ElseIf objLogInOut.MACBasedRT_FIAS(userContext.roomNo, Guestname, userContext.machineId) Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                  "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') AND (LogDetails.LoginMAC = '" & userContext.machineId & "') " & _
                          "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (Guest.GuestStatus = 'A') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"
            Else

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                             "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') " & _
                                                     "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (Guest.GuestStatus = 'A') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginBillid DESC, LogDetails.LoginId DESC"
            End If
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
            If Not IsDBNull(Ds.Tables(0).Rows(0).Item("BillRemarks")) Then
                CompanyCode = Ds.Tables(0).Rows(0).Item("BillRemarks")
            Else
                CompanyCode = ""
            End If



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
                    .item("companycode") = CompanyCode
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



