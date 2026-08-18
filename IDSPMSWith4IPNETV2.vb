Imports System.Data.Odbc
Imports TekRadiusV1

Public Class IDSPMSWith4IPNETV2
    Implements IPMSService


    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin

        Dim objLogInOut As LogInOutService
        Dim ObjPlan As New CPlan
        Dim objMail As MailService

        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        ObjElog.write2LogFile(userContext.userId, Now() & " ==== START Newlogin Process ==================" & vbCrLf)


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

        Dim TotalUsers As String = objSysConfig.GetConfig("TotalConcurUsers")

        Try

            Dim AuthStatus As Boolean
            AuthStatus = DoAuthentication(userContext) '-- Authentication with RoomNo. and LastName

            '----------------------- START COMPLEMENTARY FREE ROOM ACCESS OR NOT -------------------------------------

            If AuthStatus = True Then
                Dim EnableFreeAccess As String = objSysConfig.GetConfig("FreeRoomAccess")

                If UCase(EnableFreeAccess) = "TRUE" Then ' Check the FreeAccess Enable or Not in hotel
                    Dim RNFreeAccess As New RoomFreeAccess.FreeAccess

                    Dim IsAvilFree As Boolean = False
                    IsAvilFree = RNFreeAccess.IsAvailFreeAccessWithGuestID(userContext.roomNo, userContext.item("grcid"))  'FreeAccess available for a guest

                    If IsAvilFree Then 'FreeAccess available for a guest
                        Dim FreePlanId As Long = objSysConfig.GetConfig("FreeRoomPlanId")
                        userContext.selectedPlanId = FreePlanId
                        userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

                    ElseIf userContext.item("charge") = "YES" Then
                        userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE
                    Else
                        Return "PLEASE SELECT A PLAN"
                    End If
                End If
            End If
            '----------------------- END COMPLEMENTARY FREE ROOM ACCESS OR NOT ------------------------------------

            If AuthStatus Then

                If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"

                '- START insert userid and password to users table ---- "MSSQL Table"

                Dim userName, userpassword As String
                Dim occurence As Integer

                Dim planValidity, accessTime As Long
                Dim Bandwidth As Integer

                Dim obj_tekRadius As TekRadius
                obj_tekRadius = TekRadius.getInstance

                Dim AuthInGuestName As String = Trim(objSysConfig.GetConfig("AuthInGuestName"))

                If UCase(AuthInGuestName) = "LN" Then
                    userName = userContext.userId & "_" & userContext.guestName & "_" & Now.ToString("ddMMHHmmss")
                    userpassword = userContext.guestName '& userContext.guestName
                    userpassword = Mid(userpassword, 1, 10)
                Else
                    userName = userContext.userId & "_" & userContext.regCode & "_" & Now.ToString("ddMMHHmmss")
                    userpassword = userContext.regCode '& userContext.guestName
                End If


                occurence = obj_tekRadius.Check_user(userName)

                ObjPlan.getPlaninfo(userContext.selectedPlanId)

                accessTime = ObjPlan.planTime
                planValidity = ObjPlan.planValidity
                Bandwidth = ObjPlan.planBWDN

                If occurence < 1 Then

                    Dim IsEnableBandwidth As String = Trim(objSysConfig.GetConfig("IsEnableBandwidth"))

                    If UCase(IsEnableBandwidth) = "YES" Then
                        obj_tekRadius.adduser(userName, userpassword, accessTime, planValidity, TotalUsers, Bandwidth)
                    Else
                        obj_tekRadius.adduser(userName, userpassword, accessTime, planValidity, TotalUsers)
                    End If

                    userContext.item("Tekradiusuname") = userName ''userName
                    userContext.item("TekradiusPassword") = userpassword ''"test"
                    ObjElog.write2LogFile(userContext.userId, Now() & " -- Radius" & vbCrLf _
                                                & "-------------------- Radius Username: " & userName & vbCrLf _
                                                & "-------------------- Radius Password: " & userpassword & vbCrLf _
                                                & "-------------------- Bandwidth      : " & Bandwidth & vbCrLf _
                                                & "-------------------- Successfully inserted" & vbCrLf)
                Else
                    userContext.item("Tekradiusuname") = userName ''userName
                    userContext.item("TekradiusPassword") = userpassword ''"test"
                    ObjElog.write2LogFile(userContext.userId, Now() & " -- Radius Already Existing" & vbCrLf _
                                                & "-------------------- Radius Username: " & userName & vbCrLf _
                                                & "-------------------- Radius Password: " & userpassword & vbCrLf)
                End If
                '-------- Here I have to conform user name success fully inserted or not

                ObjElog.write2LogFile(userContext.userId, Now() & " ==== END Newlogin Process ====================" & vbCrLf)

                Return "Success"

            Else

                Dim tmsg As String = "INVALID CREDENTIAL"

                objLogInOut = LogInOutService.getInstance
                objLogInOut.loginfail(userContext, tmsg)

                objMail = MailService.getInstance
                objMail.SendAdminMail(userContext, ErrTypes.RREGLF)

                ObjElog.write2LogFile(userContext.userId, Now() & " ==== END Newlogin Process ====================" & vbCrLf)
                Return tmsg

            End If
        Catch ex As Exception
            ObjElog.writeExceptionLogFile("AAA", ex)
            Return "Dear Guest!There is some technical problem,Kindly report to admin!"
        End Try

    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin

        Dim objGuest As GuestService
        Dim accessTime As Long
        Dim objPlan As New CPlan
        Dim ObjElog As LoggerService
        Dim objLogInOut As LogInOutService
        userContext.item("serviceaccess") = SERVICETYPE.CHARGED

        ObjElog = LoggerService.gtInstance
        ObjElog.write2LogFile(userContext.userId, Now() & " ==== START Re-login Process ==================" & vbCrLf)


        If userContext.item("usermac") <> "" Or userContext.item("usermac") <> Nothing Then

            '--------- START get Planid from plans table ---------------

            Dim DeviceRecMsg As String = ""
            Dim MaxDevLimit As String
            Dim MaxMACLimit As String
            objPlan.getPlaninfo(userContext.item("planid"), "", "")
            MaxDevLimit = objPlan.TotalConCurrentDev
            MaxMACLimit = MaxDevLimit
            '--------- END get Planid from plans table -----------------

            If userContext.pmsVersion = "7.2" Then '------- Device Limitation

                If userContext.item("loginbycookie") = False Then

                    objLogInOut = LogInOutService.getInstance
                    If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.item("usermac")) Then
                        If MaxDevLimit = "" Then MaxDevLimit = "0"


                        ObjElog = LoggerService.gtInstance

                        objLogInOut = LogInOutService.getInstance
                        If objLogInOut.IsReachedMaxDev(userContext.item("billid"), MaxDevLimit) Then

                            ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Device Limit Reached -- MaxDevice Limit:" & MaxDevLimit & " ---- MAC : " & userContext.item("usermac") & vbCrLf)

                            ObjElog.write2LogFile(userContext.userId, Now() & " ==== END Re-login Process ====================" & vbCrLf)
                            userContext.item("devreachmsg") = "MAXDEVREACHED"
                            Return "MAXDEVREACHED"

                        Else
                            ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.item("usermac") & vbCrLf)
                        End If
                    End If
                End If


            ElseIf userContext.pmsVersion = "7.3" Then '------- MAC Limitation

                objLogInOut = LogInOutService.getInstance
                If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.item("usermac")) Then
                    If MaxMACLimit = "" Then MaxMACLimit = "0"

                    ObjElog = LoggerService.gtInstance

                    objLogInOut = LogInOutService.getInstance
                    If objLogInOut.IsReachedMaxMAC(userContext.item("billid"), MaxMACLimit) Then

                        ObjElog.write2LogFile(userContext.roomNo, Now() & " **** MAC Limit Reached, MAC : " & userContext.item("usermac") & vbCrLf)

                        ObjElog.write2LogFile(userContext.userId, Now() & " ==== END Re-login Process ====================" & vbCrLf)
                        userContext.item("devreachmsg") = "MAXMACREACHED"
                        Return "MAXMACREACHED"

                    Else
                        ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.item("usermac") & vbCrLf)
                    End If
                End If
            End If
        Else
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(userContext.roomNo, Now() & " -- MAC Address not get from gateway" & vbCrLf)
        End If

        If userContext.item("loginbycookie") = True Then

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(userContext.roomNo, Now() & " ************************ Cookie based login ************************" & vbCrLf)
        End If



        If userContext.item("accessgrant") Is Nothing Then
            objPlan.getPlaninfo(userContext.selectedPlanId)
            accessTime = objPlan.planTime
        Else
            If userContext.item("accessgrant") Then
                accessTime = userContext.item("remainingtime")
            Else
                accessTime = userContext.item("remainingtime")
            End If
        End If


        '---------------- START Get UserId and password for re-login  ----
        objGuest = GuestService.getInstance
        objGuest.GetRadiusUsrIdAndPwd(userContext)
        '---------------- END Get UserId and password for re-login  ----

        ObjElog = LoggerService.gtInstance

        Dim obj_tekRadius As TekRadius
        obj_tekRadius = TekRadius.getInstance
        Dim temp_username As String = userContext.item("Tekradiusuname")
        obj_tekRadius.UpdateUser(temp_username, accessTime)


        ObjElog.write2LogFile(userContext.userId, Now() & " -- Radius" & vbCrLf _
                                    & "-------------------- Radius Username: " & userContext.item("Tekradiusuname") & vbCrLf _
                                    & "-------------------- Radius Password: " & userContext.item("TekradiusPassword") & vbCrLf _
                                    & "-------------------- Radius RemainingTime  : " & accessTime & vbCrLf _
                                    & "-------------------- Successfully Updated" & vbCrLf)

        ObjElog.write2LogFile(userContext.userId, Now() & " ==== END Re-login Process ====================" & vbCrLf)

        Return "Success"

    End Function

    'Private Function DoAuthentication(ByRef userCntxt As UserContext) As Boolean

    '    Dim sqlQuery As String

    '    Dim objSysconfig As New CSysConfig
    '    Dim objElog As LoggerService
    '    Dim objPlan As New CPlan
    '    Dim objDbase As DbaseService
    '    Dim Ds As DataSet
    '    Dim Result As String = ""
    '    Dim Guestname As String = ""

    '    objElog = LoggerService.gtInstance

    '    objDbase = DbaseService.getInstance

    '    Guestname = Replace(userCntxt.guestName, "'", "''") '---- Only for database operation

    '    Dim AuthInGuestName As String = Trim(objSysconfig.GetConfig("AuthInGuestName"))

    '    If UCase(AuthInGuestName) = "LN" Then
    '        sqlQuery = "Select guestid,GuestName from guest where GuestRoomNo = '" & userCntxt.roomNo & "' and GuestName = '" & Guestname & "' and GuestStatus = 'A'"
    '    Else
    '        sqlQuery = "Select guestid,GuestName from guest where GuestRoomNo = '" & userCntxt.roomNo & "' and GuestRegCode = '" & userCntxt.regCode & "' and GuestStatus = 'A'"
    '    End If


    '    Ds = objDbase.DsWithoutUpdate(sqlQuery)

    '    If Ds.Tables(0).Rows.Count > 0 Then
    '        userCntxt.item("grcid") = Ds.Tables(0).Rows(0).Item("GuestId")

    '        If Not IsDBNull(Ds.Tables(0).Rows(0).Item("GuestName")) Then

    '            userCntxt.item("companycode") = Ds.Tables(0).Rows(0).Item("GuestName")

    '            Dim EnableDiscount As String = Trim(objSysconfig.GetConfig("EnableRoomBlock"))

    '            If EnableDiscount.ToUpper = "YES" Then
    '                FindDiscount(userCntxt)
    '            End If
    '            Result = "SUCCESS"

    '        End If
    '    Else
    '        Result = "FAILURE"

    '    End If

    '    If UCase(AuthInGuestName) = "LN" Then

    '        objElog = LoggerService.gtInstance
    '        objElog.write2LogFile(userCntxt.roomNo, Now() & " ---- Authentication Started ------------------" & vbCrLf _
    '                                & "--------------------  Room Number: " & userCntxt.roomNo & vbCrLf _
    '                                & "--------------------  Last Name: " & Guestname & vbCrLf _
    '                                & "--------------------  Auth. Status: " & Result & vbCrLf _
    '                                & Now() & " ---- Authentication Finished ------------------" & vbCrLf & vbCrLf)

    '    Else

    '        objElog = LoggerService.gtInstance
    '        objElog.write2LogFile(userCntxt.roomNo, Now() & " ---- Authentication Started ------------------" & vbCrLf _
    '                                & "--------------------  Room Number: " & userCntxt.roomNo & vbCrLf _
    '                                & "--------------------  Reg.Code: " & userCntxt.regCode & vbCrLf _
    '                                & "--------------------  Auth. Status: " & Result & vbCrLf _
    '                                & Now() & " ---- Authentication Finished ------------------" & vbCrLf & vbCrLf)
    '    End If


    '    If Result.ToUpper = "SUCCESS" Then
    '        Return True
    '    Else
    '        Return False
    '    End If


    'End Function

    Public Function DoAuthentication(ByRef userCntxt As UserContext) As Boolean

        Dim sqlQuery, Guestname As String
        Dim Result As String = ""
        Dim NoofDays As Long = 0
        Dim objSysconfig As New CSysConfig
        Dim objElog As LoggerService
        Dim objPlan As New CPlan
        Dim objDbase As DbaseService
        Dim Ds As DataSet

        Guestname = Replace(userCntxt.guestName, "'", "''") '---- Only for database operation

        objElog = LoggerService.gtInstance

        objDbase = DbaseService.getInstance

        Dim AuthInGuestName As String = Trim(objSysconfig.GetConfig("AuthInGuestName"))

        If AuthInGuestName.ToUpper = "BOTH" Then
            sqlQuery = "SELECT guestid, GuestName, GuestChkInTime, GuestExpChkOutTime FROM guest WHERE (GuestRoomNo = '" & userCntxt.roomNo & "') AND (GuestName = '" & Guestname & "' OR GuestFirstName = '" & Guestname & "') AND GuestStatus = 'A'"

        ElseIf AuthInGuestName.ToUpper = "FN" Then
            sqlQuery = "SELECT guestid, GuestName, GuestChkInTime, GuestExpChkOutTime FROM guest WHERE GuestRoomNo = '" & userCntxt.roomNo & "' AND GuestFirstName = '" & Guestname & "' and GuestStatus = 'A'"

        ElseIf AuthInGuestName.ToUpper = "LN" Then

            sqlQuery = "SELECT guestid, GuestName, GuestChkInTime, GuestExpChkOutTime FROM guest WHERE GuestRoomNo = '" & userCntxt.roomNo & "' AND GuestName = '" & Guestname & "' and GuestStatus = 'A'"

        Else
            sqlQuery = "Select guestid,GuestName from guest where GuestRoomNo = '" & userCntxt.roomNo & "' and GuestRegCode = '" & userCntxt.regCode & "' and GuestStatus = 'A'"
        End If



        Ds = objDbase.DsWithoutUpdate(sqlQuery)

        If Ds.Tables(0).Rows.Count > 0 Then

            userCntxt.item("grcid") = Ds.Tables(0).Rows(0).Item("GuestId")
            userCntxt.item("guestName") = Ds.Tables(0).Rows(0).Item("GuestName")

            Result = "SUCCESS"
            'Return True
        Else
            Result = "FAILURE"
            'Return False
        End If

        If UCase(AuthInGuestName) = "LN" Then

            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userCntxt.roomNo, Now() & " ---- Authentication Started ------------------" & vbCrLf _
                                    & "--------------------  Room Number: " & userCntxt.roomNo & vbCrLf _
                                    & "--------------------  Last Name: " & Guestname & vbCrLf _
                                    & "--------------------  Auth. Status: " & Result & vbCrLf _
                                    & Now() & " ---- Authentication Finished ------------------" & vbCrLf & vbCrLf)

        Else

            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userCntxt.roomNo, Now() & " ---- Authentication Started ------------------" & vbCrLf _
                                    & "--------------------  Room Number: " & userCntxt.roomNo & vbCrLf _
                                    & "--------------------  Reg.Code: " & userCntxt.regCode & vbCrLf _
                                    & "--------------------  Auth. Status: " & Result & vbCrLf _
                                    & Now() & " ---- Authentication Finished ------------------" & vbCrLf & vbCrLf)
        End If


        If UCase(Result) = "SUCCESS" Then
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
        Dim RefResultset As Odbc.OdbcDataReader

        objElog = LoggerService.gtInstance

        objDbase = DbaseService.getInstance

        sqlQuery = "Select DiscountCompanyname, DiscountPercentage from Discount where DiscountCompanycode = '" & userCntxt.item("companycode") & "' and DiscountIsActive = 1"

        RefResultset = objDbase.querySelect(sqlQuery)

        If RefResultset.HasRows Then

            If Not IsDBNull(RefResultset("DiscountCompanyname")) Then
                userCntxt.item("compname") = RefResultset("DiscountCompanyname")
            End If

            If Not IsDBNull(RefResultset("DiscountPercentage")) Then
                userCntxt.item("compdiscount") = RefResultset("DiscountPercentage")

                ' ----------START If Complementary means, Access time 24 hour
                If userCntxt.item("compdiscount") = "100" Then

                    userCntxt.selectedPlanId = objSysconfig.GetConfig("Complementary")
                End If
                ' ----------END If Complementary means, Access time 24 hour

            End If


            Return True
        Else
            Return False
        End If
        RefResultset.Close()

    End Function

    Public Function reNew(ByRef userContext As UserContext) As String Implements IPMSService.reNew
        Return Nothing
    End Function

    Public Function doAuth(ByRef userContext As UserContext) As Boolean Implements IPMSService.doAuth
        Dim sqlQuery As String

        Dim objSysconfig As New CSysConfig
        Dim objElog As LoggerService
        Dim objPlan As New CPlan
        Dim objDbase As DbaseService
        Dim Ds As DataSet
        Dim Result As String = ""
        Dim Guestname As String = ""

        objElog = LoggerService.gtInstance

        objDbase = DbaseService.getInstance

        Guestname = Replace(userContext.guestName, "'", "''") '---- Only for database operation

        Dim AuthInGuestName As String = Trim(objSysconfig.GetConfig("AuthInGuestName"))

        If UCase(AuthInGuestName) = "LN" Then
            sqlQuery = "Select guestid,GuestName from guest where GuestRoomNo = '" & userContext.roomNo & "' and GuestName = '" & Guestname & "' and GuestStatus = 'A'"
        Else
            sqlQuery = "Select guestid,GuestName from guest where GuestRoomNo = '" & userContext.roomNo & "' and GuestRegCode = '" & userContext.regCode & "' and GuestStatus = 'A'"
        End If


        Ds = objDbase.DsWithoutUpdate(sqlQuery)

        If Ds.Tables(0).Rows.Count > 0 Then
            userContext.item("grcid") = Ds.Tables(0).Rows(0).Item("GuestId")

            If Not IsDBNull(Ds.Tables(0).Rows(0).Item("GuestName")) Then

                userContext.item("companycode") = Ds.Tables(0).Rows(0).Item("GuestName")

                Dim EnableDiscount As String = Trim(objSysconfig.GetConfig("EnableRoomBlock"))

                If EnableDiscount.ToUpper = "YES" Then
                    FindDiscount(userContext)
                End If
                Result = "SUCCESS"

            End If
        Else
            Result = "FAILURE"

        End If

        If UCase(AuthInGuestName) = "LN" Then

            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userContext.roomNo, Now() & " ---- Authentication Started ------------------" & vbCrLf _
                                    & "--------------------  Room Number: " & userContext.roomNo & vbCrLf _
                                    & "--------------------  Last Name: " & Guestname & vbCrLf _
                                    & "--------------------  Auth. Status: " & Result & vbCrLf _
                                    & Now() & " ---- Authentication Finished ------------------" & vbCrLf & vbCrLf)

        Else

            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userContext.roomNo, Now() & " ---- Authentication Started ------------------" & vbCrLf _
                                    & "--------------------  Room Number: " & userContext.roomNo & vbCrLf _
                                    & "--------------------  Reg.Code: " & userContext.regCode & vbCrLf _
                                    & "--------------------  Auth. Status: " & Result & vbCrLf _
                                    & Now() & " ---- Authentication Finished ------------------" & vbCrLf & vbCrLf)
        End If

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
        Dim objSysconfig As New CSysConfig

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

            If objLogInOut.MACBasedRT_FIAS(userContext.roomNo, Guestname, userContext.machineId) = False Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login
                userContext.item("accessgrant") = Nothing
                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Call New Login " & vbCrLf)

                Return 0

            Else
                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Call Re-Login " & vbCrLf)
            End If
        End If
        '-------------------- END If Device limit reached, Forece to Call NEW login ---------


        Dim AuthInGuestName As String = Trim(objSysconfig.GetConfig("AuthInGuestName"))

        If UCase(AuthInGuestName) = "LN" Then
            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                   "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (GuestName = '" & Guestname & "') " & _
                                       " AND LogDetails.LoginExpTime > '" & Ctime & "') ORDER BY  LogDetails.LoginId DESC"
        Else
            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                   "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (GuestRegCode = '" & userContext.regCode & "') " & _
                                       " AND LogDetails.LoginExpTime > '" & Ctime & "') ORDER BY  LogDetails.LoginId DESC"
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



