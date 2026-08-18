Imports System.Data.Odbc

Public Class ELINACouponV001
    Implements IPMSService


    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin

        Dim objGuest As GuestService
        Dim objLogInOut As LogInOutService
        Dim objMail As MailService
        Dim ObjPlan As New CPlan

        Dim ObjSysConfig As New CSysConfig

        userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        Dim ElinaAutoUsername As String

        If DoAuthentication(userContext) Then

            If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"


            If userContext.item("usertype") = EUSERTYPE.COUPON Then
                objGuest = GuestService.getInstance
                If userContext.item("couponcount") <= 0 Or Not objGuest.isValidCoupon(userContext) Then
                    objMail = MailService.getInstance
                    objMail.SendAdminMail(userContext, ErrTypes.CExp)
                    Return "COUPON EXPIRED"

                End If
            End If


            '---------------- START insert userid and password to "radcheck" and "usergroup" table ---- "MYSQL Table"

            Dim ObjElog1 As LoggerService
            ObjElog1 = LoggerService.gtInstance
            'ObjElog1.write2LogFile(userContext.roomNo, Now() & " --------- New Login Process --------- ")

            ObjElog.write2LogFile(userContext.roomNo, Now() & " --------- New Login Process ---------" & vbCrLf _
                              & "--------------------  Plan: " & userContext.selectedPlanId & vbCrLf)


            ObjPlan.getPlaninfo(userContext.selectedPlanId)
            Dim LSGPlanId As Long = ObjSysConfig.GetConfig("LongStayPlanId")

            Dim accessTime As String
            If userContext.selectedPlanId = LSGPlanId Then
                Dim NoofDays As Integer = userContext.item("noofdays")
                accessTime = NoofDays * 86400
            Else
                accessTime = ObjPlan.planTime
            End If

            '---------------- START Create elina userid and password  ----
            objLogInOut = LogInOutService.getInstance
            ElinaAutoUsername = objLogInOut.ElinaGetUsername()

            userContext.item("elinaid") = userContext.roomNo & "_" & ElinaAutoUsername & "_" & Now.ToString("ddMMyyyyHHmmssfff")
            userContext.item("elinapwd") = userContext.roomNo.Trim

            Dim i As Integer
            For i = 0 To 100
                If IsAvilRadcheck(userContext.item("elinaid"), userContext.roomNo) = False Then

                    userContext.item("elinaid") = userContext.roomNo & "_" & ElinaAutoUsername & "_" & Now.ToString("ddMMyyyyHHmmssfff")
                Else

                    mysql_insertintoradcheck(userContext.item("elinaid"), userContext.item("elinapwd"), userContext.roomNo)
                    '  mysql_UpdateRT(userContext.item("elinaid"), accessTime, userContext.roomNo)
                    mysql_insertusergroup(userContext.item("elinaid"), ObjPlan.planName.Trim, userContext.roomNo)
                    Exit For
                End If
            Next

            objGuest = GuestService.getInstance
            objGuest.ElinaUserAdd(userContext.item("grcid"), userContext.item("elinaid"), userContext.item("elinapwd"), userContext.item("usertype"))


            ObjElog.write2LogFile(userContext.roomNo, "================== Elina Ended ==================" & vbCrLf & vbCrLf)

            '---------------- END Create elina userid and password  ----
            Return "Success"
        Else
            'coupon not available write the code to diaply error msg 
            Dim tmsg As String = "Invalid User Id / Password.Try again."
            'objLogInOut = LogInOutService.getInstance
            'objLogInOut.loginfail(userContext, tmsg)

            objMail = MailService.getInstance
            objMail.SendAdminMail(userContext, ErrTypes.CLF)


            Return tmsg

        End If

        '------------------  START Previous version, not find the remaining time, If second device login Not added RT -----------
        'If DoAuthentication(userContext) Then

        '    If userContext.item("usertype") = EUSERTYPE.COUPON Then
        '        objGuest = GuestService.getInstance
        '        If userContext.item("couponcount") <= 0 Or Not objGuest.isValidCoupon(userContext) Then

        '            If UCase(mailserviceenable) = "YES" Then
        '                objMail = MailService.getInstance
        '                objMail.SendAdminMail(userContext, ErrTypes.CExp)
        '            End If
        '            Return "COUPON EXPIRED"

        '        End If
        '    End If

        '    '---------------- START insert userid and password to "radcheck" and "usergroup" table ----

        '    ObjPlan.getPlaninfo(userContext.selectedPlanId)

        '    mysql_insertintoradcheck(userContext.userId.Trim, userContext.password.Trim)
        '    mysql_insertusergroup(userContext.userId.Trim, ObjPlan.planName.Trim)

        '    '---------------- END insert userid and password to "radcheck" and "usergroup" table ----

        '    Return "Success"
        'Else
        '    'coupon not available write the code to diaply error msg 
        '    Dim tmsg As String = "Invalid User Id / Password.Try again."
        '    objLogInOut = LogInOutService.getInstance
        '    objLogInOut.loginfail(userContext, tmsg)

        '    If UCase(mailserviceenable) = "YES" Then
        '        objMail = MailService.getInstance
        '        objMail.SendAdminMail(userContext, ErrTypes.CLF)
        '    End If

        '    Return tmsg

        'End If
        '------------------  END Previous version, not find the remaining time, If second device login Not added RT -----------

    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin
        'Dim isNewMAC As Boolean
        'Dim objMail As MailService


        'userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

        'Dim objSysConfig As New CSysConfig
        'Dim IsAllowOneMAC As String = Trim(objSysConfig.GetConfig("AllowOneMACOnly"))

        'If UCase(IsAllowOneMAC) = "YES" Then
        '    Dim objLogInOut As LogInOutService
        '    If UCase(userContext.machineId) <> UCase(userContext.item("oldmac")) Then
        '        objLogInOut = LogInOutService.getInstance
        '        objLogInOut.loginfail(userContext, "Access Denied")
        '        Return "DIFFERNTMAC"
        '        Exit Function
        '    End If
        'End If

        'Return "Success"


        Dim ObjElog1 As LoggerService
        ObjElog1 = LoggerService.gtInstance
        ObjElog1.write2LogFile(userContext.roomNo, Now() & " --------- Re-Login Process --------- ")

        userContext.item("serviceaccess") = SERVICETYPE.CHARGED
        Dim objGuest As GuestService

        Dim objLogInOut As LogInOutService
        objLogInOut = LogInOutService.getInstance

        If userContext.item("loginbycookie") = False Then

            '--------- START get Planid from plans table ---------------
            Dim objPlan2 As New CPlan
            Dim MaxDevLimit As String
            objPlan2.getPlaninfo(userContext.item("planid"), "", "")
            MaxDevLimit = objPlan2.TotalConCurrentDev
            '--------- END get Planid from plans table -----------------

            If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                If MaxDevLimit = "" Then MaxDevLimit = "0"

                Dim ObjElog As LoggerService
                ObjElog = LoggerService.gtInstance

                objLogInOut = LogInOutService.getInstance
                If objLogInOut.IsReachedMaxDev(userContext.item("billid"), MaxDevLimit) Then

                    ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Device Limit Reached -- MaxDevice Limit:" & MaxDevLimit & " ---- MAC : " & userContext.machineId & vbCrLf)
                    Return "MAXDEVREACHED"
                Else
                    ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
                End If
            End If

        End If


        '-------- START commend for satyam cinema ----------
        'Dim accessTime As Long
        'Dim objPlan As New CPlan

        'userContext.item("serviceaccess") = SERVICETYPE.CHARGED

        'If userContext.item("accessgrant") Is Nothing Then
        '    objPlan.getPlaninfo(userContext.selectedPlanId)
        '    accessTime = objPlan.planTime
        'Else
        '    If userContext.item("accessgrant") Then
        '        accessTime = userContext.item("remainingtime")
        '    Else
        '        accessTime = userContext.item("remainingtime")
        '    End If
        'End If


        'ObjElog1 = LoggerService.gtInstance
        'ObjElog1.write2LogFile(userContext.roomNo, Now() & " --------- RemainingTime:" & accessTime)
        '-------- END commend for satyam cinema ----------

        '---------------- START Get UserId and password for re-login  ----
        'Dim usertype As Integer = 0
        'Dim ElinaAutoUsername As String = ""
        'ElinaAutoUsername = objLogInOut.ElinaGetUsername()
        'userContext.item("elinaid") = userContext.roomNo & "_" & ElinaAutoUsername & "_" & Now.ToString("ddMMyyyyHHmmssfff")
        'userContext.item("elinapwd") = userContext.roomNo.Trim

        '-------- START commend for satyam cinema ----------
        'Dim i As Integer
        'For i = 0 To 100
        '    If IsAvilRadcheck(userContext.item("elinaid"), userContext.roomNo) = False Then

        '        userContext.item("elinaid") = userContext.roomNo & "_" & ElinaAutoUsername & "_" & Now.ToString("ddMMyyyyHHmmssfff")
        '    Else

        '        mysql_insertintoradcheck(userContext.item("elinaid"), userContext.item("elinapwd"), userContext.roomNo)
        '        mysql_UpdateRT(userContext.item("elinaid"), accessTime, userContext.roomNo)
        '        Exit For
        '    End If
        'Next

        'objGuest = GuestService.getInstance
        'objGuest.ElinaUserAdd(userContext.item("grcid"), userContext.item("elinaid"), userContext.item("elinapwd"), usertype)
        '-------- END commend for satyam cinema ----------
        '---------------- END Get UserId and password for re-login  ----


        '---------------- START Get UserId and password for re-login  ----
        objGuest = GuestService.getInstance
        objGuest.GetElinaUsrIdAndPwd(userContext)
        '---------------- END Get UserId and password for re-login  ----
        Return "Success"

    End Function

    Private Function DoAuthentication(ByRef userCntxt As UserContext) As Boolean

        Dim sqlQuery As String
        Dim objDbase As DbaseService
        Dim RefResultset As Odbc.OdbcDataReader

        objDbase = DbaseService.getInstance

        sqlQuery = "Select * from Coupons where CouponUserId = '" & userCntxt.userId & "' And CouponPassword = '" & userCntxt.password & "'"
        RefResultset = objDbase.querySelect(sqlQuery)

        If RefResultset.HasRows Then
            userCntxt.selectedPlanId = RefResultset("CouponPlanid")
            userCntxt.item("grcid") = RefResultset("CouponId")
            userCntxt.item("couponcount") = RefResultset("CouponCount")
            userCntxt.item("coupontype") = RefResultset("CouponType")
            Return True
        Else
            Return False
        End If

    End Function

    Private Function isNewMachineId(ByRef userCntxt As UserContext) As Boolean
        Dim sqlQuery As String
        Dim objDbase As DbaseService
        Dim RefResultset As Odbc.OdbcDataReader


        objDbase = DbaseService.getInstance

        sqlQuery = "Select count(*) as CntMAC from LogDetails Where LoginBillId = " & userCntxt.item("billid") & " And LoginMAC = '" & userCntxt.machineId & "'"
        RefResultset = objDbase.querySelect(sqlQuery)

        If RefResultset.Read Then

            If RefResultset("CntMAC") > 0 Then
                Return False
            Else
                Return True

            End If
        Else
            Return True
        End If
    End Function

    Public Function reNew(ByRef userContext As UserContext) As String Implements IPMSService.reNew

    End Function

    Private Function IsAvilRadcheck(ByVal username As String, ByVal RoomNo As String) As Boolean

        Dim DBConnection As String = ConfigurationSettings.AppSettings("MySQLDBConnection")
        Dim IsExistElinaUser As Integer
        Dim myConnection As OdbcConnection
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        Try
            ' Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" _
            '& "SERVER=" & databaseip & ";" _
            '& "DATABASE=radius;" _
            '& "UID=radius;" _
            '& "PWD=mysqlsecret;" _
            '& "OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384

            Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384


            Dim CommandText As String
            'CommandText = "Select Count(*) as IsUsrExist from radacct where username = '" & username & "' "
            CommandText = "Select Count(*) as IsUsrExist from radcheck where username = '" & username & "' "
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            Dim myCommand As New OdbcCommand(CommandText, myConnection)
            IsExistElinaUser = myCommand.ExecuteScalar()
            myConnection.Close()
            If IsExistElinaUser = 0 Then
                Return True
            Else
                Return False
            End If

        Catch ex As Exception
            Throw ex

        Finally
            If myConnection.State = ConnectionState.Open Then myConnection.Close()
        End Try

    End Function


    '---------------- Start Elina Gateway -------------------------
    '-------------------- Inserting enpaq database radcheck table
    Private Sub mysql_insertintoradcheck(ByVal user_name As String, ByVal password As String, ByVal RoomNo As String)
        Dim DBConnection As String = ConfigurationSettings.AppSettings("MySQLDBConnection")

        Dim myConnection As OdbcConnection
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        Try
            ' Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" _
            '& "SERVER=" & databaseip & ";" _
            '& "DATABASE=radius;" _
            '& "UID=radius;" _
            '& "PWD=mysqlsecret;" _
            '& "OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384

            Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384


            Dim CommandText As String
            CommandText = "INSERT INTO radcheck (username,attribute,op,value ) VALUES ('" & user_name & "','User-Password',':=','" & password & "');"
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            Dim myCommand As New OdbcCommand(CommandText, myConnection)
            myCommand.ExecuteNonQuery()

            ObjElog.write2LogFile(RoomNo, "-------------------- UserName: " & user_name & "----password: " & password & "---Inserted in radcheck table " & vbCrLf)
            'myCommand.CommandText = CommandText


            'If IsExistElinaUser <= 0 Then
            '    CommandText = "INSERT INTO radcheck (username,attribute,op,value ) VALUES ('" & user_name & "','User-Password',':=','" & password & "');"
            '    myCommand.CommandText = CommandText
            '    myCommand.ExecuteNonQuery()

            '    ObjElog.write2LogFile(RoomNo, "-------------------- RADCHECK Table Started ------------------" & vbCrLf _
            '                       & "-------------------- radcheck UserName: " & user_name & vbCrLf _
            '                        & "-------------------- radcheck password: " & password & vbCrLf)
            'Else


            'End If
            myConnection.Close()
        Catch ex As Exception
            Throw ex

        Finally
            If myConnection.State = ConnectionState.Open Then myConnection.Close()
        End Try
    End Sub
    '-------------------- Inserting enpaq database user group table

    Private Sub mysql_insertusergroup(ByVal user_name As String, ByVal bmplanname As String, ByVal RoomNo As String)
        Dim DBConnection As String = ConfigurationSettings.AppSettings("MySQLDBConnection")
        Dim IsExistElinaUser As Integer
        Dim myConnection As OdbcConnection
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance


        Try
            ' Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" _
            '& "SERVER=" & databaseip & ";" _
            '& "DATABASE=radius;" _
            '& "UID=radius;" _
            '& "PWD=mysqlsecret;" _
            '& "OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384

            Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384

            Dim CommandText As String
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            CommandText = "Select Count(*) as IsUserExist from usergroup where username = '" & user_name & "'"
            Dim myCommand As New OdbcCommand(CommandText, myConnection)
            IsExistElinaUser = myCommand.ExecuteScalar()
            If IsExistElinaUser > 0 Then
                CommandText = "Update usergroup set groupname = '" & bmplanname & "' where username = '" & user_name & "'"
                myCommand.CommandText = CommandText
                myCommand.ExecuteNonQuery()

                ObjElog.write2LogFile(RoomNo, "------------------ USERGROUP Table Started ------------------" & vbCrLf _
                                 & "-------------------- Updated usergroup UserName: " & user_name & vbCrLf _
                                  & "-------------------- Updated usergroup PlanName: " & bmplanname & vbCrLf)
            Else
                CommandText = "INSERT INTO usergroup VALUES ('" & user_name & "','" & bmplanname & "',1);"
                myCommand.CommandText = CommandText
                myCommand.ExecuteNonQuery()

                ObjElog.write2LogFile(RoomNo, "-------------------- USERGROUP Table Started ------------------" & vbCrLf _
                                  & "-------------------- Inserted usergroup UserName: " & user_name & vbCrLf _
                                   & "-------------------- Inserted usergroup PlanName: " & bmplanname & vbCrLf)
            End If
            myConnection.Close()
        Catch ex As Exception
            Throw ex
        Finally
            If myConnection.State = ConnectionState.Open Then myConnection.Close()
        End Try
    End Sub
    '-------------------- Inserting enpaq database user group table
    Private Sub mysql_UpdateRT(ByVal user_name As String, ByVal RT As Long, ByVal RoomNo As String)
        Dim DBConnection As String = ConfigurationSettings.AppSettings("MySQLDBConnection")
        Dim myConnection As OdbcConnection
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance


        Try
            ' Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" _
            '& "SERVER=" & databaseip & ";" _
            '& "DATABASE=radius;" _
            '& "UID=radius;" _
            '& "PWD=mysqlsecret;" _
            '& "OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384

            Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384

            Dim CommandText As String
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            CommandText = "insert into radcheck (username,attribute, op, value) values ('" & user_name & "','Session-Timeout',':=','" & RT & "');"

            ObjElog.write2LogFile(RoomNo, "-------------------- UserName: " & user_name & "---- RemainingTime: " & RT & "----- Inserted in radcheck table " & vbCrLf)

            Dim myCommand As New OdbcCommand(CommandText, myConnection)
            myCommand.CommandText = CommandText
            myCommand.ExecuteNonQuery()
            myConnection.Close()
        Catch ex As Exception
            Throw ex
        Finally
            If myConnection.State = ConnectionState.Open Then myConnection.Close()
        End Try
    End Sub

    '---------------------------  End Elina Gateway

    '    '---------------- Start Elina Gateway -------------------------
    '    '-------------------- Inserting enpaq database radcheck table
    '    Private Sub mysql_insertintoradcheck(ByVal user_name As String, Optional ByVal password As String = "")
    '        Dim databaseip As String = ConfigurationSettings.AppSettings("Elinadatabase")
    '        Dim planname As String
    '        Try
    '            Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" _
    '           & "SERVER=" & databaseip & ";" _
    '           & "DATABASE=easyhotspot;" _
    '           & "UID=microsense;" _
    '           & "PWD=microsense;" _
    '           & "OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384

    '            Dim CommandText As String
    '            CommandText = "INSERT INTO radcheck (username,attribute,op,value ) VALUES ('" & user_name & "','User-Password',':=','" & password & "');"
    '            Dim myConnection As New OdbcConnection(ConnectionString)
    '            myConnection.Open()
    '            Dim myCommand As New OdbcCommand(CommandText, myConnection)
    '            myCommand.ExecuteNonQuery()
    '            myConnection.Close()
    '        Catch ex As Exception
    '            ' Throw ex
    '        Finally

    '        End Try
    '    End Sub
    '    '-------------------- Inserting enpaq database user group table
    '    Private Sub mysql_insertusergroup(ByVal user_name As String, ByRef bmplanname As String)
    '        Dim databaseip As String = ConfigurationSettings.AppSettings("Elinadatabase")
    '        Dim planname As String
    '        Try
    '            Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" _
    '           & "SERVER=" & databaseip & ";" _
    '           & "DATABASE=easyhotspot;" _
    '           & "UID=microsense;" _
    '           & "PWD=microsense;" _
    '           & "OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384

    '            Dim CommandText As String
    '            CommandText = "INSERT INTO usergroup VALUES ('" & user_name & "','" & bmplanname & "',1);"
    '            Dim myConnection As New OdbcConnection(ConnectionString)
    '            myConnection.Open()
    '            Dim myCommand As New OdbcCommand(CommandText, myConnection)
    '            myCommand.ExecuteNonQuery()
    '            myConnection.Close()
    '        Catch ex As Exception
    '            ' Throw ex
    '        Finally

    '        End Try
    '    End Sub
    '    '---------------------------  End Elina Gateway

    Public Function doAuth(ByRef userContext As UserContext) As Boolean Implements IPMSService.doAuth
        Return Nothing
    End Function

    Public Function getBalaceInet(ByRef userContext As UserContext) As Long Implements IPMSService.getBalaceInet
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