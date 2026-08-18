Imports System.Data.Odbc

Public Class ELINAIDSPMSV100
    Implements IPMSService

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin


        Dim loginId As String
        Dim sql_query As String

        Dim objDbase As DbaseService

        'Dim objBill As BillService
        Dim objGuest As GuestService
        Dim objLogInOut As LogInOutService
        Dim ObjPlan As New CPlan
        Dim objMail As MailService
        Dim IsExistElinaUser As Integer
        Dim usertype As Integer
        Dim ElinaAutoUsername As String

        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance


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

        If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"

        If DoAuthentication(userContext) Then

            '---------------- START insert userid and password to "radcheck" and "usergroup" table ---- "MYSQL Table"

            ObjPlan.getPlaninfo(userContext.selectedPlanId)

            objLogInOut = LogInOutService.getInstance
            loginId = objLogInOut.ElinaGetLoginId(userContext.item("grcid"))


            If loginId = 0 Then
                ElinaAutoUsername = objLogInOut.ElinaGetUsername()
                ' userContext.item("elinaid") = userContext.regCode.Trim & "AAA"
                userContext.item("elinaid") = userContext.regCode.Trim & ElinaAutoUsername
                userContext.item("elinapwd") = userContext.roomNo.Trim
            Else
                userContext.item("elinaid") = loginId & "AAA"
                userContext.item("elinapwd") = userContext.roomNo.Trim
            End If

            If userContext.item("usertype") = EUSERTYPE.ROOM Then
                usertype = 0
            Else
                usertype = 2
            End If

            objDbase = DbaseService.getInstance
            '---------------- START insert Grcid, ElinaUserId, ElinaPassword to "ElinaUser" table ---- "MS ACCESS Table"
            sql_query = "Select count(*) as elinacount from ElinaUser where ElinaUserName= '" & userContext.item("elinaid") & "' and ElinaPassword = '" & userContext.item("elinapwd") & "'"
            IsExistElinaUser = objDbase.scalarquery(sql_query)

            If IsExistElinaUser <= 0 Then
                objGuest = GuestService.getInstance
                objGuest.ElinaUserAdd(userContext.item("grcid"), userContext.item("elinaid"), userContext.item("elinapwd"), usertype)

                ObjElog.write2LogFile(userContext.roomNo, "================== Elina Started ==================" & vbCrLf & vbCrLf _
                                              & Now() & " LoginId: " & loginId & vbCrLf _
                                               & "-------------------- Elina UserID: " & userContext.item("elinaid") & vbCrLf _
                                              & "-------------------- Elina Password: " & userContext.item("elinapwd") & vbCrLf)
            Else
                ObjElog.write2LogFile(userContext.roomNo, "-------------------- UserName and password Not Inserted in ElinaUser table " & vbCrLf)
            End If
            '---------------- END insert Grcid, ElinaUserId, ElinaPassword "ElinaUser" table ----

            mysql_insertintoradcheck(userContext.item("elinaid"), userContext.item("elinapwd"), userContext.roomNo)
            mysql_insertusergroup(userContext.item("elinaid"), ObjPlan.planName.Trim, userContext.roomNo)

            '---------------- END insert userid and password to "radcheck" and "usergroup" table ----

            ObjElog.write2LogFile(userContext.roomNo, "================== Elina Ended ==================" & vbCrLf & vbCrLf)

            Return "Success"
        Else
            Dim tmsg As String = "Invalid Roomno or Registration Code"
            objLogInOut = LogInOutService.getInstance
            objLogInOut.loginfail(userContext, tmsg)

            Dim ObjSysConfig1 As New CSysConfig
            Dim mailserviceenable As String = ObjSysConfig1.GetConfig("MailServiceEnable")

            If UCase(mailserviceenable) = "YES" Then
                objMail = MailService.getInstance
                objMail.SendAdminMail(userContext, ErrTypes.RREGLF)
            End If

            Return tmsg

        End If

    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin

        userContext.item("serviceaccess") = SERVICETYPE.CHARGED
        Dim objGuest As GuestService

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

        sqlQuery = "Select guestid,GuestName from guest where GuestRoomNo = '" & userCntxt.roomNo & "' and GuestRegCode = '" & userCntxt.regCode & "' and GuestStatus = 'A'"

        RefResultset = objDbase.querySelect(sqlQuery)

        If RefResultset.HasRows Then

            userCntxt.item("grcid") = RefResultset("GuestId")
            userCntxt.item("guestName") = RefResultset("GuestName")
            Return True
        Else
            Return False
        End If
    End Function

    Public Function reNew(ByRef userContext As UserContext) As String Implements IPMSService.reNew
        Return Nothing
    End Function

    '---------------- Start Elina Gateway -------------------------
    '-------------------- Inserting enpaq database radcheck table
    Private Sub mysql_insertintoradcheck(ByVal user_name As String, ByVal password As String, ByVal RoomNo As String)
        Dim databaseip As String = ConfigurationSettings.AppSettings("Elinadatabase")
        Dim IsExistElinaUser As Integer
        Dim myConnection As OdbcConnection
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        Try
            Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" _
           & "SERVER=" & databaseip & ";" _
           & "DATABASE=easyhotspot;" _
           & "UID=microsense;" _
           & "PWD=microsense;" _
           & "OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384

            Dim CommandText As String
            CommandText = "Select Count(*) as IsUsrExist from radcheck where username = '" & user_name & "' and value = '" & password & "'"
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            Dim myCommand As New OdbcCommand(CommandText, myConnection)
            IsExistElinaUser = myCommand.ExecuteScalar()
            If IsExistElinaUser <= 0 Then
                CommandText = "INSERT INTO radcheck (username,attribute,op,value ) VALUES ('" & user_name & "','User-Password',':=','" & password & "');"
                myCommand.CommandText = CommandText
                myCommand.ExecuteNonQuery()

                ObjElog.write2LogFile(RoomNo, "-------------------- RADCHECK Table Started ------------------" & vbCrLf _
                                   & "-------------------- radcheck UserName: " & user_name & vbCrLf _
                                    & "-------------------- radcheck password: " & password & vbCrLf)
            Else

                ObjElog.write2LogFile(RoomNo, "-------------------- UserName and password Not Inserted in radcheck table " & vbCrLf)
            End If
            myConnection.Close()
        Catch ex As Exception
            Throw ex

        Finally
            If myConnection.State = ConnectionState.Open Then myConnection.Close()
        End Try
    End Sub
    '-------------------- Inserting enpaq database user group table
    Private Sub mysql_insertusergroup(ByVal user_name As String, ByVal bmplanname As String, ByVal RoomNo As String)
        Dim databaseip As String = ConfigurationSettings.AppSettings("Elinadatabase")
        Dim IsExistElinaUser As Integer
        Dim myConnection As OdbcConnection
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance


        Try
            Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" _
           & "SERVER=" & databaseip & ";" _
           & "DATABASE=easyhotspot;" _
           & "UID=microsense;" _
           & "PWD=microsense;" _
           & "OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384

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

    '---------------------------  End Elina Gateway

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



