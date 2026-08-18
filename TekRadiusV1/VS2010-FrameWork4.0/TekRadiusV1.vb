Imports System.Configuration
Imports System.Data.SqlClient
Imports System.Security.Cryptography
Imports System.Web



Public Class TekRadius
    Private Shared gtfreeaccessInst As TekRadius = Nothing
    Private Sub New()
        'nothing
    End Sub

    Public Shared Function getInstance() As TekRadius
        If gtfreeaccessInst Is Nothing Then gtfreeaccessInst = New TekRadius
        Return gtfreeaccessInst
    End Function

    Public Function adduser(ByVal User_name As String, ByVal Pass_word As String, _
                        ByVal session_time As Integer, ByVal Expiry_time As Integer, ByVal MaxUser As Integer) As Integer



        Dim MyConnection As SqlConnection
        MyConnection = New SqlConnection(getConnectionString())


        Dim Attr_username As String = "ietf|1"
        Dim Attr_Password As String = "ietf|2"
        Dim Attr_Group As String = "ietf|0"
        Dim Attr_simultaneous As String = "tekradius|1"
        Dim Attr_usercredit As String = "tekradius|3"
        Dim Attr_sessiontimeout As String = "ietf|27"

        Dim group As String = "Default"
        Dim simul_use As Int16 = MaxUser
        '''''''
        Dim myCommand As SqlCommand
        Dim insertCmd As String


        insertCmd = "exec SP_Adduseraccount '" & User_name & "','" & Pass_word & "','" & group & "', " & _
        "'" & simul_use & "' ,'" & session_time & "','" & Expiry_time & "'"

        myCommand = New SqlCommand(insertCmd, MyConnection)

        myCommand.Connection.Open()
        Try

            adduser = myCommand.ExecuteScalar

        Catch ex As SqlException

            Throw ex
        End Try

    End Function
    Public Function DeleteMac1(ByVal MAC As String) As Integer
        Dim MyConnection As SqlConnection
        MyConnection = New SqlConnection(getConnectionString())

        Dim deleteCommand As String = "delete from radcheck where UserName like '%" & MAC & "%'"
        Dim deleteCommand1 As String = "delete from radreply where UserName like '%" & MAC & "%'"
        Dim deleteCommand2 As String = "delete from radusergroup where UserName like '%" & MAC & "%'"

        Dim myCommand As SqlCommand
        Dim myCommand1 As SqlCommand
        Dim myCommand2 As SqlCommand

        myCommand = New SqlCommand(deleteCommand, MyConnection)
        myCommand1 = New SqlCommand(deleteCommand1, MyConnection)
        myCommand2 = New SqlCommand(deleteCommand2, MyConnection)
        myCommand.Connection.Open()

        Try
            DeleteMac1 = myCommand.ExecuteNonQuery()

            myCommand1.Connection.Open()
            DeleteMac1 = myCommand1.ExecuteNonQuery()
            myCommand2.Connection.Open()
            DeleteMac1 = myCommand2.ExecuteNonQuery()
        Catch ex As SqlException
            Throw ex
        End Try



    End Function

    Public Function DeleteMac(ByVal MAC As String) As Integer
        Dim MyConnection As SqlConnection
        MyConnection = New SqlConnection(getConnectionString())

        Dim deleteCommand As String = "delete from Users where UserName like '%" & MAC & "%'"

        Dim myCommand As SqlCommand
        myCommand = New SqlCommand(deleteCommand, MyConnection)
        myCommand.Connection.Open()

        Try
            DeleteMac = myCommand.ExecuteNonQuery()

        Catch ex As SqlException
            Throw ex
        End Try



    End Function

    Public Function Get_user_Validity(ByVal s As String) As Long
        Try

            Dim MyConnection As SqlConnection
            MyConnection = New SqlConnection(getConnectionString())

            Dim sCommand As String = "select  validity from Users where UserName like '%" & s & "%'"

            Dim myCommand As SqlCommand
            myCommand = New SqlCommand(sCommand, MyConnection)
            myCommand.Connection.Open()


            ''DeleteMac = myCommand.ExecuteNonQuery()

            ''Return 864000
        Catch ex As SqlException

        End Try
        Return 864000

    End Function




    Public Function adduser(ByVal User_name As String, _
                            ByVal Pass_word As String, _
                            ByVal session_time As Integer, _
                            ByVal Expiry_time As Integer, _
                            ByVal MaxUser As Integer, _
                            ByVal Bandwidth As Integer) As Integer

        Dim MyConnection As SqlConnection
        MyConnection = New SqlConnection(getConnectionString())


        Dim group As String = "Default" '''''' Hard code
        Dim simul_use As Int16 = MaxUser

        '--------- START Get Bandwidth -------
        Dim TBandwith As String = Get4ipnetSpeed(Bandwidth)

        '--------- END Get Bandwidth ---------


        Dim myCommand As SqlCommand
        Dim insertCmd As String

        If TBandwith.ToUpper = "UNLIMITED" Then
            insertCmd = "exec SP_Adduseraccount '" & User_name & "','" & Pass_word & "','" & group & "', " & _
                 "'" & simul_use & "' ,'" & session_time & "', '" & Expiry_time & "'"

        Else
            insertCmd = "exec SP_Adduseraccount_Speed_4ipnet '" & User_name & "','" & Pass_word & "','" & group & "', " & _
                         "'" & simul_use & "' ,'" & session_time & "', '" & Expiry_time & "', '" & TBandwith & "'"

        End If

        myCommand = New SqlCommand(insertCmd, MyConnection)

        myCommand.Connection.Open()

        Try
            adduser = myCommand.ExecuteScalar

        Catch ex As SqlException
            Throw ex
        End Try

    End Function

    Public Function DeleteRadProfile(ByVal MAC As String) As Integer
        Dim MyConnection As SqlConnection
        MyConnection = New SqlConnection(getConnectionString())

        Dim deleteCommand As String = "delete from Users where UserName like '%" & MAC & "%'"

        Dim myCommand As SqlCommand
        myCommand = New SqlCommand(deleteCommand, MyConnection)
        myCommand.Connection.Open()

        Try
            DeleteRadProfile = myCommand.ExecuteNonQuery()

        Catch ex As SqlException
            Throw ex
        End Try



    End Function





    Public Function adduser(ByVal User_name As String,
                            ByVal Pass_word As String,
                            ByVal session_time As Integer,
                            ByVal Expiry_time As Integer,
                            ByVal MaxUser As Integer,
                            ByVal Bandwidth_Up As Integer,
                            ByVal Bandwidth_Dwon As Integer,
                            ByVal Gateway As String) As Integer

        Dim MyConnection As SqlConnection
        MyConnection = New SqlConnection(getConnectionString())


        Dim group As String = "Default" '''''' Hard code
        Dim simul_use As Int16 = MaxUser
        Dim TBandwith As String = ""
        '--------- START Get Bandwidth -------
        If UCase(Gateway) = "MIFI" Then

        Else
            'TBandwith = Get4ipnetSpeed(Bandwidth_Up)

        End If


        '--------- END Get Bandwidth ---------


        Dim myCommand As SqlCommand
        Dim insertCmd As String

        If UCase(Gateway) = "MIFI" Then

            insertCmd = "exec SP_Adduseraccount_Speed_MiADC '" & User_name & "','" & Pass_word & "','" & group & "', " &
                            "'" & simul_use & "' ,'" & session_time & "', '" & Expiry_time & "', '" & Bandwidth_Up & "','" & Bandwidth_Dwon & "'"
            'insertCmd = "Select Count(*) as IsUserExist from radcheck where username = '" & User_name & "'"
            'MyConnection.Open()
            'myCommand = New SqlCommand(insertCmd, MyConnection)
            'Dim IsExistElinaUser As Integer
            'IsExistElinaUser = myCommand.ExecuteScalar()
            'If IsExistElinaUser > 0 Then
            '    insertCmd = "Update radusergroup set groupname = '" & Pass_word & "' where username = '" & User_name & "'"
            '    myCommand.CommandText = insertCmd
            '    myCommand.ExecuteNonQuery()
            'Else
            '    insertCmd = "INSERT INTO radusergroup VALUES ('" & User_name & "','" & Pass_word & "',1);"
            '    myCommand.CommandText = insertCmd
            '    myCommand.ExecuteNonQuery()
            'End If
            'MyConnection.Close()
        Else
            If TBandwith.ToUpper = "UNLIMITED" Then
                insertCmd = "exec SP_Adduseraccount '" & User_name & "','" & Pass_word & "','" & group & "', " &
                     "'" & simul_use & "' ,'" & session_time & "', '" & Expiry_time & "'"

            Else
                insertCmd = "exec SP_Adduseraccount_Speed_4ipnet '" & User_name & "','" & Pass_word & "','" & group & "', " &
                             "'" & simul_use & "' ,'" & session_time & "', '" & Expiry_time & "', '" & TBandwith & "'"

            End If

        End If


        myCommand = New SqlCommand(insertCmd, MyConnection)

        myCommand.Connection.Open()

        Try
            adduser = myCommand.ExecuteScalar

        Catch ex As SqlException
            Throw ex
        End Try

    End Function


    Public Function adduserNomadixGroup(ByVal User_name As String, _
                           ByVal Pass_word As String, _
                           ByVal session_time As Integer, _
                           ByVal Expiry_time As Integer, _
                           ByVal MaxUser As Integer, _
                           ByVal Bandwidth_Up As Integer, _
                           ByVal Bandwidth_Dwon As Integer, _
                           ByVal Gateway As String, ByVal NomadixGroupPolicyID As String) As Integer

        Dim MyConnection As SqlConnection
        MyConnection = New SqlConnection(getConnectionString())


        Dim group As String = "Default" '''''' Hard code
        Dim simul_use As Int16 = MaxUser
        Dim TBandwith As String = ""
        '--------- START Get Bandwidth -------
        If UCase(Gateway) = "NOMADIX" Then

        Else
            TBandwith = Get4ipnetSpeed(Bandwidth_Up)

        End If


        '--------- END Get Bandwidth ---------


        Dim myCommand As SqlCommand
        Dim insertCmd As String
        If UCase(Gateway) = "NOMADIX" Then
            'Dim teklog As LoggerService = LoggerService.gtInstance
            'teklog.write2LogFile("AddUserNomadixGroup- " & User_name, Now() & " --------------------  Username: " & User_name & vbCrLf _
            '                                                            & "--------------------  Password : " & Pass_word & vbCrLf _
            '                                                            & "--------------------  User Group : " & group & vbCrLf _
            '                                                            & "--------------------  Simultaneous Use : " & simul_use & vbCrLf _
            '                                                            & "--------------------  Session Time : " & session_time & vbCrLf _
            '                                                            & "--------------------  Expiry Time : " & Expiry_time & vbCrLf _
            '                                                            & "--------------------  Bandwidth Up : " & Bandwidth_Up & vbCrLf _
            '                                                            & "--------------------  Bandwidth Down : " & Bandwidth_Dwon & vbCrLf _
            '                                                            & "--------------------  Nomadix Group ID : " & NomadixGroupPolicyID & vbCrLf)


            insertCmd = "exec SP_Adduseraccount_Speed_NomadixGroup '" & User_name & "','" & Pass_word & "','" & group & "', " & _
                            "'" & simul_use & "' ,'" & session_time & "', '" & Expiry_time & "', '" & Bandwidth_Up & "','" & Bandwidth_Dwon & "','" & NomadixGroupPolicyID & "'"

        Else
            If TBandwith.ToUpper = "UNLIMITED" Then
                insertCmd = "exec SP_Adduseraccount '" & User_name & "','" & Pass_word & "','" & group & "', " & _
                     "'" & simul_use & "' ,'" & session_time & "', '" & Expiry_time & "'"

            Else
                insertCmd = "exec SP_Adduseraccount_Speed_4ipnet '" & User_name & "','" & Pass_word & "','" & group & "', " & _
                             "'" & simul_use & "' ,'" & session_time & "', '" & Expiry_time & "', '" & TBandwith & "'"

            End If

        End If


        myCommand = New SqlCommand(insertCmd, MyConnection)

        myCommand.Connection.Open()

        Try
            adduserNomadixGroup = myCommand.ExecuteScalar

        Catch ex As SqlException
            Throw ex
        End Try

    End Function

    Public Function adduser(ByVal User_name As String,
                            ByVal Pass_word As String,
                            ByVal ExpireDate As String,
                            ByVal MaxUser As Integer,
                            ByVal Bandwidth_Up As Integer,
                            ByVal Bandwidth_Dwon As Integer,
                            ByVal Gateway As String) As Integer

        Dim MyConnection As SqlConnection
        MyConnection = New SqlConnection(getConnectionString())


        Dim group As String = "Default" '''''' Hard code
        Dim simul_use As Int16 = MaxUser
        Dim TBandwith As String = ""
        '--------- START Get Bandwidth -------
        If UCase(Gateway) = "MIFI" Then

        Else
            TBandwith = Get4ipnetSpeed(Bandwidth_Up)

        End If


        '--------- END Get Bandwidth ---------


        Dim myCommand As SqlCommand
        Dim insertCmd As String
        If UCase(Gateway) = "MIFI" Then
            If ExpireDate = "0" Then

                insertCmd = "exec SP_Adduseraccount_Speed_MiADC '" & User_name & "','" & Pass_word & "','" & group & "', " &
                       "'" & simul_use & "' ,'0', '0', '" & Bandwidth_Up & "','" & Bandwidth_Dwon & "'"
            Else
                insertCmd = "exec SP_Adduseraccount_Speed_MiADCManual '" & User_name & "','" & Pass_word & "','" & group & "', " &
                           "'" & simul_use & "' ,'" & ExpireDate & "',  '" & Bandwidth_Up & "','" & Bandwidth_Dwon & "'"
            End If


        Else
            'If TBandwith.ToUpper = "UNLIMITED" Then
            '    insertCmd = "exec SP_Adduseraccount '" & User_name & "','" & Pass_word & "','" & group & "', " & _
            '         "'" & simul_use & "' ,'" & session_time & "', '" & Expiry_time & "'"

            'Else
            '    insertCmd = "exec SP_Adduseraccount_Speed_4ipnet '" & User_name & "','" & Pass_word & "','" & group & "', " & _
            '                 "'" & simul_use & "' ,'" & session_time & "', '" & Expiry_time & "', '" & TBandwith & "'"

            'End If


        End If


        myCommand = New SqlCommand(insertCmd, MyConnection)

        myCommand.Connection.Open()

        Try
            adduser = myCommand.ExecuteScalar

        Catch ex As SqlException
            Throw ex
        End Try

    End Function
    Public Function adduser_TekRedius(ByVal User_name As String,
                            ByVal Pass_word As String,
                            ByVal session_time As Integer,
                            ByVal Expiry_time As Integer,
                            ByVal MaxUser As Integer,
                            ByVal BandwidthUp As Integer,
                            ByVal BandwidthDown As Integer) As Integer

        Dim MyConnection As SqlConnection
        MyConnection = New SqlConnection(getConnectionString())


        Dim group As String = "Default" '''''' Hard code
        Dim simul_use As Int16 = MaxUser



        Dim myCommand As SqlCommand
        Dim insertCmd As String


        insertCmd = "exec SP_Adduseraccount_Speed_MiADC '" & User_name & "','" & Pass_word & "','" & group & "', " &
                     "'" & simul_use & "' ,'" & session_time & "', '" & Expiry_time & "', '" & BandwidthUp & "', '" & BandwidthDown & "'"


        myCommand = New SqlCommand(insertCmd, MyConnection)

        myCommand.Connection.Open()

        Try
            adduser_TekRedius = myCommand.ExecuteScalar

        Catch ex As SqlException
            Throw ex
        End Try

    End Function

    Public Function UpdateUser(ByVal User_name As String, ByVal session_time As Integer) As Integer

        ''''Dim sqlstring As String = ConfigurationSettings.AppSettings("SQLConnection")
        ''''Dim planname As String
        'Dim myConnection As OdbcConnection
        ''''''''''''''''sql insert 

        Dim MyConnection As SqlConnection
        MyConnection = New SqlConnection(getConnectionString())

        '''''''TekRadius attributes
        Dim Attr_username As String = "ietf|1"
        Dim Attr_usercredit As String = "tekradius|3"


    
        Dim myCommand As SqlCommand
        Dim insertCmd As String

        insertCmd = "exec SP_Updateuseraccount '" & User_name & "' ,'" & session_time & "'"
        myCommand = New SqlCommand(insertCmd, MyConnection)
        myCommand.Connection.Open()

        Try
            UpdateUser = myCommand.ExecuteScalar
        Catch ex As SqlException

            Throw ex
        End Try

    End Function

    Public Function UpdateUserWithBandwidth(ByVal User_name As String, ByVal session_time As Integer, ByVal Bandwidth As String) As Integer

        ''''Dim sqlstring As String = ConfigurationSettings.AppSettings("SQLConnection")
        ''''Dim planname As String
        'Dim myConnection As OdbcConnection
        ''''''''''''''''sql insert 

        Dim MyConnection As SqlConnection
        MyConnection = New SqlConnection(getConnectionString())

        '''''''TekRadius attributes
        Dim Attr_username As String = "ietf|1"
        Dim Attr_usercredit As String = "tekradius|3"

        Dim myCommand As SqlCommand
        Dim insertCmd As String

        insertCmd = "exec SP_UpdateuseraccountWithBandwidth '" & User_name & "' ,'" & session_time & "','" & Convert.ToInt64(session_time) & "' ,'" & Bandwidth & "','" & Bandwidth & "'"
        myCommand = New SqlCommand(insertCmd, MyConnection)
        myCommand.Connection.Open()

        Try
            UpdateUserWithBandwidth = myCommand.ExecuteScalar
        Catch ex As SqlException

            Throw ex
        End Try

    End Function

    Public Function addwithbandwidth(ByVal User_name As String, ByVal Pass_word As String, _
                        ByVal session_time As Integer, ByVal NDXUP As Integer, _
                        ByVal NDXdown As Integer, ByVal Expirytime As Integer) As Integer
        Dim MyConnection As SqlConnection
        MyConnection = New SqlConnection(getConnectionString())

        Dim group As String = "1 Hour" ''''''******* Hard code
        Dim simul_use As Int16 = 2 ''''''******* Hard code
        '''''''
        Dim myCommand As SqlCommand
        Dim insertCmd As String

        insertCmd = "exec SP_Adduseraccountbandwith '" & User_name & "','" & Pass_word & "','" & group & "', " & _
        "'" & simul_use & "' ,'" & session_time & "'," & Expirytime & " ,'" & NDXUP & "','" & NDXdown & "'"

        myCommand = New SqlCommand(insertCmd, MyConnection)
        myCommand.Connection.Open()

        Try
            addwithbandwidth = myCommand.ExecuteScalar
        Catch ex As SqlException
            Throw ex
        End Try
    End Function

    Public Function Check_user(ByVal User_name As String) As Int16
        ''''''Dim sqlstring As String = ConfigurationSettings.AppSettings("SQLConnection")
        Dim MyConnection As SqlConnection
        MyConnection = New SqlConnection(getConnectionString())

        Dim myCommand As SqlCommand
        Dim insertCmd As String

        insertCmd = "select count(*) from users where username='" & User_name & "'"

        myCommand = New SqlCommand(insertCmd, MyConnection)


        myCommand.Connection.Open()
        Try
            Dim occurence As Integer = myCommand.ExecuteScalar
            Return occurence
        Catch ex As SqlException

            Throw ex
        End Try

    End Function

    Public Function Renew_user(ByVal User_name As String, ByVal session_time As Integer, _
                            ByVal Expiry_time As Integer)

        '''''Dim sqlstring As String = ConfigurationSettings.AppSettings("SQLConnection")
        Dim MyConnection As SqlConnection
        MyConnection = New SqlConnection(getConnectionString())

        Dim myCommand As SqlCommand
        Dim insertCmd As String

        insertCmd = "exec SP_Renewuser '" & User_name & "', '" & session_time & "'," & Expiry_time & ""

        myCommand = New SqlCommand(insertCmd, MyConnection)

        myCommand.Connection.Open()
        Try
            Dim occurence As Int16 = myCommand.ExecuteScalar()
            Return occurence
        Catch ex As SqlException
            Throw ex
        End Try
    End Function

    Public Function Renewwithbandwidth(ByVal User_name As String, ByVal session_time As Integer, _
                                        ByVal NDXUP As Integer, ByVal NDXdown As Integer, _
                                        ByVal Expirytime As Integer) As Integer
        Dim MyConnection As SqlConnection
        MyConnection = New SqlConnection(getConnectionString())

        Dim group As String = "1 Hour" ''''''******* Hard code
        Dim simul_use As Int16 = 2 ''''''******* Hard code
        '''''''
        Dim myCommand As SqlCommand
        Dim insertCmd As String

        insertCmd = "exec SP_RenewuserWITHBANDWIDTH '" & User_name & "', " & _
        "'" & session_time & "'," & Expirytime & " ,'" & NDXUP & "','" & NDXdown & "'"

        myCommand = New SqlCommand(insertCmd, MyConnection)
        myCommand.Connection.Open()

        Try
            Renewwithbandwidth = myCommand.ExecuteScalar
        Catch ex As SqlException
            Throw ex
        End Try
    End Function

    Public ReadOnly Property getConnectionString() As String
        Get

            Return ConfigurationSettings.AppSettings("SQLConnection")
        End Get
    End Property



    Private Function Get4ipnetSpeed(ByVal Duration As Integer) As String

        Try
            If Duration >= 55296 Then
                Return "54Mbps"

            ElseIf Duration >= 22528 Then
                Return "22Mbps"

            ElseIf Duration >= 11264 Then
                Return "11Mbps"

            ElseIf Duration >= 8192 Then
                Return "8Mbps"

            ElseIf Duration >= 5120 Then
                Return "5Mbps"

            ElseIf Duration >= 4096 Then
                Return "4Mbps"

            ElseIf Duration >= 3072 Then
                Return "3Mbps"

            ElseIf Duration >= 2048 Then
                Return "2Mbps"

            ElseIf Duration >= 1024 Then
                Return "1Mbps"

            ElseIf Duration >= 512 Then
                Return "512Kbps"

            ElseIf Duration >= 256 Then
                Return "256Kbps"

            ElseIf Duration >= 128 Then
                Return "128Kbps"

            ElseIf Duration >= 64 Then
                Return "64Kbps"

            ElseIf Duration >= 32 Then
                Return "32Kbps"

            ElseIf Duration >= 16 Then
                Return "16Kbps"

            Else
                Return "Unlimited"
            End If

        Catch ex As Exception
            Throw ex
        End Try

    End Function
End Class
