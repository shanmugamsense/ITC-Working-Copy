Public Class ProcessService
    Shared lck As New Object
    Private Shared gtProcessserviceInst As ProcessService

    Private Sub New()
        'Nothing
    End Sub

    Public Shared Function gtInstance() As ProcessService
        If gtProcessserviceInst Is Nothing Then gtProcessserviceInst = New ProcessService
        Return gtProcessserviceInst
    End Function

    ''' <summary>
    ''' Avoid the parallel login for double posting. This is find out the particular user is on process OR over
    ''' </summary>
    ''' <param name="Room_number">Room Number</param>
    ''' <param name="last_name">Last Name</param>
    ''' <param name="MAC">Machine Id</param>
    ''' <returns>1= Only one process login, 2=SAME MAC try to login, 3= Different MAC try to login </returns>
    ''' <remarks></remarks>
    Public Function AvoidParallelProcess(ByVal Room_number As String, ByVal last_name As String, ByVal MAC As String) As String

        Dim indx As Integer

        Dim ProcessStatus As Integer
        Dim sql_query, UsrIpMAC As String
        Dim RefResultset As DataSet
        Dim ProcessTime As DateTime = Now
        Dim FlagIsDataAvail As Integer = 0

        Dim ObjLog As LoggerService
        ObjLog = LoggerService.gtInstance

        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        Dim DBLastName As String = ""
        If last_name <> Nothing Then
            DBLastName = last_name.Replace("'", "''")
        End If


        SyncLock lck
            Try

                sql_query = "Select ProcessStatus, UsrIP3 from Process where (UsrIP1 = '" & Room_number & "' And usrIP2 = '" & DBLastName & "' and ProcessStatus = 1)"

                RefResultset = objDbase.DsWithoutUpdate(sql_query)

                For indx = 0 To RefResultset.Tables(0).Rows.Count - 1
                    ProcessStatus = RefResultset.Tables(0).Rows(indx).Item("ProcessStatus")
                    UsrIpMAC = RefResultset.Tables(0).Rows(indx).Item("UsrIP3")

                    FlagIsDataAvail = 1


                    ObjLog.write2LogFile(Room_number, Now() & " -- ProcessStatus: " & ProcessStatus & " -- Current MAC: " & MAC & " -- DB MAC: " & UsrIpMAC)

                    If ProcessStatus = 1 And UsrIpMAC = MAC Then
                        '' If guest try with same MAC, redirect to which URL guest try to browser 
                        ObjLog.write2LogFile(Room_number, Now() & " -- Redirect URL -- MAC: " & MAC)
                        'Response.Redirect(OS)
                        Return "2"

                    Else
                        ObjLog.write2LogFile(Room_number, Now() & " -- OnProcess -- MAC: " & MAC)
                        'Response.Redirect("Process.aspx?encry=" & url & "&Msg=Dear Guest, Please close this browser and try again.&logintype=Mifilogin")
                        Return "3"
                    End If

                Next

                If FlagIsDataAvail = 0 Then
                    ObjLog.write2LogFile(Room_number, Now() & " -- Process Initialized -- MAC: " & MAC)
                    sql_query = "INSERT INTO Process(UsrIP1, usrIP2, usrIP3, ProcessStatus) VALUES ('" & Room_number & "', '" & DBLastName & "' , '" & MAC & "', 1)"
                    objDbase.insertUpdateDelete(sql_query)

                    Return "0"
                End If


            Catch ex As Exception

                Dim errInfo As String
                ObjLog = LoggerService.gtInstance

                errInfo = "Error Message : " & ex.Message & vbCrLf & "Error Source : " & ex.Source & "  ProcessService-Exception" & vbCrLf & "Error Description : " & ex.StackTrace & vbCrLf & "Error Date: " & Now & " " & vbCrLf

                While Not IsNothing(ex.InnerException)
                    errInfo = errInfo & "-----The following InnerException reported: " & ex.InnerException.ToString() & vbCrLf
                    ex = ex.InnerException
                End While
                ObjLog.write2LogFile("Process-Ex", errInfo)

                Return "-1"

            End Try
        End SyncLock

    End Function

    ''' <summary>
    ''' Avoid the parallel login for double posting. This is find out the particular user is on process OR over
    ''' </summary>
    ''' <param name="Room_number">Room Number</param>
    ''' <param name="last_name">Last Name</param>
    ''' <param name="MAC">Machine Id</param>
    ''' <returns>1= Only one process login, 2=SAME MAC try to login, 3= Different MAC try to login </returns>
    ''' <remarks></remarks>
    Public Function AvoidParallelProcess_LogForPwd(ByVal Room_number As String, ByVal last_name As String, ByVal MAC As String) As String

        Dim indx As Integer

        Dim ProcessStatus As Integer
        Dim sql_query, UsrIpMAC As String
        Dim RefResultset As DataSet
        Dim ProcessTime As DateTime = Now
        Dim FlagIsDataAvail As Integer = 0

        Dim ObjLog As LoggerService
        ObjLog = LoggerService.gtInstance

        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        Dim DBLastName As String = ""
        If last_name <> Nothing Then
            DBLastName = last_name.Replace("'", "''")
        End If


        SyncLock lck
            Try

                sql_query = "Select ProcessStatus, UsrIP3 from Process where (UsrIP1 = '" & Room_number & "' And usrIP2 = '" & DBLastName & "' and ProcessStatus = 1)"

                RefResultset = objDbase.DsWithoutUpdate(sql_query)

                For indx = 0 To RefResultset.Tables(0).Rows.Count - 1
                    ProcessStatus = RefResultset.Tables(0).Rows(indx).Item("ProcessStatus")
                    UsrIpMAC = RefResultset.Tables(0).Rows(indx).Item("UsrIP3")

                    FlagIsDataAvail = 1


                    ObjLog.write2LogFile(Room_number, Now() & " -- ProcessStatus: " & ProcessStatus & " -- Current MAC: " & MAC & " -- DB MAC: " & UsrIpMAC)

                    If ProcessStatus = 1 And UsrIpMAC = MAC Then
                        '' If guest try with same MAC, redirect to which URL guest try to browser 
                        ObjLog.write2LogFile(Room_number, Now() & " -- Redirect URL -- MAC: " & MAC)
                        'Response.Redirect(OS)
                        Return "2"

                    Else
                        ObjLog.write2LogFile(Room_number, Now() & " -- OnProcess -- MAC: " & MAC)
                        'Response.Redirect("Process.aspx?encry=" & url & "&Msg=Dear Guest, Please close this browser and try again.&logintype=Mifilogin")
                        Return "3"
                    End If

                Next

                If FlagIsDataAvail = 0 Then
                    ObjLog.write2LogFile(Room_number, Now() & " -- Process Initialized -- MAC: " & MAC)
                    sql_query = "INSERT INTO Process(UsrIP1, usrIP2, usrIP3, ProcessStatus) VALUES ('" & Room_number & "', '" & DBLastName & "' , '" & MAC & "', 1)"
                    objDbase.insertUpdateDelete(sql_query)

                    Return "0"
                End If


            Catch ex As Exception

                Dim errInfo As String
                ObjLog = LoggerService.gtInstance

                errInfo = "Error Message : " & ex.Message & vbCrLf & "Error Source : " & ex.Source & "  ProcessService-Exception" & vbCrLf & "Error Description : " & ex.StackTrace & vbCrLf & "Error Date: " & Now & " " & vbCrLf

                While Not IsNothing(ex.InnerException)
                    errInfo = errInfo & "-----The following InnerException reported: " & ex.InnerException.ToString() & vbCrLf
                    ex = ex.InnerException
                End While
                ObjLog.write2LogFile("Process-Ex", errInfo)

                Return "-1"

            End Try
        End SyncLock

    End Function

    ''' <summary>
    ''' After Process over, need to update the processstatus as "2"
    ''' </summary>
    ''' <param name="RoomNumber">Room Number</param>
    ''' <param name="Lastname">Last Name</param>
    ''' <param name="Mac">Machine Id</param>
    ''' <remarks></remarks>
    Public Sub UpdateProcessTbl(ByVal RoomNumber As String, ByVal Lastname As String, ByVal Mac As String)
        Dim DBLastName As String = ""
        Dim sql_query As String = ""
        Dim ObjElog As LoggerService

        If Lastname <> Nothing Then
            DBLastName = Lastname.Replace("'", "''")
        End If

        Dim objDbase As DbaseService

        Try
            objDbase = DbaseService.getInstance

            sql_query = "Update Process Set ProcessStatus = 2 Where (UsrIP1 = '" & RoomNumber & "' And usrIP2 = '" & DBLastName & "' And usrIP3 = '" & Mac & "')"
            objDbase.insertUpdateDelete(sql_query)

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(RoomNumber, Now() & " -- Process Completed -- MAC: " & Mac & vbCrLf _
                                                        & "------------------------ END Login from Process -- MAC: " & Mac & vbCrLf)
        Catch ex As Exception
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile(RoomNumber, ex)
        End Try

    End Sub


    ''' <summary>
    ''' After Process over, need to update the processstatus as "2"
    ''' </summary>
    ''' <param name="RoomNumber">Room Number</param>
    ''' <param name="Lastname">Last Name</param>
    ''' <param name="Mac">Machine Id</param>
    ''' <remarks></remarks>
    Public Sub UpdateProcessTbl_LogForPwd(ByVal RoomNumber As String, ByVal Lastname As String, ByVal Mac As String)
        Dim DBLastName As String = ""
        Dim sql_query As String = ""
        Dim ObjElog As LoggerService

        If Lastname <> Nothing Then
            DBLastName = Lastname.Replace("'", "''")
        End If

        Dim objDbase As DbaseService

        Try
            objDbase = DbaseService.getInstance

            sql_query = "Update Process Set ProcessStatus = 2 Where (UsrIP1 = '" & RoomNumber & "' And usrIP2 = '" & DBLastName & "' And usrIP3 = '" & Mac & "')"
            objDbase.insertUpdateDelete(sql_query)

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(RoomNumber, Now() & " -- Process Completed -- MAC: " & Mac & vbCrLf _
                                                        & "------------------------ END Login from Process -- MAC: " & Mac & vbCrLf)
        Catch ex As Exception
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile(RoomNumber, ex)
        End Try

    End Sub
End Class

