Imports System.IO

Public Class LoggerService
    Shared lck As New Object
    Private Shared gtLoggingserviceInst As LoggerService

    Private Sub New()
        'Nothing
    End Sub

    Public Shared Function gtInstance() As LoggerService
        If gtLoggingserviceInst Is Nothing Then gtLoggingserviceInst = New LoggerService
        Return gtLoggingserviceInst
    End Function

    Public Sub write2LogFile(ByVal identifier As String, ByVal strwrite As String)
        Dim curDate As String = Now.Day & "-" & Now.Month & "-" & Now.Year
        Dim curDateFolder As String = Now.Day & DateAndTime.MonthName(Now.Month, True) & Now.Year
        Dim fileName As String = curDate & "_" & identifier
        Dim fs As FileStream
        Dim s As StreamWriter
        SyncLock lck
            Try
                If Not Directory.Exists(System.AppDomain.CurrentDomain.BaseDirectory & "\log\" & curDateFolder) Then
                    Directory.CreateDirectory(System.AppDomain.CurrentDomain.BaseDirectory & "\log\" & curDateFolder)
                End If
                fs = New FileStream(System.AppDomain.CurrentDomain.BaseDirectory & "\log\" & curDateFolder & "\" & fileName & ".log", FileMode.Append, FileAccess.Write)
                s = New StreamWriter(fs)
                s.WriteLine(strwrite)
                s.Flush()

            Catch ex As Exception
                'Throw ex
            Finally
                If Not s Is Nothing Then
                    s.Close()
                End If

                If Not fs Is Nothing Then
                    fs.Close()
                End If
            End Try
        End SyncLock
    End Sub

    Public Sub writeExceptionLogFile(ByVal identifier As String, ByVal objException As Exception)
        Dim strWrite As String
        strWrite = Now & "--Error Message : " & objException.Message & vbCrLf _
                        & "------------------Error Source : " & objException.Source & vbCrLf _
                        & "------------------Error StackTrace : " & objException.StackTrace & vbCrLf

        Call write2LogFile(identifier, strWrite)
    End Sub

End Class
