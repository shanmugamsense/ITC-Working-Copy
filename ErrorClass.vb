Imports System.IO
Public Class ErrorClass
    Public fsoLogFile As System.IO.StreamReader
    Public Sub AddError(ByVal strErr As Exception, ByVal strProcedureName As String)
        Try
            Dim fs As New FileStream(System.AppDomain.CurrentDomain.BaseDirectory & "\log\" & "Taj.log", FileMode.Append, FileAccess.Write)
            'declaring a FileStream and creating a log file named file with 
            'access mode of writing
            Dim s As New StreamWriter(fs)
            'creating a new StreamWriter and passing the filestream object fs as argument
            '  s.BaseStream.Seek(0, SeekOrigin.End)
            'the seek method is used to move the cursor to next position to avoid text to be
            'overwritten
            s.WriteLine("Error Message : " & strErr.Message & vbCrLf & "Error Source : " & strErr.Source & "  " & strProcedureName & vbCrLf & "Error Description : " & strErr.StackTrace & vbCrLf & "Error Date: " & Now & "  version 1.0 " & vbCrLf & vbCrLf)
            'writing text to the newly created file
            s.Close()
            'closing the file
        Catch Ex As Exception
        End Try
    End Sub
    Public Sub fsoLogFilew(ByVal strwrite As String)
        Dim curdate As String
        curdate = Now.Day & "-" & Now.Month & "-" & Now.Year
        Dim fs As New FileStream(System.AppDomain.CurrentDomain.BaseDirectory & "\log\" & curdate & " logFile.log", FileMode.Append, FileAccess.Write)
        'declaring a FileStream and creating a log file named file with 
        'access mode of writing
        Dim s As New StreamWriter(fs)
        'creating a new StreamWriter and passing the filestream object fs as argument
        '  s.BaseStream.Seek(0, SeekOrigin.End)
        'the seek method is used to move the cursor to next position to avoid text to be
        'overwritten
        s.WriteLine(strwrite)
        'writing text to the newly created file
        s.Close()
        'closing the file
    End Sub

End Class
