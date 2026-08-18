Public Class BlockRoom
    Private Shared gtGuestServiceinst As BlockRoom
    Sub New()

    End Sub
    Public Shared Function getInstance() As BlockRoom
        If gtGuestServiceinst Is Nothing Then gtGuestServiceinst = New BlockRoom
        Return gtGuestServiceinst
    End Function

    Public Function IsBlocked(ByVal RoomNo As String) As Boolean

        Dim SQL_query As String = ""
        Dim blockcount As Integer
        Dim ObjElog As LoggerService
        Dim errInfo As String

        Try

            Dim RefResultSet As Odbc.OdbcDataReader
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT COUNT(*) AS Block FROM Blocked WHERE BlockRoomNo = '" & RoomNo & "' AND ISBlocked = 1"

            RefResultSet = objDbase.querySelect(SQL_query)

            If RefResultSet.Read() Then

                blockcount = RefResultSet("Block")
                If blockcount = 0 Then
                    IsBlocked = False
                Else
                    IsBlocked = True
                End If

            End If
            RefResultSet.Close()
        Catch ex As Exception

            errInfo = "Error Message : " & ex.Message & vbCrLf & "Error Source : " & ex.Source & "  IsBlocked" & vbCrLf & "Error Description : " & ex.StackTrace & vbCrLf & "Error Date: " & Now & " " & vbCrLf
            'check the InnerException
            While Not IsNothing(ex.InnerException)
                errInfo = errInfo & "-----The following InnerException reported: " & ex.InnerException.ToString() & vbCrLf
                ex = ex.InnerException
            End While
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("IsBlocked", errInfo & " --  Query: " & SQL_query)

        End Try
      

    End Function

    Public Function IsBlocked_PaymentGwt(ByVal RN As String, ByVal UType As String) As Boolean

        Dim SQL_query As String = ""

        Dim date1 As Date
        date1 = Now.Date

        Try

            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT guestid FROM Guest WHERE GuestCFA0 = '" & RN & "' AND GuestUserType = " & UType & ""

            Dim Guestid As String = objDbase.scalarquery(SQL_query)

            If Guestid = Nothing Then
                Return False
            Else

                Dim objSysConfig As New CSysConfig
                Dim Planid As Long = objSysConfig.GetConfig("PaymentGwProPlanid")
                Dim BlockCount As Long = objSysConfig.GetConfig("BlockCount")


                SQL_query = "SELECT COUNT(*) AS Block FROM Bill WHERE BillGrcid = '" & Guestid & "' AND BillPlanid = " & Planid & " AND BillTime >= '" & date1 & " 00:00' AND BillTime < '" & date1 & " 23:59'"

                'SQL_query = "select max(billid) from bill where billplanid <> " & Planid & " and AND BillTime >= '" & date1 & " 00:00' AND BillTime < '" & date1 & " 23:59'"
                'Dim IsLoginPayPlan As Integer = objDbase.scalarquery(SQL_query)

                'If IsLoginPayPlan = 0 Then
                '    SQL_query = "SELECT COUNT(*) AS Block FROM Bill WHERE BillGrcid = '" & Guestid & "' AND BillPlanid = " & Planid & " AND BillTime >= '" & date1 & " 00:00' AND BillTime < '" & date1 & " 23:59'"
                'Else
                '    SQL_query = "SELECT COUNT(*) AS Block FROM Bill WHERE BillGrcid = '" & Guestid & "' AND BillPlanid = " & Planid & " AND billid > " & IsLoginPayPlan & " AND BillTime >= '" & date1 & " 00:00' AND BillTime < '" & date1 & " 23:59'"
                'End If

                Dim BlockCnt As Integer = objDbase.scalarquery(SQL_query)

                If BlockCnt >= BlockCount Then
                    Return True
                Else
                    Return False
                End If
            End If


        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(RN, "Ex-IsBlocked_Bill:" & SQL_query)
        End Try


    End Function

    Public Function IsBlocked_PaymentGwt_MySql(ByVal RN As String, ByVal UType As String) As Boolean

        Dim SQL_query As String = ""

        Dim date1 As Date
        date1 = Now.Date

        Dim currentime As String = ""
        currentime = Format(date1, "yyyy-MM-dd")

        Try

            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT guestid FROM Guest WHERE GuestCFA0 = '" & RN & "' AND GuestUserType = " & UType & ""

            Dim Guestid As String = objDbase.scalarquery(SQL_query)

            If Guestid = Nothing Then
                Return False
            Else

                Dim objSysConfig As New CSysConfig
                Dim Planid As Long = objSysConfig.GetConfig("PaymentGwProPlanid")
                Dim BlockCount As Long = objSysConfig.GetConfig("BlockCount")


                SQL_query = "SELECT COUNT(*) AS Block FROM Bill WHERE BillGrcid = '" & Guestid & "' AND BillPlanid = " & Planid & " AND BillTime >= '" & currentime & " 00:00' AND BillTime < '" & currentime & " 23:59'"

                Dim BlockCnt As Integer = objDbase.scalarquery(SQL_query)

                If BlockCnt >= BlockCount Then
                    Return True
                Else
                    Return False
                End If
            End If


        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(RN, "Ex-IsBlocked_PaymentGwt_MySql:" & SQL_query)
        End Try


    End Function


    Public Function IsBlocked_Free_MySql(ByVal RN As String, ByVal UType As String, ByVal FreePlanid As String) As Boolean

        Dim SQL_query As String = ""

        Dim date1 As Date
        date1 = Now.Date

        Dim currentime As String = ""
        currentime = Format(date1, "yyyy-MM-dd")

        Try

            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT guestid FROM Guest WHERE GuestCFA0 = '" & RN & "' AND GuestUserType = " & UType & ""

            Dim Guestid As String = objDbase.scalarquery(SQL_query)

            If Guestid = Nothing Then
                Return False
            Else

                Dim objSysConfig As New CSysConfig
                Dim BlockCount As Long = objSysConfig.GetConfig("BlockCountForFree")

                SQL_query = "SELECT COUNT(*) AS Block FROM Bill WHERE BillGrcid = '" & Guestid & "' AND BillPlanid = " & FreePlanid & " AND BillTime >= '" & currentime & " 00:00' AND BillTime < '" & currentime & " 23:59'"

                Dim BlockCnt As Integer = objDbase.scalarquery(SQL_query)

                If BlockCnt >= BlockCount Then
                    Return True
                Else
                    Return False
                End If
            End If


        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(RN, "Ex-IsBlocked_Free_MySql:" & SQL_query)
        End Try


    End Function


    Public Function IsBlocked_AndroidOS(ByVal CouponUId As String, ByVal CouponId As String, ByVal Planid As Integer) As Boolean

        Dim SQL_query As String = ""

        Dim date1 As Date
        date1 = Now.Date

        Try

            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            Dim objSysConfig As New CSysConfig
            Dim BlockCount As Long = objSysConfig.GetConfig("BlockCount")

            SQL_query = "SELECT COUNT(*) AS Block FROM Bill WHERE BillGrcid = '" & CouponId & "' AND BillPlanid = " & Planid & " AND BillTime >= '" & date1 & " 00:00' AND BillTime < '" & date1 & " 23:59'"
            Dim BlockCnt As Integer = objDbase.scalarquery(SQL_query)

            If BlockCnt >= BlockCount Then
                Return True
            Else
                Return False
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(CouponUId, "Ex-IsBlocked_AndroidOS:" & SQL_query)
        End Try

    End Function

End Class


