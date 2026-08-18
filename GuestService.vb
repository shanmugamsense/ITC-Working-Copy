Public Enum EUSERTYPE
    ROOM = 0
    COUPON = 1
    BC = 2
    MACCORNER = 3
    NR = 4
    PATIENT = 30
    PAYMENTGWT = 31
End Enum

Public Enum ECOUPONTYPE
    NORMAL = 0
    BULK
    BULKEXTRA
    BULKWITHONEDEV 'Bulkcoupon with only one device at a time (MAC Change option)
    NA  'Not Availiable
End Enum

Public Enum SERVICETYPE
    RESETCOOKIE
    CHARGEABLE
    CHARGED
    FREE
End Enum

Public Enum DEVICETYPE
    NONE = 0
    LAPTOP = 1
    MOBILE = 2
End Enum


Public Class GuestService
    Private Shared gtGuestServiceinst As GuestService

    Private Sub New()
        'nothing
    End Sub

    Public Shared Function getInstance() As GuestService
        If gtGuestServiceinst Is Nothing Then gtGuestServiceinst = New GuestService
        Return gtGuestServiceinst
    End Function

    Public Function NewGuest(ByVal userContext As UserContext) As String

        Dim guestId, roomNo, guestName As String
        Dim SQL_query As String
        Dim checkInTime As DateTime = Now
        Dim pmsversion As String
        Dim objSysConfig As New CSysConfig
        pmsversion = objSysConfig.GetConfig("PMSVersion")

        Dim objDbase As DbaseService

        ' Dim RefResultset As Odbc.OdbcDataReader
        roomNo = userContext.roomNo

        If userContext.pmsType = PMSNAMES.ADS Then
            pmsversion = objSysConfig.GetConfig("PMSVersion2")

            If pmsversion = "3" Then
                guestName = Replace(userContext.item("guestname"), "'", "''")
            Else
                guestName = Replace(Mid(userContext.guestName, 1, 15), "'", "''")
            End If
        Else
            guestName = Replace(Mid(userContext.guestName, 1, 15), "'", "''")
        End If


        objDbase = DbaseService.getInstance

        If userContext.pmsType = PMSNAMES.ADS And userContext.pmsVersion = "6" Then

            MobRegistration(userContext.roomNo, userContext.guestName)
            SQL_query = "SELECT guestid FROM Guest WHERE GuestCFA0 = '" & userContext.roomNo & "' AND GuestCFA1 = '" & userContext.guestName & "' AND GuestUserType = " & userContext.item("usertype") & " ORDER BY GuestId desc"

        ElseIf userContext.pmsType = PMSNAMES.FIAS And userContext.pmsVersion = "1.1" Then

            If (userContext.item("isasrapiauth") = "YES") Then
                SQL_query = "SELECT guestid FROM Guest WHERE GuestCFA0 = '" & userContext.roomNo & "' AND guestname = '" & userContext.guestName & "' AND GuestUserType = " & userContext.item("usertype") & " ORDER BY GuestId desc"
            Else
                SQL_query = "Select guestid from guest where (guestname = '" & guestName & "' and GuestRoomNo = '" & roomNo & "')"
            End If


        ElseIf userContext.pmsType = PMSNAMES.ADS Then
            pmsversion = objSysConfig.GetConfig("PMSVersion2")
            If pmsversion = "3" Then
                SQL_query = "Select guestid from guest where ((guestname like '" & guestName & "' OR guestname like '% " & guestName & "' OR guestname like '% " & guestName & " %' OR guestname like '% " & guestName & "%' OR Guest.GuestName like '" & guestName & " %')  AND GuestRoomNo = '" & roomNo & "')"
            Else
                SQL_query = "Select guestid from guest where (guestname = '" & guestName & "' and GuestRoomNo = '" & roomNo & "')"
            End If

        ElseIf userContext.item("logunorpwd") = "seatno" Then
            SQL_query = "Select guestid from guest where GuestRegcode = '" & userContext.item("paxid") & "'"

        ElseIf userContext.pmsType = PMSNAMES.FIDELIO And (userContext.pmsVersion = "3.0" Or userContext.pmsVersion = "3.1" Or userContext.pmsVersion = "3.2") Then

            SQL_query = "Select guestid from guest where (guestname = '" & guestName & "' and GuestRoomNo = '" & roomNo & "')"


        Else
            SQL_query = "Select max(guestid) from guest where (guestname = '" & guestName & "' and GuestRoomNo = '" & roomNo & "')"
        End If


        guestId = objDbase.scalarquery(SQL_query)

        If guestId <> Nothing Then
            Return guestId
        Else
            Dim IsClassHotel As String = Trim(objSysConfig.GetConfig("IsClassHotel"))

            If userContext.pmsType = PMSNAMES.ADS And userContext.pmsVersion = "6" Then

                Dim ExpiryDays As String = Trim(objSysConfig.GetConfig("ExpiryDays"))

                SQL_query = "INSERT INTO Guest (GuestCFA0, GuestCFA1, GuestUserType, GuestExpChkOutTime, GuestChkInTime) Values ('" & userContext.roomNo & "', '" & userContext.guestName & "', " & userContext.item("usertype") & ",  dateAdd(d," & ExpiryDays & ",getdate()), getdate())"
                objDbase.insertUpdateDelete(SQL_query)

            ElseIf userContext.pmsType = PMSNAMES.FIAS And userContext.pmsVersion = "1.1" Then

                If (userContext.item("isasrapiauth") = "YES") Then ' store emailid and password
                    SQL_query = "INSERT INTO Guest (GuestCFA0, guestname, GuestUserType, GuestChkInTime) Values ('" & userContext.roomNo & "', '" & userContext.guestName & "', " & userContext.item("usertype") & ", getdate())"
                    objDbase.insertUpdateDelete(SQL_query)
                Else
                    SQL_query = "Insert into guest (GuestName, GuestRoomNo,  GuestChkInTime) Values ('" & guestName & "', '" & roomNo & "','" & checkInTime & "')"
                    objDbase.insertUpdateDelete(SQL_query)
                End If

            ElseIf userContext.pmsType = PMSNAMES.FIDELIO And userContext.pmsVersion = "2.1" Then '--------- Taj TIC with FIDELIO with SQL Server

                SQL_query = "Insert into guest (GuestName, GuestRoomNo, GuestCFA0, GuestCFA1, GuestCFA3, GuestChkInTime) Values ('" & guestName & "', '" & roomNo & "',  '" & userContext.item("ticno") & "',  '" & userContext.item("ticlevel") & "',  '" & userContext.item("tictype") & "', '" & checkInTime & "')"
                objDbase.insertUpdateDelete(SQL_query)

            ElseIf userContext.pmsType = PMSNAMES.AMADEUS And userContext.pmsVersion = "2.1" And UCase(IsClassHotel) = "YES" Then '--------- Taj TIC with FIDELIO with SQL Server (CLASSIC Hotel)

                SQL_query = "Insert into guest (GuestName, GuestFirstName, GuestRoomNo, GuestCFA0, GuestCFA1, GuestCFA3, GuestChkInTime) Values ('" & guestName & "', '" & userContext.item("firstname") & "', '" & roomNo & "',  '" & userContext.item("ticno") & "',  '" & userContext.item("ticlevel") & "',  '" & userContext.item("tictype") & "', '" & checkInTime & "')"
                objDbase.insertUpdateDelete(SQL_query)

            ElseIf userContext.pmsType = PMSNAMES.ADS Then

                pmsversion = objSysConfig.GetConfig("PMSVersion2")

                If pmsversion = "3" Then
                    SQL_query = "Insert into guest (GuestName, GuestRoomNo, GuestRegCode, GuestChkInTime, GuestUserType) Values ('" & guestName & "', '" & roomNo & "', '" & userContext.item("mobno") & "', '" & checkInTime & "', " & userContext.item("usertype") & ")"
                    objDbase.insertUpdateDelete(SQL_query)
                Else
                    SQL_query = "Insert into guest (GuestName, GuestRoomNo,  GuestChkInTime) Values ('" & guestName & "', '" & roomNo & "','" & checkInTime & "')"
                    objDbase.insertUpdateDelete(SQL_query)
                End If

            ElseIf userContext.item("logunorpwd") = "seatno" Then
                SQL_query = "Insert into guest (GuestName, GuestRoomNo,  GuestChkInTime, GuestRegcode) Values ('" & guestName & "', '" & roomNo & "', '" & checkInTime & "', '" & userContext.item("paxid") & "')"
                objDbase.insertUpdateDelete(SQL_query)

            Else

                SQL_query = "Insert into guest (GuestName, GuestRoomNo,  GuestChkInTime) Values ('" & guestName & "', '" & roomNo & "','" & checkInTime & "')"
                objDbase.insertUpdateDelete(SQL_query)
            End If

        End If


        If userContext.pmsType = PMSNAMES.ADS And userContext.pmsVersion = "6" Then
            SQL_query = "SELECT guestid FROM Guest WHERE GuestCFA0 = '" & userContext.roomNo & "' AND GuestUserType = " & userContext.item("usertype") & " ORDER BY GuestId desc"

        ElseIf userContext.pmsType = PMSNAMES.FIAS And userContext.pmsVersion = "1.1" Then

            If (userContext.item("isasrapiauth") = "YES") Then
                SQL_query = "SELECT guestid FROM Guest WHERE GuestCFA0 = '" & userContext.roomNo & "' AND GuestUserType = " & userContext.item("usertype") & " ORDER BY GuestId desc"
            Else
                SQL_query = "Select guestid from guest where (GuestName = '" & guestName & "' and GuestRoomNo = '" & roomNo & "')"
            End If


        Else
            SQL_query = "Select guestid from guest where (GuestName = '" & guestName & "' and GuestRoomNo = '" & roomNo & "')"
        End If

        guestId = objDbase.scalarquery(SQL_query)
        Return guestId

    End Function

    Public Function NewGuest_MySql(ByVal userContext As UserContext) As String

        Dim sqlQuery As String
        Try

            Dim guestId, roomNo, guestName As String
            Dim SQL_query As String
            Dim checkInTime As DateTime = Now

            Dim objSysConfig As New CSysConfig

            Dim currentime As String
            currentime = Format(checkInTime, "yyyy-MM-dd HH:mm:ss")

            Dim objDbase As DbaseService

            objDbase = DbaseService.getInstance

            sqlQuery = "SELECT * FROM Guest WHERE GuestCFA0 = '" & userContext.roomNo & "' AND GuestUserType = 31 ORDER BY GuestId desc"
            Dim dbService As DbaseService = DbaseService.getInstance()
            Dim MobDS As DataSet = dbService.DsWithoutUpdate(sqlQuery)

            If MobDS.Tables(0).Rows.Count > 0 Then
                If MobDS.Tables(0).Rows(0).Item("GuestCFA1") <> userContext.guestName Then 'userContext.guestName as OTP , userContext.roomNo as MOBILE NO.
                    guestId = UpdateMobileRegcode_MySql(userContext.roomNo, userContext.guestName, userContext.item("usertype"))
                    Return guestId
                Else
                    Return MobDS.Tables(0).Rows(0).Item("guestid")
                End If
            Else
                guestId = NewMobileReg_MySql(userContext.roomNo, userContext.guestName, userContext.item("usertype"))
                Return guestId
            End If


            'If MobDS.Tables(0).Rows(0).Item("guestid") = Nothing Then
            '    NewMobileReg_MySql(userContext.roomNo, userContext.guestName, userContext.item("usertype"))
            'End If

            'SQL_query = "SELECT guestid FROM Guest WHERE GuestCFA0 = '" & userContext.roomNo & "' AND GuestUserType = " & userContext.item("usertype") & " ORDER BY GuestId desc"


            'guestId = objDbase.scalarquery(SQL_query)
            'Return guestId

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-NewGuest_MySql", ex)

            logger.write2LogFile("Ex-NewGuest_MySql", sqlQuery)
        End Try

    End Function

    Public Function NewGuestRegcode(ByVal userContext As UserContext) As String
        Dim guestId, roomNo, guestName, regCode, mac As String
        Dim SQL_query As String
        Dim checkInTime As DateTime = Now

        Dim objDbase As DbaseService

        Dim RefResultset As Odbc.OdbcDataReader

        roomNo = userContext.roomNo
        guestName = Replace(Mid(userContext.guestName, 1, 15), "'", "''")
        regCode = userContext.regCode
        mac = userContext.machineId

        objDbase = DbaseService.getInstance

        SQL_query = "Select guestid from guest where (guestname = '" & guestName & "' and GuestRoomNo = '" & roomNo & "' and GuestRegCode = '" & regCode & "')"
        RefResultset = objDbase.querySelect(SQL_query)

        If RefResultset.Read() Then
            Return RefResultset("GuestId")
        Else

            SQL_query = "Insert into guest (GuestName, GuestRoomNo, GuestRegCode, GuestChkInTime) Values ('" & guestName & "', '" & roomNo & "', '" & regCode & "','" & checkInTime & "')"

            objDbase.insertUpdateDelete(SQL_query)
        End If

        RefResultset.Close()

        SQL_query = "Select guestid from guest where (GuestName = '" & guestName & "' and GuestRoomNo = '" & roomNo & "' and GuestRegCode = '" & regCode & "')"
        RefResultset = objDbase.querySelect(SQL_query)

        If RefResultset.Read() Then
            guestId = RefResultset("GuestId")
            RefResultset.Close()
            Return guestId
        End If
    End Function

    Public Function NewGuestRegcode(ByVal userContext As UserCredential) As String
        Dim guestId, roomNo, guestName, regCode, mac As String
        Dim SQL_query As String
        Dim checkInTime As DateTime = Now

        Dim objDbase As DbaseService

        Dim RefResultset As Odbc.OdbcDataReader

        roomNo = userContext.usrId
        guestName = Replace(Mid(userContext.passwd, 1, 15), "'", "''")
        regCode = userContext.addtionalPasswd

        objDbase = DbaseService.getInstance
        SQL_query = "Select guestid from guest where (guestname = '" & guestName & "' and GuestRoomNo = '" & roomNo & "' and GuestRegCode = '" & regCode & "')"
        RefResultset = objDbase.querySelect(SQL_query)

        If RefResultset.Read() Then
            Return RefResultset("GuestId")
        Else

            SQL_query = "Insert into guest (GuestName, GuestRoomNo, GuestRegCode, GuestChkInTime) Values ('" & guestName & "', '" & roomNo & "', '" & regCode & "','" & checkInTime & "')"

            objDbase.insertUpdateDelete(SQL_query)
        End If

        RefResultset.Close()

        SQL_query = "Select guestid from guest where (GuestName = '" & guestName & "' and GuestRoomNo = '" & roomNo & "' and GuestRegCode = '" & regCode & "')"
        RefResultset = objDbase.querySelect(SQL_query)

        If RefResultset.Read() Then
            guestId = RefResultset("GuestId")
            RefResultset.Close()
            Return guestId
        End If
    End Function


    Public Function NewCoupon(ByVal userContext As UserContext) As String

        Dim SQL_query As String = ""
        Dim objDbase As DbaseService
        Dim guestId As String = ""
        Try

            SQL_query = "SELECT CouponId FROM Coupons WHERE (CouponUserId = '" & userContext.userId & "' AND CouponCreatedBy = 'androidos')"
            objDbase = DbaseService.getInstance
            guestId = objDbase.scalarquery(SQL_query)

            If guestId <> Nothing Then
                Return guestId
            Else
                SQL_query = "INSERT INTO Coupons (CouponUserId, CouponPassword, CouponPlanid, CouponCreatedTime, CouponCreatedBy, CouponCount, CouponType, CouponNasId) VALUES " & _
                                          "('" & userContext.userId & "', '" & userContext.password & "', " & userContext.selectedPlanId & ",  getdate(), '" & userContext.item("logunorpwd") & "', 1, 0, '" & userContext.item("nasid") & "')"

                objDbase = DbaseService.getInstance
                objDbase.insertUpdateDelete(SQL_query)

                SQL_query = "SELECT CouponId FROM Coupons WHERE (CouponUserId = '" & userContext.userId & "' AND CouponCreatedBy = 'androidos')"
                objDbase = DbaseService.getInstance
                guestId = objDbase.scalarquery(SQL_query)

                Return guestId
            End If


        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Ex-NewCoupon", "SQL Query: " & SQL_query)
            ObjElog.writeExceptionLogFile("Ex-NewCoupon", ex)
        End Try
        
    End Function
    'Public Function getGuestInfo(ByVal guestId As String) As UserCredential
    '    Dim SQL_query As String
    '    Dim roomNo, password As String
    '    Dim objDbase As DbaseService
    '    Dim RefResultset As Odbc.OdbcDataReader
    '    Dim usrCrd As New UserCredential
    '    Dim PmsName, PmsVersion As String

    '    objDbase = DbaseService.getInstance

    '    SQL_query = "Select * from guest where (guestId = " & guestId & ")"
    '    RefResultset = objDbase.querySelect(SQL_query)

    '    If RefResultset.Read() Then

    '        PmsName = ConfigurationSettings.AppSettings("PMS_Type") ' 'Get the PMS Name from web.config file
    '        PmsVersion = ConfigurationSettings.AppSettings("PMS_Version") ' 'Get the PMS Name from web.config file

    '        If UCase(PmsName) = "CLS" Then

    '            usrCrd.usrId = RefResultset("GuestRoomNo")
    '            usrCrd.passwd = RefResultset("GuestName")
    '            usrCrd.passwd = RefResultset("GuestAltPassword")

    '        ElseIf UCase(PmsName) = "IDS" Then

    '            If UCase(PmsVersion) = "2.2" Then
    '                usrCrd.usrId = RefResultset("GuestRoomNo")
    '                usrCrd.passwd = RefResultset("GuestName")
    '            Else
    '                usrCrd.usrId = RefResultset("GuestRoomNo")
    '                usrCrd.addtionalPasswd = RefResultset("GuestRegCode")
    '            End If

    '        ElseIf UCase(PmsName) = "OPERA" And PmsVersion = "29" Then
    '            usrCrd.usrId = RefResultset("GuestRoomNo")
    '            usrCrd.passwd = RefResultset("GuestName")
    '            usrCrd.addtionalPasswd = RefResultset("GuestRegCode")

    '        ElseIf UCase(PmsName) = "ELINA" And PmsVersion = "3" Then
    '            usrCrd.usrId = RefResultset("GuestRoomNo")
    '            usrCrd.passwd = RefResultset("GuestName")

    '        ElseIf UCase(PmsName) = "ELINA" And PmsVersion = "4" Then
    '            usrCrd.usrId = RefResultset("GuestRoomNo")
    '            usrCrd.passwd = RefResultset("GuestName")
    '            usrCrd.addtionalPasswd = RefResultset("GuestRegCode")

    '        ElseIf UCase(PmsName) = "FIAS" And (PmsVersion = "6" Or PmsVersion = "6.1" Or PmsVersion = "6.2") Then
    '            usrCrd.usrId = RefResultset("GuestRoomNo")
    '            usrCrd.passwd = RefResultset("GuestFirstName")

    '        ElseIf UCase(PmsName) = "ELINA" Then
    '            usrCrd.usrId = RefResultset("GuestRoomNo")
    '            usrCrd.addtionalPasswd = RefResultset("GuestRegCode")

    '        ElseIf UCase(PmsName) = "WINHMS" Then
    '            usrCrd.usrId = RefResultset("GuestRoomNo")
    '            usrCrd.addtionalPasswd = RefResultset("GuestRegCode")


    '        Else
    '            usrCrd.usrId = RefResultset("GuestRoomNo")
    '            usrCrd.passwd = RefResultset("GuestName")
    '        End If

    '        RefResultset.Close()
    '        Return usrCrd

    '    Else

    '        RefResultset.Close()
    '        Return Nothing
    '    End If

    'End Function

    Public Function getGuestInfo(ByVal guestId As String, Optional UserType As String = "ROOM") As UserCredential
        Dim SQL_query As String
        Dim roomNo, password As String
        Dim objDbase As DbaseService
        Dim Ds As DataSet
        Dim usrCrd As New UserCredential
        Dim PmsName, PmsVersion As String

        objDbase = DbaseService.getInstance

        If UCase(UserType) = "COUPON" Then

            SQL_query = "SELECT * FROM Coupons WHERE (CouponId = " & guestId & ")"
            Ds = objDbase.DsWithoutUpdate(SQL_query)

            If Ds.Tables(0).Rows.Count > 0 Then
                usrCrd.usrId = Ds.Tables(0).Rows(0).Item("CouponUserId")
                usrCrd.passwd = Ds.Tables(0).Rows(0).Item("CouponPassword")
                usrCrd.addtionalPasswd = ""
                Return usrCrd
            Else
                Return Nothing
            End If

        Else

            SQL_query = "Select * from guest where (guestId = " & guestId & ")"
            Ds = objDbase.DsWithoutUpdate(SQL_query)

            If Ds.Tables(0).Rows.Count > 0 Then

                PmsName = ConfigurationSettings.AppSettings("PMS_Type") ' 'Get the PMS Name from web.config file
                PmsVersion = ConfigurationSettings.AppSettings("PMS_Version") ' 'Get the PMS Name from web.config file

                If UCase(PmsName) = "CLS" Then

                    usrCrd.usrId = Ds.Tables(0).Rows(0).Item("GuestRoomNo")
                    usrCrd.passwd = Ds.Tables(0).Rows(0).Item("GuestName")
                    usrCrd.passwd = Ds.Tables(0).Rows(0).Item("GuestAltPassword")

                ElseIf UCase(PmsName) = "IDS" Then

                    If UCase(PmsVersion) = "2.2" Then
                        usrCrd.usrId = Ds.Tables(0).Rows(0).Item("GuestRoomNo")
                        usrCrd.passwd = Ds.Tables(0).Rows(0).Item("GuestName")
                    ElseIf (PmsVersion = "2.4" Or PmsVersion = "2.4.1" Or PmsVersion = "2.4.2") Then
                        usrCrd.passwd = Ds.Tables(0).Rows(0).Item("GuestName")
                        usrCrd.addtionalPasswd = Ds.Tables(0).Rows(0).Item("GuestRegCode")
                        usrCrd.usrId = Ds.Tables(0).Rows(0).Item("GuestRegCode")
                    Else
                        usrCrd.usrId = Ds.Tables(0).Rows(0).Item("GuestRoomNo")
                        usrCrd.addtionalPasswd = Ds.Tables(0).Rows(0).Item("GuestRegCode")
                    End If

                ElseIf UCase(PmsName) = "OPERA" And PmsVersion = "29" Then
                    usrCrd.usrId = Ds.Tables(0).Rows(0).Item("GuestRoomNo")
                    usrCrd.passwd = Ds.Tables(0).Rows(0).Item("GuestName")
                    usrCrd.addtionalPasswd = Ds.Tables(0).Rows(0).Item("GuestRegCode")

                ElseIf UCase(PmsName) = "ELINA" And PmsVersion = "3" Then
                    usrCrd.usrId = Ds.Tables(0).Rows(0).Item("GuestRoomNo")
                    usrCrd.passwd = Ds.Tables(0).Rows(0).Item("GuestName")

                ElseIf UCase(PmsName) = "ELINA" And PmsVersion = "4" Then
                    usrCrd.usrId = Ds.Tables(0).Rows(0).Item("GuestRoomNo")
                    usrCrd.passwd = Ds.Tables(0).Rows(0).Item("GuestName")
                    usrCrd.addtionalPasswd = Ds.Tables(0).Rows(0).Item("GuestRegCode")

                ElseIf UCase(PmsName) = "FIAS" And (PmsVersion = "6" Or PmsVersion = "6.1" Or PmsVersion = "6.2") Then

                    Dim objSysconfig As New CSysConfig
                    Dim AuthInGuestName As String = Trim(objSysconfig.GetConfig("AuthInGuestName"))

                    If UCase(AuthInGuestName) = "FN" Then
                        usrCrd.usrId = Ds.Tables(0).Rows(0).Item("GuestRoomNo")
                        usrCrd.passwd = Ds.Tables(0).Rows(0).Item("GuestFirstName")
                    Else
                        usrCrd.usrId = Ds.Tables(0).Rows(0).Item("GuestRoomNo")
                        usrCrd.passwd = Ds.Tables(0).Rows(0).Item("GuestName")
                    End If

                ElseIf UCase(PmsName) = "ELINA" Then
                    usrCrd.usrId = Ds.Tables(0).Rows(0).Item("GuestRoomNo")
                    usrCrd.addtionalPasswd = Ds.Tables(0).Rows(0).Item("GuestRegCode")

                ElseIf UCase(PmsName) = "WINHMS" Then
                    usrCrd.usrId = Ds.Tables(0).Rows(0).Item("GuestRoomNo")
                    usrCrd.addtionalPasswd = Ds.Tables(0).Rows(0).Item("GuestRegCode")


                Else
                    usrCrd.usrId = Ds.Tables(0).Rows(0).Item("GuestRoomNo")
                    usrCrd.passwd = Ds.Tables(0).Rows(0).Item("GuestName")
                End If

                Return usrCrd
            Else
                Return Nothing
            End If
        End If



    End Function

    Public Function getGuestInfoAPIAuth(ByVal guestId As String, ByVal IsApiAuth As String, Optional UserType As String = "ROOM") As UserCredential
        Dim SQL_query As String
        Dim roomNo, password As String
        Dim objDbase As DbaseService
        Dim Ds As DataSet
        Dim usrCrd As New UserCredential
        Dim PmsName, PmsVersion As String

        objDbase = DbaseService.getInstance

        If UCase(UserType) = "COUPON" Then

            SQL_query = "SELECT * FROM Coupons WHERE (CouponId = " & guestId & ")"
            Ds = objDbase.DsWithoutUpdate(SQL_query)

            If Ds.Tables(0).Rows.Count > 0 Then
                usrCrd.usrId = Ds.Tables(0).Rows(0).Item("CouponUserId")
                usrCrd.passwd = Ds.Tables(0).Rows(0).Item("CouponPassword")
                usrCrd.addtionalPasswd = ""
                Return usrCrd
            Else
                Return Nothing
            End If

        Else

            SQL_query = "Select * from guest where (guestId = " & guestId & ")"
            Ds = objDbase.DsWithoutUpdate(SQL_query)

            If Ds.Tables(0).Rows.Count > 0 Then

                PmsName = ConfigurationSettings.AppSettings("PMS_Type") ' 'Get the PMS Name from web.config file
                PmsVersion = ConfigurationSettings.AppSettings("PMS_Version") ' 'Get the PMS Name from web.config file

                If UCase(IsApiAuth) = "YES" Then

                    If IsDBNull(Ds.Tables(0).Rows(0).Item("GuestCFA0")) Then
                        usrCrd.usrId = "NA"
                    Else
                        usrCrd.usrId = Ds.Tables(0).Rows(0).Item("GuestCFA0")
                    End If

                    If IsDBNull(Ds.Tables(0).Rows(0).Item("GuestName")) Then
                        usrCrd.passwd = "NA"
                    Else
                        usrCrd.passwd = Ds.Tables(0).Rows(0).Item("GuestName")
                    End If


                Else

                    If IsDBNull(Ds.Tables(0).Rows(0).Item("GuestRoomNo")) Then
                        usrCrd.usrId = "NA"
                    Else
                        usrCrd.usrId = Ds.Tables(0).Rows(0).Item("GuestRoomNo")
                    End If

                    If IsDBNull(Ds.Tables(0).Rows(0).Item("GuestName")) Then
                        usrCrd.passwd = "NA"
                    Else
                        usrCrd.passwd = Ds.Tables(0).Rows(0).Item("GuestName")
                    End If

                    'usrCrd.usrId = Ds.Tables(0).Rows(0).Item("GuestRoomNo")
                    'usrCrd.passwd = Ds.Tables(0).Rows(0).Item("GuestName")
                End If

                Return usrCrd
            Else
                Return Nothing
            End If
        End If



    End Function

    Public Function getGuestInfo(ByVal Cookie As CCookies) As UserCredential
        Dim SQL_query As String
        Dim roomNo, password As String
        Dim objDbase As DbaseService
        Dim Ds As DataSet
        Dim usrCrd As New UserCredential

        objDbase = DbaseService.getInstance

        If Cookie.userType = EUSERTYPE.ROOM Then

            SQL_query = "Select * from Guest where (GuestId = " & Cookie.grcId & ")"

            Ds = objDbase.DsWithoutUpdate(SQL_query)

            If Ds.Tables(0).Rows.Count > 0 Then
                usrCrd.usrId = Ds.Tables(0).Rows(0).Item("GuestRoomNo")
                usrCrd.passwd = Ds.Tables(0).Rows(0).Item("GuestName")
                Return usrCrd
            Else
                Return Nothing
            End If


        ElseIf Cookie.userType = EUSERTYPE.COUPON Then

            Dim objSysConfig As New CSysConfig
            Dim commonFun As PMSCommonFun
            commonFun = PMSCommonFun.getInstance
            Dim PMSName, CouponVersion As String

            PMSName = objSysConfig.GetConfig("PMSName")
            CouponVersion = objSysConfig.GetConfig("CouponVersion")

            SQL_query = "Select * from Coupons where (CouponId = " & Cookie.grcId & ")"

            Ds = objDbase.DsWithoutUpdate(SQL_query)

            If Ds.Tables(0).Rows.Count > 0 Then
                usrCrd.usrId = Ds.Tables(0).Rows(0).Item("CouponUserId")
                usrCrd.passwd = Ds.Tables(0).Rows(0).Item("CouponPassword")
                usrCrd.addtionalPasswd = ""
                Return usrCrd
            Else
                Return Nothing
            End If
        End If
    End Function


    Public Function getRNAndLN(ByVal guestId As String, ByRef RN As String, ByRef LN As String)
        Dim SQL_query As String
        Dim roomNo, password As String
        Dim objDbase As DbaseService
        Dim DS As DataSet
        Dim PmsName, PmsVersion As String

        objDbase = DbaseService.getInstance

        SQL_query = "SELECT CouponRoomNo, CouponLastname FROM Coupons WHERE CouponId = " & guestId & ""

        DS = objDbase.DsWithoutUpdate(SQL_query)

        If DS.Tables(0).Rows.Count > 0 Then
            RN = DS.Tables(0).Rows(0).Item("CouponRoomNo")
            LN = DS.Tables(0).Rows(0).Item("CouponLastname")
        End If


    End Function

    Public Function IsBulkCoponWithOneDev(ByVal GuestId As String) As Boolean
        Dim SQL_query As String
        Dim CouponType As Integer
        Dim objDbase As DbaseService
        Dim DS As DataSet

        objDbase = DbaseService.getInstance
        SQL_query = "Select * from Coupons where (CouponId = " & GuestId & ")"

        DS = objDbase.DsWithoutUpdate(SQL_query)

        If DS.Tables(0).Rows.Count > 0 Then
            CouponType = DS.Tables(0).Rows(0).Item("CouponType")

            If CouponType = 3 Then
                Return True
            Else
                Return False
            End If
        Else
            Return False
        End If

    End Function

    Public Function BCMachine(ByVal MA As String) As Boolean
        Dim BcMac As Integer
        Dim SQL_query As String
        Dim objDbase As DbaseService

        objDbase = DbaseService.getInstance

        SQL_query = "Select COUNT(*) from BCMachine where (BCMachineMAC = '" & MA & "')"
        BcMac = objDbase.scalarquery(SQL_query)

        Return BcMac
    End Function

    Public Function BCMachineWithOS(ByVal MA As String) As DataSet

        Dim SQL_query As String

        Dim objDbase As DbaseService
        Dim refDataSet As DataSet

        Try

            objDbase = DbaseService.getInstance

            SQL_query = "Select BCMachineOS from BCMachine where (BCMachineMAC = '" & MA & "')"
            refDataSet = objDbase.DsWithoutUpdate(SQL_query)

            Return refDataSet

        Catch ex As Exception
            Dim objLog As LoggerService
            objLog = LoggerService.gtInstance
            objLog.writeExceptionLogFile("DB-Error", ex)

        End Try


    End Function

    Public Function FetchBCMachineOS(ByVal MAC As String) As String

        Dim SQL_query As String
        Dim objDbase As DbaseService
        Dim BCMACStatus As String

        Dim objSysConfig As New CSysConfig
        Dim BCURL As String = objSysConfig.GetConfig("BcUrl")
        Dim BCMACURL As String = objSysConfig.GetConfig("BcMACUrl")

        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        Try
            objDbase = DbaseService.getInstance
            SQL_query = "SELECT BCMachineOS FROM BCMachine where BCMachineMAC ='" & MAC & "'"
            Dim BCOS As String = objDbase.scalarquery(SQL_query)

            If UCase(BCOS) = "WINDOWS" Then
                BCMACStatus = "WINDOWS"

            ElseIf UCase(BCOS) = "MAC" Then
                BCMACStatus = "MAC"

            Else
                BCMACStatus = "NA"
            End If


            If BCMACStatus = "WINDOWS" Then
                ObjElog.write2LogFile("LoginFlow", Now.ToString() & " -- Redirect to BC Window URL, MAC :" & MAC)
                Return BCURL
            ElseIf BCMACStatus = "MAC" Then
                ObjElog.write2LogFile("LoginFlow", Now.ToString() & " -- Redirect to BC MAC URL, MAC :" & MAC)
                Return BCMACURL
            Else
                ' ObjElog.write2LogFile("LoginFlow", Now.ToString() & " -- MAC Not Available in BCMachine Table, MAC :" & MAC)
                Return "NA"
            End If


        Catch ex As Exception
            Dim objLog As LoggerService
            objLog = LoggerService.gtInstance
            objLog.writeExceptionLogFile("FetchBCMachineOS", ex)
        End Try


    End Function

    Public Function getGuestStatus(ByVal guestroomno As String) As DataSet
        Dim SQL_query As String

        Dim objDbase As DbaseService
        Dim refDataSet As DataSet

        objDbase = DbaseService.getInstance

        SQL_query = "select top 1 GuestId,GuestRoomNo,GuestAltPassword from Guest where GuestRoomNo = '" & guestroomno & "' and GuestStatus ='A' order by GuestId desc"
        refDataSet = objDbase.DsWithoutUpdate(SQL_query)

        Return refDataSet

    End Function

    Public Function getRoomNumberRegCode(ByVal guestroomno As String) As DataSet
        Dim SQL_query As String

        Dim objDbase As DbaseService
        Dim refDataSet As DataSet

        objDbase = DbaseService.getInstance

        SQL_query = "select top 1 GuestId, GuestRoomNo, GuestRegCode from Guest where GuestRoomNo = '" & guestroomno & "' and GuestStatus ='A' order by GuestId desc"
        refDataSet = objDbase.DsWithoutUpdate(SQL_query)

        Return refDataSet

    End Function

    Public Function IsComplementaryUser(ByVal Roomno As String, ByVal Regcode As String, ByVal InitCompPlanid As String) As Integer
        Dim SQL_query As String

        Dim objDbase As DbaseService

        objDbase = DbaseService.getInstance

        SQL_query = "SELECT count(*) AS InitComplnCount FROM Bill WHERE BillGrCId =(select GuestId from Guest where GuestRoomNo = '" & Roomno & "' and GuestRegCode = '" & Regcode & "' and GuestStatus = 'A' order by GuestId desc) AND BillPlanId = " & InitCompPlanid & ""
        IsComplementaryUser = objDbase.scalarquery(SQL_query)

        Return IsComplementaryUser
    End Function

    Public Function getGuestName(ByVal guestroomno As String) As DataSet
        Dim SQL_query As String

        Dim objDbase As DbaseService
        Dim refDataSet As DataSet

        objDbase = DbaseService.getInstance

        SQL_query = "select top 1 GuestName from Guest where GuestRoomNo = '" & guestroomno & "' and GuestStatus ='A' order by GuestId desc"
        refDataSet = objDbase.DsWithoutUpdate(SQL_query)

        Return refDataSet

    End Function

    Public Function GetUseridPassword(ByVal couponid As String) As DataSet
        Dim SQL_query As String

        Dim objDbase As DbaseService
        Dim refDataSet As DataSet

        objDbase = DbaseService.getInstance

        SQL_query = "select CouponUserId, CouponPassword from Coupons where CouponId = " & couponid & ""
        refDataSet = objDbase.DsWithoutUpdate(SQL_query)

        Return refDataSet

    End Function

    Public Sub deleteACoupon(ByVal couponId As Long)
        Dim SQL_query As String
        Dim objDbase As DbaseService

        objDbase = DbaseService.getInstance

        SQL_query = "Update Coupons set CouponCount = CouponCount - 1  where couponid = " & couponId
        objDbase.insertUpdateDelete(SQL_query)
    End Sub

    Public Sub deleteACoupon_UidAndPwd(ByVal Userid As String, ByVal pwd As String)

        Try

            Dim SQL_query As String
            Dim objDbase As DbaseService

            objDbase = DbaseService.getInstance

            SQL_query = "Update Coupons set CouponCount = CouponCount - 1  where CouponUserid = '" & Userid & "' and CouponPassword = '" & pwd & "'"
            objDbase.insertUpdateDelete(SQL_query)
        Catch ex As Exception
            Dim objLog As LoggerService
            objLog = LoggerService.gtInstance
            objLog.writeExceptionLogFile("Ex-deleteACoupon_UidAndPwd", ex)
        End Try

    End Sub

    Public Sub deleteACoupon_UidAndPwd_MySql(ByVal Userid As String, ByVal pwd As String)
        Dim SQL_query As String = ""
        Try


            Dim objDbase As DbaseService
            Dim CountCnt As String = ""
            objDbase = DbaseService.getInstance

            SQL_query = "select Count(*) from Coupons where CouponCount = 1  and CouponUserid = '" & Userid & "' and CouponPassword = '" & pwd & "'"
            CountCnt = objDbase.scalarquery(SQL_query)

            If CountCnt = "1" Then
                SQL_query = "Update Coupons set CouponCount = CouponCount - 1  where CouponUserid = '" & Userid & "' and CouponCount = 1 and CouponPassword = '" & pwd & "'"
                objDbase.insertUpdateDelete(SQL_query)
            End If

        Catch ex As Exception
            Dim objLog As LoggerService
            objLog = LoggerService.gtInstance
            objLog.write2LogFile("Ex-deleteACoupon_UidAndPwd", SQL_query)
            objLog.writeExceptionLogFile("Ex-deleteACoupon_UidAndPwd", ex)
        End Try

    End Sub

    Public Sub deleteACoupon_MobileAPP(ByVal Userid As String, ByVal Password As String)

        Dim SQL_query As String
        Dim objDbase As DbaseService

        objDbase = DbaseService.getInstance

        SQL_query = "Update Coupons set CouponCount = CouponCount - 1  where CouponUserId = '" & Userid & "' and CouponPassword='" & Password & "'"
        objDbase.insertUpdateDelete(SQL_query)
    End Sub

    Public Function isNewMachineId(ByRef userCntxt As UserContext) As Boolean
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

    Public Function isNewMachineId4IPNet(ByRef userCntxt As UserContext) As Boolean
        Dim sqlQuery As String
        Dim objDbase As DbaseService
        Dim RefResultset As Odbc.OdbcDataReader


        objDbase = DbaseService.getInstance

        sqlQuery = "Select count(*) as CntMAC from LogDetails Where LoginBillId = " & userCntxt.item("billid") & " And LoginMAC = '" & userCntxt.item("usermac") & "'"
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

    Public Function isValidCoupon(ByRef UserContext As UserContext) As Boolean
        Dim sql_Query As String
        Dim Ctime As DateTime
        Dim Ds As DataSet
        Dim objDbase As DbaseService

        Ctime = Now
        objDbase = DbaseService.getInstance

        sql_Query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Coupons ON Coupons.CouponId = Bill.BillGrCId) " & _
                        "WHERE (Bill.BillType = " & PMSBill.COUPON & " AND CouponPassword = '" & UserContext.password & "' AND couponcount > 0 " & _
                                "AND CouponUserId = '" & UserContext.userId & "')"

        Ds = objDbase.DsWithoutUpdate(sql_Query)

        If Ds.Tables(0).Rows.Count > 0 Then
            If Ds.Tables(0).Rows(0).Item("LoginExpTime") <= Ctime Then
                Return False

            Else
                Return True

            End If
        Else
            Return True
        End If


    End Function


    Public Function isValidCoupon_MySql_Coupon(ByRef UserContext As UserContext) As Boolean
        Dim sql_Query As String
        Dim Ctime As DateTime
        Dim Ds As DataSet
        Dim objDbase As DbaseService

        Dim currentime As String = ""
        currentime = Format(Now, "yyyy-MM-dd HH:mm:ss")

        objDbase = DbaseService.getInstance

        sql_Query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Coupons ON Coupons.CouponId = Bill.BillGrCId) " & _
                        "WHERE (Bill.BillType = " & PMSBill.COUPON & " AND CouponPassword = '" & UserContext.password & "' AND couponcount > 0 " & _
                                "AND CouponUserId = '" & UserContext.userId & "')"

        Ds = objDbase.DsWithoutUpdate(sql_Query)

        If Ds.Tables(0).Rows.Count > 0 Then
            If Ds.Tables(0).Rows(0).Item("LoginExpTime") <= currentime Then
                Return False

            Else
                Return True

            End If
        Else
            Return True
        End If


    End Function

    Public Function isValidCoupon_MySql(ByRef UserContext As UserContext) As Boolean
        Dim sql_Query As String
        Dim Ctime As DateTime
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        Dim currentime As String = ""
        Ctime = Now
        currentime = Format(Ctime, "yyyy-MM-dd HH:mm:ss")

        objDbase = DbaseService.getInstance

        sql_Query = "SELECT * FROM FROM Guest INNER JOIN LogDetails ON Guest.Guestid = LogDetails.LoginGrcId " & _
                        "WHERE (Bill.BillType = " & PMSBill.COUPON & " AND CouponPassword = '" & UserContext.password & "' AND couponcount > 0 " & _
                                "AND CouponUserId = '" & UserContext.userId & "')"

        Ds = objDbase.DsWithoutUpdate(sql_Query)

        If Ds.Tables(0).Rows.Count > 0 Then
            If Ds.Tables(0).Rows(0).Item("LoginExpTime") <= currentime Then
                Return False

            Else
                Return True

            End If
        Else
            Return True
        End If


    End Function

    Public Function isCouponUsed(ByRef UserContext As UserContext) As Boolean
        Dim sql_Query As String
        Dim Ctime As DateTime

        Dim Ds As DataSet
        Dim objDbase As DbaseService

        Ctime = Now
        objDbase = DbaseService.getInstance

        sql_Query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Coupons ON Coupons.CouponId = Bill.BillGrCId) " & _
                        "WHERE (Bill.BillType = " & PMSBill.COUPON & " AND CouponPassword = '" & UserContext.password & "' " & _
                                "AND CouponUserId = '" & UserContext.userId & "')"

        Ds = objDbase.DsWithoutUpdate(sql_Query)

        If Ds.Tables(0).Rows.Count > 0 Then
            Return True
        Else
            Return False
        End If

    End Function

    Public Function GetPlanid(ByVal guestid As String) As String
        Dim planid As String
        Dim SQL_query As String

        Dim objDbase As DbaseService
        Dim RefResultset As Odbc.OdbcDataReader


        objDbase = DbaseService.getInstance

        SQL_query = "select BillPlanId from bill where billgrcid = " & guestid & "  order by billid desc"
        RefResultset = objDbase.querySelect(SQL_query)

        If RefResultset.Read() Then
            planid = RefResultset("BillPlanId")
            RefResultset.Close()
            Return planid
        Else
            RefResultset.Close()
            Return Nothing
        End If


    End Function

    Public Function ElinaUserAdd(ByVal grcid As String, ByVal elinausername As String, ByVal elinapassword As String, ByVal usertype As Integer)

        Dim SQL_query As String

        Try
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance
            Dim Elinadate As DateTime = Now

            SQL_query = "Insert into ElinaUser (ElinaGuestId, ElinaUserName, ElinaPassword, ElinaUserType, ElinaDate) Values (" & grcid & ", '" & elinausername & "', '" & elinapassword & "', " & usertype & ", '" & Elinadate & "')"
            objDbase.insertUpdateDelete(SQL_query)

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("Ex-ElinaUserAdd", ex)
        End Try
      
    End Function

    Public Function ElinaUserAdd_MySql(ByVal grcid As String, ByVal elinausername As String, ByVal elinapassword As String, ByVal usertype As Integer)

        Dim SQL_query As String

        Try
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance
            Dim Elinadate As DateTime = Now

            Dim T_Elinadate As String = ""
            Dim T_billdate As String = ""
            T_Elinadate = Format(Elinadate, "yyyy-MM-dd HH:mm:ss")

            SQL_query = "Insert into ElinaUser (ElinaGuestId, ElinaUserName, ElinaPassword, ElinaUserType, ElinaDate) Values (" & grcid & ", '" & elinausername & "', '" & elinapassword & "', " & usertype & ", '" & T_Elinadate & "')"
            objDbase.insertUpdateDelete(SQL_query)

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("Ex-ElinaUserAdd", ex)
        End Try

    End Function

    Public Function ElinaUserAdd_PaymentGWT(ByVal grcid As String, ByVal elinausername As String, ByVal elinapassword As String, ByVal usertype As Integer, ByVal MAC As String, ByVal Vlan As String)

        Try

            Dim SQL_query As String
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance
            Dim RefResultset As Odbc.OdbcDataReader
            Dim Elinadate As DateTime = Now

            SQL_query = "Insert into ElinaUser (ElinaGuestId, ElinaUserName, ElinaPassword, ElinaUserType, ElinaDate, ElinaMAC, ElinaVlanid) Values (" & grcid & ", '" & elinausername & "', '" & elinapassword & "', " & usertype & ", '" & Elinadate & "', '" & MAC & "', '" & Vlan & "')"
            objDbase.insertUpdateDelete(SQL_query)

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("Ex-ElinaUserAdd_PaymentGWT", ex)

        End Try

    End Function

    Public Function ElinaUserAdd_PaymentGWT_MySql(ByVal grcid As String, ByVal elinausername As String, ByVal elinapassword As String, ByVal usertype As Integer, ByVal MAC As String, ByVal Vlan As String, ByVal NasId As String)

        Dim SQL_query As String
        Try

            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance
            Dim RefResultset As Odbc.OdbcDataReader
            Dim Elinadate As DateTime = Now
            Dim currentime As String
            currentime = Format(Elinadate, "yyyy-MM-dd HH:mm:ss")

            SQL_query = "Insert into ElinaUser (ElinaGuestId, ElinaUserName, ElinaPassword, ElinaUserType, ElinaDate, ElinaMAC, ElinaVlanid, ElinaNasId) Values (" & grcid & ", '" & elinausername & "', '" & elinapassword & "', " & usertype & ", '" & currentime & "', '" & MAC & "', '" & Vlan & "' , '" & NasId & "')"
            objDbase.insertUpdateDelete(SQL_query)

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("Ex-ElinaUserAdd_PaymentGWT", ex)

            ObjElog.write2LogFile("Ex-ElinaUserAdd_PaymentGWT", SQL_query)

        End Try

    End Function

    Public Function GetElinaUsrIdAndPwd(ByRef userContext As UserContext)
        Dim planid As String
        Dim SQL_query As String
        Dim usertype As Integer

        Dim objDbase As DbaseService
        Dim RefResultset As Odbc.OdbcDataReader
        If userContext.item("usertype") = EUSERTYPE.ROOM Then
            usertype = 0
        ElseIf userContext.item("usertype") = EUSERTYPE.PATIENT Then
            usertype = 30
        ElseIf userContext.item("usertype") = EUSERTYPE.PAYMENTGWT Then
            usertype = 31
        ElseIf userContext.item("usertype") = EUSERTYPE.COUPON Then
            usertype = 1
        Else
            usertype = 2
        End If

        objDbase = DbaseService.getInstance

        SQL_query = "select * from ElinaUser where ElinaGuestId = " & userContext.item("grcid") & " and ElinaUserType = " & usertype & " order by ElinaId desc"
        RefResultset = objDbase.querySelect(SQL_query)

        If RefResultset.Read() Then
            userContext.item("elinaid") = RefResultset("ElinaUserName")
            userContext.item("elinapwd") = RefResultset("ElinaPassword")
            RefResultset.Close()
        End If

    End Function

    Public Function GetElinaUsrIdAndPwd_Payment(ByVal Uid As String, ByRef MAC As String, ByRef Vlanid As String, ByRef NasId As String, ByRef GuestId As String) As String

        Dim SQL_query As String

        Dim ds As DataSet
        Try
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance


            SQL_query = "select ElinaMAC, ElinaVlanid, ElinaNasId, ElinaGuestId from ElinaUser where ElinaPassword = '" & Uid & "' and ElinaUserType = 31 order by ElinaId desc"
            ds = objDbase.DsWithoutUpdate(SQL_query)

            If ds.Tables(0).Rows.Count > 0 Then
                MAC = ds.Tables(0).Rows(0).Item("ElinaMAC")
                Vlanid = ds.Tables(0).Rows(0).Item("ElinaVlanid")
                NasId = ds.Tables(0).Rows(0).Item("ElinaNasId")
                GuestId = ds.Tables(0).Rows(0).Item("ElinaGuestId")
            Else
                MAC = "NA"
                Vlanid = "NA"
                NasId = "NA"
                GuestId = "NA"
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("Ex-GetElinaUsrIdAndPwd_Payment", ex)

            MAC = "NA"
            Vlanid = "NA"
            NasId = "NA"
            GuestId = "NA"
        End Try

    End Function


    Public Function GetElinaUsrIdAndPwd_Payment(ByVal Uid As String, ByRef MAC As String, ByRef Vlanid As String) As String

        Dim SQL_query As String

        Dim ds As DataSet
        Try
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance


            SQL_query = "select ElinaMAC, ElinaVlanid from ElinaUser where ElinaPassword = '" & Uid & "' and ElinaUserType = 31 order by ElinaId desc"
            ds = objDbase.DsWithoutUpdate(SQL_query)

            If ds.Tables(0).Rows.Count > 0 Then
                MAC = ds.Tables(0).Rows(0).Item("ElinaMAC")
                Vlanid = ds.Tables(0).Rows(0).Item("ElinaVlanid")

            Else
                MAC = "NA"
                Vlanid = "NA"
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("Ex-GetElinaUsrIdAndPwd_Payment", ex)

            MAC = "NA"
            Vlanid = "NA"
        End Try

    End Function

    Public Function GetRadiusUsrIdAndPwd(ByRef userContext As UserContext)
        Dim planid As String
        Dim SQL_query As String
        Dim usertype As Integer

        Dim objDbase As DbaseService
        Dim RefResultset As Odbc.OdbcDataReader
        If userContext.item("usertype") = EUSERTYPE.ROOM Then
            usertype = 0
        ElseIf userContext.item("usertype") = EUSERTYPE.COUPON Then
            usertype = 1
        ElseIf userContext.item("usertype") = EUSERTYPE.BC Then
            usertype = 2
        End If

        objDbase = DbaseService.getInstance

        SQL_query = "select * from RadiusUserlist where RadiusGuestId = " & userContext.item("grcid") & "" & _
                    "and RadiusUserType = " & usertype & " order by RadiususerId desc"
        RefResultset = objDbase.querySelect(SQL_query)

        If RefResultset.Read() Then
            userContext.item("Tekradiusuname") = RefResultset("RadiusUserName")
            userContext.item("TekradiusPassword") = RefResultset("RadiusPassword")
            RefResultset.Close()
        End If

    End Function

    Public Function RadiusUserAdd(ByVal grcid As String, ByVal Radiususername As String, _
       ByVal Radiuspassword As String, ByVal usertype As Integer)

        Dim SQL_query As String
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance
        Dim RefResultset As Odbc.OdbcDataReader
        Dim Radiusdate As DateTime = Now

        SQL_query = "Insert into Radiususerlist (RadiusGuestId, RadiusUserName, RadiusPassword, RadiusUserType, RadiusaddDate)" & _
            " Values (" & grcid & ", '" & Radiususername & "', '" & Radiuspassword & "'," & usertype & ",'" & Radiusdate & "')"
        objDbase.insertUpdateDelete(SQL_query)
    End Function

    Public Function FetchGuestId(ByVal userContext As UserContext) As String
        Dim guestId, roomNo, guestName As String
        Dim SQL_query As String
        Dim checkInTime As DateTime = Now
        Dim pmsversion As String
        Dim objSysConfig As New CSysConfig

        Dim objDbase As DbaseService

        Dim RefResultset As Odbc.OdbcDataReader
        roomNo = userContext.roomNo

        guestName = Replace(Mid(userContext.guestName, 1, 15), "'", "''")

        objDbase = DbaseService.getInstance

        SQL_query = "Select guestid from guest where (guestname = '" & guestName & "' and GuestRoomNo = '" & roomNo & "')"
        RefResultset = objDbase.querySelect(SQL_query)

        If RefResultset.Read() Then
            Return RefResultset("GuestId")
        Else
            Return "NA"
        End If

        RefResultset.Close()

    End Function

    Public Function GetCredential(ByRef userCntxt As UserContext, ByVal roomno As String, ByVal Lastname As String)

        'Dim Ctime, Itime, Otime, Etime As DateTime
        'Dim Accesstime, UsedTime, RemainingTime, LoginPlanTime As Long
        'Dim objDbase As DbaseService
        'Dim SQL_query As String
        'Ctime = Now
        'Dim type As String
        'Dim ds As DataSet

        'objDbase = DbaseService.getInstance

        'SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
        '               "WHERE (Guest.GuestRoomNo = '" & roomno & "' AND Guest.GuestName = '" & Lastname & "' AND LogDetails.LoginExpTime >'" & Ctime & "') ORDER BY  LogDetails.LoginId DESC"

        'ds = objDbase.DsWithoutUpdate(SQL_query)

        'If ds.Tables(0).Rows.Count > 0 Then
        '    userCntxt.item("grcid") = ds.Tables(0).Rows(0).Item("GuestId")
        '    userCntxt.item("guestName") = ds.Tables(0).Rows(0).Item("GuestName")
        '    userCntxt.item("planid") = ds.Tables(0).Rows(0).Item("BillPlanId")
        '    userCntxt.item("logintime") = ds.Tables(0).Rows(0).Item("LoginTime")

        '    type = ds.Tables(0).Rows(0).Item("BillType")
        '    If type = 0 Then
        '        userCntxt.item("usertype") = EUSERTYPE.ROOM
        '    Else
        '        userCntxt.item("usertype") = EUSERTYPE.COUPON
        '    End If

        '    '-------- START Find the Remaining time -----------
        '    Itime = ds.Tables(0).Rows(0).Item("LoginTime")
        '    Etime = ds.Tables(0).Rows(0).Item("LoginExpTime")
        '    Accesstime = ds.Tables(0).Rows(0).Item("LoginPlanTime")

        '    UsedTime = DateDiff(DateInterval.Second, Itime, Now)
        '    RemainingTime = Accesstime - UsedTime

        '    Result = RemainingTime
        '    '-------- END Find the Remaining time -----------
        'Else
        '    Result = 0
        'End If

    End Function

    Public Function FetchGuestInfoViaVLan(ByVal RoomNo As String) As DataSet
        Dim SQL_query As String
        Dim ObjElog As LoggerService

        Try
            Dim objDbase As DbaseService
            Dim refDataSet As DataSet

            objDbase = DbaseService.getInstance

            SQL_query = "SELECT GuestName FROM Guest WHERE GuestRoomNo = '" & RoomNo & "' AND GuestStatus = 'A'"
            refDataSet = objDbase.DsWithoutUpdate(SQL_query)

            Return refDataSet
        Catch ex As Exception
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("Ex-FetchVlanCrd", ex)
        End Try

    End Function

    Public Function GETGuestId(ByRef userContext As UserContext) As String
        Dim guestId, roomNo, guestName As String
        Dim SQL_query As String
        Dim checkInTime As DateTime = Now
        Dim pmsversion As String
        Dim objSysConfig As New CSysConfig

        Dim objDbase As DbaseService

        roomNo = userContext.roomNo

        guestName = Replace(Mid(userContext.guestName, 1, 15), "'", "''")

        objDbase = DbaseService.getInstance

        SQL_query = "Select guestid from guest where (guestname = '" & guestName & "' and GuestRoomNo = '" & roomNo & "')"
        guestId = objDbase.scalarquery(SQL_query)

        If guestId = "" Then
            Return 0
        Else
            userContext.item("grcid") = guestId
        End If

    End Function

    Public Function GETTICLevel(ByRef userContext As UserContext) As String
        Dim TICLevel, roomNo, guestName As String
        Dim SQL_query As String
        Dim checkInTime As DateTime = Now
        Dim pmsversion As String
        Dim objSysConfig As New CSysConfig

        Dim objDbase As DbaseService

        roomNo = userContext.roomNo

        guestName = Replace(Mid(userContext.guestName, 1, 15), "'", "''")

        objDbase = DbaseService.getInstance

        SQL_query = "Select GuestCFA1 from guest where (guestname = '" & guestName & "' and GuestRoomNo = '" & roomNo & "')"
        TICLevel = objDbase.scalarquery(SQL_query)

        If TICLevel = "" Then
            userContext.item("ticlevel") = Nothing
        Else
            userContext.item("ticlevel") = TICLevel
        End If

    End Function

    Public Function CouponActivateStatus(ByVal userid As String, ByVal password As String) As Boolean

        Dim IsActive As Integer
        Dim sql_query As String
        Dim objDbase As DbaseService

        Try
            objDbase = DbaseService.getInstance
            sql_query = "select count(*) from Coupons where CouponStatus = 1 And CouponUserId ='" & userid & "' and CouponPassword ='" & password & "'"
            IsActive = objDbase.scalarquery(sql_query)
            If (IsActive = 0) Then
                Return False 'Active
            Else
                Return True 'DeActive
            End If
        Catch ex As Exception
            Dim objLog As LoggerService
            objLog = LoggerService.gtInstance
            objLog.writeExceptionLogFile("DB-Error", ex)
            Exit Function
        End Try

    End Function


    Public Function MobRegistration(ByVal MobileNo As String, ByVal OTP As String) As String
        Try
            Dim sqlQuery As String = "SELECT top 1 * FROM Guest WHERE GuestCFA0 = '" & MobileNo & "' AND GuestUserType = 31 ORDER BY GuestId desc"
            Dim dbService As DbaseService = DbaseService.getInstance()
            Dim MobDS As DataSet = dbService.DsWithoutUpdate(sqlQuery)

            If MobDS.Tables(0).Rows.Count > 0 Then
                If MobDS.Tables(0).Rows(0).Item("GuestCFA1") = OTP Then
                    If IsExpired(MobileNo) Then
                        Call ExtentExpiry(MobileNo)
                    End If
                Else
                    UpdateMobileRegcode(MobileNo, OTP)
                End If

            Else
                NewMobileReg(MobileNo, OTP)
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    'Public Function MobRegistration_MySql(ByVal MobileNo As String, ByVal OTP As String) As String
    '    Try
    '        Dim sqlQuery As String = "SELECT * FROM Guest WHERE GuestCFA0 = '" & MobileNo & "' AND GuestUserType = 31 ORDER BY GuestId desc"
    '        Dim dbService As DbaseService = DbaseService.getInstance()
    '        Dim MobDS As DataSet = dbService.DsWithoutUpdate(sqlQuery)

    '        If MobDS.Tables(0).Rows.Count > 0 Then
    '            If MobDS.Tables(0).Rows(0).Item("GuestCFA1") <> OTP Then
    '                UpdateMobileRegcode_MySql(MobileNo, OTP)
    '            End If
    '        Else
    '            NewMobileReg(MobileNo, OTP)
    '        End If

    '        'If MobDS.Tables(0).Rows.Count > 0 Then
    '        '    If MobDS.Tables(0).Rows(0).Item("GuestCFA1") = OTP Then
    '        '        If IsExpired_MySql(MobileNo) Then
    '        '            Call ExtentExpiry_MySql(MobileNo)
    '        '        End If
    '        '    Else
    '        '        UpdateMobileRegcode_MySql(MobileNo, OTP)
    '        '    End If

    '        'Else
    '        '    NewMobileReg(MobileNo, OTP)
    '        'End If

    '    Catch ex As Exception
    '        Throw ex
    '    End Try
    'End Function

    Private Sub UpdateMobileRegcode(ByVal MobileNo As String, ByVal OTP As String)
        Try

            Dim objSysConfig As New CSysConfig
            Dim ExpiryDays As String = Trim(objSysConfig.GetConfig("ExpiryDays"))

            Dim sqlQuery As String = "UPDATE Guest SET GuestExpChkOutTime = dateAdd(d," & ExpiryDays & ",getdate()), GuestCFA1 = '" & OTP & "' WHERE GuestCFA0 = '" & MobileNo & "' AND GuestUserType = 31"
            Dim dbService As DbaseService = DbaseService.getInstance()
            dbService.insertUpdateDelete(sqlQuery)

        Catch ex As Exception
            Throw New Exception("Exception in Mobile SMS Code Update", ex)
        End Try
    End Sub

    Public Function UpdateMobileRegcode_MySql(ByVal MobileNo As String, ByVal OTP As String, ByVal UserType As String) As String
        Dim sqlQuery As String
        Dim guestId As String = ""
        Try

            Dim objSysConfig As New CSysConfig
            Dim ExpiryDays As String = Trim(objSysConfig.GetConfig("ExpiryDays"))

            Dim IsDisableExpiryDays As String = Trim(objSysConfig.GetConfig("IsDisableExpiryDays"))

            If UCase(IsDisableExpiryDays) = "YES" Then
                sqlQuery = "UPDATE Guest SET GuestExpChkOutTime = DATE_ADD(now(), INTERVAL " & ExpiryDays & " MINUTE), GuestCFA1 = '" & OTP & "' WHERE GuestCFA0 = '" & MobileNo & "' AND GuestUserType = " & UserType & ""
            Else
                sqlQuery = "UPDATE Guest SET GuestExpChkOutTime = DATE_ADD(now(), INTERVAL " & ExpiryDays & " DAY), GuestCFA1 = '" & OTP & "' WHERE GuestCFA0 = '" & MobileNo & "' AND GuestUserType = " & UserType & ""
            End If


            Dim dbService As DbaseService = DbaseService.getInstance()
            dbService.insertUpdateDelete(sqlQuery)

            sqlQuery = "SELECT guestid FROM Guest WHERE GuestCFA0 = '" & MobileNo & "' AND GuestUserType = " & UserType & " ORDER BY GuestId desc"
            guestId = dbService.scalarquery(sqlQuery)
            Return guestId

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-UpdateMobileRegcode_MySql", ex)

            logger.write2LogFile("Ex-UpdateMobileRegcode_MySql", sqlQuery)
        End Try
    End Function

    Public Function IsExpired(ByVal MobileNo As String) As Boolean
        Dim sqlQuery As String
        Try
            'SELECT COUNT(*) FROM Guest where GuestCFA0 = '919003073231' and GuestStatus = 'A' and GuestExpChkOutTime >= getdate()
            sqlQuery = "SELECT COUNT(*) FROM Guest WHERE GuestCFA0 = '" & MobileNo & "' AND GuestUserType = 31 AND GuestExpChkOutTime >= getdate()"
            Dim dbService As DbaseService = DbaseService.getInstance()
            Dim mobCount As Integer = dbService.scalarquery(sqlQuery)

            If mobCount > 0 Then
                Return False
            Else
                Return True

            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-IsExpired", ex)

            logger.write2LogFile("Ex-IsExpired", sqlQuery)
            Return True
        End Try
    End Function

    Public Function IsExpired_MySql(ByVal MobileNo As String) As Boolean
        Dim sqlQuery As String
        Try

            Dim Curdate As DateTime = Now
            Dim T_Curdate As String = ""
            T_Curdate = Format(Curdate, "yyyy-MM-dd HH:mm:ss")

            sqlQuery = "SELECT COUNT(*) FROM Guest WHERE GuestCFA0 = '" & MobileNo & "' AND GuestUserType = 31 AND GuestExpChkOutTime >= '" & T_Curdate & "'"
            Dim dbService As DbaseService = DbaseService.getInstance()
            Dim mobCount As Integer = dbService.scalarquery(sqlQuery)

            If mobCount > 0 Then
                Return False
            Else
                Return True

            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-IsExpired", ex)

            logger.write2LogFile("Ex-IsExpired", sqlQuery)
            Return True
        End Try
    End Function

    Public Sub ExtentExpiry(ByVal MobileNo As String)
        Try

            Dim objSysConfig As New CSysConfig
            Dim ExpiryDays As String = Trim(objSysConfig.GetConfig("ExpiryDays"))


            Dim sqlQuery As String = "UPDATE Guest SET GuestExpChkOutTime = dateAdd(d," & ExpiryDays & ",getdate()) WHERE GuestCFA0 = '" & MobileNo & "' AND GuestUserType = 31"
            Dim dbService As DbaseService = DbaseService.getInstance()
            dbService.insertUpdateDelete(sqlQuery)

        Catch ex As Exception
            Throw New Exception("Exception in ExtentExpiry", ex)
        End Try
    End Sub

    Public Sub ExtentExpiry_MySql(ByVal MobileNo As String)
        Try

            Dim objSysConfig As New CSysConfig
            Dim ExpiryDays As String = Trim(objSysConfig.GetConfig("ExpiryDays"))


            '  Dim sqlQuery As String = "UPDATE Guest SET GuestExpChkOutTime = dateAdd(d," & ExpiryDays & ",getdate()) WHERE GuestCFA0 = '" & MobileNo & "' AND GuestUserType = 31"
            Dim sqlQuery As String = "UPDATE Guest SET GuestExpChkOutTime = DATE_ADD(now(), INTERVAL " & ExpiryDays & " DAY) WHERE GuestCFA0 = '" & MobileNo & "' AND GuestUserType = 31"
            Dim dbService As DbaseService = DbaseService.getInstance()
            dbService.insertUpdateDelete(sqlQuery)

        Catch ex As Exception
            Throw New Exception("Exception in ExtentExpiry", ex)
        End Try
    End Sub

    Private Sub NewMobileReg(ByVal MobileNo As String, ByVal OTP As String)
        Try

            Dim objSysConfig As New CSysConfig
            Dim ExpiryDays As String = Trim(objSysConfig.GetConfig("ExpiryDays"))

            Dim sqlQuery As String = "INSERT INTO Guest (GuestCFA0, GuestCFA1, GuestUserType, GuestExpChkOutTime) Values ('" & MobileNo & "', '" & OTP & "', 31, dateAdd(d," & ExpiryDays & ",getdate()))"
            Dim dbService As DbaseService = DbaseService.getInstance()
            dbService.insertUpdateDelete(sqlQuery)

        Catch ex As Exception
            Throw New Exception("Exception in New Mobile Registration", ex)
        End Try
    End Sub

    Private Function NewMobileReg_MySql(ByVal MobileNo As String, ByVal OTP As String, ByVal UserType As String) As String
        Dim sqlQuery As String = ""
        Dim GuestId As String = ""
        Try

            Dim objSysConfig As New CSysConfig
            Dim ExpiryDays As String = Trim(objSysConfig.GetConfig("ExpiryDays"))
            Dim IsDisableExpiryDays As String = Trim(objSysConfig.GetConfig("IsDisableExpiryDays"))

            If UCase(IsDisableExpiryDays) = "YES" Then
                sqlQuery = "INSERT INTO Guest (GuestCFA0, GuestCFA1, GuestUserType, GuestExpChkOutTime) Values ('" & MobileNo & "', '" & OTP & "', " & UserType & ", DATE_ADD(now(), INTERVAL " & ExpiryDays & " MINUTE))"
            Else
                sqlQuery = "INSERT INTO Guest (GuestCFA0, GuestCFA1, GuestUserType, GuestExpChkOutTime) Values ('" & MobileNo & "', '" & OTP & "', " & UserType & ", DATE_ADD(now(), INTERVAL " & ExpiryDays & " DAY))"
            End If

            Dim dbService As DbaseService = DbaseService.getInstance()
            GuestId = dbService.insertUpdateDelete_Identity(sqlQuery)
            Return GuestId

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-NewMobileReg_MySql", ex)

            logger.write2LogFile("Ex-NewMobileReg_MySql", sqlQuery)
        End Try
    End Function


    Public Function IsValidMAC(ByVal userContext As UserContext) As Boolean

        Dim guestId As String
        Dim SQL_query As String

        Dim objDbase As DbaseService


        objDbase = DbaseService.getInstance

        SQL_query = "SELECT count(*) FROM Guest WHERE GuestCFA0 = '" & userContext.machineId & "'"

        guestId = objDbase.scalarquery(SQL_query)

        If guestId = 0 Then
            Return False
        Else
            Return True
        End If


    End Function

    Public Function InsertMobileOTP(ByVal MAC As String, ByVal MobileNo As String, ByVal OTP As String) As String
        Dim SQL_query As String

        Try

            Dim GuestId As String
            Dim objDbase As DbaseService
            Dim dbService As DbaseService = DbaseService.getInstance()


            SQL_query = "select count(*) from guest where GuestCFA1 ='" & MobileNo & "'"
            Dim reccnt As String = dbService.scalarquery(SQL_query)

            If reccnt = "0" Then
                SQL_query = "Insert into guest(GuestCFA1,GuestCFA2) values ('" & MobileNo & "','" & OTP & "')"
                GuestId = dbService.insertUpdateDeleteUnique_Identity(SQL_query)
                Return GuestId
            Else
                SQL_query = "Update guest set GuestCFA2 ='" & OTP & "' where GuestCFA1 ='" & MobileNo & "'"
                dbService.insertUpdateDelete(SQL_query)

                SQL_query = "select guestid from guest where GuestCFA1 ='" & MobileNo & "'"
                GuestId = dbService.scalarquery(SQL_query)
                Return GuestId
            End If



        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-InsertMobileOTP", ex)

            logger.write2LogFile("Ex-InsertMobileOTP", SQL_query)
        End Try
    End Function

End Class