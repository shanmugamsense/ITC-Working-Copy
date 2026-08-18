Public Enum LOGINTYPE
    NEWLOGIN = 0
    RELOGIN = 1
    UPGRADE = 2
    RENEW = 3
End Enum
Public Class AAAService
    Private Shared gtAAAServiceInst As AAAService = Nothing

    Private Sub New()
        'nothing
    End Sub

    Private Function getRemainingTime(ByVal usercontext As UserContext) As Long
        Return getRoomRemainTime(usercontext)
    End Function

    Public Shared Function getInstance() As AAAService
        If gtAAAServiceInst Is Nothing Then gtAAAServiceInst = New AAAService
        Return gtAAAServiceInst
    End Function

    Public Function AAA(ByRef userContext As UserContext) As String

        Dim Rtime As Long
        Dim PMS As IPMSService = Nothing
        Dim PMSFact As PMSServiceFatory
        PMSFact = PMSServiceFatory.getInstance

        PMS = PMSFact.getPMSService(userContext.pmsType, userContext.pmsVersion)

        If (userContext.pmsType = PMSNAMES.AMADEUS And userContext.pmsVersion = "2.1") Or _
           (userContext.pmsType = PMSNAMES.AMADEUS And userContext.pmsVersion = "3") Or _
           (userContext.pmsType = PMSNAMES.AMADEUS And (userContext.pmsVersion = "4.1.1" Or userContext.pmsVersion = "4.1.2" Or userContext.pmsVersion = "4.1.3")) Or _
           (userContext.pmsType = PMSNAMES.AMADEUS And (userContext.pmsVersion = "4.1.4" Or userContext.pmsVersion = "4.1.5" Or userContext.pmsVersion = "4.1.6")) Or _
           (userContext.pmsType = PMSNAMES.FIDELIO And userContext.pmsVersion = "2.1") Or _
           (userContext.pmsType = PMSNAMES.FIDELIO And (userContext.pmsVersion = "3" Or userContext.pmsVersion = "3.1" Or userContext.pmsVersion = "3.2")) Or _
           (userContext.pmsType = PMSNAMES.FIDELIO And (userContext.pmsVersion = "4" Or userContext.pmsVersion = "5" Or userContext.pmsVersion = "6")) Or _
           (userContext.pmsType = PMSNAMES.IDS And (userContext.pmsVersion = "2.3" Or userContext.pmsVersion = "2.2.2")) Or _
           (userContext.pmsType = PMSNAMES.IDS And (userContext.pmsVersion = "7.1" Or userContext.pmsVersion = "2.2.1" Or userContext.pmsVersion = "7.3")) Or _
           (userContext.pmsType = PMSNAMES.IDS And (userContext.pmsVersion = "7.3" Or userContext.pmsVersion = "7.4" Or userContext.pmsVersion = "7.6")) Or _
           (userContext.pmsType = PMSNAMES.IDS And (userContext.pmsVersion = "2.4" Or userContext.pmsVersion = "2.4.1" Or userContext.pmsVersion = "2.4.2")) Or _
           (userContext.pmsType = PMSNAMES.IDS And (userContext.pmsVersion = "8.1.1" Or userContext.pmsVersion = "8.1.2" Or userContext.pmsVersion = "8.1.3")) Or _
           (userContext.pmsType = PMSNAMES.IDS And (userContext.pmsVersion = "8.2.1" Or userContext.pmsVersion = "8.2.2" Or userContext.pmsVersion = "8.2.3")) Or _
           (userContext.pmsType = PMSNAMES.FIAS And (userContext.pmsVersion = "1" Or userContext.pmsVersion = "1.1" Or userContext.pmsVersion = "1.2")) Or _
           (userContext.pmsType = PMSNAMES.FIAS And (userContext.pmsVersion = "7" Or userContext.pmsVersion = "7.1" Or userContext.pmsVersion = "7.2")) Or _
           (userContext.pmsType = PMSNAMES.FIAS And (userContext.pmsVersion = "6" Or userContext.pmsVersion = "6.1" Or userContext.pmsVersion = "6.2")) Or _
           (userContext.pmsType = PMSNAMES.FIAS And (userContext.pmsVersion = "8" Or userContext.pmsVersion = "8.1" Or userContext.pmsVersion = "8.2")) Or _
           (userContext.pmsType = PMSNAMES.FIAS And userContext.pmsVersion = "3") Or _
           (userContext.pmsType = PMSNAMES.FIAS And (userContext.pmsVersion = "9.1.1" Or userContext.pmsVersion = "9.1.2" Or userContext.pmsVersion = "9.1.3")) Or _
           (userContext.pmsType = PMSNAMES.FIAS And (userContext.pmsVersion = "9.2.1" Or userContext.pmsVersion = "9.2.2" Or userContext.pmsVersion = "9.2.3")) Or _
           (userContext.pmsType = PMSNAMES.OPERA And userContext.pmsVersion = "4") Or _
           (userContext.pmsType = PMSNAMES.ADS And (userContext.pmsVersion = "1" Or userContext.pmsVersion = "2" Or userContext.pmsVersion = "3" Or userContext.pmsVersion = "4")) Or _
           (userContext.pmsType = PMSNAMES.ADS And (userContext.pmsVersion = "5" Or userContext.pmsVersion = "5.1" Or userContext.pmsVersion = "6" Or userContext.pmsVersion = "7")) Or _
           (userContext.pmsType = PMSNAMES.ADS And (userContext.pmsVersion = "7.1" Or userContext.pmsVersion = "7.2")) Or _
           (userContext.pmsType = PMSNAMES.OPERA And userContext.pmsVersion = "32.1") Or _
           (userContext.pmsType = PMSNAMES.WINHMS And (userContext.pmsVersion = "2.0.0" Or userContext.pmsVersion = "2.1.1" Or userContext.pmsVersion = "2.1.2")) Or _
           (userContext.pmsType = PMSNAMES.UNKNOWN And (userContext.pmsVersion = "2" Or userContext.pmsVersion = "2.1" Or userContext.pmsVersion = "2.2")) Or _
           (userContext.pmsType = PMSNAMES.UNKNOWN And (userContext.pmsVersion = "5.1" Or userContext.pmsVersion = "5.1.1" Or userContext.pmsVersion = "7.4")) Or _
           (userContext.pmsType = PMSNAMES.UNKNOWN And (userContext.pmsVersion = "9.4.1" Or userContext.pmsVersion = "9.4.2" Or userContext.pmsVersion = "9.5.1" Or userContext.pmsVersion = "9.5.2")) Or _
           (userContext.pmsType = PMSNAMES.UNKNOWN And (userContext.pmsVersion = "6") Or userContext.pmsVersion = "6.1") Or _
           (userContext.pmsType = PMSNAMES.UNKNOWN And (userContext.pmsVersion = "9" Or userContext.pmsVersion = "9.1" Or userContext.pmsVersion = "9.2" Or userContext.pmsVersion = "9.3")) Or _
           (userContext.pmsType = PMSNAMES.MOBILEAPP And (userContext.pmsVersion = "1" Or userContext.pmsVersion = "2" Or userContext.pmsVersion = "5" Or userContext.pmsVersion = "6")) Then

            Rtime = PMS.getBalaceInet(userContext)     '---- Get from Remaining Time in Appropriate Class, Not in AAA Class

        Else
            Rtime = getRemainingTime(userContext)      '---- Get from Remaining Time in AAA Class  
        End If

        If Rtime <= 0 Then

            If userContext.item("loginbycookie") Then

                If UCase(userContext.item("roomfreeaccess")) = "TRUE" Then 'If guest has used freeaccess, Need to delete the cookies. Particular time only free access (1hrs, 2hrs).For FortuneNewDelhi
                    Return "COOKIE"

                ElseIf userContext.pmsType = PMSNAMES.FIDELIO And userContext.pmsVersion = "2.3.2E" Then 'Need to delete the cookies, For LeMeridian-Pune
                    Return "COOKIE"
                Else
                    '=====================FREE ROOM ACCESS START=================================
                    If userContext.item("usertype") = EUSERTYPE.ROOM Or userContext.item("usertype") = EUSERTYPE.PATIENT Then
                        Dim chkFreeAccess As New FreeAccess(userContext.roomNo)

                        If chkFreeAccess.isFreeRoom() = False Then Return "COOKIE"

                    End If
                    '=====================FREE ROOM ACCESS END===================================
                End If
            End If

            userContext.item("logintype") = LOGINTYPE.NEWLOGIN       '---------- NEWLOGIN
            Return PMS.newLogin(userContext)

        ElseIf userContext.item("logintype") = LOGINTYPE.RENEW Then  '---------- RELOGIN
            Return PMS.reNew(userContext)
        Else
            userContext.item("logintype") = LOGINTYPE.RELOGIN        '---------- RENEW
            Return PMS.reLogin(userContext)
        End If

    End Function

    Private Function getRoomRemainTime(ByVal usercontext As UserContext) As Long
        Dim SQL_query, OldMAC As String
        Dim Ctime, Itime, Otime, Etime As DateTime
        Dim Accesstime, GrCId, BillId, PlanId, Rtime As Long

        Dim AccessGranted As Boolean
        Dim Guestname As String

        Dim PlanType As Integer

        Dim RefResultset As Odbc.OdbcDataReader
        Dim objDbase As DbaseService

        Dim objSysconfig As New CSysConfig

        If usercontext.pmsType = PMSNAMES.FIDELIO Then
            Guestname = Replace(Mid(usercontext.guestName, 1, 15), "'", "''")  '---- Only for database operation
        Else
            Guestname = Replace(usercontext.guestName, "'", "''")  '---- Only for database operation
        End If


        Ctime = Now
        objDbase = DbaseService.getInstance

        If usercontext.item("usertype") = EUSERTYPE.ROOM Then

            If usercontext.pmsType = PMSNAMES.FIDELIO And UCase(usercontext.pmsVersion) = "2.3.2C" Then 'One bill for one MAC
                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                            "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "') AND (LogDetails.LoginMAC = '" & usercontext.machineId & "') " & _
                                    "AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

            ElseIf usercontext.pmsType = PMSNAMES.FIDELIO Then
                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                            "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "') " & _
                                    "AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

            ElseIf usercontext.pmsType = PMSNAMES.FIAS Then

                '------------------ START PMSName "FIAS" and Version "2" --------------
                If usercontext.pmsVersion = "2" Then
                    Dim objLogInOut As LogInOutService
                    objLogInOut = LogInOutService.getInstance

                    If objLogInOut.MACBasedRT(usercontext.roomNo, Guestname, usercontext.machineId) Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login
                        SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                          "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "') AND (LogDetails.LoginMAC = '" & usercontext.machineId & "') " & _
                                  "AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

                    ElseIf UCase(usercontext.item("charge")) = "YES" Then

                        SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                                  "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "') AND (LogDetails.LoginMAC = '" & usercontext.machineId & "') " & _
                                                          "AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"
                    Else
                        SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                              "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "') " & _
                                                      "AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') AND  billplantype <> 0 AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginBillId DESC"
                    End If
                    '------------------ END PMSName "FIAS" and Version "2" --------------
                Else

                    Dim AuthInGuestName As String = Trim(objSysconfig.GetConfig("AuthInGuestName"))

                    If UCase(AuthInGuestName) = "BOTH" Then

                        SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                              "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') " & _
                                                      "AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') AND GuestStatus = 'A' AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

                    ElseIf UCase(AuthInGuestName) = "FN" Then

                        SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                              "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestFirstName = '" & Guestname & "') " & _
                                                      "AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') AND GuestStatus = 'A' AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"
                    Else

                        SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                              "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "') " & _
                                                      "AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') AND GuestStatus = 'A' AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"
                    End If


                End If

            ElseIf usercontext.pmsType = PMSNAMES.AMADEUS Then

                Dim objLogInOut As LogInOutService
                objLogInOut = LogInOutService.getInstance

                If objLogInOut.MACBasedRT(usercontext.roomNo, Guestname, usercontext.machineId) Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login

                    SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                      "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') AND (LogDetails.LoginMAC = '" & usercontext.machineId & "') " & _
                              "AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"
                Else

                    SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                                 "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') " & _
                                                         "AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"
                End If

            ElseIf usercontext.pmsType = PMSNAMES.IDS Then

                If usercontext.pmsVersion = "2.2" Or usercontext.pmsVersion = "2.2.1" Or usercontext.pmsVersion = "2.2.2" Then 'Authentication "RoomNumber" and "LastName" (included MAC and Device Limitation)

                    SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                           "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') AND (GuestName = '" & Guestname & "')" & _
                           "AND LogDetails.LoginExpTime > '" & Ctime & "') ORDER BY  LogDetails.LoginId DESC"

                Else  '-------------- Authentication "RoomNumber" and "RegistrationCode"
                    SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                           "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') AND (GuestRegCode = '" & usercontext.regCode & "')" & _
                           "AND LogDetails.LoginExpTime > '" & Ctime & "') ORDER BY  LogDetails.LoginId DESC"
                End If

            ElseIf usercontext.pmsType = PMSNAMES.CLS Then
                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                            "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestAltPassword = '" & usercontext.password & "') " & _
                                                    "AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

            ElseIf usercontext.pmsType = PMSNAMES.OPERA And usercontext.pmsVersion = "29" Then  'OPERAPMSRGR(roomnumber, lastname, Regcode)

                'SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                ' "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "') AND (GuestRegCode = '" & usercontext.regCode & "') AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') " & _
                '         "AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

                '-------------- START Check the lastname and Regcode only for mercure bangalore(room shifiting) -----------
                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                            "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "') AND (GuestRegCode = '" & usercontext.regCode & "') " & _
                                    " AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"
                '-------------- END Check the lastname and Regcode only for mercure bangalore(room shifiting) -----------
            ElseIf usercontext.pmsType = PMSNAMES.OPERA And usercontext.pmsVersion = "29.1" Then  'OPERAPMSRGR With Bandwidth(roomnumber, lastname, Regcode)

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                 "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "') AND (GuestRegCode = '" & usercontext.regCode & "') AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') " & _
                         "AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

            ElseIf usercontext.pmsType = PMSNAMES.OPERA And usercontext.pmsVersion = "29.2" Then  'OPERAPMSRGR Perday 2 hrs complementary(roomnumber, lastname, Regcode)

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                 "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "') AND (GuestRegCode = '" & usercontext.regCode & "') AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') " & _
                         "AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

            ElseIf usercontext.pmsType = PMSNAMES.OPERA And usercontext.pmsVersion = "29.3" Then  'OPERAPMSRGR With MAC limitation(It's configuration)

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                 "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "') AND (GuestRegCode = '" & usercontext.regCode & "') AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') " & _
                         "AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

            ElseIf usercontext.pmsType = PMSNAMES.OPERA And usercontext.pmsVersion = "29.4" Then  'OPERAPMSRGR With Device limitation(It's configuration)

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                 "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "') AND (GuestRegCode = '" & usercontext.regCode & "') AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') " & _
                         "AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

            ElseIf usercontext.pmsType = PMSNAMES.OPERA And usercontext.pmsVersion = "30" Then 'OPERAPMSR(Roomno)

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                            "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "') AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') " & _
                                    "AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

            ElseIf usercontext.pmsType = PMSNAMES.OPERA And usercontext.pmsVersion = "31" Then  'OPERAPMSRL(roomnumber, lastname)

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                            "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "') AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') " & _
                                    "AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

            ElseIf usercontext.pmsType = PMSNAMES.OPERA And usercontext.pmsVersion = "32" Then  'OPERAPMSRL(roomnumber, lastname), Bandwidhth capping

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                            "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "') AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') " & _
                                    "AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

                '------------- START QUERY MOVED TO APPROPRIATE CLASS
                'ElseIf usercontext.pmsType = PMSNAMES.OPERA And usercontext.pmsVersion = "32.1" Then  'OPERAPMSRL(roomnumber, lastname), Bandwidhth capping with MAC limitation

                '    SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                '                "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "') AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') " & _
                '                        "AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

                '------------- END QUERY MOVED TO APPROPRIATE CLASS

            ElseIf usercontext.pmsType = PMSNAMES.OPERA And usercontext.pmsVersion = "33" Then  'OPERAPMSRL(roomnumber, lastname), Bandwidhth capping and Vlan 

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                            "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "') AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') " & _
                                    "AND (LogDetails.LoginExpTime > '" & Ctime & "')) AND (LogDetails.LoginVlanId = " & usercontext.item("vlanid") & ") ORDER BY LogDetails.LoginId DESC"


            ElseIf usercontext.pmsType = PMSNAMES.OPERA And usercontext.pmsVersion = "34" Then  'OPERAPMSRL(roomnumber, lastname), one device only allow for a credentail


                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                       "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "') AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') " & _
                                               "AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"


            ElseIf usercontext.pmsType = PMSNAMES.WINHMS Then
                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                            "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') AND (GuestRegCode = '" & usercontext.regCode & "') " & _
                                " AND LogDetails.LoginExpTime > '" & Ctime & "') ORDER BY  LogDetails.LoginId DESC"

            ElseIf usercontext.pmsType = PMSNAMES.ELINA And (usercontext.pmsVersion = "3" Or usercontext.pmsVersion = "4") Then ' Support Elina with FIDELIO PMS Interface

                Dim objLogInOut As LogInOutService
                objLogInOut = LogInOutService.getInstance

                If objLogInOut.MACBasedRT(usercontext.roomNo, Guestname, usercontext.machineId) Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login

                    SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                      "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') AND (LogDetails.LoginMAC = '" & usercontext.machineId & "') " & _
                              "AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"
                Else

                    SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                                 "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') " & _
                                                         "AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"
                End If

            ElseIf usercontext.pmsType = PMSNAMES.ELINA Then  ' Support Elina with IDS PMS Interface
                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                            "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') AND (GuestRegCode = '" & usercontext.regCode & "') " & _
                                "AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

            Else
                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                            "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "') " & _
                                    "AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') AND (GuestRegCode = '" & usercontext.regCode & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"
            End If

        ElseIf usercontext.item("usertype") = EUSERTYPE.BC Then

            If usercontext.pmsType = PMSNAMES.FIDELIO And UCase(usercontext.pmsVersion) = "2.3.9" Then
                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                            "WHERE ((Bill.BillType = " & PMSBill.BC & ") AND (Guest.GuestName = '" & Guestname & "') " & _
                                                    "AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

            ElseIf usercontext.pmsType = PMSNAMES.FIDELIO And UCase(usercontext.pmsVersion) = "2.3.9.5" Then
                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                            "WHERE ((Bill.BillType = " & PMSBill.BC & ") AND (Guest.GuestName = '" & Guestname & "') " & _
                                                    "AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

            ElseIf usercontext.pmsType = PMSNAMES.OPERA And UCase(usercontext.pmsVersion) = "33" Then

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                           "WHERE ((Bill.BillType = " & PMSBill.BC & ") AND (Guest.GuestName = '" & Guestname & "') AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') " & _
                                                  "AND (LogDetails.LoginExpTime > '" & Ctime & "')) AND (LogDetails.LoginVlanId = " & usercontext.item("vlanid") & ") ORDER BY LogDetails.LoginId DESC"
            Else
                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                             "WHERE ((Bill.BillType = " & PMSBill.BC & ") AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') AND (GuestRegCode = '" & usercontext.regCode & "') " & _
                                "AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"
            End If

        ElseIf usercontext.item("usertype") = EUSERTYPE.MACCORNER Then

            If usercontext.pmsType = PMSNAMES.FIDELIO Then

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                             "WHERE ((Bill.BillType = " & PMSBill.MACCORNER & ") AND (Guest.GuestName = '" & Guestname & "') " & _
                                "AND (Guest.GuestRoomNo = '" & usercontext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"


            End If

        ElseIf usercontext.item("usertype") = EUSERTYPE.COUPON Then

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Coupons ON Coupons.CouponId = Bill.BillGrCId) " & _
                        "WHERE ((Bill.BillType = " & PMSBill.COUPON & ") AND (CouponPassword = '" & usercontext.password & "') " & _
                                "AND (CouponUserId = '" & usercontext.userId & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"
        End If


        RefResultset = objDbase.querySelect(SQL_query)


        If RefResultset.HasRows Then

            If usercontext.item("usertype") = EUSERTYPE.ROOM Then
                GrCId = RefResultset("GuestId")
            ElseIf usercontext.item("usertype") = EUSERTYPE.BC Then
                GrCId = RefResultset("GuestId")
            ElseIf usercontext.item("usertype") = EUSERTYPE.MACCORNER Then
                GrCId = RefResultset("GuestId")
            ElseIf usercontext.item("usertype") = EUSERTYPE.COUPON Then

                If RefResultset("CouponType") = ECOUPONTYPE.NORMAL Or RefResultset("CouponType") = ECOUPONTYPE.BULKEXTRA Or RefResultset("CouponType") = ECOUPONTYPE.BULK Or RefResultset("CouponType") = ECOUPONTYPE.BULKWITHONEDEV Then
                    GrCId = RefResultset("CouponId")
                    usercontext.item("coupontype") = RefResultset("CouponType")
                    usercontext.item("couponcount") = RefResultset("CouponCount")

                Else
                    Return 0

                End If
            End If

            If Not IsDBNull(RefResultset("LogoutTime")) Then
                Otime = RefResultset("LogoutTime")
            Else
                Otime = #1/1/1970#
            End If

            Itime = RefResultset("LoginTime")
            Etime = RefResultset("LoginExpTime")
            Accesstime = RefResultset("LoginPlanTime")
            BillId = RefResultset("LoginBillId")
            PlanId = RefResultset("BillPlanId")
            'Amount = RefResultset("BillAmount")
            AccessGranted = RefResultset("LoginAccessGranted")
            OldMAC = RefResultset("LoginMAC")

            If usercontext.pmsType = PMSNAMES.FIAS And usercontext.pmsVersion = "2" Then
                PlanType = RefResultset("BillPlanType")
            End If


            If AccessGranted Then
                Rtime = remainingTime(Ctime, Itime, Otime, Etime, Accesstime)
            Else
                Rtime = Accesstime
            End If

            If Rtime > 0 Then
                With usercontext
                    .item("lastlogintime") = Itime
                    .item("expirytime") = Etime
                    .item("remainingtime") = Rtime
                    .item("billid") = BillId
                    .item("grcid") = GrCId
                    .item("accessgrant") = AccessGranted
                    .item("oldmac") = OldMAC
                    .item("planid") = PlanId

                    If usercontext.pmsType = PMSNAMES.FIAS And usercontext.pmsVersion = "2" Then
                        .item("plantype") = PlanType
                    End If

                End With
            End If

            Return Rtime
        Else
            Return 0
        End If
    End Function

    Private Function remainingTime(ByVal Ctime As DateTime, ByVal Itime As DateTime, ByVal Otime As DateTime, ByVal Etime As DateTime, ByVal Ptime As Long) As Long
        Dim I2CSec, CrO2Esec, RSec, UsageSec As Long
        If Otime = #1/1/1970# Then
            I2CSec = DateDiff(DateInterval.Second, Itime, Ctime)
            'CrO2Esec = DateDiff(DateInterval.Second, Ctime, Etime)
            RSec = Ptime - I2CSec
        Else
            UsageSec = DateDiff(DateInterval.Second, Itime, Otime)
            CrO2Esec = DateDiff(DateInterval.Second, Ctime, Etime)
            RSec = Ptime - UsageSec
            If RSec > CrO2Esec Then RSec = CrO2Esec
        End If
        If RSec < 0 Then Return 0
        Return RSec
    End Function
End Class
