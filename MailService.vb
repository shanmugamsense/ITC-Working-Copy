Imports System.Net.Mail
Public Enum MailTypes
    Login = 0
    NightAudit = 1
    BusinessCenter = 2
End Enum

Public Enum ErrTypes
    'C = Coupon, R  = Room, L = Login, B = Bill, P = Posted, A = Added, N = Nomadix, S = Successfully, F = Failure
    'Re = Relogn, Exp = Expired, Na = NightAudit, Bc = business center, Au - Already used
    'MAC = MachineId, BK = blocked, REG = Registration Code, GT = Getname, LF=logout Failure, FB = Feedback
    'H=Hospital

    RLBPandANS
    RLBPandANSGT
    RLF
    RLFGT
    RLANSprvBP
    RLFbutBP
    RLFbutBPGT
    RReLANS
    RReLF
    RReLMACchgS
    RReLMACchgF
    RLFMACBK
    RREGLF

    HLF
    HLANS
    HReLANS
    HCReLANS
    HLBPandANS

    ndxRLBPandANS
    ndxRREGLBPandANS
    ndxRLF
    ndxRREGLF
    ndxRReLANS
    ndxRReLF
    ndxRReLMACchgS
    ndxRReLMACchgF

    CLF
    CLANS
    CReLANS
    CReLF
    CnotAN
    CExp
    CReLMACchgS
    CReLMACchgF

    NaLANSBF
    NaBPS
    NaBF
    NaANF

    BcLANS
    BcLF
    BcReLANS
    BcLFAu
    BcBPS
    BcBF

    LF
    FB
End Enum

Public Class MailService
    Private Shared gtMailServiceInst As MailService

    Private Sub New()
        'Nothing
    End Sub

    Public Shared Function getInstance() As MailService
        If gtMailServiceInst Is Nothing Then gtMailServiceInst = New MailService
        Return gtMailServiceInst
    End Function

    Public Function SendAdminMail(ByRef userContext As UserContext, ByVal typeofMail As ErrTypes) As String
        Dim Html_str, Subject, ExpiryTime, mailresult, Hotelname As String
        Dim Mtype As Integer
        Dim UsrTyp As String = "ROOM"

        Dim objSysConfig As New CSysConfig

        'If UserType = GuestTypes.Coupon Then UsrTyp = "COUPON"
        'If UserType = GuestTypes.BC Then UsrTyp = "BC"
        'If UserType = GuestTypes.Bulk Then UsrTyp = "BANQUET"
        'If UserType = GuestTypes.Free Then UsrTyp = "FREE"

        Hotelname = objSysConfig.GetConfig("HotelName")

        Html_str = "Dear Help Desk<br />" & _
         "Have a Great Day! The following is the information about a guest, who tried to login.<br /><br /><br />"


        Select Case (typeofMail)

            Case ErrTypes.ndxRReLANS
                'Re - Login Successfully
                Dim AuthInGuestName As String = Trim(objSysConfig.GetConfig("AuthInGuestName"))

                Html_str = Html_str & "<table  border=1 align=center >" & _
                    "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                    "<tr><td colspan=2>Re-Login Added in Nomadix Successfully, No Bill Posted</td></tr>" & _
                    "<tr><td>RoomNo: </td><td>" & userContext.roomNo & "</td></tr>"

                If AuthInGuestName.ToUpper = "FN" Then
                    Html_str = Html_str & "<tr><td>FirstName: </td><td>" & userContext.password & "</td></tr>"
                Else
                    Html_str = Html_str & "<tr><td>LastName: </td><td>" & userContext.password & "</td></tr>" & _
                                          "<tr><td>RegCode: </td><td>" & userContext.regCode & "</td></tr>"
                End If

                Html_str = Html_str & "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                    "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
                    "<tr><td>Remaning time: </td><td>" & userContext.item("remainingtime") & "</td></tr>" & _
                    "<tr><td>User Type: </td><td> Room </td></tr>" & _
                    "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "Re-Login Succeed:" & Hotelname & " : " & userContext.roomNo
                Mtype = MailTypes.Login

            Case ErrTypes.ndxRReLF

                Dim AuthInGuestName As String = Trim(objSysConfig.GetConfig("AuthInGuestName"))
                'Re - Login Failure
                Html_str = Html_str & "<table  border=1 align=center >" & _
                    "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                    "<tr><td colspan=2>Re-Login Failure, Not Added in Nomadix Successfully, No Bill Posted</td></tr>" & _
                    "<tr><td>RoomNo: </td><td>" & userContext.roomNo & "</td></tr>"

                If AuthInGuestName.ToUpper = "FN" Then
                    Html_str = Html_str & "<tr><td>FirstName: </td><td>" & userContext.password & "</td></tr>"
                Else
                    Html_str = Html_str & "<tr><td>LastName: </td><td>" & userContext.password & "</td></tr>" & _
                                         "<tr><td>RegCode: </td><td>" & userContext.regCode & "</td></tr>"
                End If

                Html_str = Html_str & "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                    "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                    "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
                    "<tr><td>Remaning time: </td><td>" & userContext.item("remainingtime") & "</td></tr>" & _
                    "<tr><td>User Type: </td><td> Room </td></tr>" & _
                     "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "Re-Login Failure:" & Hotelname & " : " & userContext.roomNo
                Mtype = MailTypes.Login

            Case ErrTypes.ndxRLBPandANS
                'Successful Login RoomNumber / LastName 
                Dim AuthInGuestName As String = Trim(objSysConfig.GetConfig("AuthInGuestName"))

                Dim objPlan As New CPlan
                objPlan.getPlaninfo(userContext.selectedPlanId)

                Html_str = Html_str & "<table  border=1 align=center >" & _
                    "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                    "<tr><td colspan=2>Bill Posted and Added in Nomadix Successfully </td></tr>" & _
                    "<tr><td>RoomNo: </td><td>" & userContext.roomNo & "</td></tr>"

                If AuthInGuestName.ToUpper = "FN" Then
                    Html_str = Html_str & "<tr><td>FirstName: </td><td>" & userContext.password & "</td></tr>"
                Else
                    Html_str = Html_str & "<tr><td>LastName: </td><td>" & userContext.password & "</td></tr>"
                End If

                Html_str = Html_str & "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                    "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
                    "<tr><td>Plan: </td><td>" & objPlan.planName & "</td></tr>" & _
                    "<tr><td>Plan Amount: </td><td>" & objPlan.planAmount & "</td></tr>" & _
                    "<tr><td>Duration: </td><td>" & objPlan.planTime & "</td></tr>" & _
                    "<tr><td>User Type: </td><td> Room </td></tr>" & _
                    "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "Login Succeed:" & Hotelname & " : " & userContext.roomNo
                Mtype = MailTypes.Login

            Case ErrTypes.ndxRREGLBPandANS
                'Successful Login, RoomNumber / LastName / Reg Code
                Dim objPlan As New CPlan
                objPlan.getPlaninfo(userContext.selectedPlanId)
                Html_str = Html_str & "<table  border=1 align=center >" & _
                    "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                    "<tr><td colspan=2>Bill Posted and Added in Nomadix Successfully </td></tr>" & _
                    "<tr><td>RoomNo: </td><td>" & userContext.roomNo & "</td></tr>" & _
                    "<tr><td>LastName: </td><td>" & userContext.password & "</td></tr>" & _
                    "<tr><td>RegCode: </td><td>" & userContext.regCode & "</td></tr>" & _
                    "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                    "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
                    "<tr><td>Plan: </td><td>" & objPlan.planName & "</td></tr>" & _
                    "<tr><td>Plan Amount: </td><td>" & objPlan.planAmount & "</td></tr>" & _
                    "<tr><td>Duration: </td><td>" & objPlan.planTime & "</td></tr>" & _
                    "<tr><td>User Type: </td><td> Room </td></tr>" & _
                    "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "Login Succeed:" & Hotelname & " : " & userContext.roomNo
                Mtype = MailTypes.Login

            Case ErrTypes.ndxRREGLF
                'Invalid RoomNo / LastName / Reg Code
                Html_str = Html_str & "<table  border=1 align=center >" & _
                     "<tr bgcolor=#00CCFF><td colspan=2>Error Message -- " & Hotelname & "</td></tr>" & _
                     "<tr><td colspan=2>Invalid RoomNo / Lastname/ RegCode</td></tr>" & _
                     "<tr><td>RoomNo: </td><td>" & userContext.roomNo & "</td></tr>" & _
                     "<tr><td>LastName: </td><td>" & userContext.password & "</td></tr>" & _
                     "<tr><td>RegCode: </td><td>" & userContext.regCode & "</td></tr>" & _
                     "<tr><td>Mac Address: </td><td>" & userContext.machineId & "</td></tr>" & _
                     "<tr><td>Failure Date & Time </td><td>" & Now() & "</td></tr>" & _
                     "<tr><td>User Type: </td><td> Room </td></tr>" & _
                     "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "Invalid User:" & Hotelname & " : " & userContext.roomNo
                Mtype = MailTypes.Login


            Case ErrTypes.ndxRLF
                'Invalid RoomNo / LastName 
                Html_str = Html_str & "<table  border=1 align=center >" & _
                     "<tr bgcolor=#00CCFF><td colspan=2>Error Message -- " & Hotelname & "</td></tr>" & _
                     "<tr><td colspan=2>Invalid RoomNo / Lastname</td></tr>" & _
                     "<tr><td>RoomNo: </td><td>" & userContext.roomNo & "</td></tr>" & _
                     "<tr><td>LastName: </td><td>" & userContext.password & "</td></tr>" & _
                     "<tr><td>Mac Address: </td><td>" & userContext.machineId & "</td></tr>" & _
                     "<tr><td>Failure Date & Time </td><td>" & Now() & "</td></tr>" & _
                     "<tr><td>User Type: </td><td> Room </td></tr>" & _
                     "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "Invalid User:" & Hotelname & " : " & userContext.roomNo
                Mtype = MailTypes.Login

            Case ErrTypes.RLF
                'Invalid RoomNo / LastName
                Html_str = Html_str & "<table  border=1 align=center >" & _
                     "<tr bgcolor=#00CCFF><td colspan=2>Error Message -- " & Hotelname & "</td></tr>" & _
                     "<tr><td colspan=2>Invalid RoomNo / Lastname</td></tr>" & _
                     "<tr><td>RoomNo: </td><td>" & userContext.roomNo & "</td></tr>" & _
                     "<tr><td>LastName: </td><td>" & userContext.password & "</td></tr>" & _
                     "<tr><td>Mac Address: </td><td>" & userContext.machineId & "</td></tr>" & _
                     "<tr><td>Failure Date & Time </td><td>" & Now() & "</td></tr>" & _
                     "<tr><td>User Type: </td><td> Room </td></tr>" & _
                     "<tr><td>PMS Result: </td><td>" & userContext.item("pmsrcode") & "</td></tr>" & _
                     "<tr><td>PMS Message: </td><td>" & userContext.item("pmsrmessage") & "</td></tr>" & _
                     "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "Invalid User:" & Hotelname & " : " & userContext.roomNo
                Mtype = MailTypes.Login



            Case ErrTypes.HLF
                'Invalid PatientNo / PatientName
                Html_str = Html_str & "<table  border=1 align=center >" & _
                     "<tr bgcolor=#00CCFF><td colspan=2>Error Message -- " & Hotelname & "</td></tr>" & _
                     "<tr><td colspan=2>Invalid PatientNo / PatientName</td></tr>" & _
                     "<tr><td>AdmissionNo: </td><td>" & userContext.roomNo & "</td></tr>" & _
                     "<tr><td>LastName: </td><td>" & userContext.password & "</td></tr>" & _
                     "<tr><td>Mac Address: </td><td>" & userContext.machineId & "</td></tr>" & _
                     "<tr><td>Failure Date & Time </td><td>" & Now() & "</td></tr>" & _
                     "<tr><td>User Type: </td><td> Patient </td></tr>" & _
                     "<tr><td>Result: </td><td>" & userContext.item("pmsrcode") & "</td></tr>" & _
                     "<tr><td>Message: </td><td>" & userContext.item("pmsrmessage") & "</td></tr>" & _
                     "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "Invalid User:" & Hotelname & " : " & userContext.roomNo
                Mtype = MailTypes.Login

            Case ErrTypes.RLFGT
                'Invalid RoomNo / LastName
                Html_str = Html_str & "<table  border=1 align=center >" & _
                     "<tr bgcolor=#00CCFF><td colspan=2>Error Message -- " & Hotelname & "</td></tr>" & _
                     "<tr><td colspan=2>Invalid RoomNo / Lastname</td></tr>" & _
                     "<tr><td>RoomNo: </td><td>" & userContext.roomNo & "</td></tr>" & _
                     "<tr><td>LastName: </td><td>" & userContext.item("guestname") & "</td></tr>" & _
                     "<tr><td>Mac Address: </td><td>" & userContext.machineId & "</td></tr>" & _
                     "<tr><td>Failure Date & Time </td><td>" & Now() & "</td></tr>" & _
                     "<tr><td>User Type: </td><td> Room </td></tr>" & _
                     "<tr><td>PMS Result: </td><td>" & userContext.item("pmsrcode") & "</td></tr>" & _
                     "<tr><td>PMS Message: </td><td>" & userContext.item("pmsrmessage") & "</td></tr>" & _
                     "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "Invalid User:" & Hotelname & " : " & userContext.roomNo
                Mtype = MailTypes.Login
            Case ErrTypes.RREGLF
                'Invalid RoomNo / RegCode
                Html_str = Html_str & "<table  border=1 align=center >" & _
                     "<tr bgcolor=#00CCFF><td colspan=2>Error Message -- " & Hotelname & "</td></tr>" & _
                     "<tr><td colspan=2>Invalid RoomNo / RegCode</td></tr>" & _
                     "<tr><td>RoomNo: </td><td>" & userContext.roomNo & "</td></tr>" & _
                     "<tr><td>RegCode: </td><td>" & userContext.regCode & "</td></tr>" & _
                     "<tr><td>Mac Address: </td><td>" & userContext.machineId & "</td></tr>" & _
                     "<tr><td>Failure Date & Time </td><td>" & Now() & "</td></tr>" & _
                     "<tr><td>User Type: </td><td> Room </td></tr>" & _
                     "<tr><td>PMS Result: </td><td>" & userContext.item("pmsrcode") & "</td></tr>" & _
                     "<tr><td>PMS Message: </td><td>" & userContext.item("pmsrmessage") & "</td></tr>" & _
                     "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "Invalid User:" & Hotelname & " : " & userContext.roomNo
                Mtype = MailTypes.Login

            Case ErrTypes.RLFMACBK
                ' Invalid RoomNo / LastName your MAC Address BLOCKED
                Html_str = Html_str & "<table  border=1 align=center >" & _
                     "<tr bgcolor=#00CCFF><td colspan=2>Error Message -- " & Hotelname & "</td></tr>" & _
                     "<tr><td colspan=2>MAC Address BLOCKED</td></tr>" & _
                     "<tr><td>RoomNo: </td><td>" & userContext.roomNo & "</td></tr>" & _
                     "<tr><td>LastName: </td><td>" & userContext.password & "</td></tr>" & _
                     "<tr><td>Mac Address: </td><td>" & userContext.machineId & "</td></tr>" & _
                     "<tr><td>Failure Date & Time </td><td>" & Now() & "</td></tr>" & _
                     "<tr><td>User Type: </td><td> Room </td></tr>" & _
                     "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "MAC Address BLOCKED:" & Hotelname & " : " & userContext.roomNo
                Mtype = MailTypes.Login

            Case ErrTypes.RLBPandANS
                'Successful Login
                Dim objPlan As New CPlan
                objPlan.getPlaninfo(userContext.selectedPlanId)
                Html_str = Html_str & "<table  border=1 align=center >" & _
                    "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                    "<tr><td colspan=2>Bill Posted and Added in Nomadix Successfully </td></tr>" & _
                    "<tr><td>RoomNo: </td><td>" & userContext.roomNo & "</td></tr>" & _
                    "<tr><td>LastName: </td><td>" & userContext.password & "</td></tr>" & _
                    "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                    "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
                    "<tr><td>Plan: </td><td>" & objPlan.planName & "</td></tr>" & _
                    "<tr><td>Plan Amount: </td><td>" & objPlan.planAmount & "</td></tr>" & _
                    "<tr><td>Duration: </td><td>" & objPlan.planTime & "</td></tr>" & _
                    "<tr><td>User Type: </td><td> Room </td></tr>" & _
                    "<tr><td>PMS Result: </td><td>" & userContext.item("pmsrcode") & "</td></tr>" & _
                    "<tr><td>PMS Message: </td><td>" & userContext.item("pmsrmessage") & "</td></tr>" & _
                    "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "Login Succeed:" & Hotelname & " : " & userContext.roomNo
                Mtype = MailTypes.Login

            Case ErrTypes.HLBPandANS
                'Successful Login
                Dim objPlan As New CPlan
                objPlan.getPlaninfo(userContext.selectedPlanId)
                Html_str = Html_str & "<table  border=1 align=center >" & _
                    "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                    "<tr><td colspan=2>Bill Posted and Added in Gateway Successfully </td></tr>" & _
                    "<tr><td>AdmissionNo: </td><td>" & userContext.roomNo & "</td></tr>" & _
                    "<tr><td>LastName: </td><td>" & userContext.password & "</td></tr>" & _
                    "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                    "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
                    "<tr><td>Plan: </td><td>" & objPlan.planName & "</td></tr>" & _
                    "<tr><td>Plan Amount: </td><td>" & objPlan.planAmount & "</td></tr>" & _
                    "<tr><td>Duration: </td><td>" & objPlan.planTime & "</td></tr>" & _
                    "<tr><td>User Type: </td><td> Patient </td></tr>" & _
                    "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "Login Succeed:" & Hotelname & " : " & userContext.roomNo
                Mtype = MailTypes.Login

            Case ErrTypes.RLBPandANSGT
                'Successful Login for 2.3.7
                Dim objPlan As New CPlan
                objPlan.getPlaninfo(userContext.selectedPlanId)
                Html_str = Html_str & "<table  border=1 align=center >" & _
                    "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                    "<tr><td colspan=2>Bill Posted and Added in Nomadix Successfully </td></tr>" & _
                    "<tr><td>RoomNo: </td><td>" & userContext.roomNo & "</td></tr>" & _
                    "<tr><td>LastName: </td><td>" & userContext.item("guestname") & "</td></tr>" & _
                    "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                    "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
                    "<tr><td>Plan: </td><td>" & objPlan.planName & "</td></tr>" & _
                    "<tr><td>Plan Amount: </td><td>" & objPlan.planAmount & "</td></tr>" & _
                    "<tr><td>Duration: </td><td>" & objPlan.planTime & "</td></tr>" & _
                    "<tr><td>User Type: </td><td> Room </td></tr>" & _
                    "<tr><td>PMS Result: </td><td>" & userContext.item("pmsrcode") & "</td></tr>" & _
                    "<tr><td>PMS Message: </td><td>" & userContext.item("pmsrmessage") & "</td></tr>" & _
                    "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "Login Succeed:" & Hotelname & " : " & userContext.roomNo
                Mtype = MailTypes.Login

            Case ErrTypes.RLANSprvBP
                'Successful Login for Previous Bill post (bill posted, but not added in the nomadix)
                Dim objPlan As New CPlan
                objPlan.getPlaninfo(userContext.item("planid"))
                Html_str = Html_str & "<table  border=1 align=center >" & _
                    "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                    "<tr><td colspan=2>Added in Nomadix Successfully, Already Bill Posted</td></tr>" & _
                    "<tr><td>RoomNo: </td><td>" & userContext.roomNo & "</td></tr>" & _
                    "<tr><td>LastName: </td><td>" & userContext.password & "</td></tr>" & _
                    "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                    "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
                    "<tr><td>Plan: </td><td>" & objPlan.planName & "</td></tr>" & _
                    "<tr><td>Plan Amount: </td><td>" & objPlan.planAmount & "</td></tr>" & _
                    "<tr><td>Duration: </td><td>" & userContext.item("remainingtime") & "</td></tr>" & _
                    "<tr><td>User Type: </td><td> Room </td></tr>" & _
                    "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "Login Succeed and Bill Posted already:" & Hotelname & " : " & userContext.roomNo
                Mtype = MailTypes.Login

            Case ErrTypes.RLFbutBP
                'Login failure because of Gateway error but Bill was posted in PMS
                Dim objPlan As New CPlan
                objPlan.getPlaninfo(userContext.selectedPlanId)
                Html_str = Html_str & "<table  border=1 align=center >" & _
                    "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                    "<tr><td colspan=2>Login Failure but Bill Posted</td></tr>" & _
                    "<tr><td>RoomNo: </td><td>" & userContext.roomNo & "</td></tr>" & _
                    "<tr><td>LastName: </td><td>" & userContext.password & "</td></tr>" & _
                    "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                    "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
                    "<tr><td>Plan: </td><td>" & objPlan.planName & "</td></tr>" & _
                    "<tr><td>Plan Amount: </td><td>" & objPlan.planAmount & "</td></tr>" & _
                    "<tr><td>Duration: </td><td>" & objPlan.planTime & "</td></tr>" & _
                    "<tr><td>User Type: </td><td> Room </td></tr>" & _
                    "<tr><td>PMS Result: </td><td>" & userContext.item("pmsrcode") & "</td></tr>" & _
                    "<tr><td>PMS Message: </td><td>" & userContext.item("pmsrmessage") & "</td></tr>" & _
                    "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "Login Failure, but Bill Posted:" & Hotelname & " : " & userContext.roomNo
                Mtype = MailTypes.Login
            Case ErrTypes.RLFbutBPGT
                'Login failure because of Gateway error but Bill was posted in PMS
                Dim objPlan As New CPlan
                objPlan.getPlaninfo(userContext.selectedPlanId)
                Html_str = Html_str & "<table  border=1 align=center >" & _
                    "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                    "<tr><td colspan=2>Login Failure but Bill Posted</td></tr>" & _
                    "<tr><td>RoomNo: </td><td>" & userContext.roomNo & "</td></tr>" & _
                    "<tr><td>LastName: </td><td>" & userContext.item("guestname") & "</td></tr>" & _
                    "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                    "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
                    "<tr><td>Plan: </td><td>" & objPlan.planName & "</td></tr>" & _
                    "<tr><td>Plan Amount: </td><td>" & objPlan.planAmount & "</td></tr>" & _
                    "<tr><td>Duration: </td><td>" & objPlan.planTime & "</td></tr>" & _
                    "<tr><td>User Type: </td><td> Room </td></tr>" & _
                    "<tr><td>PMS Result: </td><td>" & userContext.item("pmsrcode") & "</td></tr>" & _
                    "<tr><td>PMS Message: </td><td>" & userContext.item("pmsrmessage") & "</td></tr>" & _
                    "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "Login Failure, but Bill Posted:" & Hotelname & " : " & userContext.roomNo
                Mtype = MailTypes.Login

            Case ErrTypes.RReLANS

                Dim AuthInGuestName As String = Trim(objSysConfig.GetConfig("AuthInGuestName"))
                'Re - Login Successfully
                Html_str = Html_str & "<table  border=1 align=center >" & _
                    "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                    "<tr><td colspan=2>Re-Login Added in Nomadix Successfully, No Bill Posted</td></tr>" & _
                    "<tr><td>RoomNo: </td><td>" & userContext.roomNo & "</td></tr>"

                If AuthInGuestName.ToUpper = "FN" Then
                    Html_str = Html_str & "<tr><td>FirstName: </td><td>" & userContext.password & "</td></tr>"
                Else
                    Html_str = Html_str & "<tr><td>LastName: </td><td>" & userContext.password & "</td></tr>"
                    Html_str = Html_str & "<tr><td>RegCode: </td><td>" & userContext.regCode & "</td></tr>"
                End If

                Html_str = Html_str & "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                    "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
                    "<tr><td>Remaning time: </td><td>" & userContext.item("remainingtime") & "</td></tr>" & _
                    "<tr><td>User Type: </td><td> Room </td></tr>" & _
                    "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "Re-Login Succeed:" & Hotelname & " : " & userContext.roomNo
                Mtype = MailTypes.Login

            Case ErrTypes.HReLANS
                'Re - Login Successfully
                Html_str = Html_str & "<table  border=1 align=center >" & _
                    "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                    "<tr><td colspan=2>Re-Login Added in Gateway Successfully, No Bill Posted</td></tr>" & _
                    "<tr><td>AdmissionNo: </td><td>" & userContext.roomNo & "</td></tr>" & _
                    "<tr><td>LastName: </td><td>" & userContext.password & "</td></tr>" & _
                    "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                    "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
                    "<tr><td>Remaning time: </td><td>" & userContext.item("remainingtime") & "</td></tr>" & _
                    "<tr><td>User Type: </td><td> Patient </td></tr>" & _
                    "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "Re-Login Succeed:" & Hotelname & " : " & userContext.roomNo
                Mtype = MailTypes.Login

            Case ErrTypes.RReLF
                'Re - Login Failure
                Html_str = Html_str & "<table  border=1 align=center >" & _
                    "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                    "<tr><td colspan=2>Re-Login Failure, Not Added in Nomadix Successfully, No Bill Posted</td></tr>" & _
                    "<tr><td>RoomNo: </td><td>" & userContext.roomNo & "</td></tr>" & _
                    "<tr><td>LastName: </td><td>" & userContext.password & "</td></tr>" & _
                    "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                    "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
                    "<tr><td>Remaning time: </td><td>" & userContext.item("remainingtime") & "</td></tr>" & _
                    "<tr><td>User Type: </td><td> Room </td></tr>" & _
                     "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "Re-Login Failure:" & Hotelname & " : " & userContext.roomNo
                Mtype = MailTypes.Login

            Case ErrTypes.CLF

                If UCase(objSysConfig.GetConfig("EnableRoomNoInCoupons")) = "YES" Then

                    'Login Failure. Extra room number added
                    Html_str = Html_str & "<table  border=1 align=center >" & _
                    "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                    "<tr><td colspan=2>InValid Username / Password</td></tr>" & _
                    "<tr><td>Userid: </td><td>" & userContext.userId & "</td></tr>" & _
                    "<tr><td>Password: </td><td>" & userContext.password & "</td></tr>" & _
                    "<tr><td>MobileNo.: </td><td>" & userContext.item("temproomno") & "</td></tr>" & _
                    "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                    "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
                    "<tr><td>User Type: </td><td> Coupon </td></tr>" & _
                    "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"

                ElseIf UCase(objSysConfig.GetConfig("EnableRNAndLNInCoupons")) = "YES" Then

                    'Login Failure. Extra room number added
                    Html_str = Html_str & "<table  border=1 align=center >" & _
                    "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                    "<tr><td colspan=2>InValid Username / Password</td></tr>" & _
                    "<tr><td>Userid: </td><td>" & userContext.userId & "</td></tr>" & _
                    "<tr><td>Password: </td><td>" & userContext.password & "</td></tr>" & _
                    "<tr><td>RoomNo.: </td><td>" & userContext.item("temproomno") & "</td></tr>" & _
                    "<tr><td>Lastname.: </td><td>" & userContext.item("templastname") & "</td></tr>" & _
                    "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                    "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
                    "<tr><td>User Type: </td><td> Coupon </td></tr>" & _
                    "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Else
                    ' Re - Login Failure
                    Html_str = Html_str & "<table  border=1 align=center >" & _
                        "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                        "<tr><td colspan=2>InValid Username / Password</td></tr>" & _
                        "<tr><td>Username: </td><td>" & userContext.userId & "</td></tr>" & _
                        "<tr><td>Password: </td><td>" & userContext.password & "</td></tr>" & _
                        "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                        "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
                        "<tr><td>User Type: </td><td> Coupon </td></tr>" & _
                        "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                End If

                Subject = "Invalid User, Login Failure:" & Hotelname & " : " & userContext.userId
                Mtype = MailTypes.Login



            Case ErrTypes.CLANS
                'Coupon Successful Login
                Dim objPlan As New CPlan
                If userContext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                    objPlan.getPlaninfo(userContext.selectedPlanId, ECOUPONTYPE.BULKEXTRA)

                Else
                    objPlan.getPlaninfo(userContext.selectedPlanId)

                End If

                If UCase(objSysConfig.GetConfig("EnableRoomNoInCoupons")) = "YES" Then

                    Html_str = Html_str & "<table  border=1 align=center >" & _
                  "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                  "<tr><td colspan=2>Bill Posted and Added in Nomadix Successfully </td></tr>" & _
                  "<tr><td>Userid: </td><td>" & userContext.userId & "</td></tr>" & _
                  "<tr><td>Password: </td><td>" & userContext.password & "</td></tr>" & _
                  "<tr><td>MobileNo.: </td><td>" & userContext.item("temproomno") & "</td></tr>" & _
                  "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                  "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
                  "<tr><td>Plan: </td><td>" & objPlan.planName & "</td></tr>" & _
                  "<tr><td>Plan Amount: </td><td>" & objPlan.planAmount & "</td></tr>" & _
                  "<tr><td>Duration: </td><td>" & objPlan.planTime & "</td></tr>" & _
                  "<tr><td>User Type: </td><td> Coupon </td></tr>" & _
                  "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"

                ElseIf UCase(objSysConfig.GetConfig("EnableRNAndLNInCoupons")) = "YES" Then

                    Html_str = Html_str & "<table  border=1 align=center >" & _
                "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                "<tr><td colspan=2>Bill Posted and Added in Nomadix Successfully </td></tr>" & _
                "<tr><td>Userid: </td><td>" & userContext.userId & "</td></tr>" & _
                "<tr><td>Password: </td><td>" & userContext.password & "</td></tr>" & _
                "<tr><td>RoomNo.: </td><td>" & userContext.item("temproomno") & "</td></tr>" & _
                "<tr><td>Lastname.: </td><td>" & userContext.item("templastname") & "</td></tr>" & _
                "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
                "<tr><td>Plan: </td><td>" & objPlan.planName & "</td></tr>" & _
                "<tr><td>Plan Amount: </td><td>" & objPlan.planAmount & "</td></tr>" & _
                "<tr><td>Duration: </td><td>" & objPlan.planTime & "</td></tr>" & _
                "<tr><td>User Type: </td><td> Coupon </td></tr>" & _
                "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Else
                    Html_str = Html_str & "<table  border=1 align=center >" & _
                  "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                  "<tr><td colspan=2>Bill Posted and Added in Nomadix Successfully </td></tr>" & _
                  "<tr><td>Username: </td><td>" & userContext.userId & "</td></tr>" & _
                  "<tr><td>Password: </td><td>" & userContext.password & "</td></tr>" & _
                  "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                  "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
                  "<tr><td>Plan: </td><td>" & objPlan.planName & "</td></tr>" & _
                  "<tr><td>Plan Amount: </td><td>" & objPlan.planAmount & "</td></tr>" & _
                  "<tr><td>Duration: </td><td>" & objPlan.planTime & "</td></tr>" & _
                  "<tr><td>User Type: </td><td> Coupon </td></tr>" & _
                  "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                End If

                Subject = "Login Succeed:" & Hotelname & " : " & userContext.userId
                Mtype = MailTypes.Login

            Case ErrTypes.HLANS
                'Coupon Successful Login
                Dim objPlan As New CPlan
                If userContext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                    objPlan.getPlaninfo(userContext.selectedPlanId, ECOUPONTYPE.BULKEXTRA)

                Else
                    objPlan.getPlaninfo(userContext.selectedPlanId)

                End If

                Html_str = Html_str & "<table  border=1 align=center >" & _
                  "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                  "<tr><td colspan=2>Bill Posted and Added in Gateway Successfully </td></tr>" & _
                  "<tr><td>Username: </td><td>" & userContext.userId & "</td></tr>" & _
                  "<tr><td>Password: </td><td>" & userContext.password & "</td></tr>" & _
                  "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                  "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
                  "<tr><td>Plan: </td><td>" & objPlan.planName & "</td></tr>" & _
                  "<tr><td>Plan Amount: </td><td>" & objPlan.planAmount & "</td></tr>" & _
                  "<tr><td>Duration: </td><td>" & objPlan.planTime & "</td></tr>" & _
                  "<tr><td>User Type: </td><td> Coupon </td></tr>" & _
                  "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"


                Subject = "Login Succeed:" & Hotelname & " : " & userContext.userId
                Mtype = MailTypes.Login

            Case ErrTypes.CReLANS
                'Coupon Re - Login Successfully        

                If UCase(objSysConfig.GetConfig("EnableRoomNoInCoupons")) = "YES" Then

                    Html_str = Html_str & "<table  border=1 align=center >" & _
                 "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                 "<tr><td colspan=2>Coupon Re-Login Added in Nomadix Successfully, No Bill Posted</td></tr>" & _
                 "<tr><td>Userid: </td><td>" & userContext.userId & "</td></tr>" & _
                 "<tr><td>Password: </td><td>" & userContext.password & "</td></tr>" & _
                 "<tr><td>MobileNo.: </td><td>" & userContext.item("temproomno") & "</td></tr>" & _
                 "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                 "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
                 "<tr><td>Remaning time: </td><td>" & userContext.item("remainingtime") & "</td></tr>" & _
                 "<tr><td>User Type: </td><td> Coupon </td></tr>" & _
                 "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"

                ElseIf UCase(objSysConfig.GetConfig("EnableRNAndLNInCoupons")) = "YES" Then

                    Html_str = Html_str & "<table  border=1 align=center >" & _
             "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
             "<tr><td colspan=2>Coupon Re-Login Added in Nomadix Successfully, No Bill Posted</td></tr>" & _
             "<tr><td>Userid: </td><td>" & userContext.userId & "</td></tr>" & _
             "<tr><td>Password: </td><td>" & userContext.password & "</td></tr>" & _
             "<tr><td>RoomNo.: </td><td>" & userContext.item("temproomno") & "</td></tr>" & _
             "<tr><td>Lastname.: </td><td>" & userContext.item("templastname") & "</td></tr>" & _
             "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
             "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
             "<tr><td>Remaning time: </td><td>" & userContext.item("remainingtime") & "</td></tr>" & _
             "<tr><td>User Type: </td><td> Coupon </td></tr>" & _
             "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"

                Else

                    Html_str = Html_str & "<table  border=1 align=center >" & _
                 "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                 "<tr><td colspan=2>Coupon Re-Login Added in Nomadix Successfully, No Bill Posted</td></tr>" & _
                 "<tr><td>UserName: </td><td>" & userContext.userId & "</td></tr>" & _
                 "<tr><td>Password: </td><td>" & userContext.password & "</td></tr>" & _
                 "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                 "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
                 "<tr><td>Remaning time: </td><td>" & userContext.item("remainingtime") & "</td></tr>" & _
                 "<tr><td>User Type: </td><td> Coupon </td></tr>" & _
                 "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                End If

                Subject = "Coupon Re-Login Succeed:" & Hotelname & " : " & userContext.userId
                Mtype = MailTypes.Login


            Case ErrTypes.HCReLANS
                'Coupon Re - Login Successfully        

                Html_str = Html_str & "<table  border=1 align=center >" & _
             "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
             "<tr><td colspan=2>Coupon Re-Login Added in Gateway Successfully, No Bill Posted</td></tr>" & _
             "<tr><td>UserName: </td><td>" & userContext.userId & "</td></tr>" & _
             "<tr><td>Password: </td><td>" & userContext.password & "</td></tr>" & _
             "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
             "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
             "<tr><td>Remaning time: </td><td>" & userContext.item("remainingtime") & "</td></tr>" & _
             "<tr><td>User Type: </td><td> Coupon </td></tr>" & _
             "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"


                Subject = "Coupon Re-Login Succeed:" & Hotelname & " : " & userContext.userId
                Mtype = MailTypes.Login

            Case ErrTypes.CReLF
                'Coupon Re - Login Failure

                If UCase(objSysConfig.GetConfig("EnableRoomNoInCoupons")) = "YES" Then

                    Html_str = Html_str & "<table  border=1 align=center >" & _
               "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
               "<tr><td colspan=2>Coupon Re-Login, Not Added in Nomadix Successfully, No Bill Posted</td></tr>" & _
               "<tr><td>Userid: </td><td>" & userContext.userId & "</td></tr>" & _
               "<tr><td>Password: </td><td>" & userContext.password & "</td></tr>" & _
               "<tr><td>MobileNo.: </td><td>" & userContext.item("temproomno") & "</td></tr>" & _
               "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
               "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
               "<tr><td>Remaning time: </td><td>" & userContext.item("remainingtime") & "</td></tr>" & _
               "<tr><td>User Type: </td><td> Coupon </td></tr>" & _
               "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"

                ElseIf UCase(objSysConfig.GetConfig("EnableRNAndLNInCoupons")) = "YES" Then

                    Html_str = Html_str & "<table  border=1 align=center >" & _
           "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
           "<tr><td colspan=2>Coupon Re-Login, Not Added in Nomadix Successfully, No Bill Posted</td></tr>" & _
           "<tr><td>Userid: </td><td>" & userContext.userId & "</td></tr>" & _
           "<tr><td>Password: </td><td>" & userContext.password & "</td></tr>" & _
           "<tr><td>RoomNo.: </td><td>" & userContext.item("temproomno") & "</td></tr>" & _
           "<tr><td>Lastname.: </td><td>" & userContext.item("templastname") & "</td></tr>" & _
           "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
           "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
           "<tr><td>Remaning time: </td><td>" & userContext.item("remainingtime") & "</td></tr>" & _
           "<tr><td>User Type: </td><td> Coupon </td></tr>" & _
           "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"

                Else

                    Html_str = Html_str & "<table  border=1 align=center >" & _
               "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
               "<tr><td colspan=2>Coupon Re-Login, Not Added in Nomadix Successfully, No Bill Posted</td></tr>" & _
               "<tr><td>UserName: </td><td>" & userContext.userId & "</td></tr>" & _
               "<tr><td>Password: </td><td>" & userContext.password & "</td></tr>" & _
               "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
               "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
               "<tr><td>Remaning time: </td><td>" & userContext.item("remainingtime") & "</td></tr>" & _
               "<tr><td>User Type: </td><td> Coupon </td></tr>" & _
               "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"

                End If

                Subject = "Coupon Re-Login Succeed:" & Hotelname & " : " & userContext.userId
                Mtype = MailTypes.Login


            Case ErrTypes.CnotAN
                'Coupon Re - Login Failure
                Html_str = Html_str & "<table  border=1 align=center >" & _
                    "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                    "<tr><td colspan=2>Coupon Re-Login, Not Added in Nomadix Successfully, No Bill Posted</td></tr>" & _
                    "<tr><td>UserName: </td><td>" & userContext.userId & "</td></tr>" & _
                    "<tr><td>Password: </td><td>" & userContext.password & "</td></tr>" & _
                    "<tr><td>Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                    "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
                    "<tr><td>Remaning time: </td><td>" & userContext.item("remainingtime") & "</td></tr>" & _
                    "<tr><td>User Type: </td><td> Coupon </td></tr>" & _
                    "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "Coupon Re-Login Succeed:" & Hotelname & " : " & userContext.userId
                Mtype = MailTypes.Login

            Case ErrTypes.CExp
                'Coupon Expired

                If UCase(objSysConfig.GetConfig("EnableRoomNoInCoupons")) = "YES" Then  ' Coupon Expired. Extra room number added
                    Html_str = Html_str & "<table  border=1 align=center >" & _
                   "<tr bgcolor=#00CCFF><td colspan=2>Error Message -- " & Hotelname & "</td></tr>" & _
                   "<tr><td colspan=2>Coupon Expired</td></tr>" & _
                   "<tr><td>Userid: </td><td>" & userContext.userId & "</td></tr>" & _
                   "<tr><td>Password: </td><td>" & userContext.password & "</td></tr>" & _
                   "<tr><td>MobileNo.: </td><td>" & userContext.item("temproomno") & "</td></tr>" & _
                   "<tr><td>Mac Address: </td><td>" & userContext.machineId & "</td></tr>" & _
                   "<tr><td>User Type: </td><td> Coupon </td></tr>" & _
                   "<tr><td>Failure Time: </td><td>" & Now() & "</td></tr>" & _
                   "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"

                ElseIf UCase(objSysConfig.GetConfig("EnableRNAndLNInCoupons")) = "YES" Then

                    Html_str = Html_str & "<table  border=1 align=center >" & _
                 "<tr bgcolor=#00CCFF><td colspan=2>Error Message -- " & Hotelname & "</td></tr>" & _
                 "<tr><td colspan=2>Coupon Expired</td></tr>" & _
                 "<tr><td>Userid: </td><td>" & userContext.userId & "</td></tr>" & _
                 "<tr><td>Password: </td><td>" & userContext.password & "</td></tr>" & _
                 "<tr><td>RoomNo.: </td><td>" & userContext.item("temproomno") & "</td></tr>" & _
                 "<tr><td>Lastname.: </td><td>" & userContext.item("templastname") & "</td></tr>" & _
                 "<tr><td>Mac Address: </td><td>" & userContext.machineId & "</td></tr>" & _
                 "<tr><td>User Type: </td><td> Coupon </td></tr>" & _
                 "<tr><td>Failure Time: </td><td>" & Now() & "</td></tr>" & _
                 "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Else
                    Html_str = Html_str & "<table  border=1 align=center >" & _
                  "<tr bgcolor=#00CCFF><td colspan=2>Error Message -- " & Hotelname & "</td></tr>" & _
                  "<tr><td colspan=2>Coupon Expired</td></tr>" & _
                  "<tr><td>Username: </td><td>" & userContext.userId & "</td></tr>" & _
                  "<tr><td>Password: </td><td>" & userContext.password & "</td></tr>" & _
                  "<tr><td>Mac Address: </td><td>" & userContext.machineId & "</td></tr>" & _
                  "<tr><td>User Type: </td><td> Coupon </td></tr>" & _
                  "<tr><td>Failure Time: </td><td>" & Now() & "</td></tr>" & _
                  "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                End If

                Subject = "Coupon Expired:" & Hotelname & " : " & userContext.userId
                Mtype = MailTypes.Login

            Case ErrTypes.ndxRReLMACchgS
                'Mac Change wired to wireless vice versa
                Html_str = Html_str & "<table  border=1 align=center >" & _
                    "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                    "<tr><td colspan=2>ReLogin Mac Change wired to wireless vice versa</td></tr>" & _
                    "<tr><td>UserName: </td><td>" & userContext.roomNo & "</td></tr>" & _
                    "<tr><td>GuestName: </td><td>" & userContext.password & "</td></tr>" & _
                    "<tr><td>RegCode: </td><td>" & userContext.regCode & "</td></tr>" & _
                    "<tr><td>Old Mac: </td><td>" & userContext.item("oldmac") & "</td></tr>" & _
                    "<tr><td>New Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                    "<tr><td>MacChange Time: </td><td>" & Now() & "</td></tr>" & _
                    "<tr><td>Duration: </td><td>" & userContext.item("remainingtime") & "</td></tr>" & _
                    "<tr><td>User Type: </td><td> Room </td></tr>" & _
                    "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "MAC Change Succeed:" & Hotelname & " : " & userContext.roomNo
                Mtype = MailTypes.Login

            Case ErrTypes.ndxRReLMACchgF
                'Mac Change wired to wireless vice versa, but field in gateway addition

                Dim AuthInGuestName As String = Trim(objSysConfig.GetConfig("AuthInGuestName"))


                Html_str = Html_str & "<table  border=1 align=center >" & _
                    "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                    "<tr><td colspan=2>ReLogin, Mac Change wired to wireless vice versa Failed, GateWay Error </td></tr>" & _
                    "<tr><td>RoomNo: </td><td>" & userContext.roomNo & "</td></tr>"

                If AuthInGuestName.ToUpper = "FN" Then
                    Html_str = Html_str & "<tr><td>FirstName: </td><td>" & userContext.password & "</td></tr>"
                Else
                    Html_str = Html_str & "<tr><td>LastName: </td><td>" & userContext.password & "</td></tr>" & _
                                         "<tr><td>RegCode: </td><td>" & userContext.regCode & "</td></tr>"
                End If

                Html_str = Html_str & "<tr><td>Old Mac: </td><td>" & userContext.item("oldmac") & "</td></tr>" & _
                    "<tr><td>New Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                    "<tr><td>MacChange Time: </td><td>" & Now() & "</td></tr>" & _
                    "<tr><td>Duration: </td><td>" & userContext.item("remainingtime") & "</td></tr>" & _
                    "<tr><td>User Type: </td><td> Room </td></tr>" & _
                    "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "MAC Change Succeed:" & Hotelname & " : " & userContext.roomNo
                Mtype = MailTypes.Login

            Case ErrTypes.RReLMACchgS

                Dim AuthInGuestName As String = Trim(objSysConfig.GetConfig("AuthInGuestName"))

                'Mac Change wired to wireless vice versa
                Html_str = Html_str & "<table  border=1 align=center >" & _
                    "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                    "<tr><td colspan=2>ReLogin Mac Change wired to wireless vice versa</td></tr>" & _
                    "<tr><td>RoomNo: </td><td>" & userContext.roomNo & "</td></tr>"

                If AuthInGuestName.ToUpper = "FN" Then
                    Html_str = Html_str & "<tr><td>FirstName: </td><td>" & userContext.password & "</td></tr>"
                Else
                    Html_str = Html_str & "<tr><td>LastName: </td><td>" & userContext.password & "</td></tr>"
                End If

                Html_str = Html_str & "<tr><td>Old Mac: </td><td>" & userContext.item("oldmac") & "</td></tr>" & _
                    "<tr><td>New Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                    "<tr><td>MacChange Time: </td><td>" & Now() & "</td></tr>" & _
                    "<tr><td>Duration: </td><td>" & userContext.item("remainingtime") & "</td></tr>" & _
                    "<tr><td>User Type: </td><td> Room </td></tr>" & _
                    "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "MAC Change Succeed:" & Hotelname & " : " & userContext.roomNo
                Mtype = MailTypes.Login

            Case ErrTypes.RReLMACchgF
                'Mac Change wired to wireless vice versa, but field in gateway addition
                Html_str = Html_str & "<table  border=1 align=center >" & _
                    "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                    "<tr><td colspan=2>ReLogin, Mac Change wired to wireless vice versa Failed, GateWay Error </td></tr>" & _
                    "<tr><td>UserName: </td><td>" & userContext.roomNo & "</td></tr>" & _
                    "<tr><td>Password: </td><td>" & userContext.password & "</td></tr>" & _
                    "<tr><td>Old Mac: </td><td>" & userContext.item("oldmac") & "</td></tr>" & _
                    "<tr><td>New Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                    "<tr><td>MacChange Time: </td><td>" & Now() & "</td></tr>" & _
                    "<tr><td>Duration: </td><td>" & userContext.item("remainingtime") & "</td></tr>" & _
                    "<tr><td>User Type: </td><td> Room </td></tr>" & _
                    "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "MAC Change Succeed:" & Hotelname & " : " & userContext.roomNo
                Mtype = MailTypes.Login

            Case ErrTypes.CReLMACchgS
                'Mac Change wired to wireless vice versa

                If UCase(objSysConfig.GetConfig("EnableRoomNoInCoupons")) = "YES" Then  ' Coupon Expired. Extra room number added

                    Html_str = Html_str & "<table  border=1 align=center >" & _
                  "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                  "<tr><td colspan=2>ReLogin Mac Change wired to wireless vice versa</td></tr>" & _
                  "<tr><td>Userid: </td><td>" & userContext.userId & "</td></tr>" & _
                  "<tr><td>Password: </td><td>" & userContext.password & "</td></tr>" & _
                  "<tr><td>MobileNo.: </td><td>" & userContext.item("temproomno") & "</td></tr>" & _
                  "<tr><td>Old Mac: </td><td>" & userContext.item("oldmac") & "</td></tr>" & _
                  "<tr><td>New Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                  "<tr><td>MacChange Time: </td><td>" & Now() & "</td></tr>" & _
                  "<tr><td>Duration: </td><td>" & userContext.item("remainingtime") & "</td></tr>" & _
                  "<tr><td>User Type: </td><td> Coupon </td></tr>" & _
                  "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"

                ElseIf UCase(objSysConfig.GetConfig("EnableRNAndLNInCoupons")) = "YES" Then

                    Html_str = Html_str & "<table  border=1 align=center >" & _
                "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                "<tr><td colspan=2>ReLogin Mac Change wired to wireless vice versa</td></tr>" & _
                "<tr><td>Userid: </td><td>" & userContext.userId & "</td></tr>" & _
                "<tr><td>Password: </td><td>" & userContext.password & "</td></tr>" & _
                "<tr><td>RoomNo.: </td><td>" & userContext.item("temproomno") & "</td></tr>" & _
                "<tr><td>Lastname.: </td><td>" & userContext.item("templastname") & "</td></tr>" & _
                "<tr><td>Old Mac: </td><td>" & userContext.item("oldmac") & "</td></tr>" & _
                "<tr><td>New Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                "<tr><td>MacChange Time: </td><td>" & Now() & "</td></tr>" & _
                "<tr><td>Duration: </td><td>" & userContext.item("remainingtime") & "</td></tr>" & _
                "<tr><td>User Type: </td><td> Coupon </td></tr>" & _
                "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"

                Else
                    Html_str = Html_str & "<table  border=1 align=center >" & _
                  "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                  "<tr><td colspan=2>ReLogin Mac Change wired to wireless vice versa</td></tr>" & _
                  "<tr><td>UserName: </td><td>" & userContext.userId & "</td></tr>" & _
                  "<tr><td>GuestName: </td><td>" & userContext.password & "</td></tr>" & _
                  "<tr><td>Old Mac: </td><td>" & userContext.item("oldmac") & "</td></tr>" & _
                  "<tr><td>New Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                  "<tr><td>MacChange Time: </td><td>" & Now() & "</td></tr>" & _
                  "<tr><td>Duration: </td><td>" & userContext.item("remainingtime") & "</td></tr>" & _
                  "<tr><td>User Type: </td><td> Coupon </td></tr>" & _
                  "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"

                End If

                Subject = "MAC Change Succeed:" & Hotelname & " : " & userContext.userId
                Mtype = MailTypes.Login

            Case ErrTypes.CReLMACchgF
                'Mac Change wired to wireless vice versa, but field in gateway addition
                Html_str = Html_str & "<table  border=1 align=center >" & _
                    "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                    "<tr><td colspan=2>ReLogin, Mac Change wired to wireless vice versa Failed, GateWay Error </td></tr>" & _
                    "<tr><td>UserName: </td><td>" & userContext.userId & "</td></tr>" & _
                    "<tr><td>GuestName: </td><td>" & userContext.password & "</td></tr>" & _
                    "<tr><td>RegCode: </td><td>" & userContext.regCode & "</td></tr>" & _
                    "<tr><td>Old Mac: </td><td>" & userContext.item("oldmac") & "</td></tr>" & _
                    "<tr><td>New Mac: </td><td>" & userContext.machineId & "</td></tr>" & _
                    "<tr><td>MacChange Time: </td><td>" & Now() & "</td></tr>" & _
                    "<tr><td>Duration: </td><td>" & userContext.item("remainingtime") & "</td></tr>" & _
                    "<tr><td>User Type: </td><td> Coupon </td></tr>" & _
                    "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "MAC Change Succeed:" & Hotelname & " : " & userContext.userId
                Mtype = MailTypes.Login

            Case ErrTypes.LF
                'MAC Deletion Unsuccessful, while click the logout option
                Html_str = Html_str & "<table  border=1 align=center >" & _
                    "<tr bgcolor=#00CCFF><td colspan=2>Information -- " & Hotelname & "</td></tr>" & _
                    "<tr><td colspan=2>MAC Deletion Unsuccessful, Deleted the Following MAC address from Nomadix </td></tr>" & _
                    "<tr><td>UserName: </td><td>" & userContext.userId & "</td></tr>" & _
                    "<tr><td>GuestName: </td><td>" & userContext.password & "</td></tr>" & _
                    "<tr><td>RegCode: </td><td>" & userContext.regCode & "</td></tr>" & _
                    "<tr><td>Mac Address: </td><td>" & userContext.machineId & "</td></tr>" & _
                    "<tr><td>Macdelete Time: </td><td>" & Now() & "</td></tr></table>"
                Subject = "MAC Deletion Unsuccessfully:" & Hotelname & " : " & userContext.userId
                Mtype = MailTypes.Login

            Case ErrTypes.NaLANSBF
                'During Night Audit Login And Added in Nomadix but bill posting is pending
                Dim objPlan As New CPlan
                objPlan.getPlaninfo(userContext.selectedPlanId)
                Html_str = Html_str & "<table  border=1 align=center >" & _
                                     "<tr bgcolor=#00CCFF><td colspan=2>Information Message -- " & Hotelname & "</td></tr>" & _
                                     "<tr><td colspan=2>Night Audit--Login Successfully, but bill posting is Pending</td></tr>" & _
                                     "<tr><td>RoomNo: </td><td>" & userContext.roomNo & "</td></tr>" & _
                                     "<tr><td>LastName: </td><td>" & userContext.guestName & "</td></tr>" & _
                                     "<tr><td>Mac Address: </td><td>" & userContext.machineId & "</td></tr>" & _
                                     "<tr><td>LoginTime: </td><td>" & Now() & "</td></tr>" & _
                                     "<tr><td>Plan: </td><td>" & objPlan.planName & "</td></tr>" & _
                                     "<tr><td>Plan Amount: </td><td>" & objPlan.planAmount & "</td></tr>" & _
                                     "<tr><td>Duration: </td><td>" & objPlan.planTime & "</td></tr>" & _
                                     "<tr><td>User Type: </td><td> Room </td></tr>" & _
                                     "<tr><td>PMS Result: </td><td>" & userContext.item("pmsrcode") & "</td></tr>" & _
                                     "<tr><td>PMS Message: </td><td>" & userContext.item("pmsrmessage") & "</td></tr>" & _
                                     "<tr><td>User Requested Url: </td><td>" & userContext.requestedPage & "</td></tr></table>"
                Subject = "Night Audit--Login Successfully, Bill Pending: " & Hotelname & " : " & userContext.roomNo
                Mtype = MailTypes.Login

            Case ErrTypes.FB
                'Feedback()
                Html_str = Html_str & "<table  border=1 align=center >" & _
                                     "<tr bgcolor=#00CCFF><td colspan=2>Information Message -- " & Hotelname & "</td></tr>" & _
                                     "<tr><td colspan=2>Feedback : Feedback from Guest</td></tr>" & _
                                     "<tr><td>Username: </td><td>" & userContext.roomNo & "</td></tr>" & _
                                     "<tr><td>Password: </td><td>" & userContext.guestName & "</td></tr>" & _
                                     "<tr><td>Mac Address: </td><td>" & userContext.machineId & "</td></tr>" & _
                                     "<tr><td>Feedback Time: </td><td>" & Now() & "</td></tr>" & _
                                     "<tr><td>Internet Service </td><td>" & userContext.item("inetservice") & "</td></tr>" & _
                                     "<tr><td>VPN</td><td>" & userContext.item("vpn") & "</td></tr>" & _
                                     "<tr><td colspan=2>Suggestions</td> </tr>" & _
                                      "<tr><td colspan=2>" & userContext.item("suggestion") & "</td></tr></table></body></html>"
                Subject = "Feedback:Feedback from Guest: " & Hotelname & " : " & userContext.roomNo
                Mtype = MailTypes.Login

            Case ErrTypes.NaANF
                '    During Night Audit Login And Added in Nomadix Failure
                '    Html_str = Html_str & "<table  border='1' align='center' >" & _
                '                         "<tr bgcolor=#00CCFF><td colspan='2'>Information Message -- " & Hotelname & "</td></tr>" & _
                '                         "<tr><td colspan='2'>Night Audit--Login Successfully, but bill posting is Pending</td></tr>" & _
                '                         "<tr><td>Username: </td><td>" & Uid & "</td></tr>" & _
                '                         "<tr><td>Password: </td><td>" & Pwd & "</td></tr>" & _
                '                         "<tr><td>Mac Address: </td><td>" & Mac & "</td></tr>" & _
                '                         "<tr><td>Plan: </td><td>" & Planname & "</td></tr>" & _
                '                         "<tr><td>Plan Amount: </td><td>" & PlanAmount & "</td></tr>" & _
                '                         "<tr><td>Duration: </td><td>" & Duration & "</td></tr>" & _
                '                         "<tr><td>User Type: </td><td> " & UsrTyp & " </td></tr>" & _
                '                         "<tr><td>Login Failure: </td><td>" & Now() & "</td></tr>" & _
                '                         "<tr><td>User Requested Url: </td><td>" & Url & "</td></tr></table>"
                '    Subject = "Night Audit--Login, Not Added in Nomadix : " & Hotelname & " : " & Uid
                '    Mtype = MailTypes.Login

                'Case ErrTypes.NaBPS
                '    'During Night Audit Login And Added in Nomadix Failure
                '    Html_str = Html_str & "<table  border='1' align='center' >" & _
                '                         "<tr bgcolor=#00CCFF><td colspan='2'>Information Message -- " & Hotelname & "</td></tr>" & _
                '                         "<tr><td colspan='2'>Night Audit--Bill Posted Successfully</td></tr>" & _
                '                         "<tr><td>Username: </td><td>" & Uid & "</td></tr>" & _
                '                         "<tr><td>Password: </td><td>" & Pwd & "</td></tr>" & _
                '                         "<tr><td>Mac Address: </td><td>" & Mac & "</td></tr>" & _
                '                         "<tr><td>Plan: </td><td>" & Planname & "</td></tr>" & _
                '                         "<tr><td>Plan Amount: </td><td>" & PlanAmount & "</td></tr>" & _
                '                         "<tr><td>Duration: </td><td>" & Duration & "</td></tr>" & _
                '                         "<tr><td>User Type: </td><td> " & UsrTyp & " </td></tr>" & _
                '                         "<tr><td>Login Time: </td><td>" & OtherMsg & "</td></tr>" & _
                '                         "<tr><td>Bill Posted: </td><td>" & Now() & "</td></tr>" & _
                '                         "<tr><td>User Requested Url: </td><td>" & Url & "</td></tr></table>"
                '    Subject = "Night Audit -- Bill Posted Successfully : " & Hotelname & " : " & Uid
                '    Mtype = MailTypes.Login

                'Case ErrTypes.NaBF
                '    'During Night Audit Login And Added in Nomadix Failure
                '    Html_str = Html_str & "<table  border='1' align='center' >" & _
                '                         "<tr bgcolor=#00CCFF><td colspan='2'>Information Message -- " & Hotelname & "</td></tr>" & _
                '                         "<tr><td colspan='2'>Night Audit--Bill Posting Unsuccessful, RoomNo / LastName incorrect, Deleted the Following MAC address from Nomadix</td></tr>" & _
                '                         "<tr><td>Username: </td><td>" & Uid & "</td></tr>" & _
                '                         "<tr><td>Password: </td><td>" & Pwd & "</td></tr>" & _
                '                         "<tr><td>Mac Address: </td><td>" & Mac & "</td></tr>" & _
                '                         "<tr><td>Plan: </td><td>" & Planname & "</td></tr>" & _
                '                         "<tr><td>Plan Amount: </td><td>" & PlanAmount & "</td></tr>" & _
                '                         "<tr><td>Duration: </td><td>" & Duration & "</td></tr>" & _
                '                         "<tr><td>User Type: </td><td> " & UsrTyp & " </td></tr>" & _
                '                         "<tr><td>Login Time: </td><td>" & OtherMsg & "</td></tr>" & _
                '                         "<tr><td>Bill Failure: </td><td>" & Now() & "</td></tr>" & _
                '                         "<tr><td>User Requested Url: </td><td>" & Url & "</td></tr></table>"
                '    Subject = "Night Audit -- Bill Posting Unsuccessfull : " & Hotelname & " : " & Uid
                '    Mtype = MailTypes.Login

                '    Case ErrTypes.BcLANS
                '        'BC Login And Added in Nomadix Successfully
                '        Html_str = Html_str & "<table  border='1' align='center' >" & _
                '                             "<tr bgcolor=#00CCFF><td colspan='2'>Information Message -- " & Hotelname & "</td></tr>" & _
                '                             "<tr><td colspan='2'>BC Login Successful</td></tr>" & _
                '                             "<tr><td>Username: </td><td>" & Uid & "</td></tr>" & _
                '                             "<tr><td>Password: </td><td>" & Pwd & "</td></tr>" & _
                '                             "<tr><td>Mac Address: </td><td>" & Mac & "</td></tr>" & _
                '                             "<tr><td>User Type: </td><td> " & UsrTyp & " </td></tr>" & _
                '                             "<tr><td>Login Time: </td><td>" & OtherMsg & "</td></tr>" & _
                '                             "<tr><td>User Requested Url: </td><td>" & Url & "</td></tr></table>"
                '        Subject = "BC Login Successfull : " & Hotelname & " : " & Uid
                '        Mtype = MailTypes.Login

                '    Case ErrTypes.BcReLANS
                '        'BC ReLogin And Added in Nomadix Successfully
                '        Html_str = Html_str & "<table  border='1' align='center' >" & _
                '                             "<tr bgcolor=#00CCFF><td colspan='2'>Information Message -- " & Hotelname & "</td></tr>" & _
                '                             "<tr><td colspan='2'>BC Re-Login Successful</td></tr>" & _
                '                             "<tr><td>Username: </td><td>" & Uid & "</td></tr>" & _
                '                             "<tr><td>Password: </td><td>" & Pwd & "</td></tr>" & _
                '                             "<tr><td>Mac Address: </td><td>" & Mac & "</td></tr>" & _
                '                             "<tr><td>User Type: </td><td> " & UsrTyp & " </td></tr>" & _
                '                             "<tr><td>Login Time: </td><td>" & OtherMsg & "</td></tr>" & _
                '                             "<tr><td>User Requested Url: </td><td>" & Url & "</td></tr></table>"
                '        Subject = "BC Re-Login Successfull : " & Hotelname & " : " & Uid
                '        Mtype = MailTypes.Login

                '    Case ErrTypes.BcLF
                '        'BC ReLogin And Added in Nomadix Successfully
                '        Html_str = Html_str & "<table  border='1' align='center' >" & _
                '                             "<tr bgcolor=#00CCFF><td colspan='2'>Information Message -- " & Hotelname & "</td></tr>" & _
                '                             "<tr><td colspan='2'>BC Login Failure</td></tr>" & _
                '                             "<tr><td>Username: </td><td>" & Uid & "</td></tr>" & _
                '                             "<tr><td>Password: </td><td>" & Pwd & "</td></tr>" & _
                '                             "<tr><td>Mac Address: </td><td>" & Mac & "</td></tr>" & _
                '                             "<tr><td>User Type: </td><td> " & UsrTyp & " </td></tr>" & _
                '                             "<tr><td>Failure Time: </td><td>" & OtherMsg & "</td></tr>" & _
                '                             "<tr><td>User Requested Url: </td><td>" & Url & "</td></tr></table>"
                '        Subject = "BC Login Failure : " & Hotelname & " : " & Uid
                '        Mtype = MailTypes.Login

                '    Case ErrTypes.BcBPS
                '        'BC Bill Posted Successfully
                '        Html_str = Html_str & "<table  border='1' align='center' >" & _
                '                             "<tr bgcolor=#00CCFF><td colspan='2'>Information Message -- " & Hotelname & "</td></tr>" & _
                '                             "<tr><td colspan='2'>BC Bill Posted Successfully</td></tr>" & _
                '                             "<tr><td>Username: </td><td>" & Uid & "</td></tr>" & _
                '                             "<tr><td>Password: </td><td>" & Pwd & "</td></tr>" & _
                '                             "<tr><td>Mac Address: </td><td>" & Mac & "</td></tr>" & _
                '                             "<tr><td>User Type: </td><td> " & UsrTyp & " </td></tr>" & _
                '                             "<tr><td>Bill Posted Time: </td><td>" & OtherMsg & "</td></tr>" & _
                '                             "</table>"
                '        Subject = "BC Bill Posted Login Successfully : " & Hotelname & " : " & Uid
                '        Mtype = MailTypes.Login
        End Select
        Call Sendmail(Mtype, Subject, Html_str, userContext.roomNo)
    End Function

    Private Sub Sendmail(ByVal mailtype As Integer, ByVal Subject As String, ByVal Body As String, ByVal logIdentifier As String)

        Dim FromAddr, ToAddr(), CcAddr(), tmpaddr, errInfo As String

        Dim objSysConfig As New CSysConfig
        Dim ObjElog As LoggerService = LoggerService.gtInstance()

        Try
            FromAddr = objSysConfig.GetConfig("HlpDskID")
            ToAddr = objSysConfig.GetConfig("SF_ToAdd").Split(",")
            CcAddr = objSysConfig.GetConfig("SF_CcAdd").Split(",")

            If UCase(objSysConfig.GetConfig("EnableEMailService")) = "YES" Then

                Dim S_ToAddr, S_CcAddr As String

                S_ToAddr = objSysConfig.GetConfig("SF_ToAdd")
                S_CcAddr = objSysConfig.GetConfig("SF_CcAdd")

                Dim BCcAddr As String = objSysConfig.GetConfig("SF_BCcAdd")
                Dim TempBody As String = "<html><body>" & Body & "</body></html>"

                Dim objLogInOut As LogInOutService
                objLogInOut = LogInOutService.getInstance
                objLogInOut.MailAlertViaService(FromAddr, S_ToAddr, S_CcAddr, BCcAddr, Subject, TempBody)

            Else
                If UCase(objSysConfig.GetConfig("MailAlert")) = "TRUE" Then

                    Dim mailClient As SmtpClient = Nothing
                    mailClient = New SmtpClient()

                    mailClient.Host = objSysConfig.GetConfig("MailServer")

                    Dim mailBody As New MailMessage
                    For Each tmpaddr In ToAddr
                        tmpaddr = tmpaddr.Trim()
                        If tmpaddr = "" Then Continue For
                        mailBody.To.Add(tmpaddr)
                    Next
                    For Each tmpaddr In CcAddr
                        tmpaddr = tmpaddr.Trim()
                        If tmpaddr = "" Then Continue For
                        mailBody.CC.Add(tmpaddr)
                    Next
                    mailBody.From = New MailAddress(FromAddr)
                    mailBody.IsBodyHtml = True
                    mailBody.Subject = Subject
                    mailBody.Body = Body
                    mailClient.Send(mailBody)
                    mailBody.Dispose()
                Else
                    'ObjElog = LoggerService.gtInstance
                    'ObjElog.write2LogFile(logIdentifier, Now() & " ---- Mail Sent Status : MailAlert Diabled " & vbCrLf)
                End If
            End If

        Catch ex As Exception
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile(logIdentifier, ex)
        End Try

        'Imports System.Web.Mail from TOP
        'Dim FromAddr, ToAddr, CcAddr As String

        'Dim Mail As New MailMessage
        'Dim objSysConfig As New CSysConfig
        'Dim ObjElog As LoggerService

        'If UCase(objSysConfig.GetConfig("MailAlert")) = "TRUE" Then

        '    Select Case (mailtype)
        '        Case MailTypes.Login
        '            FromAddr = objSysConfig.GetConfig("HlpDskID")
        '            ToAddr = objSysConfig.GetConfig("SF_ToAdd")
        '            CcAddr = objSysConfig.GetConfig("SF_CcAdd")
        '        Case Else
        '            FromAddr = objSysConfig.GetConfig("HlpDskID")
        '            ToAddr = objSysConfig.GetConfig("SF_ToAdd")
        '            CcAddr = objSysConfig.GetConfig("SF_CcAdd")
        '    End Select


        '    Try
        '        SmtpMail.SmtpServer = objSysConfig.GetConfig("MailServer") 'Smtp Server ip or mail server name
        '        Mail.To = ToAddr ' To Address
        '        Mail.From = FromAddr ' From address
        '        Mail.Cc = CcAddr 'cc Address
        '        Mail.Subject = Subject ' message subject
        '        Mail.BodyFormat = MailFormat.Html 'Mail Format
        '        Mail.Body = "<html><body>" & Body & "</body></html>" 'Mail Body
        '        SmtpMail.Send(Mail) 'Send a Mail

        '        ObjElog = LoggerService.gtInstance
        '        ObjElog.write2LogFile(logIdentifier, Now() & " ---- Mail Sent Status : Success" & vbCrLf)

        '    Catch ex As Exception
        '        Dim errInfo As String

        '        ObjElog = LoggerService.gtInstance
        '        errInfo = "Error Message : " & ex.Message & vbCrLf & "Error Source : " & ex.Source & "  Sendmail()" & vbCrLf & "Error Description : " & ex.StackTrace & vbCrLf & "Error Date: " & Now & "  version 1.0 " & vbCrLf
        '        'check the InnerException
        '        While Not IsNothing(ex.InnerException)
        '            errInfo = errInfo & "-----The following InnerException reported: " + ex.InnerException.ToString() & vbCrLf
        '            ex = ex.InnerException
        '        End While
        '        ObjElog.write2LogFile(logIdentifier, errInfo)

        '    Finally
        '        Mail = Nothing
        '        objSysConfig = Nothing
        '    End Try
        'Else
        '    ObjElog = LoggerService.gtInstance
        '    ObjElog.write2LogFile(logIdentifier, Now() & " ---- Mail Sent Status : Mail Service Diabled" & vbCrLf)
        'End If
    End Sub
End Class
