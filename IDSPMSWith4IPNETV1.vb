Imports System.Data.Odbc
Imports TekRadiusV1

Public Class IDSPMSWith4IPNETV1
    Implements IPMSService


    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin

        Dim objLogInOut As LogInOutService
        Dim ObjPlan As New CPlan
        Dim objMail As MailService
        '''''***Text log file creation objects
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance
        '''''***End Text log file creation objects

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

        Dim TotalUsers As String = objSysConfig.GetConfig("TotalConcurUsers")

        Try
            If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"

            If DoAuthentication(userContext) Then

                '-- START insert userid and password to users table ---- "MSSQL Table"
                '-- Which belongs to TekRadius
                Dim userName, userpassword As String
                Dim occurence As Integer
                Dim obj_tekRadius As TekRadius
                Dim planValidity, accessTime As Long
                Dim Bandwidth As Integer
                ''--Instance creation for Tekradius database service
                obj_tekRadius = TekRadius.getInstance
                ''-- End Instance creation for Tekradius database service

                userName = userContext.userId & "_" & userContext.regCode & "_" & Now.ToString("ddMMHHmmss")
                userpassword = userContext.regCode '& userContext.guestName

                occurence = obj_tekRadius.Check_user(userName)

                ObjPlan.getPlaninfo(userContext.selectedPlanId)

                accessTime = ObjPlan.planTime
                planValidity = ObjPlan.planValidity
                Bandwidth = ObjPlan.planBWDN

                If occurence < 1 Then

                    Dim IsEnableBandwidth As String = Trim(objSysConfig.GetConfig("IsEnableBandwidth"))

                    If UCase(IsEnableBandwidth) = "YES" Then
                        obj_tekRadius.adduser(userName, userpassword, accessTime, planValidity, TotalUsers, Bandwidth)
                    Else
                        obj_tekRadius.adduser(userName, userpassword, accessTime, planValidity, TotalUsers)
                    End If

                    userContext.item("Tekradiusuname") = userName ''userName
                    userContext.item("TekradiusPassword") = userpassword ''"test"
                    ' ObjElog.write2LogFile(userContext.item("Tekradiusuname"), Now() & " -- Radius" & vbCrLf _
                    ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Radius" & vbCrLf _
                                                & "-------------------- Radius Username: " & userName & vbCrLf _
                                                & "-------------------- Radius Password: " & userpassword & vbCrLf _
                                                & "-------------------- Bandwidth      : " & Bandwidth & vbCrLf _
                                                & "-------------------- Successfully inserted" & vbCrLf)
                Else
                    userContext.item("Tekradiusuname") = userName ''userName
                    userContext.item("TekradiusPassword") = userpassword ''"test"
                    ' ObjElog.write2LogFile(userContext.item("Tekradiusuname"), Now() & " -- Radius Already Existing" & vbCrLf _
                    ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Radius Already Existing" & vbCrLf _
                                                & "-------------------- Radius Username: " & userName & vbCrLf _
                                                & "-------------------- Radius Password: " & userpassword & vbCrLf)
                End If
                ''''''''''Here I have to conform user name success fully inserted or not
                Return "Success"
                '''''''''''''''''''''''''''''''''''''End HSG200
            Else
                Dim tmsg As String = "INVALID CREDENTIAL"

                objLogInOut = LogInOutService.getInstance
                objLogInOut.loginfail(userContext, tmsg)

                Dim mailserviceenable As String = objSysConfig.GetConfig("MailServiceEnable")

                If UCase(mailserviceenable) = "YES" Then
                    objMail = MailService.getInstance
                    objMail.SendAdminMail(userContext, ErrTypes.RREGLF)
                End If

                Return tmsg

            End If
        Catch ex As Exception
            ObjElog.writeExceptionLogFile("AAA", ex)
            Return "Dear Guest!There is some technical problem,Kindly report to admin!"
        End Try

    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin

        Dim objGuest As GuestService
        Dim accessTime As Long
        Dim objPlan As New CPlan

        userContext.item("serviceaccess") = SERVICETYPE.CHARGED

        If userContext.item("accessgrant") Is Nothing Then
            objPlan.getPlaninfo(userContext.selectedPlanId)
            accessTime = objPlan.planTime
        Else
            If userContext.item("accessgrant") Then
                accessTime = userContext.item("remainingtime")
            Else
                accessTime = userContext.item("remainingtime")
            End If
        End If


        '---------------- START Get UserId and password for re-login  ----
        objGuest = GuestService.getInstance
        objGuest.GetRadiusUsrIdAndPwd(userContext)
        '---------------- END Get UserId and password for re-login  ----

        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        Dim obj_tekRadius As TekRadius
        obj_tekRadius = TekRadius.getInstance
        Dim temp_username As String = userContext.item("Tekradiusuname")
        obj_tekRadius.UpdateUser(temp_username, accessTime)


        '  ObjElog.write2LogFile(userContext.item("Tekradiusuname"), Now() & " -- Radius" & vbCrLf _
        ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Radius" & vbCrLf _
                                    & "-------------------- Radius Username: " & userContext.item("Tekradiusuname") & vbCrLf _
                                    & "-------------------- Radius Password: " & userContext.item("TekradiusPassword") & vbCrLf _
                                    & "-------------------- Radius RemainingTime  : " & accessTime & vbCrLf _
                                    & "-------------------- Successfully Updated" & vbCrLf)

        Return "Success"
    End Function

    Private Function DoAuthentication(ByRef userCntxt As UserContext) As Boolean

        Dim sqlQuery As String

        Dim objSysconfig As New CSysConfig
        Dim objElog As LoggerService
        Dim objPlan As New CPlan
        Dim objDbase As DbaseService
        Dim RefResultset As Odbc.OdbcDataReader

        objElog = LoggerService.gtInstance

        objDbase = DbaseService.getInstance

        sqlQuery = "Select guestid,GuestName from guest where GuestRoomNo = '" & userCntxt.roomNo & "' and GuestRegCode = '" & userCntxt.regCode & "' and GuestStatus = 'A'"

        RefResultset = objDbase.querySelect(sqlQuery)

        If RefResultset.HasRows Then

            userCntxt.item("grcid") = RefResultset("GuestId")
            If Not IsDBNull(RefResultset("GuestName")) Then

                userCntxt.item("companycode") = RefResultset("GuestName")

                RefResultset.Close()

                FindDiscount(userCntxt)
            End If

            Return True
        Else
            Return False
        End If
    End Function

    Private Function FindDiscount(ByRef userCntxt As UserContext) As Boolean

        Dim sqlQuery As String

        Dim objSysconfig As New CSysConfig
        Dim objElog As LoggerService
        Dim objPlan As New CPlan
        Dim objDbase As DbaseService
        Dim RefResultset As Odbc.OdbcDataReader

        objElog = LoggerService.gtInstance

        objDbase = DbaseService.getInstance

        sqlQuery = "Select DiscountCompanyname, DiscountPercentage from Discount where DiscountCompanycode = '" & userCntxt.item("companycode") & "' and DiscountIsActive = 1"

        RefResultset = objDbase.querySelect(sqlQuery)

        If RefResultset.HasRows Then

            If Not IsDBNull(RefResultset("DiscountCompanyname")) Then
                userCntxt.item("compname") = RefResultset("DiscountCompanyname")
            End If

            If Not IsDBNull(RefResultset("DiscountPercentage")) Then
                userCntxt.item("compdiscount") = RefResultset("DiscountPercentage")

                ' ----------START If Complementary means, Access time 24 hour
                If userCntxt.item("compdiscount") = "100" Then

                    userCntxt.selectedPlanId = objSysconfig.GetConfig("Complementary")
                End If
                ' ----------END If Complementary means, Access time 24 hour

            End If


            Return True
        Else
            Return False
        End If
        RefResultset.Close()

    End Function

    Public Function reNew(ByRef userContext As UserContext) As String Implements IPMSService.reNew
        Return Nothing
    End Function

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



