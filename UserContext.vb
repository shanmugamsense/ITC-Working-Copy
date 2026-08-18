Imports System.IO
Imports System.Runtime.Serialization.Formatters.Binary
Imports System.Runtime.Serialization

Public Class UserContext
    Private UsrCrd As UserCredential
    Private ADUser As StructADCred
    Private selectedPlan As String
    Private MACAddress As String
    Private requestPage As String
    Private nasId As String
    Private vlan As String
    Private GatewayIP As String
    Private Others As New Hashtable
    Dim commonFun As PMSCommonFun
    Shared lck As New Object

    Public Sub New(ByVal usrcred As UserCredential, ByVal pmsType As PMSNAMES, ByVal pmsVer As String, ByVal planid As String, ByVal httpReq As HttpRequest)
        UsrCrd.usrId = usrcred.usrId
        UsrCrd.passwd = usrcred.passwd
        UsrCrd.addtionalPasswd = usrcred.addtionalPasswd
        UsrCrd.pmsType = pmsType
        UsrCrd.pmsVersion = pmsVer
        selectedPlan = planid
        MACAddress = httpReq.QueryString("MA")
        requestPage = httpReq.QueryString("OS")
        nasId = httpReq.QueryString("UI")
        GatewayIP = extractNasIP(httpReq)
    End Sub
    '------------------------- START ELINA ROOM AND COUPON USER Through Cookies -------------------
    Public Sub New(ByVal usrcred As UserCredential, ByVal pmsType As PMSNAMES, ByVal pmsVer As String, ByVal planid As String, ByVal test As String, ByVal httpReq As HttpRequest)
        UsrCrd.usrId = usrcred.usrId
        UsrCrd.passwd = usrcred.passwd
        UsrCrd.addtionalPasswd = usrcred.addtionalPasswd
        UsrCrd.pmsType = pmsType
        UsrCrd.pmsVersion = pmsVer
        selectedPlan = planid
        ' MACAddress = httpReq.QueryString("mac")
        'requestPage = httpReq.QueryString("userurl")
        commonFun = PMSCommonFun.getInstance
        Dim qs As String = httpReq.QueryString("encry")
        MACAddress = commonFun.DecrptQueryString("mac", qs)
        MACAddress = MACAddress.Replace("-", "")
        requestPage = commonFun.DecrptQueryString("userurl", qs)
    End Sub

    'This for Mi-Fi AP
    Public Sub New(ByVal usrcred As UserCredential, ByVal pmsType As PMSNAMES, ByVal pmsVer As String, ByVal planid As String, ByVal Opt1 As String, ByVal Opt2 As String, ByVal Opt3 As String, ByVal Opt4 As String, ByVal httpReq As HttpRequest)
        UsrCrd.usrId = usrcred.usrId
        UsrCrd.passwd = usrcred.passwd
        UsrCrd.addtionalPasswd = usrcred.addtionalPasswd
        UsrCrd.pmsType = pmsType
        UsrCrd.pmsVersion = pmsVer
        selectedPlan = planid
        commonFun = PMSCommonFun.getInstance
        Dim qs As String = httpReq.QueryString("encry")
        MACAddress = commonFun.DecrptQueryString("client_mac", qs)
        MACAddress = MACAddress.Replace(":", "")
        requestPage = commonFun.DecrptQueryString("userurl", qs)
    End Sub
    '------------------------- START Encryption ROOM AND COUPON USER Through Cookies -------------------
    Public Sub New(ByVal usrcred As UserCredential, ByVal pmsType As PMSNAMES, ByVal pmsVer As String, ByVal planid As String, ByVal Opt1 As String, ByVal Opt2 As String, ByVal httpReq As HttpRequest)
        UsrCrd.usrId = usrcred.usrId
        UsrCrd.passwd = usrcred.passwd
        UsrCrd.addtionalPasswd = usrcred.addtionalPasswd
        UsrCrd.pmsType = pmsType
        UsrCrd.pmsVersion = pmsVer
        selectedPlan = planid
        'MACAddress = httpReq.QueryString("MA")
        'requestPage = httpReq.QueryString("OS")
        'nasId = httpReq.QueryString("UI")

        '--------- START get the original value for Encrpted url--------------
        commonFun = PMSCommonFun.getInstance
        Dim qs As String = httpReq.QueryString("encry")
        MACAddress = commonFun.DecrptQueryString("MA", qs)
        requestPage = commonFun.DecrptQueryString("OS", qs)
        nasId = commonFun.DecrptQueryString("UI", qs)
        vlan = commonFun.DecrptQueryString("RN", qs)
        '--------- END get the original value  for Encrpted url--------------

    End Sub

    Public Sub New(ByVal uId As String, ByVal pwd As String, ByVal pmsType As PMSNAMES, ByVal pmsVer As String, ByVal Opt1 As String, ByVal Opt2 As String, ByVal Opt3 As String, ByVal Opt4 As String, ByVal httpReq As HttpRequest)
        UsrCrd.usrId = uId
        UsrCrd.passwd = pwd
        UsrCrd.pmsType = pmsType
        UsrCrd.pmsVersion = pmsVer
        selectedPlan = -1
        '--------- START get the original value for Encrpted url--------------
        commonFun = PMSCommonFun.getInstance
        Dim qs As String = httpReq.QueryString("encry")
        MACAddress = commonFun.DecrptQueryString("MA", qs)
        requestPage = commonFun.DecrptQueryString("OS", qs)
        nasId = commonFun.DecrptQueryString("UI", qs)
        vlan = commonFun.DecrptQueryString("RN", qs)
        '--------- END get the original value  for Encrpted url--------------
    End Sub

    Public Sub New(ByVal uId As String, ByVal pwd As String, ByVal pmsType As PMSNAMES, ByVal pmsVer As String, ByVal httpReq As HttpRequest)
        UsrCrd.usrId = uId
        UsrCrd.passwd = pwd
        UsrCrd.pmsType = pmsType
        UsrCrd.pmsVersion = pmsVer
        selectedPlan = -1
        MACAddress = httpReq.QueryString("MA")
        requestPage = httpReq.QueryString("OS")
        nasId = httpReq.QueryString("UI")
        GatewayIP = extractNasIP(httpReq)
    End Sub

    Public Sub New(ByVal uId As String, ByVal pwd As String, ByVal httpReq As HttpRequest)
        UsrCrd.usrId = uId
        UsrCrd.passwd = pwd
        selectedPlan = -1
        MACAddress = httpReq.QueryString("MA")
        requestPage = httpReq.QueryString("OS")
        nasId = httpReq.QueryString("UI")
    End Sub

    Public Sub New(ByVal uId As String, ByVal pwd As String, ByVal planId As String, ByVal httpReq As HttpRequest)
        UsrCrd.usrId = uId
        UsrCrd.passwd = pwd
        selectedPlan = planId
        MACAddress = httpReq.QueryString("MA")
        requestPage = httpReq.QueryString("OS")
        nasId = httpReq.QueryString("UI")
    End Sub

    Public Sub New(ByVal uId As String, ByVal pwd As String, ByVal planId As String, ByVal pmsType As PMSNAMES, ByVal pmsVer As String, ByVal httpReq As HttpRequest)
        UsrCrd.usrId = uId
        UsrCrd.passwd = pwd
        UsrCrd.pmsType = pmsType
        UsrCrd.pmsVersion = pmsVer
        selectedPlan = planId
        MACAddress = httpReq.QueryString("MA")
        requestPage = httpReq.QueryString("OS")
        nasId = httpReq.QueryString("UI")
    End Sub

    Public Sub New(ByVal uId As String, ByVal pwd As String, ByVal addPwd As String, ByVal planId As String, ByVal pmsType As PMSNAMES, ByVal pmsVer As String, ByVal httpReq As HttpRequest)
        UsrCrd.usrId = uId
        UsrCrd.passwd = pwd
        UsrCrd.addtionalPasswd = Replace(addPwd, "'", "")
        UsrCrd.pmsType = pmsType
        UsrCrd.pmsVersion = pmsVer
        selectedPlan = planId
        MACAddress = httpReq.QueryString("MA")
        requestPage = httpReq.QueryString("OS")
        nasId = httpReq.QueryString("UI")
    End Sub

    Public Sub New(ByVal uId As String, ByVal pwd As String, ByVal addPwd As String, ByVal planId As String, ByVal pmsType As PMSNAMES, ByVal pmsVer As String, ByVal opt1 As String, ByVal opt2 As String, ByVal opt3 As String, ByVal httpReq As HttpRequest)
        UsrCrd.usrId = uId
        UsrCrd.passwd = pwd
        UsrCrd.addtionalPasswd = Replace(addPwd, "'", "")
        UsrCrd.pmsType = pmsType
        UsrCrd.pmsVersion = pmsVer
        selectedPlan = planId
        'MACAddress = httpReq.QueryString("MA")
        'requestPage = httpReq.QueryString("OS")
        'nasId = httpReq.QueryString("UI")
        '--------- START get the original value for Encryption --------------
        commonFun = PMSCommonFun.getInstance
        Dim qs As String = httpReq.QueryString("encry")
        MACAddress = commonFun.DecrptQueryString("MA", qs)
        requestPage = commonFun.DecrptQueryString("OS", qs)
        nasId = commonFun.DecrptQueryString("UI", qs)
        vlan = commonFun.DecrptQueryString("RN", qs)
        '--------- END get the original value for Encryption --------------
    End Sub

    Public Sub New(ByVal uId As String, ByVal pwd As String, ByVal planId As String, ByVal pmsType As PMSNAMES, ByVal pmsVer As String, ByVal optional1 As String, ByVal optional2 As String, ByVal httpReq As HttpRequest)
        UsrCrd.usrId = uId
        UsrCrd.passwd = pwd
        UsrCrd.pmsType = pmsType
        UsrCrd.pmsVersion = pmsVer
        selectedPlan = planId
        '--------- START get the original value for Encryption --------------
        commonFun = PMSCommonFun.getInstance
        Dim qs As String = httpReq.QueryString("encry")
        MACAddress = commonFun.DecrptQueryString("MA", qs)
        requestPage = commonFun.DecrptQueryString("OS", qs)
        nasId = commonFun.DecrptQueryString("UI", qs)
        vlan = commonFun.DecrptQueryString("RN", qs)
        '--------- END get the original value for Encryption --------------
    End Sub
    '------------------------- START ELINA ROOM USER -------------------
    Public Sub New(ByVal uId As String, ByVal pwd As String, ByVal addPwd As String, ByVal planId As String, ByVal pmsType As PMSNAMES, ByVal pmsVer As String, ByVal MAC As String, ByVal reqPage As String)
        UsrCrd.usrId = uId
        UsrCrd.passwd = pwd
        UsrCrd.addtionalPasswd = Replace(addPwd, "'", "")
        UsrCrd.pmsType = pmsType
        UsrCrd.pmsVersion = pmsVer
        selectedPlan = planId
        MACAddress = MAC
        MACAddress = MACAddress.Replace("-", "")
        MACAddress = MACAddress.Replace(":", "")
        requestPage = reqPage
    End Sub
    '------------------------- START ELINA COUPON USER -------------------
    Public Sub New(ByVal uId As String, ByVal pwd As String, ByVal planId As String, ByVal pmsType As PMSNAMES, ByVal pmsVer As String, ByVal MAC As String, ByVal reqPage As String)
        UsrCrd.usrId = uId
        UsrCrd.passwd = pwd
        UsrCrd.pmsType = pmsType
        UsrCrd.pmsVersion = pmsVer
        selectedPlan = planId
        MACAddress = MAC
        MACAddress = MACAddress.Replace("-", "")
        MACAddress = MACAddress.Replace(":", "")
        requestPage = reqPage
    End Sub
    '------------------------- END ELINA COUPON USER ------------------
    Public Sub New(ByVal uId As String, ByVal pwd As String, ByVal addPwd As String, ByVal planId As String, ByVal httpReq As HttpRequest)
        UsrCrd.usrId = uId
        UsrCrd.passwd = pwd
        UsrCrd.addtionalPasswd = Replace(addPwd, "'", "")
        selectedPlan = planId
        MACAddress = httpReq.QueryString("MA")
        requestPage = httpReq.QueryString("OS")
        nasId = httpReq.QueryString("UI")
    End Sub

    Public Sub New(ByVal uId As String, ByVal pwd As String, ByVal pmsType As PMSNAMES, ByVal pmsVer As String, ByVal nomadixip As String, ByVal Mac As String)
        UsrCrd.usrId = uId
        UsrCrd.passwd = pwd
        UsrCrd.pmsType = pmsType
        UsrCrd.pmsVersion = pmsVer
        GatewayIP = nomadixip
        MACAddress = Mac
    End Sub

    Public Sub New(ByVal uId As String, ByVal MAC As String)
        UsrCrd.usrId = uId
        MACAddress = MAC
    End Sub

    Public Sub New(ByVal uId As String, ByVal MAC As String, ByVal regcode As String)
        UsrCrd.usrId = uId
        MACAddress = MAC
        UsrCrd.addtionalPasswd = regcode
    End Sub

    Public Sub New(ByVal uId As String, ByVal MAC As String, ByVal regcode As String, ByVal lastname As String)
        UsrCrd.usrId = uId
        MACAddress = MAC
        UsrCrd.passwd = lastname
    End Sub

    Public Sub New(ByVal pmsType As PMSNAMES, ByVal pmsVer As String)
        UsrCrd.pmsType = pmsType
        UsrCrd.pmsVersion = pmsVer
    End Sub

    'Set and Read usrId Variable Start
    ReadOnly Property userId() As String
        Get
            Return UsrCrd.usrId
        End Get
    End Property

    ReadOnly Property roomNo() As String
        Get
            Return UsrCrd.usrId
        End Get
    End Property
    'Set and Read usrId Variable End

    'Set and Read Passwd Variable Start
    ReadOnly Property password() As String
        Get
            Return UsrCrd.passwd
        End Get
    End Property

    ReadOnly Property guestName() As String
        Get
            Return UsrCrd.passwd
        End Get
    End Property
    'Set and Read Passwd Variable End

    ReadOnly Property regCode() As String
        Get
            Return UsrCrd.addtionalPasswd
        End Get
    End Property

    Property selectedPlanId() As String
        Get
            Return selectedPlan
        End Get
        Set(ByVal Value As String)
            selectedPlan = Value
        End Set
    End Property

    'ReadOnly Property selectedPlanId2() As String
    '    Get
    '        Return selectedPlan
    '    End Get
    'End Property

    ReadOnly Property machineId() As String
        Get
            Return MACAddress
        End Get
    End Property

    ReadOnly Property requestedPage() As String
        Get
            Return requestPage
        End Get
    End Property

    ReadOnly Property nomadixId() As String
        Get
            Return nasId
        End Get
    End Property

    ReadOnly Property vlanid() As String
        Get
            Return vlan
        End Get
    End Property

    ReadOnly Property NomadixIP() As String
        Get
            Return GatewayIP
        End Get
    End Property

    ReadOnly Property pmsType() As PMSNAMES
        Get
            Return UsrCrd.pmsType
        End Get
    End Property

    ReadOnly Property pmsVersion() As String
        Get
            Return UsrCrd.pmsVersion
        End Get
    End Property

    ReadOnly Property ADUserID() As String
        Get
            Return ADUser.ADuserid
        End Get
    End Property

    ReadOnly Property ADPassword() As String
        Get
            Return ADUser.ADuserid
        End Get
    End Property

    Property item(ByVal strKey As String)
        Get
            Return Others.Item(strKey)
        End Get
        Set(ByVal Value)
            If Others.ContainsKey(strKey) Then
                Others.Item(strKey) = Value
            Else
                Others.Add(strKey, Value)
            End If
        End Set
    End Property

    Private Function extractNasIP(ByVal qryString As HttpRequest) As String
        Dim url, IP As String
        Dim urlary() As String


        url = qryString.QueryString("UURL")

        If Trim(url) = "" Then
            url = qryString.QueryString("UIP")
            IP = Trim(url)

        Else
            urlary = url.Split("/")
            IP = Trim(urlary(2).Split(":")(0))

        End If

        If IP = "" Then Throw New Exception("Gateway IP is Missing")

        Return IP
    End Function

    Public Function Serialize(ByVal logid As String) As Boolean

        If logid = "" Or logid = Nothing Then
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("LoginFlow", vbCrLf & Now() & " -- Logid is EMPTY" & vbCrLf)
            Return False
        End If


        ' Create a hashtable of values that will eventually be serialized.

        Dim UsrCred As New Hashtable

        ' To serialize the hashtable (and its key/value pairs),  
        ' you must first open a stream for writing. 
        ' In this case, use a file stream.
        'Dim fs As New FileStream("E:\kannan\DataFile.dat", FileMode.Create)

        Dim fs As FileStream = Nothing
        SyncLock lck
            Try

                Dim strPath As String = System.AppDomain.CurrentDomain.BaseDirectory()

                If Not Directory.Exists(strPath & "log\Session") Then
                    Dim ds As DirectoryInfo = Directory.CreateDirectory(strPath & "log\Session")
                End If

                strPath = strPath & "log\Session\" & logid & ".dat"
                fs = New FileStream(strPath, FileMode.Create)

                ' Construct a BinaryFormatter and use it to serialize the data to the stream.
                Dim formatter As New BinaryFormatter

                UsrCred.Add("grcid", Others.Item("grcid"))

                If machineId = "" Then
                    UsrCred.Add("machineId", Others.Item("machineId"))
                Else
                    UsrCred.Add("machineId", machineId)
                End If
                If requestedPage = "" Then
                    UsrCred.Add("requestedPage", Others.Item("requestedPage"))
                Else
                    UsrCred.Add("requestedPage", requestedPage)
                End If

                UsrCred.Add("vlanid", vlan)
                UsrCred.Add("roomNo", roomNo)
                UsrCred.Add("guestname", guestName)
                UsrCred.Add("regcode", regCode)
                UsrCred.Add("selectedPlanId", selectedPlanId)

                UsrCred.Add("serviceaccess", Others.Item("serviceaccess"))
                UsrCred.Add("logintime", Others.Item("logintime"))
                UsrCred.Add("accessgrant", Others.Item("accessgrant"))
                UsrCred.Add("expirytime", Others.Item("expirytime"))
                UsrCred.Add("lastlogintime", Others.Item("lastlogintime"))
                UsrCred.Add("planid", Others.Item("planid"))

                UsrCred.Add("usertype", Others.Item("usertype"))
                UsrCred.Add("freeaccess", Others.Item("freeaccess"))
                UsrCred.Add("coupontype", Others.Item("coupontype"))
                UsrCred.Add("remainingtime", Others.Item("remainingtime"))

                UsrCred.Add("upgrade", Others.Item("upgrade"))
                UsrCred.Add("allowfree", Others.Item("allowfree"))

                UsrCred.Add("ticlevel", Others.Item("ticlevel"))
                UsrCred.Add("tictype", Others.Item("tictype"))
                UsrCred.Add("ticno", Others.Item("ticno"))

                UsrCred.Add("errorcode", Others.Item("errorcode"))
                UsrCred.Add("errormsg", Others.Item("errormsg"))
                UsrCred.Add("guestposition", Others.Item("guestposition"))

                UsrCred.Add("loginby", Others.Item("loginby"))
                UsrCred.Add("firstname", Others.Item("firstname"))
                UsrCred.Add("foliono", Others.Item("foliono"))
                UsrCred.Add("reservationno", Others.Item("reservationno"))

                UsrCred.Add("temproomno", Others.Item("temproomno")) 'Room Number added in CouponLogin Page

                UsrCred.Add("devreachmsg", Others.Item("devreachmsg")) 'For take decision, let go for new login
                UsrCred.Add("tempdevreachmsg", Others.Item("tempdevreachmsg")) 'For take decision, let go for secure new login

                UsrCred.Add("nasid", Others.Item("nasid")) 'FOR ADS, VLANID
                UsrCred.Add("mobno", Others.Item("mobno"))
                UsrCred.Add("loginbycookie", Others.Item("loginbycookie"))
                UsrCred.Add("extradevofday", Others.Item("extradevofday"))
                UsrCred.Add("cookiemac", Others.Item("cookiemac"))
                UsrCred.Add("billid", Others.Item("billid"))
                UsrCred.Add("logunorpwd", Others.Item("logunorpwd"))
                UsrCred.Add("loginfrom", Others.Item("loginfrom"))
                UsrCred.Add("loginfrompage", Others.Item("loginfrompage"))
                UsrCred.Add("devicetype", Others.Item("devicetype"))
                UsrCred.Add("easylogin", Others.Item("easylogin"))
                UsrCred.Add("sessionid", Others.Item("sessionid"))
                UsrCred.Add("noofdays", Others.Item("noofdays"))
                UsrCred.Add("compcode", Others.Item("compcode"))

                UsrCred.Add("mobos", Others.Item("mobos"))
                UsrCred.Add("mobver", Others.Item("mobver"))
                UsrCred.Add("ua", Others.Item("ua"))

                UsrCred.Add("dob", Others.Item("dob"))
                UsrCred.Add("isasrapiauth", Others.Item("isasrapiauth"))

                UsrCred.Add("payselectplanid", Others.Item("payselectplanid"))
                UsrCred.Add("gatewayip", Others.Item("gatewayip"))

                formatter.Serialize(fs, UsrCred)
                Return True
            Catch ex As Exception
                '--------------------------- START Write exception log ------------
                Dim ObjElog As LoggerService
                ObjElog = LoggerService.gtInstance
                ObjElog.writeExceptionLogFile("Serialize-Ex", ex)
                '--------------------------- END Write exception log ------------
                Return False
            Finally
                If Not IsNothing(fs) Then
                    fs.Close()
                End If
            End Try

        End SyncLock

    End Function

    Public Function DeSerialize(ByVal logid As String) As Hashtable

        If logid = "" Or logid = Nothing Then Return Nothing

        Dim UsrCred As Hashtable = Nothing

        'Open the file containing the data that you want to deserialize.
        'Dim fs As New FileStream("E:\microsense\web\MPLChennai\TIC_Coupon\Log\DataFile.dat", FileMode.Open)

        Dim fs As FileStream = Nothing
        SyncLock lck
            Try

                Dim strPath As String = System.AppDomain.CurrentDomain.BaseDirectory()
                strPath = strPath & "\log\Session\" & logid & ".dat"

                If File.Exists(strPath) Then
                    fs = New FileStream(strPath, FileMode.Open)

                    Dim formatter As New BinaryFormatter

                    ' Deserialize the hashtable from the file and 
                    ' assign the reference to the local variable.
                    UsrCred = DirectCast(formatter.Deserialize(fs), Hashtable)

                    Return UsrCred
                Else
                    Return Nothing
                End If
             
            Catch ex As Exception
                ' Response.Write("Failed to deserialize. Reason: " & ex.Message)
                '--------------------------- START Write exception log ------------
                Dim ObjElog As LoggerService
                ObjElog = LoggerService.gtInstance
                ObjElog.writeExceptionLogFile("DeSerialize-Ex", ex)
                '--------------------------- END Write exception log ------------
                Return Nothing
            Finally
                If Not IsNothing(fs) Then
                    fs.Close()
                End If
            End Try
        End SyncLock

    End Function

End Class

Public Structure UserCredential
    Dim usrId As String
    Dim passwd As String
    Dim addtionalPasswd As String
    Dim pmsType As PMSNAMES
    Dim pmsVersion As String
End Structure

Public Structure StructADCred
    Dim ADuserid As String
    Dim ADpassword As String
End Structure

Public Structure ADCCredential
    Dim MACAddress As String
    Dim Vlanid As String
End Structure

Public Structure StructBytes
    Dim BytesUp As String
    Dim BytesDown As String
End Structure

Structure gwReponse
    Dim errorMsg, ErrorDesc As String
End Structure
Public Structure structLogdetail
    Dim ClientIP As String
    Dim LoginMac As String
End Structure

Public Enum PMSNAMES
    CLS
    IDS
    FIDELIO
    OPERA
    AMADEUS
    BRILLIANT
    WINHMS
    ELINA
    FIAS
    ADS
    MOBILEAPP
    UNKNOWN
End Enum


