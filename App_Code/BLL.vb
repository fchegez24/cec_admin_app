Imports System.Security.Cryptography
Imports Microsoft.VisualBasic
Imports System.Web.Mail
Imports System.Web
Imports System.Collections.Generic
Imports System.Data.SqlClient
Imports System.Data.OleDb
Imports System.Data.Odbc
Imports System.Drawing
Imports System.Drawing.Imaging
Imports System.Web.UI.UserControl
Imports Microsoft.ApplicationBlocks.Data
Imports System.Data.Common
Imports System.Web.SessionState.HttpSessionState
Imports System.Diagnostics
Imports System
Imports System.IO
Imports System.Text
Imports System.Net
Imports System.Net.Mail
Imports System.Threading
Imports Newtonsoft.Json

Public Class APP_BLL

    Public Shared EMAIL_PASSWORD As String = "f_27811324"
    Public Shared EMAIL_SOURCE As String = "admin@cecfacilities.com"

    'Public Shared EMAIL_HOST As String = "mail5009.site4now.net"
    'Public Shared EMAIL_PORT As Integer = 465
    'Public Shared issecure As Boolean = True

    Public Shared EMAIL_HOST As String = "mail.cecfacilities.com"
    Public Shared EMAIL_PORT As Integer = 25
    Public Shared issecure As Boolean = False

    Public Shared URL_Validation As String = "https://cec.signwytechnologies.com/v1/p4p/web/validation/"
    Public Shared URL_GenerateToken As String = "https://cec.signwytechnologies.com/v1/p4p/web/generatetoken/"
    Public Shared URL_EnrollOpay As String = "https://api.cec.com/v1/opay/createWallet/"
    Public Shared ApikeyAdm As String = "SoUrXu1w4z7C9FbIeKhNkQmTpVsYv2xA8D0GcJfLiOkRnUqWtZ"

#Region "ERROR LOG"
    Public Shared Sub WriteLogNoEmail(ByVal msg As String)
        If msg.ToString.Contains("Thread was being aborted") Then
            ''do nothing
        Else
            Dim context As HttpContext = HttpContext.Current
            Dim _path As String
            _path = "~/App_Logs\ErrorLog.txt"
            Dim path As String = context.Server.MapPath(_path)
            Dim writer As New System.IO.StreamWriter(path, True)
            writer.WriteLine(msg + " " + New APP_BLL().Get_Date() & " " & New APP_BLL().Get_Time())
            writer.Close()
        End If
    End Sub
    Public Shared Sub WriteLog(ByVal msg As String)
        If msg.ToString.Contains("Thread was being aborted") Then
            ''do nothing
        Else
            Dim context As HttpContext = HttpContext.Current
            Dim _path As String
            _path = "~/App_Logs\ErrorLog.txt"
            Dim path As String = context.Server.MapPath(_path)
            Dim writer As New System.IO.StreamWriter(path, True)
            writer.WriteLine(msg + " " + New APP_BLL().Get_Date() & " " & New APP_BLL().Get_Time())
            writer.Close()


            Dim ErrorDate, ErrorTime As String
            ErrorDate = Format(DateTime.Now, "dd-MMM-yyyy")
            ErrorTime = Format(DateTime.Now, "hh:mm:ss tt")
            Dim ThisEmailSubject As String = "Appcec Admin : New Error Occurred (" & ErrorDate & ", " & ErrorTime & ")"
            Dim ThisEmailBody As String = ""
            ThisEmailBody = ThisEmailBody & "Hello Admin, "
            ThisEmailBody = ThisEmailBody & "<br><br>"
            ThisEmailBody = ThisEmailBody & "The following error just occurred on the above App. <br><br>"
            ThisEmailBody = ThisEmailBody & "<b>Date : </b>" & ErrorDate & "<br>"
            ThisEmailBody = ThisEmailBody & "<b>Time : </b>" & ErrorTime & "<br><br>"
            ThisEmailBody = ThisEmailBody & msg
            ThisEmailBody = ThisEmailBody & "<br><br><br>Thanks."

            SEND_EMAIL(ThisEmailSubject, ThisEmailBody, "info@cec.com", "stephen.ocheme@cec.com", True)


        End If
    End Sub
#End Region
#Region "DATE GETTER"
    Public Function Get_Date() As String
        Return Format(DateTime.Now, "dd/MM/yyyy")
    End Function
#End Region
#Region "TIME GETTER"
    Public Function Get_Time() As String
        Return Format(DateAndTime.Now, "hh:mm:ss tt").ToUpper
    End Function
#End Region

    Public Shared Function GetCBNBankCode(ByVal BankName As String) As String
        Dim ReturnCode As String = ""

        'Code - Bank
        '023 - CITIBANK NIG LTD
        '101 - PROVIDUS BANK PLC
        '068 - STANDARD CHARTERED BANK NIGERIA LTD
        '100 - SUNTRUST BANK NIG LTD


        'Access Bank	ABP	044
        'Diamond Bank	DBL	063
        'EcoBank	EBN	050
        'FCMB	FCMB	214
        'Fidelity Bank	FBP	070
        'First Bank	FBN	011
        'GTBank	GTB	058
        'Heritage Bank	HEB	030
        'Jaiz Bank	JAB	301
        'Keystone Bank	PHB	082
        'Polaris Bank	SBN	076
        'Stanbic Bank	CBP	039
        'Sterling Bank	SBP	232
        'UBA	UBA	033
        'Union Bank	UBP	032
        'Unity Bank	UBN	215
        'Wema Bank	WEMA	035
        'Zenith Bank	ZIB	057 

        '===========================================

        'Access Bank	ABP	044
        'Diamond Bank	DBL	063
        'EcoBank	EBN	050
        'FCMB	FCMB	214
        'Fidelity Bank	FBP	070
        'First Bank	FBN	011
        'GTBank	GTB	058 

        If BankName = "Access Bank" Then
            ReturnCode = "044"

        ElseIf BankName = "Diamond Bank" Then
            ReturnCode = "063"

        ElseIf BankName = "EcoBank" Then
            ReturnCode = "050"

        ElseIf BankName = "FCMB" Then
            ReturnCode = "214"

        ElseIf BankName = "Fidelity Bank" Then
            ReturnCode = "070"

        ElseIf BankName = "First Bank" Then
            ReturnCode = "011"

        ElseIf BankName = "GTBank" Then
            ReturnCode = "058"

            'Heritage Bank	HEB	030
            'Jaiz Bank	JAB	301
            'Keystone Bank	PHB	082
            'Polaris Bank	SBN	076
            'Stanbic Bank	CBP	039
            'Sterling Bank	SBP	232
            'UBA	UBA	033

        ElseIf BankName = "Heritage Bank" Then
            ReturnCode = "030"

        ElseIf BankName = "Jaiz Bank" Then
            ReturnCode = "301"

        ElseIf BankName = "Keystone Bank" Then
            ReturnCode = "082"

        ElseIf BankName = "Polaris Bank" Then
            ReturnCode = "076"

        ElseIf BankName = "Stanbic Bank" Then
            ReturnCode = "039"

        ElseIf BankName = "Sterling Bank" Then
            ReturnCode = "232"

        ElseIf BankName = "UBA" Then
            ReturnCode = "033"


            'Union Bank	UBP	032
            'Unity Bank	UBN	215
            'Wema Bank	WEMA	035
            'Zenith Bank	ZIB	057
        ElseIf BankName = "Union Bank" Then
            ReturnCode = "032"

        ElseIf BankName = "Unity Bank" Then
            ReturnCode = "215"

        ElseIf BankName = "Wema Bank" Then
            ReturnCode = "035"

        ElseIf BankName = "Zenith Bank" Then
            ReturnCode = "057"





        Else
            ReturnCode = BankName
        End If

        Return ReturnCode


    End Function


    Public Shared Function EvalDate(ByVal Value) As String

        If Value Is String.Empty Then
            Return "-"
        ElseIf Value Is DBNull.Value Then
            Return "-"
        Else
            Return "<b>" & Format(CDate(Value), "dd-MMM-yyyy") & "</b>"
        End If


    End Function
    Public Shared Function EvalDateTime(ByVal Value) As String

        If Value Is String.Empty Then
            Return "-"
        ElseIf Value Is DBNull.Value Then
            Return "-"
        Else
            Return "<b>" & Format(CDate(Value), "dd MMM yyyy | hh:mm:tt") & "</b>"
        End If


    End Function
    Public Shared Function EvalAccountTypeClass(ByVal Value) As String

        If Value Is String.Empty Then
            Return "label label-info"
        ElseIf Value = "Customer" Then 'Customer
            Return "label label-warning"
        ElseIf Value = "Merchant" Then 'Merchant
            Return "label label-dangerred" 'dangerred info warning
        ElseIf Value = "3rd Party System" Then '3rd Party System
            Return "label label-info"
        Else
            Return "label label-info"
        End If
    End Function
    Public Shared Function EvalMeterType(ByVal Value) As String
        If Value Is String.Empty Then
            Return "label label-info"
        ElseIf Value Is DBNull.Value Then
            Return "label label-info"
        ElseIf LCase(Value) = "prepaid" Then
            Return "label label-prepaid"
        ElseIf LCase(Value) = "postpaid" Then
            Return "label label-postpaid"
        End If
    End Function
    Public Shared Function EvalInfoClass(ByVal Value) As String
        If Value Is String.Empty Then
            Return "label label-info"
        Else
            Return "label label-info"
        End If
    End Function
    Public Shared Function EvalWalletTransactionTypeClass(ByVal Value) As String

        If Value Is String.Empty Then
            Return "label label-info"
        ElseIf Value Is DBNull.Value Then
            Return "label label-info"
        ElseIf Value = "Credit" Then
            Return "label label-successful"
        ElseIf Value = "Debit" Then
            Return "label label-dangerred"
        Else
            Return "label label-info"
        End If
    End Function
    Public Shared Function EvalWalletTransactionTypeClass_OLD(ByVal Value) As String

        If Value Is String.Empty Then
            Return "label label-info"
        ElseIf Value Is DBNull.Value Then
            Return "label label-info"
        ElseIf Value = "Wallet Credit" Then
            Return "label label-successful"
        ElseIf Value = "Wallet Debit" Then
            Return "label label-dangerred"
        Else
            Return "label label-info"
        End If
    End Function
    Public Shared Function EvalSuccessFailedClass(ByVal Value As String) As String

        If Value Is String.Empty Then
            Return "label label-dangerred"
        ElseIf Value = "True" Then
            Return "label label-successful"
        ElseIf Value = "confirmed" Then
            Return "label label-successful"
        ElseIf Value = "False" Then
            Return "label label-dangerred"
        Else
            Return "label label-dangerred"
        End If
    End Function
    Public Shared Function EvalSuccessFailed(ByVal Value As String) As String

        If Value Is String.Empty Then
            Return "-"
        ElseIf Value = "True" Or Value = "confirmed" Or Value = "1" Then
            Return "&nbsp;Success&nbsp;"
        ElseIf Value = "False" Or Value = "0" Then
            Return "&nbsp;Failed&nbsp;"
        Else
            Return "&nbsp;" & Value & "&nbsp;"
        End If
    End Function
    Public Shared Function EvalEmpty(ByVal Value) As String

        If Value Is String.Empty Then
            Return "-"
        ElseIf Value Is DBNull.Value Then
            Return "-"
        Else
            Return Value
        End If
    End Function
    Public Shared Function EvalName(ByVal CustType, ByVal MechantName, ByVal Customername) As String

        If CustType = "Merchant" Then
            If MechantName Is String.Empty Then
                Return "-"
            ElseIf MechantName Is DBNull.Value Then
                Return "-"
            Else
                Return MechantName
            End If
        ElseIf CustType = "Customer" Then

            If Customername Is String.Empty Then
                Return "-"
            ElseIf Customername Is DBNull.Value Then
                Return "-"
            Else
                Return Customername
            End If
        End If
    End Function


    Public Shared Function LogNarration(ByVal Value) As String

        If Value Is String.Empty Then
            Return "-"
        ElseIf Value Is DBNull.Value Then
            Return "-"
        Else
            Return Value.Replace(";", "<br>")
        End If
    End Function
    Public Shared Function EvalMonth(ByVal Value) As String

        If Value Is String.Empty Then
            Return ""
        ElseIf Value Is DBNull.Value Then
            Return ""
        ElseIf Value = "1" Then
            Return "Jan"
        ElseIf Value = "2" Then
            Return "Feb"
        ElseIf Value = "3" Then
            Return "Mar"
        ElseIf Value = "4" Then
            Return "Apr"
        ElseIf Value = "5" Then
            Return "May"
        ElseIf Value = "6" Then
            Return "Jun"
        ElseIf Value = "7" Then
            Return "Jul"
        ElseIf Value = "8" Then
            Return "Aug"
        ElseIf Value = "9" Then
            Return "Sep"
        ElseIf Value = "10" Then
            Return "Oct"
        ElseIf Value = "11" Then
            Return "Nov"
        ElseIf Value = "12" Then
            Return "Dec"
        Else
            Return Value
        End If
    End Function

    Public Shared Function EvalMoney(ByVal Value) As String
        Dim newCulture As System.Globalization.CultureInfo = System.Threading.Thread.CurrentThread.CurrentCulture.Clone()

        ''newCulture.NumberFormat.CurrencySymbol = "(&#8358;) "
        'newCulture.NumberFormat.CurrencyDecimalDigits = 2
        'newCulture.NumberFormat.CurrencyDecimalSeparator = "."
        'newCulture.NumberFormat.CurrencyGroupSeparator = ","
        'System.Threading.Thread.CurrentThread.CurrentCulture = newCulture
        If Value Is String.Empty Then
            Return FormatNumber(0, 2)
        ElseIf Value Is DBNull.Value Then
            Return FormatNumber(0, 2)
        ElseIf Not IsNumeric(Value) Then
            Return FormatNumber(0, 2)
        Else
            Return "<b> " & FormatNumber(Value, 2) & " </b>"
        End If
    End Function

    Public Shared Function EvalLength(ByVal Value, ByVal Length) As String

        If Value Is String.Empty Then
            Return "-"
        Else
            If Len(Value) > Length Then
                Return Left(Value, Length - 2) & " .."
            Else
                Return Value
            End If
        End If

    End Function
    Public Shared Function EvalPadZero(ByVal Value As String) As String

        If Value Is String.Empty Then
            Return "-"
        Else
            If Len(Value) = 1 Then
                Return "00" & Value
            ElseIf Len(Value) = 2 Then
                Return "0" & Value
            Else
                Return Value
            End If
        End If

        Return Value

    End Function

    Public Shared Function ApplicationKey() As String

        Dim letters As Char() = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ1234567890".ToCharArray
        'Dim max As Integer = New Random().Next(6, 10)
        Dim max As Integer = New Random().Next(49, 49)
        Dim TheApplicationKey As String = ""
        Dim i As Integer
        For i = 0 To max
            TheApplicationKey = TheApplicationKey & letters(New Random(DateTime.Now.Millisecond + i).Next(0, 62))
        Next

        Return TheApplicationKey

    End Function
    Public Shared Function SendEmail_Emailer(ByVal FromEmail As String, ByVal ToEmail As String, ByVal TheSubject As String, ByVal TheEmailBody As String) As Boolean
        Try

            Return SEND_EMAIL(TheSubject, TheEmailBody, FromEmail, ToEmail, True)


        Catch ex As Exception

            APP_BLL.WriteLog(ex.Message + " :" + ex.StackTrace)
            Return False
        End Try

    End Function
    Public Shared Function RandomPIN() As String

        Dim letters As Char() = "1234567890".ToCharArray
        'Dim max As Integer = New Random().Next(6, 10)
        Dim max As Integer = New Random().Next(16, 16)
        Dim TheRandomPIN As String = ""
        Dim i As Integer
        For i = 0 To max
            TheRandomPIN = TheRandomPIN & letters(New Random(DateTime.Now.Millisecond + i).Next(0, 10))
        Next

        Return TheRandomPIN

    End Function
    Public Shared Function RandomPassword() As String

        Dim letters As Char() = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ1234567890".ToCharArray
        Dim max As Integer = New Random().Next(11, 11)
        Dim Password As String = ""
        Dim i As Integer
        For i = 0 To max
            Password = Password & letters(New Random(DateTime.Now.Millisecond + i).Next(0, 62))
        Next

        Return Password

    End Function

    Public Shared Function EvalOnOff(ByVal Value As String) As String

        If Value Is String.Empty Then
            Return "-"
        ElseIf Value = "1" Then
            Return "&nbsp;Yes&nbsp;"
        ElseIf Value = "0" Then
            Return "&nbsp;No&nbsp;"
        Else
            Return "-"
        End If
    End Function

    Public Shared Function EvalYesNo(ByVal Value) As String

        If Value Is String.Empty Then
            Return "-"
        ElseIf Value = "True" Or Value = "1" Then
            Return "&nbsp;Yes&nbsp;"
        ElseIf Value = "False" Or Value = "0" Then
            Return "&nbsp;No&nbsp;"
        Else
            Return "-"
        End If
    End Function

    Public Shared Function EvalOnOffClass(ByVal Value) As String

        If Value Is String.Empty Then
            Return "label label-dangerred"
        ElseIf Value = 1 Then
            Return "label label-successful"
        ElseIf Value = 0 Then
            Return "label label-dangerred"
        Else
            Return "label label-dangerred"
        End If
    End Function

    Public Shared Function EvalYesNoClass(ByVal Value) As String

        If Value Is String.Empty Then
            Return "label label-dangerred"
        ElseIf Value = "True" Then
            Return "label label-successful"
        ElseIf Value = "False" Then
            Return "label label-dangerred"
        Else
            Return "label label-dangerred"
        End If
    End Function
    Public Shared Function EvalYesNoColor(ByVal Value) As Color

        If Value Is String.Empty Then
            Return Color.Red
        ElseIf Value = "True" Then
            Return Color.Green
        ElseIf Value = "False" Then
            Return Color.Red
        Else
            Return Color.Red
        End If
    End Function

    Public Shared Function EvalComplainText(ByVal Value) As String
        If Value = 0 Then
            Return "New"
        ElseIf Value = 1 Then
            Return "Pending"
        ElseIf Value = 2 Then
            Return "Resolved"
        Else
            Return "Closed"
        End If
    End Function

    Public Shared Function EvalComplainTip(ByVal Value) As String
        If Value = 0 Then
            Return "New Ticket"
        ElseIf Value = 1 Then
            Return "Pending Ticket"
        ElseIf Value = 2 Then
            Return "Resolved Ticket"
        Else
            Return "Closed Ticket"
        End If
    End Function
    Public Shared Function EvalComplainNoColor(ByVal Value) As Color

        If Value = 0 Then
            Return Color.Red
        ElseIf Value = 1 Then
            Return Color.Yellow
        ElseIf Value = 2 Then
            Return Color.YellowGreen
        Else
            Return Color.Green
        End If
    End Function
    Public Shared Function ErrorMessage(ByVal Message As String, ByVal Type As String)
        Dim str As String = ""
        If Type.ToUpper = "SUCCESS" Then
            str = " <img src=../App_Images/tick.png style=vertical-align:middle /> <b>" & Message & "</b>"
        ElseIf Type.ToUpper = "ERROR" Then
            str = " <img src=../App_Images/exclamation-red.png style=vertical-align:middle /> <b>" & Message & "</b>"
        ElseIf Type.ToUpper = "INFO" Then
            str = " <img src=../App_Images/information-balloon.png style=vertical-align:middle /> <b>" & Message & "</b>"
        ElseIf Type.ToUpper = "ATTENTION" Then
            str = " <img src=../App_Images/exclamation.png style=vertical-align:middle /> <b>" & Message & "</b>"
        End If
        Return str
    End Function
    Public Shared Function ErrorMessageWeb(ByVal Message As String, ByVal Type As String)
        Dim str As String = ""
        If Type.ToUpper = "SUCCESS" Then
            str = " <img src=App_Images/tick.png style=vertical-align:middle /> <b>" & Message & "</b>"
        ElseIf Type.ToUpper = "ERROR" Then
            str = " <img src=App_Images/exclamation-red.png style=vertical-align:middle /> <b>" & Message & "</b>"
        ElseIf Type.ToUpper = "INFO" Then
            str = " <img src=App_Images/information-balloon.png style=vertical-align:middle /> <b>" & Message & "</b>"
        ElseIf Type.ToUpper = "ATTENTION" Then
            str = " <img src=App_Images/exclamation.png style=vertical-align:middle /> <b>" & Message & "</b>"
        End If
        Return str
    End Function

    Public Shared Function SendSMS(ByVal SMSFrom As String, ByVal ToPhone As String, ByVal SMSBody As String) As Boolean
        Try

            Return SEND_SMS(SMSFrom, ToPhone, SMSBody)

        Catch ex As Exception

            APP_BLL.WriteLog(ex.Message + " :" + ex.StackTrace)
            Return False
        End Try

    End Function



    Public Shared Function SMS_Infobip_SendMessage(ByVal MessageToSend As String, ByVal ToPhoneNumber As String) As String
        ''SMS_Vas2Net_SendMessage
        ''https://www.v2nmobile.com/api/httpsms.php?u=hoyawoye@chamsswitch.com&p=Cha234!&m=sending+a+test+message&r=2348062577889&s=SmartParcel
        ''http://www.v2nmobile.com/api/httpsms.php?u=hoyawoye@chamsswitch.com&p=Cha234!&m=sending+a+test+message&r=2348097844895&s=testV2NAPI
        'Try
        '    Dim TheRecipient As String = DECODE_MSISDN(ToPhoneNumber)

        '    Dim TheReply As String = ""
        '    Dim TheFullURL As String = ""
        '    Dim Username As String = "hoyawoye@chamsswitch.com"
        '    Dim Password As String = "Cha234!"
        '    Dim Sender As String = "cec" 'cec SmartParcel
        '    Dim TheMessage As String = HttpContext.Current.Server.UrlEncode(MessageToSend)
        '    Dim ThePhoneNumber As String = HttpContext.Current.Server.UrlEncode(TheRecipient) 'TheRecipient ToPhoneNumber

        '    Dim TheURL As String = "http://www.v2nmobile.com/api/httpsms.php"
        '    TheFullURL = TheURL & "?u=" & Username & "&p=" & Password & "&s=" & Sender & "&m=" & TheMessage & "&r=" & ThePhoneNumber
        '    ''http://www.v2nmobile.com/api/httpsms.php?u=hoyawoye@chamsswitch.com&p=Cha234!&s=cec&m=test&254715413688
        '    Dim str As String = ""

        '    ServicePointManager.ServerCertificateValidationCallback = New Net.Security.RemoteCertificateValidationCallback(AddressOf CertificateValidationCallBack)
        '    ServicePointManager.SecurityProtocol = CType(3072, SecurityProtocolType)


        '    ' Prepare web request...
        '    Dim myRequest As System.Net.HttpWebRequest = DirectCast(System.Net.HttpWebRequest.Create(TheFullURL), System.Net.HttpWebRequest)
        '    myRequest.ContentType = "application/x-www-form-urlencoded"
        '    myRequest.Method = "GET"

        '    Dim ReturnResponse As System.Net.HttpWebResponse = CType(myRequest.GetResponse(), System.Net.HttpWebResponse)
        '    Dim readStream As New StreamReader(ReturnResponse.GetResponseStream())
        '    str = readStream.ReadToEnd()
        '    ReturnResponse.Close()
        '    readStream.Close()

        '    If str <> "00" Then
        '        APP_BLL.WriteLog("Vas2Net SMS returned " & str)
        '    End If

        'Return str

        'Catch exc As Exception
        '    APP_BLL.WriteLog(exc.Message + " : " + exc.StackTrace)
        '    Return ""
        'End Try

    End Function
    Public Shared Function SEND_SMS(ByVal SMSFrom As String, ByVal ToPhone As String, ByVal SMSBody As String) As Boolean
        'route this through AppSMSServer
        'Try

        '    Dim SMSToSend As String
        '    SMSToSend = Replace(SMSBody, "<br>", "")
        '    ToPhone = Replace(ToPhone, " ", "")
        '    ToPhone = DecodePhoneNumber(ToPhone)

        '    'http://api2.infobip.com/api/sendsms/plain?user=xxx&password=xxxx&sender=Friend&SMSText=messagetext&GSM=38598514674
        '    'primary = http://api2.infobip.com/api/sendsms/plain
        '    'backup = http://api.infobip.com/api/sendsms/plain

        '    Dim TheURL As String = ""
        '    TheURL = "http://api2.infobip.com/api/sendsms/plain?user=UdoNw&password=yahooyahoo&sender=" & SMSFrom & "&GSM=" & ToPhone & "&SMSText=" & SMSToSend
        '    Dim str As String = ""
        '    ' Prepare web request...
        '    Dim myRequest As Net.HttpWebRequest = DirectCast(Net.HttpWebRequest.Create(TheURL), Net.HttpWebRequest)
        '    myRequest.ContentType = "application/x-www-form-urlencoded" ' 
        '    myRequest.Method = "GET"

        '    Dim ReturnResponse As System.Net.HttpWebResponse = CType(myRequest.GetResponse(), System.Net.HttpWebResponse)
        '    Dim readStream As New StreamReader(ReturnResponse.GetResponseStream())
        '    str = readStream.ReadToEnd()
        '    APP_BLL.WriteLog("SendSMS = Infobip Return ID = " & str)
        '    ReturnResponse.Close()
        '    readStream.Close()
        '    Return True
        '    'Return str

        'Catch exc As Exception
        '    APP_BLL.WriteLog(exc.Message + " : " + exc.StackTrace)
        '    Return False
        'End Try

    End Function

    Public Shared Function DecodePhoneNumber(ByVal PhoneNumber As String) As String
        Try
            PhoneNumber = Right(PhoneNumber, 10)
            PhoneNumber = "234" & PhoneNumber
            Return PhoneNumber

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return 0
        End Try
    End Function

    Public Shared Function SendEmail_NewUser(ByVal EmailAddress As String, ByVal Fullname As String, ByVal UserPassword As String)
        'Try

        '    Dim ThisEmailSubject As String = ""
        '    Dim ThisEmailBody As String = ""
        '    ThisEmailBody = ThisEmailBody & "Hello " & Fullname & ", "
        '    ThisEmailBody = ThisEmailBody & "<br><br>"
        '    ThisEmailBody = ThisEmailBody & "An account has been created for you on cec.<br><br>"
        '    ThisEmailBody = ThisEmailBody & "<b>Email Address : </b>" & EmailAddress & "<br>"
        '    ThisEmailBody = ThisEmailBody & "<b>Password : </b>" & UserPassword & "<br><br>"
        '    ThisEmailBody = ThisEmailBody & "Please visit <a href=https://admin.cec.com>https://admin.cec.com</a> to login.<br><br>"
        '    ThisEmailBody = ThisEmailBody & "Endeavour to keep your login details safe at all times.<br><br>"
        '    ThisEmailBody = ThisEmailBody & "Please contact us on <a href=mailto:info@cec.com>info@cec.com</a> for assistance if needed.<br><br>"
        '    ThisEmailBody = ThisEmailBody & "Thanks,"
        '    ThisEmailBody = ThisEmailBody & "<br><b>The cec Team.</b>"

        '    ThisEmailSubject = "cec : New Admin User Account"

        '    SEND_EMAIL(ThisEmailSubject, ThisEmailBody, "info@cec.com", EmailAddress, True)

        '    Return ""
        'Catch ex As Exception
        '    APP_BLL.WriteLog(ex.Message + " :" + ex.StackTrace)
        '    Return ""
        'End Try

    End Function
    Public Shared Function SendEmail_MerchantForgotPassword(ByVal EmailAddress As String, ByVal MerchantName As String, ByVal UserPassword As String)
        'Try

        '    Dim ThisEmailSubject As String = ""
        '    Dim ThisEmailBody As String = ""
        '    ThisEmailBody = ThisEmailBody & "Hello " & MerchantName & ", "
        '    ThisEmailBody = ThisEmailBody & "<br><br>"
        '    ThisEmailBody = ThisEmailBody & "Your password has been reset on cec. <br><br>"
        '    ThisEmailBody = ThisEmailBody & "<b>New Password : </b>" & UserPassword & "<br><br>"
        '    ThisEmailBody = ThisEmailBody & "Endeavour to keep your login details safe at all times.<br><br>"
        '    ThisEmailBody = ThisEmailBody & "Please contact us on <a href=mailto:info@cec.com>info@cec.com</a> for assistance if needed.<br><br>"
        '    ThisEmailBody = ThisEmailBody & "Thanks,"
        '    ThisEmailBody = ThisEmailBody & "<br><b>The cec Team.</b>"

        '    ThisEmailSubject = "cec : Your password has been reset"

        '    SEND_EMAIL(ThisEmailSubject, ThisEmailBody, "info@cec.com", EmailAddress, True)

        '    Return ""
        'Catch ex As Exception
        '    APP_BLL.WriteLog(ex.Message + " :" + ex.StackTrace)
        '    Return ""
        'End Try

    End Function
    Public Shared Function SendEmail_CustomerForgotPassword(ByVal EmailAddress As String, ByVal CustomerName As String, ByVal UserPassword As String)
        'Try

        '    Dim ThisEmailSubject As String = ""
        '    Dim ThisEmailBody As String = ""
        '    ThisEmailBody = ThisEmailBody & "Hello " & CustomerName & ", "
        '    ThisEmailBody = ThisEmailBody & "<br><br>"
        '    ThisEmailBody = ThisEmailBody & "Your password has been reset on cec. <br><br>"
        '    ThisEmailBody = ThisEmailBody & "<b>New Password : </b>" & UserPassword & "<br><br>"
        '    ThisEmailBody = ThisEmailBody & "Endeavour to keep your login details safe at all times.<br><br>"
        '    ThisEmailBody = ThisEmailBody & "Please contact us on <a href=mailto:info@cec.com>info@cec.com</a> for assistance if needed.<br><br>"
        '    ThisEmailBody = ThisEmailBody & "Thanks,"
        '    ThisEmailBody = ThisEmailBody & "<br><b>The cec Team.</b>"

        '    ThisEmailSubject = "cec : Your password has been reset"

        '    SEND_EMAIL(ThisEmailSubject, ThisEmailBody, "info@cec.com", EmailAddress, True)

        '    Return ""
        'Catch ex As Exception
        '    APP_BLL.WriteLog(ex.Message + " :" + ex.StackTrace)
        '    Return ""
        'End Try

    End Function
    Public Shared Function SendSms_CustomerForgotPassword(ByVal PhoneNumber As String, ByVal CustomerName As String, ByVal UserPassword As String)
        'Try


        '    Dim ThisSmsBody As String = ""
        '    ThisSmsBody = ThisSmsBody & " Hello " + CustomerName
        '    ThisSmsBody = ThisSmsBody & " Your password has been reset on cec."
        '    ThisSmsBody = ThisSmsBody & " New Password is " + UserPassword
        '    ThisSmsBody = ThisSmsBody & " Endeavour to keep your login details safe at all times."
        '    ThisSmsBody = ThisSmsBody & " Thanks"
        '    SMS_Infobip_SendMessage(ThisSmsBody, PhoneNumber)
        '    Return ""
        'Catch ex As Exception
        '    APP_BLL.WriteLog(ex.Message + " :" + ex.StackTrace)
        '    Return ""
        'End Try

    End Function


    Public Shared Function SMS_SEND(ByVal TheMessage As String, ByVal ToPhoneNumber As String) As String

        Try


            ServicePointManager.ServerCertificateValidationCallback = New Net.Security.RemoteCertificateValidationCallback(AddressOf CertificateValidationCallBack)
            ServicePointManager.SecurityProtocol = CType(3072, SecurityProtocolType)

            Dim _apicesmsapiobj As New Apicesmsapiobj()
            Dim resp As New ApicesmsResp()

            _apicesmsapiobj.from = "CEC_ZM"
            _apicesmsapiobj.message = TheMessage
            _apicesmsapiobj.to = DECODE_MSISDN(ToPhoneNumber)


            Dim ThePostJSON As String = JsonConvert.SerializeObject(_apicesmsapiobj)

            Dim TheReply As String = ""
            Dim TheURL As String = "http://smsapi.apiceit.com"

            Dim myRequest As Net.HttpWebRequest = DirectCast(Net.HttpWebRequest.Create(TheURL), Net.HttpWebRequest)
            myRequest.Method = "POST"
            myRequest.ContentType = "application/json"
            myRequest.Accept = "application/json"
            ''myRequest.Headers.Add("Authorization", "api_key ")

            Dim TheResponseString As String = ""
            Dim newStream As IO.Stream = myRequest.GetRequestStream()
            Dim streamWriter As IO.StreamWriter = New StreamWriter(newStream, System.Text.Encoding.ASCII)
            streamWriter.Write(ThePostJSON)
            streamWriter.Close()

            Dim ReturnResponse As System.Net.HttpWebResponse = CType(myRequest.GetResponse(), System.Net.HttpWebResponse)
            Dim readStream As New StreamReader(ReturnResponse.GetResponseStream())
            TheResponseString = readStream.ReadToEnd()
            ReturnResponse.Close()
            readStream.Close()
            Try
                resp = JsonConvert.DeserializeObject(Of ApicesmsResp)(TheResponseString)
                Return resp.status
            Catch exc As Exception
                APP_BLL.WriteLog(exc.Message + " : " + exc.StackTrace)
                Return exc.Message
            End Try
        Catch exc As Exception
            APP_BLL.WriteLog(exc.Message + " : " + exc.StackTrace)
            Return exc.Message
        End Try

    End Function




    Public Shared Function AddHyphensToToken(ByVal Token As String) As String
        Try
            Dim HyphenatedToken As String = ""
            'HyphenatedToken = Token

            If Len(Token) = 20 Then

                Dim tokenraw As String = Token.Replace("-", "").Replace(" ", "")
                Dim Token1 As String = tokenraw.Substring(0, 4)
                Dim Token2 As String = tokenraw.Substring(4, 4)
                Dim Token3 As String = tokenraw.Substring(8, 4)
                Dim Token4 As String = tokenraw.Substring(12, 4)
                Dim Token5 As String = tokenraw.Substring(16, 4)

                HyphenatedToken = Token1 & "-" & Token2 & "-" & Token3 & "-" & Token4 & "-" & Token5

            Else

                HyphenatedToken = Token


            End If

            Return HyphenatedToken

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return 0
        End Try
    End Function
    Public Shared Function DECODE_MSISDN(ByVal GSM_NO As String) As String
        Try
            GSM_NO = Right(GSM_NO, 9)
            GSM_NO = "260" & GSM_NO
            Return GSM_NO

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return 0
        End Try
    End Function

    Shared Function CertificateValidationCallBack(
   ByVal sender As Object,
   ByVal certificate As X509Certificates.X509Certificate,
   ByVal chain As X509Certificates.X509Chain,
   ByVal sslPolicyErrors As Net.Security.SslPolicyErrors
) As Boolean

        Return True
    End Function


    Public Shared Function SendEmail_ComplainResp(ByVal PhoneNumber As String, ByVal ResolutionMessage As String) As Boolean
        Try

            '    Dim ThisEmailSubject As String = ""
            '    Dim ThisEmailBody As String = ""
            '    ThisEmailBody = ThisEmailBody & ResolutionMessage & ".<br><br>"
            '    ThisEmailBody = ThisEmailBody & "Please visit <a href=https://www.cec.com/>https://cec.com</a> .<br><br>"
            '    ThisEmailBody = ThisEmailBody & "Please contact us on <a href=mailto:info@cec.com>info@cec.com</a> for assistance if needed.<br><br>"
            '    ThisEmailBody = ThisEmailBody & "Thanks,"
            '    ThisEmailBody = ThisEmailBody & "<br><b>The cec Team.</b>"

            '    ThisEmailSubject = "cec : Complain Resolution"

            '    SEND_EMAIL(ThisEmailSubject, ThisEmailBody, "info@cec.com", Email, True)
            SMS_SEND(ResolutionMessage, PhoneNumber)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " :" + ex.StackTrace)
            Return True
        End Try
        Return True
    End Function

    Public Shared Function SendEmail_ComplainClosed(ByVal Email As String) As Boolean
        'Try



        '    Dim ThisEmailSubject As String = ""
        '    Dim ThisEmailBody As String = ""
        '    ThisEmailBody = ThisEmailBody & ResolutionMessage & ".<br><br>"
        '    ThisEmailBody = ThisEmailBody & "Please visit <a href=https://www.cec.com/>https://cec.com</a> .<br><br>"
        '    ThisEmailBody = ThisEmailBody & "Please contact us on <a href=mailto:info@cec.com>info@cec.com</a> for assistance if needed.<br><br>"
        '    ThisEmailBody = ThisEmailBody & "Thanks,"
        '    ThisEmailBody = ThisEmailBody & "<br><b>The cec Team.</b>"

        '    ThisEmailSubject = "cec : Complain Resolution"

        '    SEND_EMAIL(ThisEmailSubject, ThisEmailBody, "info@cec.com", Email, True)

        '    Return True
        'Catch ex As Exception
        '    APP_BLL.WriteLog(ex.Message + " :" + ex.StackTrace)
        '    Return True
        'End Try
        Return True
    End Function


    Public Shared Function SendEmail_MerchantAdd(ByVal MerchantName As String, ByVal MerchantEmail As String, ByVal Password As String)
        ' Try
        '
        '     Dim ThisEmailSubject As String = ""
        '     Dim ThisEmailBody As String = ""
        '     ThisEmailBody = ThisEmailBody & "Hello " & MerchantName & ", "
        '     ThisEmailBody = ThisEmailBody & "<br><br>"
        '     ThisEmailBody = ThisEmailBody & "An account has been created for you on cec.<br><br>"
        '     ThisEmailBody = ThisEmailBody & "<b>Merchant Name : </b>" & MerchantName & "<br>"
        '     ThisEmailBody = ThisEmailBody & "<b>Merchant Email : </b>" & MerchantEmail & "<br>"
        '     ThisEmailBody = ThisEmailBody & "<b>Password : </b>" & Password & "<br><br>"
        '     ThisEmailBody = ThisEmailBody & "Please visit <a href=https://www.cec.com/merchant/default.aspx>https://cec.com/merchant/default.aspx</a> to login.<br><br>"
        '     ThisEmailBody = ThisEmailBody & "Endeavour to keep your login details safe at all times.<br><br>"
        '     ThisEmailBody = ThisEmailBody & "Please contact us on <a href=mailto:info@cec.com>info@cec.com</a> for assistance if needed.<br><br>"
        '     ThisEmailBody = ThisEmailBody & "Thanks,"
        '     ThisEmailBody = ThisEmailBody & "<br><b>The cec Team.</b>"
        '
        '     ThisEmailSubject = "cec : New Merchant Account"
        '
        '     SEND_EMAIL(ThisEmailSubject, ThisEmailBody, "info@cec.com", MerchantEmail, True)
        '
        Return ""
        ' Catch ex As Exception
        '     APP_BLL.WriteLog(ex.Message + " :" + ex.StackTrace)
        '     Return ""
        ' End Try

    End Function
    Public Shared Function SendEmail_CustomerAdd(ByVal CustomerName As String, ByVal CustomerEmail As String, ByVal Password As String)
        ' Try
        '
        '     Dim ThisEmailSubject As String = ""
        '     Dim ThisEmailBody As String = ""
        '     ThisEmailBody = ThisEmailBody & "Hello " & CustomerName & ", "
        '     ThisEmailBody = ThisEmailBody & "<br><br>"
        '     ThisEmailBody = ThisEmailBody & "An account has been created for you on cec.<br><br>"
        '     ThisEmailBody = ThisEmailBody & "<b>Customer Name : </b>" & CustomerName & "<br>"
        '     ThisEmailBody = ThisEmailBody & "<b>Customer Email : </b>" & CustomerEmail & "<br>"
        '     ThisEmailBody = ThisEmailBody & "<b>Password : </b>" & Password & "<br><br>"
        '     ThisEmailBody = ThisEmailBody & "Please visit <a href=https://www.cec.com>https://www.cec.com</a> to login.<br><br>"
        '     ThisEmailBody = ThisEmailBody & "Endeavour to keep your login details safe at all times.<br><br>"
        '     ThisEmailBody = ThisEmailBody & "Please contact us on <a href=mailto:info@cec.com>info@cec.com</a> for assistance if needed.<br><br>"
        '     ThisEmailBody = ThisEmailBody & "Thanks,"
        '     ThisEmailBody = ThisEmailBody & "<br><b>The cec Team.</b>"
        '
        '     ThisEmailSubject = "cec : New Customer Account"
        '
        '     SEND_EMAIL(ThisEmailSubject, ThisEmailBody, "info@cec.com", CustomerEmail, True)
        '
        Return ""
        ' Catch ex As Exception
        '     APP_BLL.WriteLog(ex.Message + " :" + ex.StackTrace)
        '     Return ""
        ' End Try

    End Function
    Public Shared Function SendEmail_NewBankAccount(ByVal BankName As String, ByVal AccountName As String, ByVal AccountNumber As String)
        ' Try
        '
        '     Dim ThisEmailSubject As String = ""
        '     Dim ThisEmailBody As String = ""
        '     ThisEmailBody = ThisEmailBody & "Hello,"
        '     ThisEmailBody = ThisEmailBody & "<br><br>"
        '     ThisEmailBody = ThisEmailBody & "A new bank account has been created on cec.<br><br>"
        '     ThisEmailBody = ThisEmailBody & "<b>Bank Name : </b>" & BankName & "<br>"
        '     ThisEmailBody = ThisEmailBody & "<b>Account Name : </b>" & AccountName & "<br>"
        '     ThisEmailBody = ThisEmailBody & "<b>Account Number : </b>" & AccountNumber & "<br><br>"
        '     ThisEmailBody = ThisEmailBody & "Thanks,"
        '     ThisEmailBody = ThisEmailBody & "<br><b>The cec Team.</b>"
        '
        '     ThisEmailSubject = "cec : New Bank Account Created"
        '
        '     SEND_EMAIL(ThisEmailSubject, ThisEmailBody, "info@cec.com", "stephen.ocheme@cec.com", True)
        '
        Return ""
        ' Catch ex As Exception
        '     APP_BLL.WriteLog(ex.Message + " :" + ex.StackTrace)
        '     Return ""
        ' End Try

    End Function
    Public Shared Function SendEmail_ForgotPassword(ByVal EmailAddress As String, ByVal Fullname As String, ByVal UserPassword As String)
        Try

            Dim ThisEmailSubject As String = ""
            Dim ThisEmailBody As String = ""
            ThisEmailBody = ThisEmailBody & "Hello " & Fullname & ", "
            ThisEmailBody = ThisEmailBody & "<br><br>"
            ThisEmailBody = ThisEmailBody & "Your password has been reset.<br><br>"
            ThisEmailBody = ThisEmailBody & "<b>Password : </b>" & UserPassword & "<br><br>"
            ThisEmailBody = ThisEmailBody & "Endeavour to keep your login details safe at all times.<br><br>"
            ThisEmailBody = ThisEmailBody & "Thanks,"
            ThisEmailBody = ThisEmailBody & "<br><b>The cec Team.</b>"

            ThisEmailSubject = "cec : Your password has been reset"

            SEND_EMAIL(ThisEmailSubject, ThisEmailBody, "info@cec.com", EmailAddress, True)

            Return ""
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " :" + ex.StackTrace)
            Return ""
        End Try

    End Function
    Public Shared Function SendEmail_NewApplicationAdd(ByVal ApplicationName As String, ByVal ApplicationCode As String)
        'Try
        '
        '    Dim ThisEmailSubject As String = ""
        '    Dim ThisEmailBody As String = ""
        '
        '    ThisEmailBody = ThisEmailBody & "A new application has been created on cec.<br><br>"
        '    ThisEmailBody = ThisEmailBody & "<b>Application : </b>" & ApplicationName & "<br>"
        '    ThisEmailBody = ThisEmailBody & "<b>Application Code : </b>" & ApplicationCode & "<br><br>"
        '    ThisEmailBody = ThisEmailBody & "<br>Thanks."
        '
        '    ThisEmailSubject = "cec : New Application Created (" & ApplicationName & ")"
        '
        '    SEND_EMAIL(ThisEmailSubject, ThisEmailBody, "info@cec.com", "stephen.ocheme@cec.com", True)
        '
        Return ""
        'Catch ex As Exception
        '    APP_BLL.WriteLog(ex.Message + " :" + ex.StackTrace)
        '    Return ""
        'End Try

    End Function
    Public Shared Function SendEmail_NewBankAdd(ByVal BankName As String, ByVal BankCode As String)
        ' Try
        '
        '     Dim ThisEmailSubject As String = ""
        '     Dim ThisEmailBody As String = ""
        '
        '     ThisEmailBody = ThisEmailBody & "A new bank has been created on cec.<br><br>"
        '     ThisEmailBody = ThisEmailBody & "<b>Bank Name : </b>" & BankName & "<br>"
        '     ThisEmailBody = ThisEmailBody & "<b>Bank Code : </b>" & BankCode & "<br><br>"
        '     ThisEmailBody = ThisEmailBody & "<br>Thanks."
        '
        '     ThisEmailSubject = "cec : New Bank Created (" & BankName & ")"
        '
        '     SEND_EMAIL(ThisEmailSubject, ThisEmailBody, "info@cec.com", "stephen.ocheme@cec.com", True)
        '
        Return ""
        ' Catch ex As Exception
        '     APP_BLL.WriteLog(ex.Message + " :" + ex.StackTrace)
        '     Return ""
        ' End Try

    End Function
    Public Shared Function SendEmail_NewDiscoAdd(ByVal DiscoName As String, ByVal DiscoCode As String)
        'Try
        '
        '    Dim ThisEmailSubject As String = ""
        '    Dim ThisEmailBody As String = ""
        '
        '    ThisEmailBody = ThisEmailBody & "A new disco has been created on cec.<br><br>"
        '    ThisEmailBody = ThisEmailBody & "<b>Disco Name : </b>" & DiscoName & "<br>"
        '    ThisEmailBody = ThisEmailBody & "<b>Disco Code : </b>" & DiscoCode & "<br><br>"
        '    ThisEmailBody = ThisEmailBody & "<br>Thanks."
        '
        '    ThisEmailSubject = "cec : New Disco Created (" & DiscoName & ")"
        '
        '    SEND_EMAIL(ThisEmailSubject, ThisEmailBody, "info@cec.com", "stephen.ocheme@cec.com", True)
        '
        Return ""
        'Catch ex As Exception
        '    APP_BLL.WriteLog(ex.Message + " :" + ex.StackTrace)
        '    Return ""
        'End Try

    End Function
    Public Shared Function SendEmail_NewPaymentMode(ByVal PaymentMode As String)
        'Try
        '
        '    Dim ThisEmailSubject As String = ""
        '    Dim ThisEmailBody As String = ""
        '
        '    ThisEmailBody = ThisEmailBody & "A new payment mode has been created on cec.<br><br>"
        '    ThisEmailBody = ThisEmailBody & "<b>Payment Mode : </b>" & PaymentMode & "<br><br>"
        '    ThisEmailBody = ThisEmailBody & "<br>Thanks."
        '
        '    ThisEmailSubject = "cec : New Payment Mode Created (" & PaymentMode & ")"
        '
        '    SEND_EMAIL(ThisEmailSubject, ThisEmailBody, "info@cec.com", "stephen.ocheme@cec.com", True)
        '
        Return ""
        'Catch ex As Exception
        '    APP_BLL.WriteLog(ex.Message + " :" + ex.StackTrace)
        '    Return ""
        'End Try

    End Function

    Public Shared Function SendEmail_CreditApplication(ByVal ApplicationName As String, ByVal CreditAmount As String)
        ' Try
        '
        '     Dim ThisEmailSubject As String = ""
        '     Dim ThisEmailBody As String = ""
        '     ThisEmailBody = ThisEmailBody & "Hello,"
        '     ThisEmailBody = ThisEmailBody & "<br><br>"
        '     ThisEmailBody = ThisEmailBody & "An application account has been credited on cec.<br><br>"
        '     ThisEmailBody = ThisEmailBody & "<b>Application : </b>" & ApplicationName & "<br>"
        '     ThisEmailBody = ThisEmailBody & "<b>Amount (&#8358;) : </b>" & FormatNumber(CreditAmount, 2) & "<br><br>"
        '     ThisEmailBody = ThisEmailBody & "Thanks,"
        '     ThisEmailBody = ThisEmailBody & "<br><b>The cec Team.</b>"
        '
        '     ThisEmailSubject = "cec : Application Account Credited"
        '
        '     SEND_EMAIL(ThisEmailSubject, ThisEmailBody, "info@cec.com", "stephen.ocheme@cec.com", True)
        '
        '
        '     'ThisEmailSubject = ""
        '     'ThisEmailBody = ""
        '     'ThisEmailBody = ThisEmailBody & "Hello " & ApplicationName & ","
        '     'ThisEmailBody = ThisEmailBody & "<br><br>"
        '     'ThisEmailBody = ThisEmailBody & "Your account hase been credited on cec.<br><br>"
        '     'ThisEmailBody = ThisEmailBody & "<b>Amount (&#8358;) : </b>" & FormatNumber(CreditAmount, 2) & "<br><br>"
        '     'ThisEmailBody = ThisEmailBody & "Thanks,"
        '     'ThisEmailBody = ThisEmailBody & "<br><b>The cec Team.</b>"
        '
        '     'ThisEmailSubject = "cec : Your Account has been Credited"
        '
        '     'SEND_EMAIL(ThisEmailSubject, ThisEmailBody, "info@cec.com", ApplicationEmail, True)
        '
        '
        Return ""
        ' Catch ex As Exception
        '     APP_BLL.WriteLog(ex.Message + " :" + ex.StackTrace)
        '     Return ""
        ' End Try

    End Function
    Public Shared Function SendEmail_CreditMerchant(ByVal MerchantName As String, ByVal CreditAmount As String, ByVal MerchantEmail As String)
        'Try
        '
        '    Dim ThisEmailSubject As String = ""
        '    Dim ThisEmailBody As String = ""
        '    ThisEmailBody = ThisEmailBody & "Hello,"
        '    ThisEmailBody = ThisEmailBody & "<br><br>"
        '    ThisEmailBody = ThisEmailBody & "A merchant account has been credited on cec.<br><br>"
        '    ThisEmailBody = ThisEmailBody & "<b>Merchant : </b>" & MerchantName & "<br>"
        '    ThisEmailBody = ThisEmailBody & "<b>Amount (&#8358;) : </b>" & FormatNumber(CreditAmount, 2) & "<br><br>"
        '    ThisEmailBody = ThisEmailBody & "Thanks,"
        '    ThisEmailBody = ThisEmailBody & "<br><b>The cec Team.</b>"
        '
        '    ThisEmailSubject = "cec : Merchant Account Credited"
        '
        '    SEND_EMAIL(ThisEmailSubject, ThisEmailBody, "info@cec.com", "stephen.ocheme@cec.com", True)
        '
        '
        '    ThisEmailSubject = ""
        '    ThisEmailBody = ""
        '    ThisEmailBody = ThisEmailBody & "Hello " & MerchantName & ","
        '    ThisEmailBody = ThisEmailBody & "<br><br>"
        '    ThisEmailBody = ThisEmailBody & "Your account has been credited on cec.<br><br>"
        '    ThisEmailBody = ThisEmailBody & "<b>Amount (&#8358;) : </b>" & FormatNumber(CreditAmount, 2) & "<br><br>"
        '    ThisEmailBody = ThisEmailBody & "Thanks,"
        '    ThisEmailBody = ThisEmailBody & "<br><b>The cec Team.</b>"
        '
        '    ThisEmailSubject = "cec : Your merchant account has been credited"
        '
        '    SEND_EMAIL(ThisEmailSubject, ThisEmailBody, "info@cec.com", MerchantEmail, True)
        '
        '
        Return ""
        'Catch ex As Exception
        '    APP_BLL.WriteLog(ex.Message + " :" + ex.StackTrace)
        '    Return ""
        'End Try

    End Function
    Public Shared Function SendEmail_CreditCustomer(ByVal CustomerName As String, ByVal CreditAmount As String, ByVal CustomerEmail As String)
        Try

            ' Dim ThisEmailSubject As String = ""
            ' Dim ThisEmailBody As String = ""
            ' ThisEmailBody = ThisEmailBody & "Hello,"
            ' ThisEmailBody = ThisEmailBody & "<br><br>"
            ' ThisEmailBody = ThisEmailBody & "A customer account has been credited on cec.<br><br>"
            ' ThisEmailBody = ThisEmailBody & "<b>Customer : </b>" & CustomerName & "<br>"
            ' ThisEmailBody = ThisEmailBody & "<b>Amount (&#8358;) : </b>" & FormatNumber(CreditAmount, 2) & "<br><br>"
            ' ThisEmailBody = ThisEmailBody & "Thanks,"
            ' ThisEmailBody = ThisEmailBody & "<br><b>The cec Team.</b>"
            '
            ' ThisEmailSubject = "cec : Customer Account Credited"
            '
            ' SEND_EMAIL(ThisEmailSubject, ThisEmailBody, "info@cec.com", "" True)
            '
            '
            ' ThisEmailSubject = ""
            ' ThisEmailBody = ""
            ' ThisEmailBody = ThisEmailBody & "Hello " & CustomerName & ","
            ' ThisEmailBody = ThisEmailBody & "<br><br>"
            ' ThisEmailBody = ThisEmailBody & "Your account has been credited on cec.<br><br>"
            ' ThisEmailBody = ThisEmailBody & "<b>Amount : </b>" & FormatNumber(CreditAmount, 2) & "<br><br>"
            ' ThisEmailBody = ThisEmailBody & "Thanks,"
            ' ThisEmailBody = ThisEmailBody & "<br><b>The cec Team.</b>"
            '
            ' ThisEmailSubject = "cec : Your customer account has been credited"
            '
            ' SEND_EMAIL(ThisEmailSubject, ThisEmailBody, "info@cec.com", CustomerEmail, True)
            '
            '
            Return ""
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " :" + ex.StackTrace)
            Return ""
        End Try

    End Function


#Region "PASSWORD ENCRYPTION"
    Public Shared Function MD5_Pwd(ByVal OriginalPassword As String)

        Dim OriginalBytes As Byte()
        Dim EncodedBytes As Byte()
        Dim md5 As MD5

        'Instantiate MD5CryptoServiceProvider, get bytes for original password and compute hash (encoded password)
        md5 = New MD5CryptoServiceProvider()
        OriginalBytes = ASCIIEncoding.Default.GetBytes(OriginalPassword)
        EncodedBytes = md5.ComputeHash(OriginalBytes)

        'Convert encoded bytes back to a 'readable' string
        Return BitConverter.ToString(EncodedBytes)

    End Function
#End Region

    Public Shared Function SEND_EMAIL_HTTPGET(ByVal TheSubject As String, ByVal Email_Body As String, ByVal From_Email As String, ByVal To_Email As String, ByVal addKeys As Boolean) As Boolean

        Try
            'Dim TheReply As String = ""
            'Dim TheFullURL As String = ""
            'Dim ProductKey As String = "Yu1x4z7C0FbIeLhNkQnTpWsZ2y"
            '
            'Dim EmailFrom As String = HttpContext.Current.Server.UrlEncode(From_Email)
            'Dim EmailTo As String = HttpContext.Current.Server.UrlEncode(To_Email)
            'Dim EmailBCC As String = "stephen.ocheme@cec.com"
            'Dim EmailSubject As String = HttpContext.Current.Server.UrlEncode(TheSubject)
            'Dim EmailBody As String = HttpContext.Current.Server.UrlEncode(Email_Body)
            'Dim EmailPriority As String = "High"
            'Dim EmailSendAsHTML As String = "Yes"
            '
            'Dim TheURL As String = "http://appemailserver.softbaseng.com/api/Email.aspx" ' http://localhost/AppEmailServer/api/Email.aspx
            '
            'TheFullURL = TheURL & "?ProductKey=" & ProductKey & "&EmailFrom=" & EmailFrom & "&EmailTo=" & EmailTo & "&EmailBCC=" & EmailBCC & "&EmailSubject=" & EmailSubject & "&EmailBody=" & EmailBody & "&EmailPriority=" & EmailPriority & "&EmailSendAsHTML=" & EmailSendAsHTML
            '
            ''APP_BLL.WriteLog("TheFullURL==" & TheFullURL)
            'Dim str As String = ""
            '' Prepare web request...
            'Dim myRequest As System.Net.HttpWebRequest = DirectCast(System.Net.HttpWebRequest.Create(TheFullURL), System.Net.HttpWebRequest)
            'myRequest.ContentType = "application/x-www-form-urlencoded" ' "text/html" '"text/html; charset=utf-8" '
            'myRequest.Method = "GET"
            '
            'Dim ReturnResponse As System.Net.HttpWebResponse = CType(myRequest.GetResponse(), System.Net.HttpWebResponse)
            'Dim readStream As New StreamReader(ReturnResponse.GetResponseStream())
            'str = readStream.ReadToEnd()
            'ReturnResponse.Close()
            'readStream.Close()
            'APP_BLL.WriteLog("SendEmail == " + str)
            Return True


        Catch exc As Exception
            APP_BLL.WriteLog(exc.Message + " : " + exc.StackTrace)
            Return False
        End Try

    End Function
    Public Shared Function SEND_EMAIL(ByVal TheSubject As String, ByVal Email_Body As String, ByVal From_Email As String, ByVal To_Email As String, ByVal addKeys As Boolean) As Boolean

        Try
            ServicePointManager.SecurityProtocol = CType(3072, SecurityProtocolType)
            Dim UserName As String = EMAIL_SOURCE
            Dim MailServer As New System.Net.Mail.SmtpClient(EMAIL_HOST, EMAIL_PORT)
            Dim Password As String = EMAIL_PASSWORD
            Dim Email As New System.Net.Mail.MailMessage
            Dim SenderAddress As New System.Net.Mail.MailAddress(UserName, "cec admin")
            Dim ToAddress As New System.Net.Mail.MailAddress(To_Email, "")
            Email.From = SenderAddress
            Email.To.Add(ToAddress)
            Email.Subject = TheSubject
            Email.IsBodyHtml = True
            Email.Body = Email_Body
            Email.Priority = System.Net.Mail.MailPriority.High
            MailServer.Credentials = New System.Net.NetworkCredential(UserName, Password)
            MailServer.Host = EMAIL_HOST
            MailServer.Port = EMAIL_PORT
            MailServer.EnableSsl = issecure
            ' MailServer.UseDefaultCredentials = True
            MailServer.DeliveryMethod = SmtpDeliveryMethod.Network
            MailServer.Send(Email)


            Return True

        Catch exc As Exception
            APP_BLL.WriteLogNoEmail(exc.Message + " : " + exc.StackTrace)
            Return False
        End Try

    End Function
    Public Shared Function SEND_EMAIL_httmp(ByVal TheSubject As String, ByVal Email_Body As String, ByVal From_Email As String, ByVal To_Email As String, ByVal addKeys As Boolean) As Boolean

        'Try
        '    Dim TheReply As String = ""
        '    Dim TheFullURL As String = ""
        '    Dim ProductKey As String = "Yu1x4z7C0FbIeLhNkQnTpWsZ2y"
        '    Dim EmailFrom As String = HttpContext.Current.Server.UrlEncode(From_Email)
        '    Dim EmailTo As String = HttpContext.Current.Server.UrlEncode(To_Email)
        '    Dim EmailBCC As String = "stephen.ocheme@cec.com"
        '    Dim EmailSubject As String = HttpContext.Current.Server.UrlEncode(TheSubject)
        '    Dim EmailBody As String = HttpContext.Current.Server.UrlEncode(Email_Body)
        '    Dim EmailPriority As String = "High"
        '    Dim EmailSendAsHTML As String = "Yes"
        '    'Dim TheURL As String = "http://localhost/AppEmailServerV2/api/EmailHttpPost.aspx"
        '    Dim TheURL As String = "http://appemailserver.softbaseng.com/api/EmailHttpPost.aspx" 'http://appemailserver.softbaseng.com/api/Email.aspx  http://localhost/AppEmailServer/api/Email.aspx

        '    TheFullURL = TheURL & "?ProductKey=" & ProductKey & "&EmailFrom=" & EmailFrom & "&EmailTo=" & EmailTo & "&EmailBCC=" & EmailBCC & "&EmailSubject=" & EmailSubject & "&EmailPriority=" & EmailPriority & "&EmailSendAsHTML=" & EmailSendAsHTML
        '    '& "&EmailBody=" & EmailBody

        '    Dim str As String = ""


        '    ' Prepare web request...
        '    Dim myRequest As Net.HttpWebRequest = DirectCast(Net.HttpWebRequest.Create(TheFullURL), Net.HttpWebRequest)
        '    myRequest.Method = "POST"
        '    myRequest.ContentType = "text/html; charset=utf-8"
        '    Dim newStream As IO.Stream = myRequest.GetRequestStream()
        '    Dim streamWriter As IO.StreamWriter = New StreamWriter(newStream, System.Text.Encoding.UTF8)

        '    Dim soapRequest As String = EmailBody

        '    'Send the data.
        '    streamWriter.Write(soapRequest)
        '    streamWriter.Close()

        '    '--------------------------------------------------------------------

        '    Dim ReturnResponse As System.Net.HttpWebResponse = CType(myRequest.GetResponse(), System.Net.HttpWebResponse)

        '    ' Get the stream associated with the response.
        '    Dim ReturnStream As Stream = ReturnResponse.GetResponseStream()

        '    ' Pipes the stream to a higher level stream reader with the required encoding format. 
        '    Dim readStream As New StreamReader(ReturnStream, System.Text.Encoding.UTF8)

        '    str = readStream.ReadToEnd()
        '    ReturnResponse.Close()
        '    readStream.Close()


        '    'APP_BLL.WriteLog("SEND_EMAIL_HTTP_POST Response : " & str)
        '    Return True




        '    '' Prepare web request...
        '    'Dim myRequest As System.Net.HttpWebRequest = DirectCast(System.Net.HttpWebRequest.Create(TheFullURL), System.Net.HttpWebRequest)
        '    'myRequest.ContentType = "application/x-www-form-urlencoded"
        '    'myRequest.Method = "GET"

        '    'Dim ReturnResponse As System.Net.HttpWebResponse = CType(myRequest.GetResponse(), System.Net.HttpWebResponse)
        '    'Dim readStream As New StreamReader(ReturnResponse.GetResponseStream())
        '    ''str = readStream.ReadToEnd()
        '    'ReturnResponse.Close()
        '    'readStream.Close()
        '    'Return True

        'Catch exc As Exception
        '    APP_BLL.WriteLog(exc.Message + " : " + exc.StackTrace)
        '    Return False
        'End Try

    End Function

    Public Shared Function Plot_Line_Graph(ByVal dt As DataTable, ByVal XAxis As String, ByVal YAxis As String, ByVal GraphLabel As String, ByVal GraphID As String) As String
        Try
            Dim scr As String = "script"
            Dim strScript As String = ""

            Dim GraphString As String = ""
            Dim dt1 As DataTable = dt
            Dim i As Integer = 0
            If dt1.Rows.Count > 0 Then
                For i = 0 To dt1.Rows.Count - 1
                    Dim TheData As String = ""
                    Dim TheDate As Date
                    Dim TheYear As String = ""
                    Dim TheMonth As String = ""
                    Dim TheDay As String = ""
                    TheDate = CDate(dt1.Rows(i).Item(XAxis))
                    TheYear = TheDate.Year
                    TheMonth = TheDate.Month
                    TheDay = TheDate.Day
                    TheData = dt1.Rows(i).Item(YAxis).ToString
                    GraphString = GraphString & "JSON.push([(new Date(" & TheYear & "," & TheMonth - 1 & "," & TheDay & ")).getTime(), " & TheData & "]);" & vbCrLf
                Next
            Else
                'no data
            End If

            strScript = strScript & "$(document).ready(function() {" & vbCrLf
            strScript = strScript & "var JSON = [];" & vbCrLf
            strScript = strScript & GraphString & vbCrLf
            strScript = strScript & "var data1 = [" & vbCrLf
            strScript = strScript & "{ label: """ & GraphLabel & """, data: JSON, color: App.getLayoutColorCode('blue') } " & vbCrLf
            strScript = strScript & " ]; " & vbCrLf

            strScript = strScript & " $.plot(""#" & GraphID & """, data1, $.extend(true, {}, Plugins.getFlotDefaults(), {" & vbCrLf
            strScript = strScript & "xaxis: {" & vbCrLf
            strScript = strScript & "mode: ""time""," & vbCrLf
            strScript = strScript & "tickSize: [1, ""day""]," & vbCrLf
            'strScript = strScript & "timeformat: ""%d.%b.%y""," & vbCrLf
            strScript = strScript & "tickLength: 0" & vbCrLf
            strScript = strScript & "}," & vbCrLf
            strScript = strScript & "series: {" & vbCrLf
            strScript = strScript & "lines: {" & vbCrLf
            strScript = strScript & "fill: true," & vbCrLf
            strScript = strScript & "lineWidth: 1.5" & vbCrLf
            strScript = strScript & "}," & vbCrLf
            strScript = strScript & "points: {" & vbCrLf
            strScript = strScript & "show: true," & vbCrLf
            strScript = strScript & "radius: 2.5," & vbCrLf
            strScript = strScript & "lineWidth: 1.1" & vbCrLf
            strScript = strScript & "}," & vbCrLf
            strScript = strScript & "grow: { active: true, growings:[ { stepMode: ""maximum"" } ] }" & vbCrLf
            strScript = strScript & "}," & vbCrLf
            strScript = strScript & "grid: {" & vbCrLf
            strScript = strScript & "hoverable: true," & vbCrLf
            strScript = strScript & "clickable: true" & vbCrLf
            strScript = strScript & "}," & vbCrLf
            strScript = strScript & "tooltip: true," & vbCrLf
            strScript = strScript & "tooltipOpts: {" & vbCrLf
            strScript = strScript & "content: '%s: %y'" & vbCrLf
            strScript = strScript & "}" & vbCrLf
            strScript = strScript & "}));" & vbCrLf
            strScript = strScript & "});" & vbCrLf


            strScript = "<script type='text/javascript'>" & strScript & "</" & "script>"

            Return strScript

        Catch exc As Exception
            APP_BLL.WriteLog(exc.Message + " : " + exc.StackTrace)
            Return ""
        End Try

    End Function
    Public Shared Function Plot_AmCharts_OneLine_Graph(ByVal dt As DataTable, ByVal XAxis As String, ByVal YAxis As String, ByVal YAxisTitle As String, ByVal GraphID As String) As String
        Try
            Dim scr As String = "script"
            Dim strScript As String = ""


            Dim GraphString As String = ""
            Dim dt1 As DataTable = dt
            Dim i As Integer = 0
            If dt1.Rows.Count > 0 Then
                For i = 0 To dt1.Rows.Count - 1
                    Dim TheData As String = ""
                    Dim TheDate As Date
                    Dim TheYear As String = ""
                    Dim TheMonth As String = ""
                    Dim TheDay As String = ""
                    TheDate = CDate(dt1.Rows(i).Item(XAxis))
                    TheYear = TheDate.Year
                    TheMonth = TheDate.Month
                    TheDay = TheDate.Day
                    TheData = dt1.Rows(i).Item(YAxis).ToString
                    GraphString = GraphString & "chartData.push({date: new Date(" & TheYear & "," & TheMonth - 1 & "," & TheDay & "), " & YAxis & ": " & TheData & "});" & vbCrLf
                Next
            Else
                'no data
            End If



            strScript = strScript & "var chart;" & vbCrLf
            strScript = strScript & "var chartData = [];" & vbCrLf
            strScript = strScript & "var chartCursor;" & vbCrLf

            strScript = strScript & "AmCharts.ready(function () {" & vbCrLf
            strScript = strScript & GraphString & vbCrLf

            '// SERIAL CHART
            strScript = strScript & "chart = new AmCharts.AmSerialChart();" & vbCrLf
            strScript = strScript & "chart.dataProvider = chartData;" & vbCrLf
            strScript = strScript & "chart.categoryField = ""date"";" & vbCrLf
            strScript = strScript & "chart.balloon.bulletSize = 5;" & vbCrLf

            '// AXES
            '// category
            strScript = strScript & "var categoryAxis = chart.categoryAxis;" & vbCrLf
            strScript = strScript & "categoryAxis.parseDates = true;" & vbCrLf '// as our data is date-based, we set parseDates to true"
            strScript = strScript & "categoryAxis.minPeriod = ""DD"";" & vbCrLf '// our data is daily, so we set minPeriod to DD"
            strScript = strScript & "categoryAxis.dashLength = 1;" & vbCrLf
            strScript = strScript & "categoryAxis.minorGridEnabled = true;" & vbCrLf
            strScript = strScript & "categoryAxis.twoLineMode = true;" & vbCrLf
            strScript = strScript & "categoryAxis.dateFormats = [{period: 'fff',format: 'JJ:NN:SS'}," & vbCrLf
            strScript = strScript & "{period: 'ss',format: 'JJ:NN:SS'},{period: 'mm',format: 'JJ:NN'}," & vbCrLf
            strScript = strScript & "{period: 'hh',format: 'JJ:NN'},{period: 'DD',format: 'DD'}," & vbCrLf
            strScript = strScript & "{period: 'WW',format: 'DD'},{period: 'MM',format: 'MMM'}," & vbCrLf
            strScript = strScript & "{period: 'YYYY',format: 'YYYY'}];" & vbCrLf
            strScript = strScript & "categoryAxis.axisColor = ""#DADADA"";" & vbCrLf

            '//value
            strScript = strScript & "var valueAxis = new AmCharts.ValueAxis();" & vbCrLf
            strScript = strScript & "valueAxis.axisAlpha = 0;" & vbCrLf
            strScript = strScript & "valueAxis.dashLength = 1;" & vbCrLf
            strScript = strScript & "chart.addValueAxis(valueAxis);" & vbCrLf

            '//graph
            strScript = strScript & "var graph = new AmCharts.AmGraph();" & vbCrLf
            strScript = strScript & "graph.title = """ & YAxisTitle & " "";" & vbCrLf
            strScript = strScript & "graph.balloonText = """ & YAxisTitle & " : <b>[[value]]</b> "";" & vbCrLf
            strScript = strScript & "graph.valueField = """ & YAxis & """;" & vbCrLf ' visits
            strScript = strScript & "graph.bullet = ""round"";" & vbCrLf
            strScript = strScript & "graph.bulletBorderColor = ""#FFFFFF"";" & vbCrLf
            strScript = strScript & "graph.bulletBorderThickness = 2;" & vbCrLf
            strScript = strScript & "graph.bulletBorderAlpha = 1;" & vbCrLf
            strScript = strScript & "graph.lineThickness = 2;" & vbCrLf
            strScript = strScript & "graph.lineColor = ""#4d77cc"";" & vbCrLf  'new color : #4d77cc    old color : #54728c
            strScript = strScript & "graph.negativeLineColor = ""#000000"";" & vbCrLf
            strScript = strScript & "graph.hideBulletsCount = 50;" & vbCrLf '// this makes the chart to hide bullets when there are more than 50 series in selection"
            strScript = strScript & "chart.addGraph(graph);" & vbCrLf

            '//LEGEND
            strScript = strScript & "var legend = new AmCharts.AmLegend();" & vbCrLf
            strScript = strScript & "legend.useGraphSettings= true;" & vbCrLf
            strScript = strScript & "chart.addLegend(legend);" & vbCrLf

            '// CURSOR
            strScript = strScript & "chartCursor = new AmCharts.ChartCursor();" & vbCrLf
            strScript = strScript & "chartCursor.cursorPosition = ""mouse"";" & vbCrLf
            strScript = strScript & "chartCursor.pan = false;" & vbCrLf '// set it to fals if you want the cursor to work in "select" mode
            strScript = strScript & "chart.addChartCursor(chartCursor);" & vbCrLf

            strScript = strScript & "chart.creditsPosition = ""bottom-right"";" & vbCrLf

            '// WRITE
            strScript = strScript & "chart.write(""" & GraphID & """);" & vbCrLf 'chartdiv
            strScript = strScript & "});" & vbCrLf




            ''strScript = strScript & GraphString & vbCrLf 

            'strScript = "<script type='text/javascript'>" & strScript & "</" & "script>"
            strScript = "<script>" & strScript & "</" & "script>"


            Return strScript

        Catch exc As Exception
            APP_BLL.WriteLog(exc.Message + " : " + exc.StackTrace)
            Return ""
        End Try

    End Function

    Public Shared Function Plot_AmChart_PieChart3D(ByVal dt As DataTable, ByVal XAxis As String, ByVal YAxis As String, ByVal YAxisTitle As String, ByVal GraphID As String) As String
        Dim strScript As String = ""


        Dim GraphString As String = ""
        Dim dt1 As DataTable = dt
        Dim i As Integer = 0
        If dt1.Rows.Count > 0 Then
            For i = 0 To dt1.Rows.Count - 1
                Dim TheData As String = ""
                Dim TheName As String = ""
                TheName = dt1.Rows(i).Item(XAxis).ToString
                TheData = dt1.Rows(i).Item(YAxis).ToString
                If i = dt1.Rows.Count - 1 Then
                    GraphString = GraphString & "{""" & XAxis & """: """ & TheName & """,""" & YAxis & """:" & TheData & "}" & vbCrLf
                Else
                    GraphString = GraphString & "{""" & XAxis & """: """ & TheName & """,""" & YAxis & """:" & TheData & "}," & vbCrLf
                End If


            Next
        Else
            'no data
        End If

        Try
            strScript = strScript & " am4core.useTheme(am4themes_animated); " & vbCrLf
            ''strScript = strScript & "var chart = am4core.create(""" & GraphID & """, am4charts.PieChart); " & vbCrLf
            strScript = strScript & " var chart = am4core.create(""" & GraphID & """, am4charts.PieChart3D);" & vbCrLf
            strScript = strScript & " chart.innerRadius = am4core.percent(40);" & vbCrLf
            strScript = strScript & "chart.data = [ " & vbCrLf
            strScript = strScript & GraphString & vbCrLf
            strScript = strScript & "];" & vbCrLf
            strScript = strScript & "var pieSeries = chart.series.push(new am4charts.PieSeries3D());" & vbCrLf
            strScript = strScript & "pieSeries.dataFields.value = """ & YAxis & """;" & vbCrLf
            strScript = strScript & "pieSeries.dataFields.category = """ & XAxis & """;" & vbCrLf
            strScript = strScript & "pieSeries.slices.template.propertyFields.fill = ""color"";" & vbCrLf
            strScript = strScript & "pieSeries.slices.template.stroke = am4core.color(""#fff"");" & vbCrLf
            strScript = strScript & "pieSeries.slices.template.strokeWidth = 2;" & vbCrLf
            strScript = strScript & "pieSeries.slices.template.strokeOpacity = 1;" & vbCrLf

            '// Disabling labels And ticks on inner circle" & vbCrLf
            strScript = strScript & "pieSeries.labels.template.disabled = true;" & vbCrLf
            strScript = strScript & "pieSeries.ticks.template.disabled = true;" & vbCrLf

            '// Disable sliding out of slices" & vbCrLf
            strScript = strScript & "pieSeries.slices.template.states.getKey(""hover"").properties.shiftRadius = 0;" & vbCrLf
            strScript = strScript & "pieSeries.slices.template.states.getKey(""hover"").properties.scale = 1.1;" & vbCrLf

            ''  strScript = strScript & "chart.legend = new am4charts.Legend();" & vbCrLf

            strScript = "<script>" & strScript & "</" & "script>"
            Return strScript

        Catch exc As Exception
            ''APP_BLL.WriteLog(exc.Message + " : " + exc.StackTrace)
            Return ""
        End Try

    End Function

    Public Shared Function Plot_AmCharts_ThreeLine_Graph(ByVal dt As DataTable, ByVal XAxis As String, ByVal YAxis1 As String, ByVal YAxis1Title As String, ByVal YAxis2 As String, ByVal YAxis2Title As String, ByVal YAxis3 As String, ByVal YAxis3Title As String, ByVal GraphID As String) As String
        Try
            Dim scr As String = "script"
            Dim strScript As String = ""


            Dim GraphString As String = ""
            Dim dt1 As DataTable = dt
            Dim i As Integer = 0
            If dt1.Rows.Count > 0 Then
                For i = 0 To dt1.Rows.Count - 1
                    Dim TheData1 As String = ""
                    Dim TheData2 As String = ""
                    Dim TheData3 As String = ""
                    Dim TheDate As Date
                    Dim TheYear As String = ""
                    Dim TheMonth As String = ""
                    Dim TheDay As String = ""
                    TheDate = CDate(dt1.Rows(i).Item(XAxis))
                    TheYear = TheDate.Year
                    TheMonth = TheDate.Month
                    TheDay = TheDate.Day
                    TheData1 = dt1.Rows(i).Item(YAxis1).ToString
                    TheData2 = dt1.Rows(i).Item(YAxis2).ToString
                    TheData3 = dt1.Rows(i).Item(YAxis3).ToString
                    'GraphString = GraphString & "chartData.push({date: new Date(" & TheYear & "," & TheMonth - 1 & "," & TheDay & "), " & YAxis & ": " & TheData & "});" & vbCrLf
                    GraphString = GraphString & "chartData.push({date: new Date(" & TheYear & "," & TheMonth - 1 & "," & TheDay & ")"

                    If YAxis1 <> "" Then
                        GraphString = GraphString & ", " & YAxis1 & ": " & TheData1
                    End If

                    If YAxis2 <> "" Then
                        GraphString = GraphString & ", " & YAxis2 & ": " & TheData2

                    End If

                    If YAxis3 <> "" Then
                        GraphString = GraphString & ", " & YAxis3 & ": " & TheData3

                    End If

                    GraphString = GraphString & "});" & vbCrLf

                    'strScript = strScript & "chartData.push({date: new Date(2014,5,5),visits: 206});" & vbCrLf
                Next
            Else
                'no data
            End If



            strScript = strScript & "var chart;" & vbCrLf
            strScript = strScript & "var chartData = [];" & vbCrLf
            strScript = strScript & "var chartCursor;" & vbCrLf

            strScript = strScript & "AmCharts.ready(function () {" & vbCrLf
            strScript = strScript & GraphString & vbCrLf
            'strScript = strScript & "chartData.push({date: new Date(2014,5,5),visits: 206});" & vbCrLf
            'strScript = strScript & "chartData.push({date: new Date(2014,5,6),visits: 1475});" & vbCrLf
            'strScript = strScript & "chartData.push({date: new Date(2014,5,7),visits: 35});" & vbCrLf
            'strScript = strScript & "chartData.push({date: new Date(2014,5,8),visits: 860});" & vbCrLf
            'strScript = strScript & "chartData.push({date: new Date(2014,5,9),visits: 165});" & vbCrLf
            'strScript = strScript & "chartData.push({date: new Date(2014,5,10),visits: 127});" & vbCrLf

            '// SERIAL CHART
            strScript = strScript & "chart = new AmCharts.AmSerialChart();" & vbCrLf
            strScript = strScript & "chart.dataProvider = chartData;" & vbCrLf
            strScript = strScript & "chart.categoryField = ""date"";" & vbCrLf
            strScript = strScript & "chart.balloon.bulletSize = 5;" & vbCrLf

            '// AXES
            '// category
            strScript = strScript & "var categoryAxis = chart.categoryAxis;" & vbCrLf
            strScript = strScript & "categoryAxis.parseDates = true;" & vbCrLf '// as our data is date-based, we set parseDates to true"
            strScript = strScript & "categoryAxis.minPeriod = ""DD"";" & vbCrLf '// our data is daily, so we set minPeriod to DD"
            strScript = strScript & "categoryAxis.dashLength = 1;" & vbCrLf
            strScript = strScript & "categoryAxis.minorGridEnabled = true;" & vbCrLf
            strScript = strScript & "categoryAxis.twoLineMode = true;" & vbCrLf
            strScript = strScript & "categoryAxis.dateFormats = [{period: 'fff',format: 'JJ:NN:SS'}," & vbCrLf
            strScript = strScript & "{period: 'ss',format: 'JJ:NN:SS'},{period: 'mm',format: 'JJ:NN'}," & vbCrLf
            strScript = strScript & "{period: 'hh',format: 'JJ:NN'},{period: 'DD',format: 'DD'}," & vbCrLf
            strScript = strScript & "{period: 'WW',format: 'DD'},{period: 'MM',format: 'MMM'}," & vbCrLf
            strScript = strScript & "{period: 'YYYY',format: 'YYYY'}];" & vbCrLf
            strScript = strScript & "categoryAxis.axisColor = ""#DADADA"";" & vbCrLf

            '//value
            strScript = strScript & "var valueAxis = new AmCharts.ValueAxis();" & vbCrLf
            strScript = strScript & "valueAxis.axisAlpha = 0;" & vbCrLf
            strScript = strScript & "valueAxis.dashLength = 1;" & vbCrLf
            strScript = strScript & "chart.addValueAxis(valueAxis);" & vbCrLf

            '//graph
            If YAxis1 <> "" Then
                strScript = strScript & "var graph = new AmCharts.AmGraph();" & vbCrLf
                strScript = strScript & "graph.title = """ & YAxis1Title & " "";" & vbCrLf
                strScript = strScript & "graph.balloonText = """ & YAxis1Title & " : <b>[[value]]</b> "";" & vbCrLf
                strScript = strScript & "graph.valueField = """ & YAxis1 & """;" & vbCrLf ' visits
                strScript = strScript & "graph.bullet = ""round"";" & vbCrLf
                strScript = strScript & "graph.bulletBorderColor = ""#FFFFFF"";" & vbCrLf
                strScript = strScript & "graph.bulletBorderThickness = 2;" & vbCrLf
                strScript = strScript & "graph.bulletBorderAlpha = 1;" & vbCrLf
                strScript = strScript & "graph.lineThickness = 2;" & vbCrLf
                strScript = strScript & "graph.lineColor = ""#000000"";" & vbCrLf
                strScript = strScript & "graph.negativeLineColor = ""#000000"";" & vbCrLf
                strScript = strScript & "graph.hideBulletsCount = 50;" & vbCrLf '// this makes the chart to hide bullets when there are more than 50 series in selection"
                strScript = strScript & "chart.addGraph(graph);" & vbCrLf
            End If


            If YAxis2 <> "" Then
                strScript = strScript & "var graph = new AmCharts.AmGraph();" & vbCrLf
                strScript = strScript & "graph.title = """ & YAxis2Title & " "";" & vbCrLf
                strScript = strScript & "graph.balloonText = """ & YAxis2Title & " : <b>[[value]]</b> "";" & vbCrLf
                strScript = strScript & "graph.valueField = """ & YAxis2 & """;" & vbCrLf ' visits
                strScript = strScript & "graph.bullet = ""round"";" & vbCrLf
                strScript = strScript & "graph.bulletBorderColor = ""#FFFFFF"";" & vbCrLf
                strScript = strScript & "graph.bulletBorderThickness = 2;" & vbCrLf
                strScript = strScript & "graph.bulletBorderAlpha = 1;" & vbCrLf
                strScript = strScript & "graph.lineThickness = 2;" & vbCrLf
                strScript = strScript & "graph.lineColor = ""#006600"";" & vbCrLf
                strScript = strScript & "graph.negativeLineColor = ""#000000"";" & vbCrLf
                strScript = strScript & "graph.hideBulletsCount = 50;" & vbCrLf '// this makes the chart to hide bullets when there are more than 50 series in selection"
                strScript = strScript & "chart.addGraph(graph);" & vbCrLf
            End If


            If YAxis3 <> "" Then
                strScript = strScript & "var graph = new AmCharts.AmGraph();" & vbCrLf
                strScript = strScript & "graph.title = """ & YAxis3Title & " "";" & vbCrLf
                strScript = strScript & "graph.balloonText = """ & YAxis3Title & " : <b>[[value]]</b> "";" & vbCrLf
                strScript = strScript & "graph.valueField = """ & YAxis3 & """;" & vbCrLf ' visits
                strScript = strScript & "graph.bullet = ""round"";" & vbCrLf
                strScript = strScript & "graph.bulletBorderColor = ""#FFFFFF"";" & vbCrLf
                strScript = strScript & "graph.bulletBorderThickness = 2;" & vbCrLf
                strScript = strScript & "graph.bulletBorderAlpha = 1;" & vbCrLf
                strScript = strScript & "graph.lineThickness = 2;" & vbCrLf
                strScript = strScript & "graph.lineColor = ""#800000"";" & vbCrLf
                strScript = strScript & "graph.negativeLineColor = ""#000000"";" & vbCrLf
                strScript = strScript & "graph.hideBulletsCount = 50;" & vbCrLf '// this makes the chart to hide bullets when there are more than 50 series in selection"
                strScript = strScript & "chart.addGraph(graph);" & vbCrLf
            End If

            '//LEGEND
            strScript = strScript & "var legend = new AmCharts.AmLegend();" & vbCrLf
            strScript = strScript & "legend.useGraphSettings= true;" & vbCrLf
            strScript = strScript & "chart.addLegend(legend);" & vbCrLf


            '// CURSOR
            strScript = strScript & "chartCursor = new AmCharts.ChartCursor();" & vbCrLf
            strScript = strScript & "chartCursor.cursorPosition = ""mouse"";" & vbCrLf
            strScript = strScript & "chartCursor.pan = false;" & vbCrLf '// set it to fals if you want the cursor to work in "select" mode
            strScript = strScript & "chart.addChartCursor(chartCursor);" & vbCrLf

            strScript = strScript & "chart.creditsPosition = ""bottom-right"";" & vbCrLf

            '// WRITE
            strScript = strScript & "chart.write(""" & GraphID & """);" & vbCrLf 'chartdiv
            strScript = strScript & "});" & vbCrLf




            ''strScript = strScript & GraphString & vbCrLf 

            'strScript = "<script type='text/javascript'>" & strScript & "</" & "script>"
            strScript = "<script>" & strScript & "</" & "script>"


            Return strScript

        Catch exc As Exception
            APP_BLL.WriteLog(exc.Message + " : " + exc.StackTrace)
            Return ""
        End Try

    End Function


    Public Shared Function Plot_AmCharts_OneBar_Graph(ByVal dt As DataTable, ByVal XAxis As String, ByVal YAxis As String, ByVal YAxisTitle As String, ByVal GraphID As String) As String
        Try
            Dim scr As String = "script"
            Dim strScript As String = ""


            Dim GraphString As String = ""
            Dim dt1 As DataTable = dt
            Dim i As Integer = 0
            If dt1.Rows.Count > 0 Then
                For i = 0 To dt1.Rows.Count - 1
                    Dim TheData As String = ""
                    Dim TheName As String = ""
                    TheName = dt1.Rows(i).Item(XAxis).ToString
                    TheData = dt1.Rows(i).Item(YAxis).ToString
                    If i = dt1.Rows.Count - 1 Then
                        GraphString = GraphString & "{""" & XAxis & """: """ & TheName & """,""" & YAxis & """:" & TheData & "}" & vbCrLf
                    Else
                        GraphString = GraphString & "{""" & XAxis & """: """ & TheName & """,""" & YAxis & """:" & TheData & "}," & vbCrLf
                    End If


                Next
            Else
                'no data
            End If


            strScript = strScript & "var barchart;" & vbCrLf

            strScript = strScript & "var barchartData = [" & vbCrLf
            strScript = strScript & GraphString & vbCrLf
            strScript = strScript & "];" & vbCrLf


            strScript = strScript & "AmCharts.ready(function () {" & vbCrLf
            '// SERIAL CHART
            strScript = strScript & "barchart = new AmCharts.AmSerialChart();" & vbCrLf
            strScript = strScript & "barchart.dataProvider = barchartData;" & vbCrLf
            strScript = strScript & "barchart.categoryField = """ & XAxis & """;" & vbCrLf
            strScript = strScript & "barchart.startDuration = 1;" & vbCrLf

            '// AXES
            '// category
            strScript = strScript & "var categoryAxis = barchart.categoryAxis;" & vbCrLf
            strScript = strScript & "categoryAxis.labelRotation = 45;" & vbCrLf  ' 0,1   === Possible values from -90 to 90.
            strScript = strScript & "categoryAxis.gridPosition = ""start"";" & vbCrLf

            '// value
            '// in case you don't want to change default settings of value axis,
            '// you don't need to create it, as one value axis is created automatically.

            '// GRAPH
            strScript = strScript & "var bargraph = new AmCharts.AmGraph();" & vbCrLf
            strScript = strScript & "bargraph.valueField = """ & YAxis & """;" & vbCrLf
            strScript = strScript & "bargraph.balloonText = """ & YAxisTitle & " : <b>[[value]]</b> "";" & vbCrLf
            strScript = strScript & "bargraph.type = ""column"";" & vbCrLf
            strScript = strScript & "bargraph.lineAlpha = 0;" & vbCrLf
            strScript = strScript & "bargraph.fillAlphas = 0.8;" & vbCrLf
            strScript = strScript & "barchart.addGraph(bargraph);" & vbCrLf

            '// CURSOR
            strScript = strScript & "var barchartCursor = new AmCharts.ChartCursor();" & vbCrLf
            strScript = strScript & "barchartCursor.cursorAlpha = 0;" & vbCrLf
            strScript = strScript & "barchartCursor.zoomable = true;" & vbCrLf
            strScript = strScript & "barchartCursor.categoryBalloonEnabled = false;" & vbCrLf
            strScript = strScript & "barchart.addChartCursor(barchartCursor);" & vbCrLf

            strScript = strScript & "barchart.creditsPosition = ""top-right"";" & vbCrLf
            strScript = strScript & "barchart.write(""" & GraphID & """);" & vbCrLf 'chartdiv
            strScript = strScript & "});" & vbCrLf

            strScript = "<script>" & strScript & "</" & "script>"

            Return strScript

        Catch exc As Exception
            APP_BLL.WriteLog(exc.Message + " : " + exc.StackTrace)
            Return ""
        End Try

    End Function
    Public Shared Function Plot_AmCharts_ThreeBar_Graph(ByVal dt As DataTable, ByVal XAxis As String, ByVal YAxis1 As String, ByVal YAxis1Title As String, ByVal YAxis1Color As String, ByVal YAxis2 As String, ByVal YAxis2Title As String, ByVal YAxis2Color As String, ByVal YAxis3 As String, ByVal YAxis3Title As String, ByVal YAxis3Color As String, ByVal GraphID As String) As String


        Try
            Dim scr As String = "script"
            Dim strScript As String = ""


            Dim GraphString As String = ""
            Dim dt1 As DataTable = dt
            Dim i As Integer = 0
            If dt1.Rows.Count > 0 Then
                For i = 0 To dt1.Rows.Count - 1
                    Dim TheData1 As String = ""
                    Dim TheData2 As String = ""
                    Dim TheData3 As String = ""
                    Dim TheName As String = ""
                    TheName = dt1.Rows(i).Item(XAxis).ToString
                    TheData1 = dt1.Rows(i).Item(YAxis1).ToString
                    TheData2 = dt1.Rows(i).Item(YAxis2).ToString
                    TheData3 = dt1.Rows(i).Item(YAxis3).ToString
                    If i = dt1.Rows.Count - 1 Then
                        GraphString = GraphString & "{""" & XAxis & """: """ & TheName & """,""" & YAxis1 & """:" & TheData1 & ",""" & YAxis2 & """:" & TheData2 & ",""" & YAxis3 & """:" & TheData3 & "}" & vbCrLf
                    Else
                        GraphString = GraphString & "{""" & XAxis & """: """ & TheName & """,""" & YAxis1 & """:" & TheData1 & ",""" & YAxis2 & """:" & TheData2 & ",""" & YAxis3 & """:" & TheData3 & "}," & vbCrLf
                    End If


                Next
            Else
                'no data
            End If


            strScript = strScript & "var barchart;" & vbCrLf

            strScript = strScript & "var barchartData = [" & vbCrLf
            strScript = strScript & GraphString & vbCrLf
            strScript = strScript & "];" & vbCrLf


            strScript = strScript & "AmCharts.ready(function () {" & vbCrLf
            '// SERIAL CHART
            strScript = strScript & "barchart = new AmCharts.AmSerialChart();" & vbCrLf
            strScript = strScript & "barchart.dataProvider = barchartData;" & vbCrLf
            strScript = strScript & "barchart.categoryField = """ & XAxis & """;" & vbCrLf
            strScript = strScript & "barchart.startDuration = 1;" & vbCrLf


            strScript = strScript & "barchart.plotAreaBorderColor = ""#DADADA"";" & vbCrLf
            strScript = strScript & "barchart.plotAreaBorderAlpha = 1;" & vbCrLf
            '// this single line makes the chart a bar chart
            strScript = strScript & "barchart.rotate = false;" & vbCrLf



            '// AXES
            '// category
            strScript = strScript & "var categoryAxis = barchart.categoryAxis;" & vbCrLf
            'strScript = strScript & "categoryAxis.labelRotation = 0;" & vbCrLf
            strScript = strScript & "categoryAxis.gridPosition = ""start"";" & vbCrLf
            strScript = strScript & "categoryAxis.gridAlpha = 0.1;" & vbCrLf
            strScript = strScript & "categoryAxis.axisAlpha = 0;" & vbCrLf


            '// Value
            strScript = strScript & "var valueAxis = new AmCharts.ValueAxis();" & vbCrLf
            strScript = strScript & "valueAxis.axisAlpha = 0;" & vbCrLf
            strScript = strScript & "valueAxis.gridAlpha = 0.1;" & vbCrLf
            strScript = strScript & "valueAxis.position = ""bottom"";" & vbCrLf
            strScript = strScript & "barchart.addValueAxis(valueAxis);" & vbCrLf



            '// GRAPH
            If YAxis1 <> "" Then
                strScript = strScript & "var bargraph1 = new AmCharts.AmGraph();" & vbCrLf
                strScript = strScript & "bargraph1.type = ""column"";" & vbCrLf
                strScript = strScript & "bargraph1.title = """ & YAxis1Title & """;" & vbCrLf
                strScript = strScript & "bargraph1.valueField = """ & YAxis1 & """;" & vbCrLf
                strScript = strScript & "bargraph1.balloonText = """ & YAxis1Title & " : <b>[[value]]</b> "";" & vbCrLf
                strScript = strScript & "bargraph1.lineAlpha = 0;" & vbCrLf
                strScript = strScript & "bargraph1.fillAlphas = 1;" & vbCrLf
                strScript = strScript & "bargraph1.fillColors = """ & YAxis1Color & """;" & vbCrLf
                strScript = strScript & "barchart.addGraph(bargraph1);" & vbCrLf
            End If

            If YAxis2 <> "" Then
                strScript = strScript & "var bargraph2 = new AmCharts.AmGraph();" & vbCrLf
                strScript = strScript & "bargraph2.type = ""column"";" & vbCrLf
                strScript = strScript & "bargraph2.title = """ & YAxis2Title & """;" & vbCrLf
                strScript = strScript & "bargraph2.valueField = """ & YAxis2 & """;" & vbCrLf
                strScript = strScript & "bargraph2.balloonText = """ & YAxis2Title & " : <b>[[value]]</b> "";" & vbCrLf
                strScript = strScript & "bargraph2.lineAlpha = 0;" & vbCrLf
                strScript = strScript & "bargraph2.fillAlphas = 1;" & vbCrLf
                strScript = strScript & "bargraph2.fillColors = """ & YAxis2Color & """;" & vbCrLf
                strScript = strScript & "barchart.addGraph(bargraph2);" & vbCrLf
            End If

            If YAxis3 <> "" Then
                strScript = strScript & "var bargraph3 = new AmCharts.AmGraph();" & vbCrLf
                strScript = strScript & "bargraph3.type = ""column"";" & vbCrLf
                strScript = strScript & "bargraph3.title = """ & YAxis3Title & """;" & vbCrLf
                strScript = strScript & "bargraph3.valueField = """ & YAxis3 & """;" & vbCrLf
                strScript = strScript & "bargraph3.balloonText = """ & YAxis3Title & " : <b>[[value]]</b> "";" & vbCrLf
                strScript = strScript & "bargraph3.lineAlpha = 0;" & vbCrLf
                strScript = strScript & "bargraph3.fillAlphas = 1;" & vbCrLf
                strScript = strScript & "bargraph3.fillColors = """ & YAxis3Color & """;" & vbCrLf
                strScript = strScript & "barchart.addGraph(bargraph3);" & vbCrLf
            End If




            '// LEGEND
            strScript = strScript & "var barlegend = new AmCharts.AmLegend();" & vbCrLf
            strScript = strScript & "barchart.addLegend(barlegend);" & vbCrLf




            ''// CURSOR
            'strScript = strScript & "var barchartCursor = new AmCharts.ChartCursor();" & vbCrLf
            'strScript = strScript & "barchartCursor.cursorAlpha = 0;" & vbCrLf
            'strScript = strScript & "barchartCursor.zoomable = true;" & vbCrLf
            'strScript = strScript & "barchartCursor.categoryBalloonEnabled = false;" & vbCrLf
            'strScript = strScript & "barchart.addChartCursor(barchartCursor);" & vbCrLf

            strScript = strScript & "barchart.creditsPosition = ""top-right"";" & vbCrLf
            strScript = strScript & "barchart.write(""" & GraphID & """);" & vbCrLf 'chartdiv
            strScript = strScript & "});" & vbCrLf

            strScript = "<script>" & strScript & "</" & "script>"

            Return strScript

        Catch exc As Exception
            APP_BLL.WriteLog(exc.Message + " : " + exc.StackTrace)
            Return ""
        End Try

    End Function
    Public Shared Function Plot_AmCharts_OneBar_Graph_Backup(ByVal dt As DataTable, ByVal XAxis As String, ByVal YAxis As String, ByVal YAxisTitle As String, ByVal GraphID As String) As String
        Try
            Dim scr As String = "script"
            Dim strScript As String = ""


            Dim GraphString As String = ""
            Dim dt1 As DataTable = dt
            Dim i As Integer = 0
            If dt1.Rows.Count > 0 Then
                For i = 0 To dt1.Rows.Count - 1
                    Dim TheData As String = ""
                    Dim TheName As String = ""
                    TheName = dt1.Rows(i).Item(XAxis).ToString
                    TheData = dt1.Rows(i).Item(YAxis).ToString
                    If i = dt1.Rows.Count - 1 Then
                        GraphString = GraphString & "{""" & XAxis & """: """ & TheName & """,""" & YAxis & """:" & TheData & "}" & vbCrLf
                    Else
                        GraphString = GraphString & "{""" & XAxis & """: """ & TheName & """,""" & YAxis & """:" & TheData & "}," & vbCrLf
                    End If


                Next
            Else
                'no data
            End If


            strScript = strScript & "var barchart;" & vbCrLf

            strScript = strScript & "var barchartData = [" & vbCrLf
            strScript = strScript & GraphString & vbCrLf
            strScript = strScript & "];" & vbCrLf


            strScript = strScript & "AmCharts.ready(function () {" & vbCrLf
            '// SERIAL CHART
            strScript = strScript & "barchart = new AmCharts.AmSerialChart();" & vbCrLf
            strScript = strScript & "barchart.dataProvider = barchartData;" & vbCrLf
            strScript = strScript & "barchart.categoryField = """ & XAxis & """;" & vbCrLf
            strScript = strScript & "barchart.startDuration = 1;" & vbCrLf

            '// AXES
            '// category
            strScript = strScript & "var categoryAxis = barchart.categoryAxis;" & vbCrLf
            strScript = strScript & "categoryAxis.labelRotation = 0;" & vbCrLf  ' 0,1   === Possible values from -90 to 90.
            strScript = strScript & "categoryAxis.gridPosition = ""start"";" & vbCrLf

            '// value
            '// in case you don't want to change default settings of value axis,
            '// you don't need to create it, as one value axis is created automatically.

            '// GRAPH
            strScript = strScript & "var bargraph = new AmCharts.AmGraph();" & vbCrLf
            strScript = strScript & "bargraph.valueField = """ & YAxis & """;" & vbCrLf
            strScript = strScript & "bargraph.balloonText = """ & YAxisTitle & " : <b>[[value]]</b> "";" & vbCrLf
            strScript = strScript & "bargraph.type = ""column"";" & vbCrLf
            strScript = strScript & "bargraph.lineAlpha = 0;" & vbCrLf
            strScript = strScript & "bargraph.fillAlphas = 0.8;" & vbCrLf
            strScript = strScript & "barchart.addGraph(bargraph);" & vbCrLf

            '// CURSOR
            strScript = strScript & "var barchartCursor = new AmCharts.ChartCursor();" & vbCrLf
            strScript = strScript & "barchartCursor.cursorAlpha = 0;" & vbCrLf
            strScript = strScript & "barchartCursor.zoomable = true;" & vbCrLf
            strScript = strScript & "barchartCursor.categoryBalloonEnabled = false;" & vbCrLf
            strScript = strScript & "barchart.addChartCursor(barchartCursor);" & vbCrLf

            strScript = strScript & "barchart.creditsPosition = ""top-right"";" & vbCrLf
            strScript = strScript & "barchart.write(""" & GraphID & """);" & vbCrLf 'chartdiv
            strScript = strScript & "});" & vbCrLf

            strScript = "<script>" & strScript & "</" & "script>"

            Return strScript

        Catch exc As Exception
            APP_BLL.WriteLog(exc.Message + " : " + exc.StackTrace)
            Return ""
        End Try

    End Function
End Class