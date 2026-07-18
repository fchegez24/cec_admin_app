Imports Microsoft.VisualBasic
Imports Microsoft.ApplicationBlocks.Data
Imports System.IO
Imports System.Net
Imports Newtonsoft.Json
Imports System.Security.Cryptography

Public Class DAL_CUS_Customers
    Dim cn As SqlConnection
    Public Sub New()
        cn = New SqlConnection(DAL_ConnectionString.ConnectionString)
    End Sub
    Public Function CUS_Customers_Delete(ByVal CustomerID As Integer) As Boolean
        Try
            Dim params() As SqlParameter = {New SqlParameter("@CustomerID", CustomerID)}
            SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "CUS_Customers_Delete", params)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function CUS_Customers_Fetch(ByVal CustomerID As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@CustomerID", CustomerID)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "CUS_Customers_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function CUS_Customers_FetchByDateAndStatus(ByVal Status As Integer, ByVal datefrom As Date, dateTo As Date) As DataSet
        Try
            Dim params() As SqlParameter = {New SqlParameter("@Status", Status),
                                            New SqlParameter("@datefrom", datefrom),
                                            New SqlParameter("@dateTo", dateTo)}
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "CUS_Customers_FetchByDateAndStatus", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function

    Public Function Delete_Transaction_Progress(ByVal trans_ref As String) As Boolean
        Try
            cn.Open()
            Dim updateStmnt = "update CUS_Transaction_Progress set status=5 where trans_ref = '" + trans_ref + "'"
            Dim cmd As SqlCommand = New SqlCommand(updateStmnt, cn)
            Dim adap As SqlDataAdapter = New SqlDataAdapter()
            adap.InsertCommand = New SqlCommand(updateStmnt, cn)
            adap.InsertCommand.ExecuteNonQuery()
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function

    Public Function WS_API_CUS_Transaction_Progress_FetchByRef(ByVal trans_ref As String) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@trans_ref", trans_ref)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "WS_API_CUS_Transaction_Progress_FetchByRef", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function

    Public Function P4P_Transaction_Progress_FailedByDate(ByVal FecthDateFrom As Date, ByVal FecthDateTo As Date, ByVal ismerchant As Integer, ByVal merchantid As Integer, ByVal MeterNo As String, ByVal RefNo As String) As DataSet

        Try
            Dim params() As SqlParameter = {New SqlParameter("@FecthDateFrom", FecthDateFrom),
                                            New SqlParameter("@FecthDateTo", FecthDateTo),
                                            New SqlParameter("@ismerchant", ismerchant),
                                            New SqlParameter("@merchantId", merchantid),
                                            New SqlParameter("@MeterNo", MeterNo),
                                            New SqlParameter("@RefNo", RefNo)}
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "WS_API_CUS_Transaction_Progress_Fetch_ByDate_Failed", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function

    Public Function P4P_Transaction_Progress_FailedAll() As DataSet
        Try

            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "WS_API_CUS_Transaction_Progress_Fetch_All_Failed")
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function CUS_Customers_Insert(ByVal _CUS_CustomersInfo As CUS_CustomersInfo) As Boolean
        Try
            With _CUS_CustomersInfo
                Dim params() As SqlParameter = {New SqlParameter("@CustomerName", .CustomerName),
                                                New SqlParameter("@CustomerEmail", .CustomerEmail),
                                                New SqlParameter("@CustomerPhone", .CustomerPhone),
                                                New SqlParameter("@CustomerBalance", .CustomerBalance),
                                                New SqlParameter("@Password", .Password),
                                                New SqlParameter("@CustomerActive", .CustomerActive),
                                                New SqlParameter("@CreatedBy", .CreatedBy)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "CUS_Customers_Insert", params)
                Return True
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function CUS_Customers_Update(ByVal _CUS_CustomersInfo As CUS_CustomersInfo) As Boolean
        Try
            With _CUS_CustomersInfo
                Dim params() As SqlParameter = {New SqlParameter("@CustomerID", .CustomerID),
                                                New SqlParameter("@CustomerName", .CustomerName),
                                                New SqlParameter("@CustomerEmail", .CustomerEmail),
                                                New SqlParameter("@CustomerPhone", .CustomerPhone),
                                                New SqlParameter("@CustomerActive", .CustomerActive)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "CUS_Customers_Update", params)
                Return True
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function CUS_Customers_ForgotPassword(ByVal CustomerEmail As String) As DataSet
        Try
            Dim params() As SqlParameter = {New SqlParameter("@CustomerEmail", CustomerEmail)}
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "CUS_Customers_ForgotPassword", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function CUS_Customers_NewPassword(ByVal CustomerEmail As String, ByVal Password As String) As Boolean
        Try
            Dim params() As SqlParameter = {New SqlParameter("@CustomerEmail", CustomerEmail),
                                            New SqlParameter("@Password", Password)}

            SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "CUS_Customers_NewPassword", params)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function CUS_Customers_CheckIfExists(ByVal CustomerEmail As String) As DataSet
        Try
            Dim params() As SqlParameter = {New SqlParameter("@CustomerEmail", CustomerEmail)}
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "CUS_Customers_CheckIfExists", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function CUS_Customers_Filter(ByVal CustomerName As String, ByVal CustomerEmail As String, ByVal CustomerPhone As String) As DataSet
        Try
            Dim params() As SqlParameter = {New SqlParameter("@CustomerName", CustomerName),
                                            New SqlParameter("@CustomerEmail", CustomerEmail),
                                            New SqlParameter("@CustomerPhone", CustomerPhone)}
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "CUS_Customers_Filter", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function CUS_Customers_UpdateBalance(ByVal _CUS_CustomersInfo As CUS_CustomersInfo) As Boolean
        Try
            With _CUS_CustomersInfo
                Dim params() As SqlParameter = {New SqlParameter("@CustomerID", .CustomerID),
                                                New SqlParameter("@CustomerBalance", .CustomerBalance),
                                                New SqlParameter("@PaymentMethodCode", .merchantPayment.PaymentMethodCode),
                                                New SqlParameter("@PaymentMethod", .merchantPayment.PaymentMethod),
                                                New SqlParameter("@bankName", .merchantPayment.BankName),
                                                New SqlParameter("@BankingSlip", .merchantPayment.BankSlipNo),
                                                New SqlParameter("@CreatedBy", .CreatedBy)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "CUS_Customers_UpdateBalance", params)
                Return True
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Shared Function CertificateValidationCallBack(
        ByVal sender As Object, ByVal certificate As X509Certificates.X509Certificate,
        ByVal chain As X509Certificates.X509Chain, ByVal sslPolicyErrors As Net.Security.SslPolicyErrors
        ) As Boolean
        Return True
    End Function
    Public Function ReprocessTransaction(ByVal _JSON_P4PGenerateTokenWeb As JSON_P4PGenerateTokenWeb) As JSON_P4PGenerateTokenWebResponse
        Dim ThisResponse As New JSON_P4PGenerateTokenWebResponse


        Try
            Dim RequestJSON As String = ""
            Dim ResponseJSON As String = ""
            Dim TheURL As String = APP_BLL.URL_GenerateToken
            Dim _backendcall As New backendcall
            ServicePointManager.ServerCertificateValidationCallback = New Net.Security.RemoteCertificateValidationCallback(AddressOf CertificateValidationCallBack)
            ServicePointManager.SecurityProtocol = CType(3072, SecurityProtocolType)
            RequestJSON = JsonConvert.SerializeObject(_JSON_P4PGenerateTokenWeb)
            APP_BLL.WriteLog("Admin Reprocess" & RequestJSON)
            Dim myRequest As Net.HttpWebRequest = DirectCast(Net.HttpWebRequest.Create(TheURL), Net.HttpWebRequest)
            myRequest.Method = "POST"
            myRequest.ContentType = "application/json"
            Dim newStream As IO.Stream = myRequest.GetRequestStream()
            Dim streamWriter As IO.StreamWriter = New StreamWriter(newStream, System.Text.Encoding.ASCII)
            Dim soapRequest As String = RequestJSON
            streamWriter.Write(soapRequest)
            streamWriter.Close()

            Dim ReturnResponse As HttpWebResponse = CType(myRequest.GetResponse(), HttpWebResponse)
            Dim ReturnStream As Stream = ReturnResponse.GetResponseStream()
            Dim readStream As New StreamReader(ReturnStream, System.Text.Encoding.UTF8)
            ResponseJSON = readStream.ReadToEnd()
            ReturnResponse.Close()
            readStream.Close()

            APP_BLL.WriteLog("Admin Reprocess" & ResponseJSON)
            ThisResponse = JsonConvert.DeserializeObject(Of JSON_P4PGenerateTokenWebResponse)(ResponseJSON)

        Catch ex As Exception
            ThisResponse.statuscode = "97"
            ThisResponse.statusmessage = "Unable to reprocess transaction Admin site Exception "
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try

        Return ThisResponse
    End Function

    Public Function ADM_Complaints_SubmitComment(_CustomerComplains As CustomerComplains) As Boolean

        Dim lb_ret As Boolean
        Try
            With _CustomerComplains
                Dim params() As SqlParameter = {New SqlParameter("@ComplaintId", .ComplaintId),
                                                New SqlParameter("@ComplianState", .ComplianState),
                                                New SqlParameter("@ResolutionInfo", .ResolutionInfo),
                                                New SqlParameter("@ResolvedBy", .ResolvedBy)
                                            }
                SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_Complaints_SubmitComment", params)
            End With


            lb_ret = True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            lb_ret = False
        Finally
            cn.Close()
        End Try
        Return lb_ret
    End Function
    Public Function ADM_Complaints_UpdateStatus(ByVal ComplaintId As Integer, ByVal ComplianState As Integer) As Boolean
        Dim lb_ret As Boolean
        Try

            Dim params() As SqlParameter = {New SqlParameter("@ComplaintId", ComplaintId),
                                            New SqlParameter("@ComplianState", ComplianState)}

            SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_Complaints_UpdateStatus", params)
            lb_ret = True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            lb_ret = False
        Finally
            cn.Close()
        End Try
        Return lb_ret
    End Function
    Public Function ADM_Complaints_Fetch(ByVal ComplaintId As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@ComplaintId", ComplaintId)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_Complaints_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
End Class


Public Class CustomerComplains
    Private _ComplaintId As Integer
    Private _CustomerId As Integer
    Private _MerchantId As Integer
    Private _Email As String
    Private _Name As String
    Private _Phone As String
    Private _MeterNumber As String
    Private _TypeOfComplaint As String
    Private _AddationallyInfo As String
    Private _ResolutionInfo As String
    Private _ComplianState As String
    Private _ComplainDate As Date
    Private _ResolutionDate As Date
    Private _ResolvedBy As String


    Public Property ComplaintId As Integer
        Get
            Return _ComplaintId
        End Get
        Set(value As Integer)
            _ComplaintId = value
        End Set
    End Property

    Public Property CustomerId As Integer
        Get
            Return _CustomerId
        End Get
        Set(value As Integer)
            _CustomerId = value
        End Set
    End Property

    Public Property MerchantId As Integer
        Get
            Return _MerchantId
        End Get
        Set(value As Integer)
            _MerchantId = value
        End Set
    End Property

    Public Property Email As String
        Get
            Return _Email
        End Get
        Set(value As String)
            _Email = value
        End Set
    End Property

    Public Property Phone As String
        Get
            Return _Phone
        End Get
        Set(value As String)
            _Phone = value
        End Set
    End Property

    Public Property MeterNumber As String
        Get
            Return _MeterNumber
        End Get
        Set(value As String)
            _MeterNumber = value
        End Set
    End Property

    Public Property TypeOfComplaint As String
        Get
            Return _TypeOfComplaint
        End Get
        Set(value As String)
            _TypeOfComplaint = value
        End Set
    End Property

    Public Property AddationallyInfo As String
        Get
            Return _AddationallyInfo
        End Get
        Set(value As String)
            _AddationallyInfo = value
        End Set
    End Property

    Public Property ResolutionInfo As String
        Get
            Return _ResolutionInfo
        End Get
        Set(value As String)
            _ResolutionInfo = value
        End Set
    End Property

    Public Property ComplianState As String
        Get
            Return _ComplianState
        End Get
        Set(value As String)
            _ComplianState = value
        End Set
    End Property

    Public Property ComplainDate As Date
        Get
            Return _ComplainDate
        End Get
        Set(value As Date)
            _ComplainDate = value
        End Set
    End Property

    Public Property ResolutionDate As Date
        Get
            Return _ResolutionDate
        End Get
        Set(value As Date)
            _ResolutionDate = value
        End Set
    End Property

    Public Property Name As String
        Get
            Return _Name
        End Get
        Set(value As String)
            _Name = value
        End Set
    End Property

    Public Property ResolvedBy As String
        Get
            Return _ResolvedBy
        End Get
        Set(value As String)
            _ResolvedBy = value
        End Set
    End Property
End Class

Public Class Transaction_Progress

    Private _email As String
    Private _phonenumber As String
    Private _name As String
    Private _customerID As Integer
    Private _Merchantid As Integer
    Private _transactionID As Integer
    Private _transactionReference As String
    Private _meterType As String
    Private _meterNumber As String
    Private _amount As String
    Private _disco As String
    Private _paymentMode As String
    Private _paymentChannel As String
    Private _ReError As String
    Private _ind_payment As String


    Public Property email() As String
        Get
            Return _email
        End Get
        Set(ByVal Value As String)
            _email = Value
        End Set
    End Property
    Public Property phonenumber() As String
        Get
            Return _phonenumber
        End Get
        Set(ByVal Value As String)
            _phonenumber = Value
        End Set
    End Property
    Public Property name() As String
        Get
            Return _name
        End Get
        Set(ByVal Value As String)
            _name = Value
        End Set
    End Property
    Public Property Merchantid() As Integer
        Get
            Return _Merchantid
        End Get
        Set(ByVal Value As Integer)
            _Merchantid = Value
        End Set
    End Property
    Public Property customerID() As Integer
        Get
            Return _customerID
        End Get
        Set(ByVal Value As Integer)
            _customerID = Value
        End Set
    End Property
    Public Property transactionID() As Integer
        Get
            Return _transactionID
        End Get
        Set(ByVal Value As Integer)
            _transactionID = Value
        End Set
    End Property
    Public Property transactionReference() As String
        Get
            Return _transactionReference
        End Get
        Set(ByVal Value As String)
            _transactionReference = Value
        End Set
    End Property
    Public Property meterType() As String
        Get
            Return _meterType
        End Get
        Set(ByVal Value As String)
            _meterType = Value
        End Set
    End Property
    Public Property meterNumber() As String
        Get
            Return _meterNumber
        End Get
        Set(ByVal Value As String)
            _meterNumber = Value
        End Set
    End Property
    Public Property amount() As String
        Get
            Return _amount
        End Get
        Set(ByVal Value As String)
            _amount = Value
        End Set
    End Property
    Public Property disco() As String
        Get
            Return _disco
        End Get
        Set(ByVal Value As String)
            _disco = Value
        End Set
    End Property
    Public Property paymentMode() As String
        Get
            Return _paymentMode
        End Get
        Set(ByVal Value As String)
            _paymentMode = Value
        End Set
    End Property

    Public Property PaymentChannel As String
        Get
            Return _paymentChannel
        End Get
        Set(value As String)
            _paymentChannel = value
        End Set
    End Property

    Public Property ReError As String
        Get
            Return _ReError
        End Get
        Set(value As String)
            _ReError = value
        End Set
    End Property

    Public Property Ind_payment As String
        Get
            Return _ind_payment
        End Get
        Set(value As String)
            _ind_payment = value
        End Set
    End Property
End Class


Public Class JSON_P4PGenerateTokenWeb

    Private _apikey As String
    Private _disco As String
    Private _metertype As String
    Private _meternumber As String
    Private _amount As String
    Private _customerid As String
    Private _merchantid As String
    Private _name As String
    Private _phone As String
    Private _email As String
    Private _trans_ref_orig As String
    Private _orderId As String
    Private _paymentMode As String
    Private _transactionID As String
    Private _paymentGateway As String
    Private _meterAddress As String

    Public Property meterAddress As String
        Get
            Return _meterAddress
        End Get
        Set(ByVal value As String)
            _meterAddress = value
        End Set
    End Property

    Public Property paymentGateway() As String
        Get
            Return _paymentGateway
        End Get
        Set(ByVal value As String)
            _paymentGateway = value
        End Set
    End Property
    Public Property transactionID() As String
        Get
            Return _transactionID
        End Get
        Set(ByVal value As String)
            _transactionID = value

        End Set
    End Property


    Public Property Apikey() As String
        Get
            Return _apikey
        End Get
        Set(ByVal Value As String)
            _apikey = Value
        End Set
    End Property
    Public Property Disco() As String
        Get
            Return _disco
        End Get
        Set(ByVal Value As String)
            _disco = Value
        End Set
    End Property
    Public Property Metertype() As String
        Get
            Return _metertype
        End Get
        Set(ByVal Value As String)
            _metertype = Value
        End Set
    End Property
    Public Property Meternumber() As String
        Get
            Return _meternumber
        End Get
        Set(ByVal Value As String)
            _meternumber = Value
        End Set
    End Property
    Public Property Amount() As String
        Get
            Return _amount
        End Get
        Set(ByVal Value As String)
            _amount = Value
        End Set
    End Property
    Public Property Customerid() As String
        Get
            Return _customerid
        End Get
        Set(ByVal Value As String)
            _customerid = Value
        End Set
    End Property
    Public Property Merchantid() As String
        Get
            Return _merchantid
        End Get
        Set(ByVal Value As String)
            _merchantid = Value
        End Set
    End Property
    Public Property Name() As String
        Get
            Return _name
        End Get
        Set(ByVal Value As String)
            _name = Value
        End Set
    End Property
    Public Property Phone() As String
        Get
            Return _phone
        End Get
        Set(ByVal Value As String)
            _phone = Value
        End Set
    End Property
    Public Property Email() As String
        Get
            Return _email
        End Get
        Set(ByVal Value As String)
            _email = Value
        End Set
    End Property
    Public Property Trans_ref_orig() As String
        Get
            Return _trans_ref_orig
        End Get
        Set(ByVal Value As String)
            _trans_ref_orig = Value
        End Set
    End Property
    Public Property OrderId() As String
        Get
            Return _orderId
        End Get
        Set(ByVal Value As String)
            _orderId = Value
        End Set
    End Property
    Public Property PaymentMode() As String
        Get
            Return _paymentMode
        End Get
        Set(ByVal Value As String)
            _paymentMode = Value
        End Set
    End Property

End Class
Public Class JSON_P4PGenerateTokenWebResponse

    Private _statuscode As String
    Private _statusmessage As String
    Private _transactionreference As String
    Private _customer As JSON_VendCustomer
    Private _token As JSON_VendToken
    Private _paymentPurpose As String
    Private _arrears As String

    Public Property statuscode() As String
        Get
            Return _statuscode
        End Get
        Set(ByVal Value As String)
            _statuscode = Value
        End Set
    End Property
    Public Property statusmessage() As String
        Get
            Return _statusmessage
        End Get
        Set(ByVal Value As String)
            _statusmessage = Value
        End Set
    End Property
    Public Property transactionreference() As String
        Get
            Return _transactionreference
        End Get
        Set(ByVal Value As String)
            _transactionreference = Value
        End Set
    End Property
    Public Property customer() As JSON_VendCustomer
        Get
            Return _customer
        End Get
        Set(ByVal Value As JSON_VendCustomer)
            _customer = Value
        End Set
    End Property
    Public Property token() As JSON_VendToken
        Get
            Return _token
        End Get
        Set(ByVal Value As JSON_VendToken)
            _token = Value
        End Set
    End Property
    Public Property arrears() As String
        Get
            Return _arrears
        End Get
        Set(ByVal Value As String)
            _arrears = Value
        End Set
    End Property


End Class

Public Class JSON_VendCustomer
#Region " Private Variables "
    Private _name As String
    Private _address As String
    Private _businessUnit As String
#End Region
#Region " Properties "
    Public Property name() As String
        Get
            Return _name
        End Get
        Set(ByVal Value As String)
            _name = Value
        End Set
    End Property
    Public Property address() As String
        Get
            Return _address
        End Get
        Set(ByVal Value As String)
            _address = Value
        End Set
    End Property
    Public Property BusinessUnit() As String
        Get
            Return _businessUnit
        End Get
        Set(ByVal Value As String)
            _businessUnit = Value
        End Set
    End Property
#End Region
End Class
Public Class JSON_VendToken
#Region " Private Variables "
    Private _stdtoken As String
    Private _stdtokenunits As String
    Private _bssttoken As String
    Private _bssttokenunits As String
#End Region
#Region " Properties "
    Public Property stdtoken() As String
        Get
            Return _stdtoken
        End Get
        Set(ByVal Value As String)
            _stdtoken = Value
        End Set
    End Property
    Public Property stdtokenunits() As String
        Get
            Return _stdtokenunits
        End Get
        Set(ByVal Value As String)
            _stdtokenunits = Value
        End Set
    End Property
    Public Property bssttoken() As String
        Get
            Return _bssttoken
        End Get
        Set(ByVal Value As String)
            _bssttoken = Value
        End Set
    End Property
    Public Property bssttokenunits() As String
        Get
            Return _bssttokenunits
        End Get
        Set(ByVal Value As String)
            _bssttokenunits = Value
        End Set
    End Property
#End Region
End Class
