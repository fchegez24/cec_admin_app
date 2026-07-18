Imports Microsoft.VisualBasic
Imports Microsoft.ApplicationBlocks.Data
Imports Newtonsoft.Json
Imports System.IO
Imports System.Net

Public Class DAL_ADM_Merchants
    Dim cn As SqlConnection
    Public Sub New()
        cn = New SqlConnection(DAL_ConnectionString.ConnectionString)
    End Sub


    Public Function EnRollToOpay(ByVal _MerchantsEnrolOpay As JSON_MerchantsEnrolOpay) As createVwalleRespJson
        Dim ThisResponse As New createVwalleRespJson


        Try
            Dim RequestJSON As String = ""
            Dim ResponseJSON As String = ""
            Dim TheURL As String = APP_BLL.URL_EnrollOpay
            RequestJSON = JsonConvert.SerializeObject(_MerchantsEnrolOpay)
            ServicePointManager.ServerCertificateValidationCallback = New Net.Security.RemoteCertificateValidationCallback(AddressOf APP_BLL.CertificateValidationCallBack)
            ServicePointManager.SecurityProtocol = CType(3072, SecurityProtocolType)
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


            ThisResponse = JsonConvert.DeserializeObject(Of createVwalleRespJson)(ResponseJSON)

        Catch ex As Exception
            ThisResponse.Code = "97"
            ThisResponse.Message = "Unable to reprocess transaction Admin site Exception"
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try

        Return ThisResponse
    End Function

    Public Function ADM_Merchants_Delete(ByVal MerchantID As Integer) As Boolean
        Try
            Dim params() As SqlParameter = {New SqlParameter("@MerchantID", MerchantID)}
            SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_Merchants_Delete", params)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_SuperMerchant_Fetch(ByVal MerchantID As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@MerchantID", MerchantID)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_SuperMerchant_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function

    Public Function ADM_Merchants_FetchByname(ByVal Name As String) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@Merchantname", Name)
            Return SqlHelper.ExecuteDataset(cn, CommandType.Text, "SELECT  [MerchantID]  FROM [dbo].[ADM_Merchants] where MerchantName=@Merchantname", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_Merchants_Fetch(ByVal MerchantID As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@MerchantID", MerchantID)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_Merchants_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_Discos_Fetch(ByVal DiscoID As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@DiscoID", DiscoID)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_Discos_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_Merchants_Applicant_Fetch(ByVal ApplicantId As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@ApplicantId", ApplicantId)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_Merchants_Applicant_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function Adm_allocate_account(ByVal _ADM_MerchantsInfo As ADM_MerchantsInfo) As Boolean
        Dim _DAL_ADM_MerchantSetting As New DAL_ADM_MerchantSetting
        Dim _ADM_MerchankSetting As New ADM_MerchankSetting
        _ADM_MerchankSetting.CreatedBy = _ADM_MerchantsInfo.CreatedBy
        _ADM_MerchankSetting.DateCreated = Now.Date
        _ADM_MerchankSetting.MerchantID = _ADM_MerchantsInfo.MerchantID
        _ADM_MerchankSetting.ParamActive = True
        _ADM_MerchankSetting.ParamCat = "Bank Identification"
        _ADM_MerchankSetting.ParamName = "payerAccountNumber"
        _ADM_MerchankSetting.ParamValue = ADM_Fetch_and_hold_account()
        If _DAL_ADM_MerchantSetting.ADM_VirtualAccount_Insert(_ADM_MerchankSetting) Then
            Return True
        Else
            Return False
        End If
    End Function
    Public Function ADM_Fetch_and_hold_account() As String
        Dim AccNo As String = " "
        Try
            Dim dt As DataTable = SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_Fetch_and_hold_account").Tables(0)
            If dt.Rows.Count > 0 Then
                AccNo = dt.Rows(0).Item("AccNo").ToString
            End If
        Catch ex As Exception
            AccNo = " "
        Finally
            cn.Close()
        End Try
        Return AccNo
    End Function


    Public Function ADM_MerchantComm_Fetch(ByVal ComId As Integer, ByVal ind_act As Integer) As DataSet

        Try
            Dim params() As SqlParameter = {New SqlParameter("@ComId", ComId),
                                            New SqlParameter("@ind_act", ind_act)}
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_MerchantComm_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function

    Public Function ADM_MerchantComm_Insert(ByVal _ADM_MerchantComm As ADM_MerchantComm) As Boolean
        Try
            With _ADM_MerchantComm
                Dim params() As SqlParameter = {New SqlParameter("@Disco", .Disco),
                                                New SqlParameter("@MeterType", .MeterType),
                                                New SqlParameter("@Merchantid", .Merchantid),
                                                New SqlParameter("@Commission", .Commission),
                                                New SqlParameter("@CommissionCap", .CommissionCap),
                                                New SqlParameter("@ValidFrom", .ValidFrom),
                                                New SqlParameter("@ValidTo", .ValidTo),
                                                New SqlParameter("@Active", .Active)
                                                }

                SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_MerchantComm_Insert", params)
            End With
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
        Return False
    End Function

    Public Function ADM_Merchants_Insert(ByVal _ADM_MerchantsInfo As ADM_MerchantsInfo) As Boolean
        Try
            With _ADM_MerchantsInfo
                Dim params() As SqlParameter = {New SqlParameter("@MerchantName", .MerchantName),
                                                New SqlParameter("@StateID", .StateID),
                                                New SqlParameter("@MerchantEmail", .MerchantEmail),
                                                New SqlParameter("@MerchantPhone", .MerchantPhone),
                                                New SqlParameter("@MerchantComm", .MerchantComm),
                                                New SqlParameter("@IndSuper", .IndSuper),
                                                New SqlParameter("@ParentMerchantId", .ParentMerchantId),
                                                New SqlParameter("@MerchantBalance", .MerchantBalance),
                                                New SqlParameter("@Password", .Password),
                                                New SqlParameter("@MerchantActive", .MerchantActive),
                                                New SqlParameter("@CreatedBy", .CreatedBy),
                                                New SqlParameter("@Areacode", .Areacode),
                                                 New SqlParameter("@IndcashOffice", .IndcashOffice),
                                                New SqlParameter("@CollectionOffoce", .CollectionOffoce)}

                Dim dt As DataTable = SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_Merchants_Insert", params).Tables(0)

                ''  

                If dt.Rows.Count > 0 Then
                    Dim merchantId = CInt(dt.Rows(0).Item("merchantId").ToString)
                    _ADM_MerchantsInfo.MerchantID = merchantId
                    If Adm_allocate_account(_ADM_MerchantsInfo) Then
                        Return True
                    End If
                End If

            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
        Return False
    End Function
    Public Function ADM_MerchantsApplicant_Update(ByVal _ADM_ApplicantInfo As ADM_ApplicantInfo) As Boolean
        Try
            With _ADM_ApplicantInfo
                Dim params() As SqlParameter = {New SqlParameter("@AplicantName", .ApplicantName),
                                                New SqlParameter("@StateID", .ApplicantState),
                                                New SqlParameter("@AplicantEmail", .ApplicantEmail),
                                                New SqlParameter("@AplicantPhone", .ApplicantPhone),
                                                New SqlParameter("@AplicantCode", 0),
                                                New SqlParameter("@AplicantID", .ApplicantID),
                                                New SqlParameter("@AplicationStatus", .ApplicationStatus),
                                                New SqlParameter("@CreatedBy", .ACreatedBy),
                                                New SqlParameter("@DateCreated", .ADateCreated)
                                                }

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_Merchant_Aplicant_Update", params)
                Return True

            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function



    Public Function ADM_Merchants_Update(ByVal _ADM_MerchantsInfo As ADM_MerchantsInfo) As Boolean
        Try
            With _ADM_MerchantsInfo
                Dim params() As SqlParameter = {New SqlParameter("@MerchantID", .MerchantID),
                                                New SqlParameter("@MerchantName", .MerchantName),
                                                New SqlParameter("@StateID", .StateID),
                                                New SqlParameter("@MerchantEmail", .MerchantEmail),
                                                New SqlParameter("@MerchantPhone", .MerchantPhone),
                                                New SqlParameter("@MerchantActive", .MerchantActive),
                                                New SqlParameter("@MerchantCommi", .MerchantComm),
                                                New SqlParameter("@IndSuper", .IndSuper),
                                                New SqlParameter("@ParentMerchantId", .ParentMerchantId),
                                                New SqlParameter("@Areacode", .Areacode),
                                                New SqlParameter("@IndcashOffice", .IndcashOffice),
                                                New SqlParameter("@CollectionOffoce", .CollectionOffoce),
                                                New SqlParameter("@UseOpayWallet", .UseOpayWallet)
                }

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_Merchants_Update", params)
                Return True
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function

    Public Function ADM_AedcArea_Fetch() As DataSet
        Try

            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_AedcArea_Fetch")
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_AedcCashOffice_Fetch(ByVal areacode As String) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@areacode", areacode)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_AedcCashOffice_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_Merchants_ForgotPassword(ByVal MerchantEmail As String) As DataSet
        Try
            Dim params() As SqlParameter = {New SqlParameter("@MerchantEmail", MerchantEmail)}
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_Merchants_ForgotPassword", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_Merchants_NewPassword(ByVal MerchantEmail As String, ByVal Password As String) As Boolean
        Try
            Dim params() As SqlParameter = {New SqlParameter("@MerchantEmail", MerchantEmail),
                                            New SqlParameter("@Password", Password)}

            SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_Merchants_NewPassword", params)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_Merchants_CheckIfExists(ByVal MerchantEmail As String) As DataSet
        Try
            Dim params() As SqlParameter = {New SqlParameter("@MerchantEmail", MerchantEmail)}
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_Merchants_CheckIfExists", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_Merchants_CheckIfEnrolled(ByVal MerchantEmail As String) As DataSet
        Try
            Dim params() As SqlParameter = {New SqlParameter("@MerchantEmail", MerchantEmail)}
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_Merchants_CheckIfEnrolled", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_Merchants_Filter(ByVal MerchantName As String, ByVal MerchantCode As String, ByVal MerchantEmail As String, ByVal MerchantPhone As String) As DataSet
        Try
            Dim params() As SqlParameter = {New SqlParameter("@MerchantName", MerchantName),
                                            New SqlParameter("@MerchantCode", MerchantCode),
                                            New SqlParameter("@MerchantEmail", MerchantEmail),
                                            New SqlParameter("@MerchantPhone", MerchantPhone)}
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_Merchants_Filter", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_Merchants_UpdateBalance(ByVal _ADM_MerchantsInfo As ADM_MerchantsInfo) As Boolean
        Try
            With _ADM_MerchantsInfo
                Dim params() As SqlParameter = {New SqlParameter("@MerchantID", .MerchantID),
                                                New SqlParameter("@MerchantBalance", .MerchantBalance),
                                                New SqlParameter("@PaymentMethodCode", .merchantPayment.PaymentMethodCode),
                                                New SqlParameter("@PaymentMethod", .merchantPayment.PaymentMethod),
                                                New SqlParameter("@WalletFundModeID", 3),
                                                New SqlParameter("@bankName", .merchantPayment.BankName),
                                                New SqlParameter("@BankingSlip", .merchantPayment.BankSlipNo),
                                                New SqlParameter("@CreatedBy", .CreatedBy)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_Merchants_UpdateBalance", params)
                Return True
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
End Class

Public Class createVwalleResp
    Private _depositCode As String
    Private _name As String
    Private _refId As String
    Private _emailOrPhone As String
    Private _accountType As String

    Public Property DepositCode As String
        Get
            Return _depositCode
        End Get
        Set(value As String)
            _depositCode = value
        End Set
    End Property

    Public Property Name As String
        Get
            Return _name
        End Get
        Set(value As String)
            _name = value
        End Set
    End Property

    Public Property RefId As String
        Get
            Return _refId
        End Get
        Set(value As String)
            _refId = value
        End Set
    End Property

    Public Property EmailOrPhone As String
        Get
            Return _emailOrPhone
        End Get
        Set(value As String)
            _emailOrPhone = value
        End Set
    End Property

    Public Property AccountType As String
        Get
            Return _accountType
        End Get
        Set(value As String)
            _accountType = value
        End Set
    End Property
End Class

Public Class createVwalleRespJson
    Private _code As String
    Private _message As String
    Private _data As createVwalleResp

    Public Property Code As String
        Get
            Return _code
        End Get
        Set(value As String)
            _code = value
        End Set
    End Property

    Public Property Message As String
        Get
            Return _message
        End Get
        Set(value As String)
            _message = value
        End Set
    End Property

    Public Property Data As createVwalleResp
        Get
            Return _data
        End Get
        Set(value As createVwalleResp)
            _data = value
        End Set
    End Property
End Class
