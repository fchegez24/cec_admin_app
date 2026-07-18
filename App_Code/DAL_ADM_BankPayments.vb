Imports Microsoft.VisualBasic
Imports Microsoft.ApplicationBlocks.Data

Public Class DAL_ADM_BankPayments

    Dim cn As SqlConnection

    Public Sub New()
        cn = New SqlConnection(DAL_ConnectionString.ConnectionString)
    End Sub

    Public Function ADM_FetchPayments_Fetch(ByVal Status As String, ByVal dateFrom As Date, ByVal dateto As Date) As DataSet

        Dim sql As String = " SELECT [NotiFicationID],[BankID],[transactionId],[aggregatorId],[accountNumber],[Amount],[acctType], " &
                            " [sourcePtid],[description],[dateCreated],[effectiveDate],[payerAccountNumber],[payerName], " &
                            " [originBankCode],[channelName],[currency],[source],[MerchantID],[Status]  FROM [dbo].[BPAY_NotificationsLog] " &
                            " where [effectiveDate] between  @dateFrom and  @dateto and [Status]=@ Status"

        Try
            Dim params() As SqlParameter = {New SqlParameter("@Status", Status),
                                            New SqlParameter("@dateFrom", dateFrom),
                                            New SqlParameter("@dateto", dateto)
                      }
            Return SqlHelper.ExecuteDataset(cn, CommandType.Text, sql, params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_FetchPayments_Fetch(ByVal Status As String) As DataSet

        Dim sql As String = " SELECT TOP 500 [NotiFicationID],[BankID],[transactionId],[aggregatorId],[accountNumber],[Amount],[acctType], " &
                            " [sourcePtid],[description],[dateCreated],[effectiveDate],[payerAccountNumber],[payerName], " &
                            " [originBankCode],[channelName],[currency],[source],[MerchantID],[Status]  FROM [dbo].[BPAY_NotificationsLog] " &
                            " where [Status]=@Status ORDER BY  [NotiFicationID] DESC"

        Try
            Dim params As SqlParameter = New SqlParameter("@Status", Status)
            Return SqlHelper.ExecuteDataset(cn, CommandType.Text, sql, params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function

    Public Function WS_BPAY_Notification_update(ByVal _BPAY_Notification As Adm_bankPaymentDetails, ByVal Status As String, ByVal MerchantID As Long, ByVal logid As Long) As DataSet

        Try
            Dim sql = "UPDATE [dbo].[BPAY_NotificationsLog] " &
                      " SET Status = @Status , " &
                      " MerchantID = @MerchantID " &
                      " WHERE [transactionId] = @transactionId and " &
                      " [BankID] = @BankID and NotiFicationID=@NotificationId "



            With _BPAY_Notification
                Dim params() As SqlParameter = {New SqlParameter("@transactionId", .transactionId),
                                                New SqlParameter("@Status", Status),
                                                New SqlParameter("@MerchantID", MerchantID),
                                                New SqlParameter("@BankID", .id),
                                                New SqlParameter("@NotificationId", logid)
                }
                Return SqlHelper.ExecuteDataset(cn, CommandType.Text, sql, params)
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function

    Public Function ADM_FetchPayments_Fetch(ByVal Notif_id As Long) As DataSet

        Dim sql As String = ""

        If Notif_id = 0 Then
            sql = " SELECT [NotiFicationID],[BankID],[transactionId],[aggregatorId],[accountNumber],[Amount],[acctType], " &
                            " [sourcePtid],[description],[dateCreated],[effectiveDate],[payerAccountNumber],[payerName], " &
                            " [originBankCode],[channelName],[currency],[source],[MerchantID],[Status]  FROM [dbo].[BPAY_NotificationsLog] "
        Else
            sql = " SELECT [NotiFicationID],[BankID],[transactionId],[aggregatorId],[accountNumber],[Amount],[acctType], " &
                            " [sourcePtid],[description],[dateCreated],[effectiveDate],[payerAccountNumber],[payerName], " &
                            " [originBankCode],[channelName],[currency],[source],[MerchantID],[Status]  FROM [dbo].[BPAY_NotificationsLog] " &
                            " where [NotiFicationID] =@NotiFicationID "

        End If
        Try
            Dim params As SqlParameter = New SqlParameter("@NotiFicationID", Notif_id)
            Return SqlHelper.ExecuteDataset(cn, CommandType.Text, sql, params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function

    Public Function ADM_FetchPayments_Fetch_TranId(ByVal transactionId As String) As DataSet

        Dim sql As String = ""


        sql = " SELECT [NotiFicationID],[BankID],[transactionId],[aggregatorId],[accountNumber],[Amount],[acctType], " &
                            " [sourcePtid],[description],[dateCreated],[effectiveDate],[payerAccountNumber],[payerName], " &
                            " [originBankCode],[channelName],[currency],[source],[MerchantID],[Status]  FROM [dbo].[BPAY_NotificationsLog] " &
                            " where [transactionId] =@transactionId "


        Try
            Dim params As SqlParameter = New SqlParameter("@transactionId", transactionId)
            Return SqlHelper.ExecuteDataset(cn, CommandType.Text, sql, params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function


End Class




#Region " ADM_BankPaymentNotification "

Public Class ADM_BankPayments

        Private Property _success As Boolean
    Private Property _data As List(Of Adm_bankPaymentDetails)

    Public Property success() As Boolean
            Get
                Return _success
            End Get
            Set(ByVal Value As Boolean)
                _success = Value
            End Set
        End Property

    Public Property data() As List(Of Adm_bankPaymentDetails)
        Get
            Return _data
        End Get
        Set(ByVal Value As List(Of Adm_bankPaymentDetails))
            _data = Value
        End Set
    End Property

End Class

Public Class Adm_bankPaymentDetails
#Region " Private Variables "
    Private _notificationId As String
    Private _responseStatus As String
    Private _id As String
    Private _aggregatorId As String
    Private _accountNumber As String
    Private _amount As String
    Private _acctType As String
    Private _sourcePtid As String
    Private _description As String
    Private _dateCreated As String
    Private _effectiveDate As String
    Private _payerAccountNumber As String
    Private _payerName As String
    Private _originBankCode As String
    Private _originBankName As String
    Private _channelName As String
    Private _transactionId As String
    Private _MerchantID As Long
    Private _currency As String
    Private _source As String


#End Region

#Region " Properties "

    Public Property notificationId() As String
        Get
            Return _notificationId
        End Get
        Set(ByVal Value As String)
            _notificationId = Value
        End Set
    End Property
    Public Property responseStatus() As String
        Get
            Return _responseStatus
        End Get
        Set(ByVal Value As String)
            _responseStatus = Value
        End Set
    End Property
    Public Property id() As String
        Get
            Return _id
        End Get
        Set(ByVal Value As String)
            _id = Value
        End Set
    End Property
    Public Property aggregatorId() As String
        Get
            Return _aggregatorId
        End Get
        Set(ByVal Value As String)
            _aggregatorId = Value
        End Set
    End Property
    Public Property accountNumber() As String
        Get
            Return _accountNumber
        End Get
        Set(ByVal Value As String)
            _accountNumber = Value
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
    Public Property acctType() As String
        Get
            Return _acctType
        End Get
        Set(ByVal Value As String)
            _acctType = Value
        End Set
    End Property
    Public Property sourcePtid() As String
        Get
            Return _sourcePtid
        End Get
        Set(ByVal Value As String)
            _sourcePtid = Value
        End Set
    End Property
    Public Property description() As String
        Get
            Return _description
        End Get
        Set(ByVal Value As String)
            _description = Value
        End Set
    End Property
    Public Property dateCreated() As String
        Get
            Return _dateCreated
        End Get
        Set(ByVal Value As String)
            _dateCreated = Value
        End Set
    End Property
    Public Property effectiveDate() As String
        Get
            Return _effectiveDate
        End Get
        Set(ByVal Value As String)
            _effectiveDate = Value
        End Set
    End Property
    Public Property payerAccountNumber() As String
        Get
            Return _payerAccountNumber
        End Get
        Set(ByVal Value As String)
            _payerAccountNumber = Value
        End Set
    End Property
    Public Property payerName() As String
        Get
            Return _payerName
        End Get
        Set(ByVal Value As String)
            _payerName = Value
        End Set
    End Property
    Public Property originBankCode() As String
        Get
            Return _originBankCode
        End Get
        Set(ByVal Value As String)
            _originBankCode = Value
        End Set
    End Property
    Public Property originBankName() As String
        Get
            Return _originBankName
        End Get
        Set(ByVal Value As String)
            _originBankName = Value
        End Set
    End Property
    Public Property channelName() As String
        Get
            Return _channelName
        End Get
        Set(ByVal Value As String)
            _channelName = Value
        End Set
    End Property
    Public Property transactionId() As String
        Get
            Return _transactionId
        End Get
        Set(ByVal Value As String)
            _transactionId = Value
        End Set
    End Property
    Public Property currency() As String
        Get
            Return _currency
        End Get
        Set(ByVal Value As String)
            _currency = Value
        End Set
    End Property
    Public Property MerchantID() As Long
        Get
            Return _MerchantID
        End Get
        Set(ByVal Value As Long)
            _MerchantID = Value
        End Set
    End Property

    Public Property source() As String
        Get
            Return _source
        End Get
        Set(ByVal Value As String)
            _source = Value
        End Set
    End Property

#End Region
End Class




#End Region