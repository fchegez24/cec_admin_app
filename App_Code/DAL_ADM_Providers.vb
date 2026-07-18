Imports Microsoft.VisualBasic
Imports Microsoft.ApplicationBlocks.Data
Imports System.Net
Imports System.IO
Imports Newtonsoft.Json

Public Class DAL_ADM_Providers
    Dim cn As SqlConnection
    Public Sub New()
        cn = New SqlConnection(DAL_ConnectionString.ConnectionString)
    End Sub

    'Public Function ADM_Provider_Fetch(ByVal ProviderId As Integer) As DataSet
    '    Try
    '        Dim params As SqlParameter = New SqlParameter("@ProviderId", ProviderId)
    '        Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_Provider_Fetch", params)
    '    Catch ex As Exception
    '        APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
    '        Return Nothing
    '    Finally
    '        cn.Close()
    '    End Try
    'End Function
    Public Function ProviderStaControlFetch() As DataSet
        Try

            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "P4P_ADM_ProviderStaControlFetch")
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ProviderStaControlFetchById(ByVal ControlId As Integer) As DataSet
        Try
            Dim params() As SqlParameter = {New SqlParameter("@ControlId", ControlId)}
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "P4P_ADM_ProviderStaControlFetchbYID", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ProviderStaControlInsert(ByVal _providerControl As providerControl) As Boolean
        Try
            Dim params() As SqlParameter = {
                New SqlParameter("@Disco", _providerControl.Disco),
                New SqlParameter("@Provide", _providerControl.Provide),
                New SqlParameter("@meterType", _providerControl.meterType),
                New SqlParameter("@Priority", _providerControl.Priority),
                New SqlParameter("@IndActive", _providerControl.IndActive),
                New SqlParameter("@RequestProcs", _providerControl.RequestProcs),
                New SqlParameter("@FailedProcs", _providerControl.FailedProcs),
                New SqlParameter("@LastUpdate", _providerControl.LastUpdate),
                New SqlParameter("@AutoSwitchState", _providerControl.AutoSwitchState),
                New SqlParameter("@AdminSwitch", _providerControl.AdminSwitch)
            }
            SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "P4P_ADM_ProviderStaControlInsert", params)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ProviderStaControlUpdate(ByVal _providerControl As providerControl) As Boolean
        Try
            Dim params() As SqlParameter = {
                New SqlParameter("@Disco", _providerControl.Disco),
                New SqlParameter("@Provide", _providerControl.Provide),
                New SqlParameter("@meterType", _providerControl.meterType),
                New SqlParameter("@Priority", _providerControl.Priority),
                New SqlParameter("@IndActive", _providerControl.IndActive),
                New SqlParameter("@LastUpdate", _providerControl.LastUpdate),
                New SqlParameter("@AutoSwitchState", _providerControl.AutoSwitchState),
                New SqlParameter("@AdminSwitch", _providerControl.AdminSwitch)
            }
            SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "P4P_ADM_ProviderStaControlUpdate", params)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function

    Public Sub GetProviderAccountSummary()

        Try
            Dim RequestJSON As String = ""
            Dim ResponseJSON As String = ""
            Dim TheURL As String = "https://api.pay4power.com/v1/p4p/provider/walletbalance/"
            Dim _backendcall As New backendcall
            With _backendcall
                .Apikey = "kRnTqWtZv3y6B8EaGdJgMiPlSoUrXu1w4z7C9FbHeKhNjQmTpV"
            End With
            RequestJSON = JsonConvert.SerializeObject(_backendcall)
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


        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
    End Sub


    Public Function ADM_DailyProviderAccStatus() As DataSet
        Try

            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_DailyProvider")
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_PeriodProviderAccStatus(ByVal ReportDate As Date, ByVal ReportDateTo As Date) As DataSet
        Try
            Dim params() As SqlParameter = {New SqlParameter("@dateFrom", ReportDate),
                                            New SqlParameter("@dateTo", ReportDateTo)}
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_PeriodProviderAccStatus", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function

    Public Function ADM_Provider_Delete(ByVal ProviderId As Integer) As Boolean
        Try
            Dim params() As SqlParameter = {New SqlParameter("@ProviderId", ProviderId)}
            SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_Provider_Delete", params)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_Provider_Fetch(ByVal ProviderId As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@ProviderId", ProviderId)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_Provider_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_Provider_Insert(ByVal _ADM_ProviderInfo As ADM_ProviderInfo) As Boolean
        Try
            With _ADM_ProviderInfo
                Dim params() As SqlParameter = {New SqlParameter("@ProviderName", .ProviderName),
                                                New SqlParameter("@ProviderCode", .ProviderCode),
                                                New SqlParameter("@RegDate", .RegDate),
                                                New SqlParameter("@WalletMinBal", .WalletMinBal),
                                                New SqlParameter("@IndActive", .IndActive)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_Provider_Insert", params)
                Return True
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_Provider_Update(ByVal _ADM_ProviderInfo As ADM_ProviderInfo) As Boolean
        Try
            With _ADM_ProviderInfo
                Dim params() As SqlParameter = {New SqlParameter("@ProviderId", .ProviderId),
                                                New SqlParameter("@ProviderName", .ProviderName),
                                                New SqlParameter("@ProviderCode", .ProviderCode),
                                                New SqlParameter("@WalletMinBal", .WalletMinBal),
                                                New SqlParameter("@IndActive", .IndActive)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_Provider_Update", params)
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

Public Class backendcall
    Private _apikey As String

    Public Property Apikey As String
        Get
            Return _apikey
        End Get
        Set(value As String)
            _apikey = value
        End Set
    End Property
End Class

Public Class providerControl
    Private _Disco As String
    Private _meterType As String
    Private _Provide As String
    Private _Priority As Integer
    Private _IndActive As Boolean
    Private _RequestProcs As Integer
    Private _FailedProcs As Integer
    Private _LastUpdate As Date
    Private _AutoSwitchState As Boolean
    Private _AdminSwitch As Boolean



    Public Property meterType As String
        Get
            Return _meterType
        End Get
        Set(value As String)
            _meterType = value
        End Set
    End Property

    Public Property Disco As String
        Get
            Return _Disco
        End Get
        Set(value As String)
            _Disco = value
        End Set
    End Property

    Public Property Provide As String
        Get
            Return _Provide
        End Get
        Set(value As String)
            _Provide = value
        End Set
    End Property

    Public Property Priority As Integer
        Get
            Return _Priority
        End Get
        Set(value As Integer)
            _Priority = value
        End Set
    End Property

    Public Property IndActive As Boolean
        Get
            Return _IndActive
        End Get
        Set(value As Boolean)
            _IndActive = value
        End Set
    End Property

    Public Property RequestProcs As Integer
        Get
            Return _RequestProcs
        End Get
        Set(value As Integer)
            _RequestProcs = value
        End Set
    End Property

    Public Property FailedProcs As Integer
        Get
            Return _FailedProcs
        End Get
        Set(value As Integer)
            _FailedProcs = value
        End Set
    End Property

    Public Property LastUpdate As Date
        Get
            Return _LastUpdate
        End Get
        Set(value As Date)
            _LastUpdate = value
        End Set
    End Property

    Public Property AutoSwitchState As Boolean
        Get
            Return _AutoSwitchState
        End Get
        Set(value As Boolean)
            _AutoSwitchState = value
        End Set
    End Property

    Public Property AdminSwitch As Boolean
        Get
            Return _AdminSwitch
        End Get
        Set(value As Boolean)
            _AdminSwitch = value
        End Set
    End Property
End Class

Public Class ADM_ProviderInfo
    Private _ProviderId As Integer
    Private _ProviderCode As String
    Private _ProviderName As String
    Private _WalletMinBal As Decimal
    Private _RegDate As Date
    Private _IndActive As Boolean

    Public Property ProviderId As Integer
        Get
            Return _ProviderId
        End Get
        Set(value As Integer)
            _ProviderId = value
        End Set
    End Property
    Public Property ProviderCode As String
        Get
            Return _ProviderCode
        End Get
        Set(value As String)
            _ProviderCode = value
        End Set
    End Property

    Public Property ProviderName As String
        Get
            Return _ProviderName
        End Get
        Set(value As String)
            _ProviderName = value
        End Set
    End Property

    Public Property WalletMinBal As Decimal
        Get
            Return _WalletMinBal
        End Get
        Set(value As Decimal)
            _WalletMinBal = value
        End Set
    End Property

    Public Property RegDate As Date
        Get
            Return _RegDate
        End Get
        Set(value As Date)
            _RegDate = value
        End Set
    End Property

    Public Property IndActive As Boolean
        Get
            Return _IndActive
        End Get
        Set(value As Boolean)
            _IndActive = value
        End Set
    End Property
End Class