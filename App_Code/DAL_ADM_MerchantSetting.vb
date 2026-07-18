Imports Microsoft.VisualBasic
Imports Microsoft.ApplicationBlocks.Data

Public Class DAL_ADM_MerchantSetting
    Dim cn As SqlConnection
    Public Sub New()
        cn = New SqlConnection(DAL_ConnectionString.ConnectionString)
    End Sub
    Public Function ADM_MechantSetting_Fetch(ByVal SettingID As Integer) As DataSet

        Dim sql As String = ""

        If SettingID = 0 Then
            sql = "SELECT [SettingID],P.[MerchantID] ,M.MerchantName ,[ParamCat],[ParamName] ,[ParamValue],[ParamActive]  " &
                ", P.[CreatedBy] ,P.[DateCreated] FROM [dbo].[ADM_MerchantParam] P,ADM_Merchants M WHERE M.MerchantID=P.MerchantID   and [ParamActive]=1 "
        Else
            sql = "SELECT [SettingID],P.[MerchantID] ,M.MerchantName ,[ParamCat],[ParamName] ,[ParamValue],[ParamActive]  " &
                ", P.[CreatedBy] ,P.[DateCreated] FROM [dbo].[ADM_MerchantParam] P,ADM_Merchants M WHERE M.MerchantID=P.MerchantID and [SettingID]= @SettingID"
        End If

        Try
            Dim params As SqlParameter = New SqlParameter("@SettingID", SettingID)
            Return SqlHelper.ExecuteDataset(cn, CommandType.Text, sql, params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function

    Public Function ADM_MechantSetting_Insert(ByVal _ADM_MerchankSetting As ADM_MerchankSetting) As Boolean
        Try
            With _ADM_MerchankSetting
                Dim params() As SqlParameter = {New SqlParameter("@MerchantID", .MerchantID),
                                                New SqlParameter("@ParamCat", .ParamCat),
                                                New SqlParameter("@ParamName", .ParamName),
                                                New SqlParameter("@ParamValue", .ParamValue),
                                                New SqlParameter("@ParamActive", .ParamActive),
                                                New SqlParameter("@CreatedBy", .CreatedBy),
                                                New SqlParameter("@DateCreated", .DateCreated)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_MechantSetting_Insert", params)
                Return True
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_VirtualAccount_Insert(ByVal _ADM_MerchankSetting As ADM_MerchankSetting) As Boolean
        Try
            With _ADM_MerchankSetting
                Dim params() As SqlParameter = {New SqlParameter("@MerchantID", .MerchantID),
                                                New SqlParameter("@ParamCat", .ParamCat),
                                                New SqlParameter("@ParamName", .ParamName),
                                                New SqlParameter("@ParamValue", .ParamValue),
                                                New SqlParameter("@ParamActive", .ParamActive),
                                                New SqlParameter("@CreatedBy", .CreatedBy),
                                                New SqlParameter("@DateCreated", .DateCreated)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_VirtualAccount_Insert", params)
                Return True
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function

    Public Function ADM_MechantSetting_Update(ByVal _ADM_MerchankSetting As ADM_MerchankSetting) As Boolean

        Dim sql As String = " UPDATE [dbo].[ADM_MerchantParam]  SET[ParamValue] = @ParamValue,[ParamActive] =@ParamActive ,[CreatedBy] =	@CreatedBy, " &
                            " WHERE [MerchantID] =@MerchantID and [ParamCat] = @ParamCat and [ParamName] = @ParamName "

        Try
            With _ADM_MerchankSetting
                Dim params() As SqlParameter = {New SqlParameter("@MerchantID", .MerchantID),
                                                New SqlParameter("@ParamCat", .ParamCat),
                                                New SqlParameter("@ParamName", .ParamName),
                                                New SqlParameter("@ParamValue", .ParamValue),
                                                New SqlParameter("@ParamActive", .ParamActive),
                                                New SqlParameter("@CreatedBy", .CreatedBy)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.Text, sql, params)
                Return True
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_MechantSetting_Delete(ByVal SettingId As Integer) As Boolean
        Dim sql As String = "DELETE FROM [dbo].[ADM_MerchantParam] WHERE SettingID=@SettingID"
        Try
            Dim params() As SqlParameter = {New SqlParameter("@SettingID", SettingId)}
            SqlHelper.ExecuteNonQuery(cn, CommandType.Text, sql, params)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
End Class

#Region "ADM_MerchankSetting Object Class "

Public Class ADM_MerchankSetting
#Region " Private Variables "
    Private _SettingID As Integer
    Private _MerchantID As Integer
    Private _ParamCat As String
    Private _ParamName As String
    Private _ParamValue As String
    Private _ParamActive As Boolean
    Private _CreatedBy As Integer
    Private _DateCreated As Date
#End Region
#Region " Properties "
    Public Property SettingID() As Integer
        Get
            Return _SettingID
        End Get
        Set(ByVal Value As Integer)
            _SettingID = Value
        End Set
    End Property

    Public Property MerchantID() As Integer
        Get
            Return _MerchantID
        End Get
        Set(ByVal Value As Integer)
            _MerchantID = Value
        End Set
    End Property

    Public Property ParamCat() As String
        Get
            Return _ParamCat
        End Get
        Set(ByVal Value As String)
            _ParamCat = Value
        End Set
    End Property

    Public Property ParamName() As String
        Get
            Return _ParamName
        End Get
        Set(ByVal Value As String)
            _ParamName = Value
        End Set
    End Property

    Public Property ParamValue() As String
        Get
            Return _ParamValue
        End Get
        Set(ByVal Value As String)
            _ParamValue = Value
        End Set
    End Property
    Public Property ParamActive() As Boolean
        Get
            Return _ParamActive
        End Get
        Set(ByVal Value As Boolean)
            _ParamActive = Value
        End Set
    End Property
    Public Property CreatedBy() As Integer
        Get
            Return _CreatedBy
        End Get
        Set(ByVal Value As Integer)
            _CreatedBy = Value
        End Set
    End Property
    Public Property DateCreated() As Date
        Get
            Return _DateCreated
        End Get
        Set(ByVal Value As Date)
            _DateCreated = Value
        End Set
    End Property
#End Region
End Class
#End Region