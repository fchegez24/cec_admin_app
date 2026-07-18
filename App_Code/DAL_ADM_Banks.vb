Imports Microsoft.VisualBasic
Imports Microsoft.ApplicationBlocks.Data

Public Class DAL_ADM_Banks
    Dim cn As SqlConnection
    Public Sub New()
        cn = New SqlConnection(DAL_ConnectionString.ConnectionString)
    End Sub
    Public Function ADM_Banks_Delete(ByVal BankID As Integer) As Boolean
        Try
            Dim params() As SqlParameter = {New SqlParameter("@BankID", BankID)}
            SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_Banks_Delete", params)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_Banks_Fetch(ByVal BankID As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@BankID", BankID)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_Banks_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_Banks_Insert(ByVal _ADM_BanksInfo As ADM_BanksInfo) As Boolean
        Try
            With _ADM_BanksInfo
                Dim params() As SqlParameter = {New SqlParameter("@BankName", .BankName), _
                                                New SqlParameter("@BankCode", .BankCode), _
                                                New SqlParameter("@BankCBNCode", .BankCBNCode), _
                                                New SqlParameter("@BankActive", .BankActive), _
                                                New SqlParameter("@CreatedBy", .CreatedBy)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_Banks_Insert", params)
                Return True
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_Banks_Update(ByVal _ADM_BanksInfo As ADM_BanksInfo) As Boolean
        Try
            With _ADM_BanksInfo
                Dim params() As SqlParameter = {New SqlParameter("@BankID", .BankID), _
                                                New SqlParameter("@BankName", .BankName), _
                                                New SqlParameter("@BankCode", .BankCode), _
                                                New SqlParameter("@BankCBNCode", .BankCBNCode), _
                                                New SqlParameter("@BankActive", .BankActive)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_Banks_Update", params)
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