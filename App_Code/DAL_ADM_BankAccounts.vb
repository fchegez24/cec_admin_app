Imports Microsoft.VisualBasic
Imports Microsoft.ApplicationBlocks.Data

Public Class DAL_ADM_BankAccounts
    Dim cn As SqlConnection
    Public Sub New()
        cn = New SqlConnection(DAL_ConnectionString.ConnectionString)
    End Sub
    Public Function ADM_BankAccounts_Delete(ByVal BankAccountID As Integer) As Boolean
        Try
            Dim params() As SqlParameter = {New SqlParameter("@BankAccountID", BankAccountID)}
            SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_BankAccounts_Delete", params)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_BankAccounts_Fetch(ByVal BankAccountID As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@BankAccountID", BankAccountID)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_BankAccounts_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_BankAccounts_Insert(ByVal _ADM_BankAccountsInfo As ADM_BankAccountsInfo) As Boolean
        Try
            With _ADM_BankAccountsInfo
                Dim params() As SqlParameter = {New SqlParameter("@BankID", .BankID), _
                                                New SqlParameter("@AccountName", .AccountName), _
                                                New SqlParameter("@AccountNumber", .AccountNumber), _
                                                New SqlParameter("@BankAccountActive", .BankAccountActive), _
                                                New SqlParameter("@CreatedBy", .CreatedBy)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_BankAccounts_Insert", params)
                Return True
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_BankAccounts_Update(ByVal _ADM_BankAccountsInfo As ADM_BankAccountsInfo) As Boolean
        Try
            With _ADM_BankAccountsInfo
                Dim params() As SqlParameter = {New SqlParameter("@BankAccountID", .BankAccountID), _
                                                New SqlParameter("@BankID", .BankID), _
                                                New SqlParameter("@AccountName", .AccountName), _
                                                New SqlParameter("@AccountNumber", .AccountNumber), _
                                                New SqlParameter("@BankAccountActive", .BankAccountActive)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_BankAccounts_Update", params)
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