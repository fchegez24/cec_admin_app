Imports Microsoft.VisualBasic
Imports Microsoft.ApplicationBlocks.Data

Public Class DAL_ADM_WalletTransactionTypes
    Dim cn As SqlConnection
    Public Sub New()
        cn = New SqlConnection(DAL_ConnectionString.ConnectionString)
    End Sub
    Public Function ADM_WalletTransactionTypes_Delete(ByVal WalletTransactionTypeID As Integer) As Boolean
        Try
            Dim params() As SqlParameter = {New SqlParameter("@WalletTransactionTypeID", WalletTransactionTypeID)}
            SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_WalletTransactionTypes_Delete", params)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function

    Public Function ADM_WalletTransactionTypes_Fetch(ByVal WalletTransactionTypeID As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@WalletTransactionTypeID", WalletTransactionTypeID)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_WalletTransactionTypes_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function

    Public Function ADM_WalletTransactionTypes_Insert(ByVal _ADM_WalletTransactionTypesInfo As ADM_WalletTransactionTypesInfo) As Boolean
        Try
            With _ADM_WalletTransactionTypesInfo
                Dim params() As SqlParameter = {New SqlParameter("@WalletTransactionType", .WalletTransactionType), _
                                                New SqlParameter("@CreatedBy", .CreatedBy)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_WalletTransactionTypes_Insert", params)
                Return True
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function

    Public Function ADM_WalletTransactionTypes_Update(ByVal _ADM_WalletTransactionTypesInfo As ADM_WalletTransactionTypesInfo) As Boolean
        Try
            With _ADM_WalletTransactionTypesInfo
                Dim params() As SqlParameter = {New SqlParameter("@WalletTransactionTypeID", .WalletTransactionTypeID), _
                                                New SqlParameter("@WalletTransactionType", .WalletTransactionType)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_WalletTransactionTypes_Update", params)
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
