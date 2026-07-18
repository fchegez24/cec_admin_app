Imports Microsoft.VisualBasic
Imports Microsoft.ApplicationBlocks.Data

Public Class DAL_P4P_WalletTransactions
    Dim cn As SqlConnection
    Public Sub New()
        cn = New SqlConnection(DAL_ConnectionString.ConnectionString)
    End Sub
    Public Function P4P_WalletTransactions_Delete(ByVal WalletTransactionID As Integer) As Boolean
        Try
            Dim params() As SqlParameter = {New SqlParameter("@WalletTransactionID", WalletTransactionID)}
            SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "P4P_WalletTransactions_Delete", params)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function

    Public Function P4P_WalletTransactions_Fetch(ByVal WalletTransactionID As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@WalletTransactionID", WalletTransactionID)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "P4P_WalletTransactions_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function

    Public Function P4P_WalletTransactions_Insert(ByVal _P4P_WalletTransactionsInfo As P4P_WalletTransactionsInfo) As Boolean
        Try
            With _P4P_WalletTransactionsInfo
                Dim params() As SqlParameter = {New SqlParameter("@ApplicationID", .ApplicationID), _
                                                New SqlParameter("@CustomerID", .CustomerID), _
                                                New SqlParameter("@MerchantID", .MerchantID), _
                                                New SqlParameter("@WalletTransactionTypeID", .WalletTransactionTypeID), _
                                                New SqlParameter("@WalletFundModeID", .WalletFundModeID), _
                                                New SqlParameter("@TransactionAmount", .TransactionAmount), _
                                                New SqlParameter("@PreviousWalletBalance", .PreviousWalletBalance), _
                                                New SqlParameter("@NewWalletBalance", .NewWalletBalance), _
                                                New SqlParameter("@Narration", .Narration), _
                                                New SqlParameter("@CreatedBy", .CreatedBy)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "P4P_WalletTransactions_Insert", params)
                Return True
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function

    Public Function P4P_WalletTransactions_Update(ByVal _P4P_WalletTransactionsInfo As P4P_WalletTransactionsInfo) As Boolean
        Try
            With _P4P_WalletTransactionsInfo
                Dim params() As SqlParameter = {New SqlParameter("@WalletTransactionID", .WalletTransactionID), _
                                                New SqlParameter("@ApplicationID", .ApplicationID), _
                                                New SqlParameter("@CustomerID", .CustomerID), _
                                                New SqlParameter("@MerchantID", .MerchantID), _
                                                New SqlParameter("@WalletTransactionTypeID", .WalletTransactionTypeID), _
                                                New SqlParameter("@WalletFundModeID", .WalletFundModeID), _
                                                New SqlParameter("@TransactionAmount", .TransactionAmount), _
                                                New SqlParameter("@PreviousWalletBalance", .PreviousWalletBalance), _
                                                New SqlParameter("@NewWalletBalance", .NewWalletBalance), _
                                                New SqlParameter("@Narration", .Narration)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "P4P_WalletTransactions_Update", params)
                Return True
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function

    Public Function P4P_WalletTransactions_FetchByCustomerID(ByVal CustomerID As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@CustomerID", CustomerID)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "P4P_WalletTransactions_FetchByCustomerID", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function P4P_WalletTransactions_FetchByMerchantID(ByVal MerchantID As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@MerchantID", MerchantID)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "P4P_WalletTransactions_FetchByMerchantID", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function P4P_WalletTransactions_FetchAll() As DataSet
        Try

            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "P4P_WalletTransactions_FetchAll")
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function P4P_WalletTransactions_FetchByApplicationID(ByVal ApplicationID As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@ApplicationID", ApplicationID)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "P4P_WalletTransactions_FetchByApplicationID", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function P4P_WalletTransactions_Filter(ByVal ReportDate As String, ByVal ReportDateTo As String, ByVal ApplicationID As Integer, ByVal CustomerName As String, ByVal MerchantName As String, ByVal WalletTransactionTypeID As Integer, ByVal WalletFundModeID As Integer) As DataSet
        Try
            Dim params() As SqlParameter = {New SqlParameter("@ReportDate", ReportDate), _
                                            New SqlParameter("@ReportDateTo", ReportDateTo), _
                                            New SqlParameter("@ApplicationID", ApplicationID), _
                                            New SqlParameter("@CustomerName", CustomerName), _
                                            New SqlParameter("@MerchantName", MerchantName), _
                                            New SqlParameter("@WalletTransactionTypeID", WalletTransactionTypeID), _
                                            New SqlParameter("@WalletFundModeID", WalletFundModeID)}
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "P4P_WalletTransactions_Filter", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
End Class
