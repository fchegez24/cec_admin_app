Imports Microsoft.VisualBasic
Imports Microsoft.ApplicationBlocks.Data

Public Class DAL_P4P_Transactions 
    Dim cn As SqlConnection
    Public Sub New()
        cn = New SqlConnection(DAL_ConnectionString.ConnectionString)
    End Sub
    Public Function P4P_Transactions_Fetch(ByVal TransactionID As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@TransactionID", TransactionID)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "P4P_Transactions_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    'Public Function P4P_Transactions_Filter(ByVal ReportDate As String, ByVal ReportDateTo As String, ByVal ApplicationID As Integer, ByVal DiscoID As Integer, ByVal OurTransactionReference As String, ByVal PaymentModeID As Integer, ByVal MeterNumber As String, ByVal TransactionSuccessful As String) As DataSet
    '    Try
    '        Dim params() As SqlParameter = {New SqlParameter("@ReportDate", ReportDate), _
    '                                        New SqlParameter("@ReportDateTo", ReportDateTo), _
    '                                        New SqlParameter("@ApplicationID", ApplicationID), _
    '                                        New SqlParameter("@DiscoID", DiscoID), _
    '                                        New SqlParameter("@OurTransactionReference", OurTransactionReference), _
    '                                        New SqlParameter("@PaymentModeID", PaymentModeID), _
    '                                        New SqlParameter("@MeterNumber", MeterNumber), _
    '                                        New SqlParameter("@TransactionSuccessful", TransactionSuccessful)}
    '        Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "P4P_Transactions_Filter", params)
    '    Catch ex As Exception
    '        APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
    '        Return Nothing
    '    Finally
    '        cn.Close()
    '    End Try
    'End Function
    Public Function P4P_Transactions_Filter(ByVal ReportDate As String, ByVal ReportDateTo As String, ByVal ApplicationID As Integer, ByVal DiscoID As Integer, ByVal OurTransactionReference As String, ByVal PaymentModeID As Integer, ByVal MeterNumber As String, ByVal TransactionSuccessful As String, ByVal AccountTypeID As String, ByVal MerchantId As String, ByVal MeterType As String) As DataSet
        Try
            Dim params() As SqlParameter = {New SqlParameter("@ReportDate", ReportDate),
                                            New SqlParameter("@ReportDateTo", ReportDateTo),
                                            New SqlParameter("@ApplicationID", ApplicationID),
                                            New SqlParameter("@DiscoID", DiscoID),
                                            New SqlParameter("@OurTransactionReference", OurTransactionReference),
                                            New SqlParameter("@PaymentModeID", PaymentModeID),
                                            New SqlParameter("@MeterNumber", MeterNumber),
                                            New SqlParameter("@AccountTypeID", AccountTypeID),
                                            New SqlParameter("@TransactionSuccessful", TransactionSuccessful),
                                            New SqlParameter("@MechantID", MerchantId),
                                            New SqlParameter("@MeterType", MeterType)
            }
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "P4P_Transactions_Filter", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function P4P_Transactions_FetchByCustomerID(ByVal CustomerID As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@CustomerID", CustomerID)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "P4P_Transactions_FetchByCustomerID", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function P4P_Transactions_FetchByMerchantID(ByVal MerchantID As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@MerchantID", MerchantID)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "P4P_Transactions_FetchByMerchantID", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
End Class
