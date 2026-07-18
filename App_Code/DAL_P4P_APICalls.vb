Imports Microsoft.VisualBasic
Imports Microsoft.ApplicationBlocks.Data
Imports System.Data.SqlClient

Public Class DAL_P4P_APICalls
    Dim cn As SqlConnection
    Public Sub New()
        cn = New SqlConnection(DAL_ConnectionString.ConnectionString)
    End Sub
    Public Function P4P_APICalls_Filter(ByVal ReportDate As String, ByVal ReportDateTo As String, ByVal ApplicationID As String, ByVal APICallTypeID As String, ByVal StatusCode As String, ByVal TransactionSuccessful As String) As DataSet

        Try
            Dim params() As SqlParameter = {New SqlParameter("@ReportDate", ReportDate), _
                                            New SqlParameter("@ReportDateTo", ReportDateTo), _
                                            New SqlParameter("@ApplicationID", ApplicationID), _
                                            New SqlParameter("@APICallTypeID", APICallTypeID), _
                                            New SqlParameter("@StatusCode", StatusCode), _
                                            New SqlParameter("@TransactionSuccessful", TransactionSuccessful)}

            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "P4P_APICalls_Filter", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function P4P_APICalls_Fetch(ByVal APICallID As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@APICallID", APICallID)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "P4P_APICalls_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
End Class