Imports Microsoft.VisualBasic
Imports Microsoft.ApplicationBlocks.Data

Public Class DAL_SYS_Pages
    Dim cn As SqlConnection
    Public Sub New()
        cn = New SqlConnection(DAL_ConnectionString.ConnectionString)
    End Sub
    Public Function SYS_Pages_Fetch(ByVal PageID As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@PageID", PageID)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "SYS_Pages_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
End Class