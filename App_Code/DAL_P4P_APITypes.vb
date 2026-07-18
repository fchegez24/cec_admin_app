Imports Microsoft.VisualBasic
Imports Microsoft.ApplicationBlocks.Data 

Public Class DAL_P4P_APITypes
    Dim cn As SqlConnection
    Public Sub New()
        cn = New SqlConnection(DAL_ConnectionString.ConnectionString)
    End Sub
    Public Function P4P_APITypes_Fetch(ByVal APITypeID As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@APITypeID", APITypeID)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "P4P_APITypes_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
End Class