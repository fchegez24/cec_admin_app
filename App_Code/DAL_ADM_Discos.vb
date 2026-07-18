Imports Microsoft.VisualBasic
Imports Microsoft.ApplicationBlocks.Data

Public Class DAL_ADM_Discos
    Dim cn As SqlConnection
    Public Sub New()
        cn = New SqlConnection(DAL_ConnectionString.ConnectionString)
    End Sub
    Public Function ADM_Discos_Delete(ByVal DiscoID As Integer) As Boolean
        Try
            Dim params() As SqlParameter = {New SqlParameter("@DiscoID", DiscoID)}
            SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_Discos_Delete", params)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_Discos_Fetch(ByVal DiscoID As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@DiscoID", DiscoID)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_Discos_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_Discos_Insert(ByVal _ADM_DiscosInfo As ADM_DiscosInfo) As Boolean
        Try
            With _ADM_DiscosInfo
                Dim params() As SqlParameter = {New SqlParameter("@DiscoName", .DiscoName),
                                                New SqlParameter("@DiscoCode", .DiscoCode),
                                                New SqlParameter("@CreatedBy", .CreatedBy)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_Discos_Insert", params)
                Return True
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_Discos_Update(ByVal _ADM_DiscosInfo As ADM_DiscosInfo) As Boolean
        Try
            With _ADM_DiscosInfo
                Dim params() As SqlParameter = {New SqlParameter("@DiscoID", .DiscoID), _
                                                New SqlParameter("@DiscoName", .DiscoName), _
                                                New SqlParameter("@DiscoCode", .DiscoCode)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_Discos_Update", params)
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