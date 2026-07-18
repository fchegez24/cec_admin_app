Imports Microsoft.VisualBasic 
Imports Microsoft.ApplicationBlocks.Data

Public Class DAL_ADM_Applications
    Dim cn As SqlConnection
    Public Sub New()
        cn = New SqlConnection(DAL_ConnectionString.ConnectionString)
    End Sub
    Public Function ADM_Applications_Fetch(ByVal ApplicationID As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@ApplicationID", ApplicationId)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_Applications_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_Applications_CheckIfExists(ByVal ApplicationName As String, ByVal ApplicationCode As String, ByVal ApplicationKey As String) As DataSet
        Try
            Dim params() As SqlParameter = {New SqlParameter("@ApplicationName", ApplicationName), _
                                            New SqlParameter("@ApplicationCode", ApplicationCode), _
                                            New SqlParameter("@ApplicationKey", ApplicationKey)}
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_Applications_CheckIfExists", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_Applications_Delete(ByVal ApplicationID As Integer) As Boolean
        Try
            Dim params() As SqlParameter = {New SqlParameter("@ApplicationID", ApplicationID)}
            SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_Applications_Delete", params)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_Applications_Insert(ByVal _ADM_ApplicationsInfo As ADM_ApplicationsInfo) As Boolean
        Try
            With _ADM_ApplicationsInfo
                Dim params() As SqlParameter = {New SqlParameter("@ApplicationName", .ApplicationName), _
                                                New SqlParameter("@ApplicationCode", .ApplicationCode), _
                                                New SqlParameter("@ApplicationDescription", .ApplicationDescription), _
                                                New SqlParameter("@ApplicationBalance", .ApplicationBalance), _
                                                New SqlParameter("@ApplicationKey", .ApplicationKey), _
                                                New SqlParameter("@ApplicationActive", .ApplicationActive), _
                                                New SqlParameter("@CreatedBy", .CreatedBy)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_Applications_Insert", params)
                Return True
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_Applications_Update(ByVal _ADM_ApplicationsInfo As ADM_ApplicationsInfo) As Boolean
        Try
            With _ADM_ApplicationsInfo
                Dim params() As SqlParameter = {New SqlParameter("@ApplicationID", .ApplicationID), _
                                                New SqlParameter("@ApplicationName", .ApplicationName), _
                                                New SqlParameter("@ApplicationCode", .ApplicationCode), _
                                                New SqlParameter("@ApplicationDescription", .ApplicationDescription), _
                                                New SqlParameter("@ApplicationKey", .ApplicationKey), _
                                                New SqlParameter("@ApplicationActive", .ApplicationActive)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_Applications_Update", params)
                Return True
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_Applications_UpdateCheckIfExists(ByVal ApplicationID As Integer, ByVal ApplicationName As String) As DataSet
        Try
            Dim params() As SqlParameter = {New SqlParameter("@ApplicationID", ApplicationID), _
                                            New SqlParameter("@ApplicationName", ApplicationName)}
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_Applications_UpdateCheckIfExists", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_Applications_UpdateBalance(ByVal _ADM_ApplicationsInfo As ADM_ApplicationsInfo) As Boolean
        Try
            With _ADM_ApplicationsInfo
                Dim params() As SqlParameter = {New SqlParameter("@ApplicationID", .ApplicationID), _
                                                New SqlParameter("@ApplicationBalance", .ApplicationBalance), _
                                                New SqlParameter("@CreatedBy", .CreatedBy)}
                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_Applications_UpdateBalance", params)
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