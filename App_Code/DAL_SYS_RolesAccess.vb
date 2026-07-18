Imports Microsoft.VisualBasic
Imports Microsoft.ApplicationBlocks.Data

Public Class DAL_SYS_RolesAccess
    Dim cn As SqlConnection
    Public Sub New()
        cn = New SqlConnection(DAL_ConnectionString.ConnectionString)
    End Sub
    Public Function SYS_RolesAccess_Delete_ByRoleID(ByVal RoleID As Integer) As Boolean
        Try
            Dim params() As SqlParameter = {New SqlParameter("@RoleID", RoleID)}
            SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "SYS_RolesAccess_Delete_ByRoleID", params)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function SYS_RolesAccess_Delete(ByVal AccessID As Integer) As Boolean
        Try
            Dim params() As SqlParameter = {New SqlParameter("@AccessID", AccessID)}
            SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "SYS_RolesAccess_Delete", params)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function SYS_RolesAccess_Fetch(ByVal AccessID As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@AccessID", AccessID)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "SYS_RolesAccess_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function SYS_RolesAccess_Insert(ByVal _SYS_RolesAccessInfo As SYS_RolesAccessInfo) As Boolean
        Try
            With _SYS_RolesAccessInfo
                Dim params() As SqlParameter = {New SqlParameter("@RoleID", .RoleID), _
                                                New SqlParameter("@PageID", .PageID), _
                                                New SqlParameter("@AccessView", .AccessView), _
                                                New SqlParameter("@CreatedBy", .CreatedBy)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "SYS_RolesAccess_Insert", params)
                Return True
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function SYS_RolesAccess_Fetch_ByRoleID(ByVal RoleID As Integer) As DataSet
        Try
            Dim params() As SqlParameter = {New SqlParameter("@RoleID", RoleID)}
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "SYS_RolesAccess_Fetch_ByRoleID", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
End Class