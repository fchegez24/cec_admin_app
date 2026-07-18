Imports Microsoft.VisualBasic
Imports Microsoft.ApplicationBlocks.Data

Public Class DAL_SYS_Roles
    Dim cn As SqlConnection
    Public Sub New()
        cn = New SqlConnection(DAL_ConnectionString.ConnectionString)
    End Sub
    Public Function SYS_Roles_Fetch(ByVal RoleID As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@RoleID", RoleID)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "SYS_Roles_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function SYS_Roles_Delete(ByVal RoleID As Integer) As Boolean
        Try
            Dim params() As SqlParameter = {New SqlParameter("@RoleID", RoleID)}
            SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "SYS_Roles_Delete", params)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function SYS_Roles_Insert(ByVal _SYS_RolesInfo As SYS_RolesInfo) As Boolean
        Try
            With _SYS_RolesInfo
                Dim params() As SqlParameter = {New SqlParameter("@RoleName", .RoleName), _
                                                New SqlParameter("@RoleActive", .RoleActive), _
                                                New SqlParameter("@CreatedBy", .CreatedBy)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "SYS_Roles_Insert", params)
                Return True
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function SYS_Roles_Update(ByVal _SYS_RolesInfo As SYS_RolesInfo) As Boolean
        Try
            With _SYS_RolesInfo
                Dim params() As SqlParameter = {New SqlParameter("@RoleID", .RoleID), _
                                                New SqlParameter("@RoleName", .RoleName), _
                                                New SqlParameter("@RoleActive", .RoleActive)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "SYS_Roles_Update", params)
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