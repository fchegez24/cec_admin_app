Imports Microsoft.VisualBasic
Imports Microsoft.ApplicationBlocks.Data

Public Class DAL_SYS_Users
    Dim cn As SqlConnection
    Public Sub New()
        cn = New SqlConnection(DAL_ConnectionString.ConnectionString)
    End Sub
    Public Function SYS_Users_Insert_Admin(ByVal _SYS_UsersInfo As SYS_UsersInfo) As Boolean
        Try
            With _SYS_UsersInfo
                Dim params() As SqlParameter = {New SqlParameter("@RoleID", .RoleID), _
                                                New SqlParameter("@UserPassword", .UserPassword), _
                                                New SqlParameter("@Fullname", .Fullname), _
                                                New SqlParameter("@UserEmail", .UserEmail), _
                                                New SqlParameter("@Active", .Active), _
                                                New SqlParameter("@CreatedBy", .CreatedBy)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "SYS_Users_Insert_Admin", params)
                Return True
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function SYS_Users_Update_Admin(ByVal _SYS_UsersInfo As SYS_UsersInfo) As Boolean
        Try
            With _SYS_UsersInfo
                Dim params() As SqlParameter = {New SqlParameter("@UserID", .UserID), _
                                                New SqlParameter("@RoleID", .RoleID), _
                                                New SqlParameter("@Fullname", .Fullname), _
                                                New SqlParameter("@UserEmail", .UserEmail), _
                                                New SqlParameter("@Active", .Active)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "SYS_Users_Update_Admin", params)
                Return True
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function SYS_Users_FetchAdminUsers() As DataSet
        Try
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "SYS_Users_FetchAdminUsers")
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function SYS_Users_Delete(ByVal UserID As Integer) As Boolean
        Try
            Dim params() As SqlParameter = {New SqlParameter("@UserID", UserID)}
            SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "SYS_Users_Delete", params)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function SYS_Users_NewPassword(ByVal UserEmail As String, ByVal UserPassword As String) As Boolean
        Try
            Dim params() As SqlParameter = {New SqlParameter("@UserEmail", UserEmail), _
                                            New SqlParameter("@UserPassword", UserPassword)}

            SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "SYS_Users_NewPassword", params)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function SYS_Users_Login(ByVal _SYS_UsersInfo As SYS_UsersInfo) As DataSet
        Try
            With _SYS_UsersInfo
                Dim params() As SqlParameter = {New SqlParameter("@UserEmail", .UserEmail), _
                                                New SqlParameter("@UserPassword", .UserPassword)}
                Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "SYS_Users_Login", params)

            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function SYS_Users_ForgotPassword(ByVal UserEmail As String) As DataSet
        Try
            Dim params() As SqlParameter = {New SqlParameter("@UserEmail", UserEmail)}
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "SYS_Users_ForgotPassword", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function SYS_Users_CheckIfExists(ByVal UserEmail As String) As DataSet
        Try
            Dim params() As SqlParameter = {New SqlParameter("@UserEmail", UserEmail)}
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "SYS_Users_CheckIfExists", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function SYS_Users_CheckPassword(ByVal _SYS_UsersInfo As SYS_UsersInfo) As DataSet
        Try
            With _SYS_UsersInfo
                Dim params() As SqlParameter = {New SqlParameter("@UserID", .UserID), _
                                                New SqlParameter("@UserPassword", .UserPassword)}
                Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "SYS_Users_CheckPassword", params)

            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function SYS_Users_UpdatePassword(ByVal _SYS_UsersInfo As SYS_UsersInfo) As Boolean
        Try
            With _SYS_UsersInfo
                Dim params() As SqlParameter = {New SqlParameter("@UserID", .UserID), _
                                                New SqlParameter("@UserPassword", .UserPassword)}
                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "SYS_Users_UpdatePassword", params)
                Return True
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function SYS_Users_Fetch(ByVal UserID As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@UserID", UserID)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "SYS_Users_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
End Class