Imports Microsoft.VisualBasic
Imports Microsoft.ApplicationBlocks.Data

Public Class DAL_ADM_AccountTypes
    Dim cn As SqlConnection
    Public Sub New()
        cn = New SqlConnection(DAL_ConnectionString.ConnectionString)
    End Sub
    Public Function ADM_AccountTypes_Delete(ByVal AccountTypeID As Integer) As Boolean
        Try
            Dim params() As SqlParameter = {New SqlParameter("@AccountTypeID", AccountTypeID)}
            SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_AccountTypes_Delete", params)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_AccountTypes_Fetch(ByVal AccountTypeID As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@AccountTypeID", AccountTypeID)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_AccountTypes_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_AccountTypes_Insert(ByVal _ADM_AccountTypesInfo As ADM_AccountTypesInfo) As Boolean
        Try
            With _ADM_AccountTypesInfo
                Dim params() As SqlParameter = {New SqlParameter("@AccountTypeName", .AccountTypeName), _
                                                New SqlParameter("@AccountTypeCode", .AccountTypeCode), _
                                                New SqlParameter("@AccountTypeActive", .AccountTypeActive), _
                                                New SqlParameter("@CreatedBy", .CreatedBy)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_AccountTypes_Insert", params)
                Return True
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_AccountTypes_Update(ByVal _ADM_AccountTypesInfo As ADM_AccountTypesInfo) As Boolean
        Try
            With _ADM_AccountTypesInfo
                Dim params() As SqlParameter = {New SqlParameter("@AccountTypeID", .AccountTypeID), _
                                                New SqlParameter("@AccountTypeName", .AccountTypeName), _
                                                New SqlParameter("@AccountTypeCode", .AccountTypeCode), _
                                                New SqlParameter("@AccountTypeActive", .AccountTypeActive)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_AccountTypes_Update", params)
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