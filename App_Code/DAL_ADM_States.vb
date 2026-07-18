Imports Microsoft.VisualBasic
Imports Microsoft.ApplicationBlocks.Data

Public Class DAL_ADM_States
    Dim cn As SqlConnection
    Public Sub New()
        cn = New SqlConnection(DAL_ConnectionString.ConnectionString)
    End Sub
    Public Function ADM_States_Delete(ByVal StateID As Integer) As Boolean
        Try
            Dim params() As SqlParameter = {New SqlParameter("@StateID", StateID)}
            SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_States_Delete", params)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_States_Fetch(ByVal StateID As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@StateID", StateID)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_States_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_States_Insert(ByVal _ADM_StatesInfo As ADM_StatesInfo) As Boolean
        Try
            With _ADM_StatesInfo
                Dim params() As SqlParameter = {New SqlParameter("@StateCode", .StateCode), _
                                                New SqlParameter("@StateName", .StateName), _
                                                New SqlParameter("@StateActive", .StateActive), _
                                                New SqlParameter("@CreatedBy", .CreatedBy)}
                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_States_Insert", params)
                Return True
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_States_Update(ByVal _ADM_StatesInfo As ADM_StatesInfo) As Boolean
        Try
            With _ADM_StatesInfo
                Dim params() As SqlParameter = {New SqlParameter("@StateID", .StateID), _
                                                New SqlParameter("@StateCode", .StateCode), _
                                                New SqlParameter("@StateName", .StateName), _
                                                New SqlParameter("@StateActive", .StateActive)}
                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_States_Update", params)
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