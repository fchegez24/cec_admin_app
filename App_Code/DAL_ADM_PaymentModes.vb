Imports Microsoft.VisualBasic
Imports Microsoft.ApplicationBlocks.Data

Public Class DAL_ADM_PaymentModes
    Dim cn As SqlConnection
    Public Sub New()
        cn = New SqlConnection(DAL_ConnectionString.ConnectionString)
    End Sub
    Public Function ADM_PaymentModes_Delete(ByVal PaymentModeID As Integer) As Boolean
        Try
            Dim params() As SqlParameter = {New SqlParameter("@PaymentModeID", PaymentModeID)}
            SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_PaymentModes_Delete", params)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_PaymentModes_Fetch(ByVal PaymentModeID As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@PaymentModeID", PaymentModeID)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_PaymentModes_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_PaymentModes_Insert(ByVal _ADM_PaymentModesInfo As ADM_PaymentModesInfo) As Boolean
        Try
            With _ADM_PaymentModesInfo
                Dim params() As SqlParameter = {New SqlParameter("@PaymentMode", .PaymentMode), _
                                                New SqlParameter("@CreatedBy", .CreatedBy)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_PaymentModes_Insert", params)
                Return True
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function ADM_PaymentModes_Update(ByVal _ADM_PaymentModesInfo As ADM_PaymentModesInfo) As Boolean
        Try
            With _ADM_PaymentModesInfo
                Dim params() As SqlParameter = {New SqlParameter("@PaymentModeID", .PaymentModeID), _
                                                New SqlParameter("@PaymentMode", .PaymentMode)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_PaymentModes_Update", params)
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