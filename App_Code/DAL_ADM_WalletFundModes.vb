Imports Microsoft.VisualBasic
Imports Microsoft.ApplicationBlocks.Data

Public Class DAL_ADM_WalletFundModes
    Dim cn As SqlConnection
    Public Sub New()
        cn = New SqlConnection(DAL_ConnectionString.ConnectionString)
    End Sub
    Public Function ADM_WalletFundModes_Delete(ByVal WalletFundModeID As Integer) As Boolean
        Try
            Dim params() As SqlParameter = {New SqlParameter("@WalletFundModeID", WalletFundModeID)}
            SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_WalletFundModes_Delete", params)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function

    Public Function ADM_WalletFundModes_Fetch(ByVal WalletFundModeID As Integer) As DataSet
        Try
            Dim params As SqlParameter = New SqlParameter("@WalletFundModeID", WalletFundModeID)
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_WalletFundModes_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function

    Public Function ADM_WalletFundModes_Insert(ByVal _ADM_WalletFundModesInfo As ADM_WalletFundModesInfo) As Boolean
        Try
            With _ADM_WalletFundModesInfo
                Dim params() As SqlParameter = {New SqlParameter("@WalletFundMode", .WalletFundMode), _
                                                New SqlParameter("@CreatedBy", .CreatedBy)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_WalletFundModes_Insert", params)
                Return True
            End With
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function

    Public Function ADM_WalletFundModes_Update(ByVal _ADM_WalletFundModesInfo As ADM_WalletFundModesInfo) As Boolean
        Try
            With _ADM_WalletFundModesInfo
                Dim params() As SqlParameter = {New SqlParameter("@WalletFundModeID", .WalletFundModeID), _
                                                New SqlParameter("@WalletFundMode", .WalletFundMode)}

                SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_WalletFundModes_Update", params)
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
