Imports System
Imports Microsoft.VisualBasic
Imports Microsoft.ApplicationBlocks.Data
Imports System.Data.SqlClient
Imports System.Data.OleDb
Imports System.IO
Imports System.Collections.Generic
Imports System.Data
Imports Microsoft.ApplicationBlocks
Imports System.Web.Mail
Imports System.Web
Imports System.Diagnostics
Imports System.Drawing
Imports System.Drawing.Imaging
Imports System.Web.UI.UserControl
Imports System.Data.Common
Imports System.Web.SessionState.HttpSessionState
Imports System.Net
Imports System.Threading
Imports System.Runtime.Remoting
Imports Newtonsoft.Json
Imports MySql.Data.MySqlClient



Public Class APP_DAL
    Dim cn As SqlConnection
    Dim con As MySqlConnection
    Public Sub New()
        cn = New SqlConnection(DAL_ConnectionString.ConnectionString)
        con = New MySqlConnection(DAL_ConnectionString.ConnecFacilities)
    End Sub


    Public Function Page_Access(ByVal RoleID As Integer, ByVal PageFile As String) As DataSet
        Try
            Dim params() As SqlParameter = {New SqlParameter("@PageFile", PageFile),
                                            New SqlParameter("@RoleID", RoleID)}

            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "SYS_Page_Access", params)

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
            Return Nothing
        End Try
    End Function
    Public Function STAT_Global_Fetch() As DataSet
        Try
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "STAT_Global_Fetch")
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function STAT_Global_Ex_Fetch() As DataSet
        Try
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "STAT_Global_Ex_Fetch")
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function



    Public Function STA_DailyTransactions_Filter(ByVal ReportDate As String, ByVal ReportDateTo As String, ByVal ApplicationID As Integer, ByVal DiscoID As Integer, ByVal OurTransactionReference As String, ByVal PaymentModeID As Integer, ByVal MeterNumber As String, ByVal TransactionSuccessful As String, ByVal AccountTypeID As String, ByVal MerchantId As String, ByVal MeterType As String) As DataSet
        Try
            Dim params() As SqlParameter = {New SqlParameter("@ReportDate", ReportDate),
                                            New SqlParameter("@ReportDateTo", ReportDateTo),
                                            New SqlParameter("@ApplicationID", ApplicationID),
                                            New SqlParameter("@DiscoID", DiscoID),
                                            New SqlParameter("@OurTransactionReference", OurTransactionReference),
                                            New SqlParameter("@PaymentModeID", PaymentModeID),
                                            New SqlParameter("@MeterNumber", MeterNumber),
                                            New SqlParameter("@AccountTypeID", AccountTypeID),
                                            New SqlParameter("@TransactionSuccessful", TransactionSuccessful),
                                            New SqlParameter("@MechantID", MerchantId),
                                            New SqlParameter("@MeterType", MeterType)
            }
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "P4P_Transactions_Daily_Filter", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try

    End Function
    Public Function STA_MonthlyTransactions_Filter(ByVal TheYear As String, ByVal TheMonth As String) As DataSet
        Try
            Dim params() As SqlParameter = {New SqlParameter("@TheMonth", TheMonth),
                                            New SqlParameter("@TheYear", TheYear)}

            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "STA_MonthlyTransactions_Filter", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function


    Public Function getPayment(Servicename As String, startDate As String, EndDate As String, ByVal status As String, Optional ByVal ind_rep As Integer = 0) As DataSet
        Try
            Dim params() As SqlParameter = {New SqlParameter("@servicename", Servicename),
                                            New SqlParameter("@startdate", startDate),
                                            New SqlParameter("@enddate", EndDate)}

            If ind_rep = 0 Then
                Return SqlHelper.ExecuteDataset(cn, CommandType.Text, "SELECT top 100 receipt_no, service_name, paynarration, identifier, amount_paid, pay_option, date_act, payment_status, isnull(TransactionId,receipt_no) TransactionId,isnull(AccountNumber,'0') AccountNumberTransactionId,AccountNumber FROM dbo.allpayments order by date_act desc", params)
            Else
                If status = "confirmed" Then
                    Return SqlHelper.ExecuteDataset(cn, CommandType.Text, "SELECT receipt_no, service_name, paynarration, identifier, amount_paid, pay_option, date_act, payment_status, isnull(TransactionId,receipt_no) TransactionId,isnull(AccountNumber,'0') AccountNumberTransactionId,AccountNumber FROM allpayments WHERE service_name like @servicename and date_act >= @startdate and date_act <= @enddate and payment_status='confirmed'", params)

                Else
                    Return SqlHelper.ExecuteDataset(cn, CommandType.Text, "SELECT receipt_no, service_name, paynarration, identifier, amount_paid, pay_option, date_act, payment_status, isnull(TransactionId,receipt_no) TransactionId,isnull(AccountNumber,'0') AccountNumberTransactionId,AccountNumber FROM allpayments WHERE service_name like @servicename and date_act >= @startdate and date_act <= @enddate and payment_status <> 'confirmed'", params)

                End If
            End If
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function

    Public Function getPaymentms(Servicename As String, startDate As String, EndDate As String, ByVal status As String, Optional ByVal ind_rep As Integer = 0) As DataSet

        Dim dt1 As New DataTable()
        Dim dt2 As New DataTable()
        Dim ds As New DataSet()
        Dim cmd As New MySqlCommand("SELECT receipt_no, service_name, paynarration, identifier, amount_paid, pay_option, date_act, payment_status, TransactionId,AccountNumber FROM allpayments WHERE service_name like %' @servicename '% and data_act between @startdate and @enddate LIMIT 100")

        If ind_rep = 0 Then
            '' Return SqlHelper.ExecuteDataset(cn, CommandType.Text, "SELECT top 100 receipt_no, service_name, paynarration, identifier, amount_paid, pay_option, date_act, payment_status, isnull(TransactionId,receipt_no) TransactionId,isnull(AccountNumber,'0') AccountNumberTransactionId,AccountNumber FROM dbo.allpayments order by date_act desc", params)
            cmd = New MySqlCommand("SELECT receipt_no, service_name, paynarration, identifier, amount_paid, pay_option, date_act, payment_status, TransactionId,AccountNumber FROM allpayments  order by date_act desc  LIMIT 100")

        Else
            If status = "confirmed" Then
                cmd = New MySqlCommand("SELECT receipt_no, service_name, paynarration, identifier, amount_paid, pay_option, date_act, payment_status,  ifnull(TransactionId,receipt_no) TransactionId,ifnull(AccountNumber,'0') AccountNumber FROM allpayments  WHERE service_name like @servicename and date_act >= @startdate and date_act <= @enddate and payment_status='confirmed'  order by date_act desc  ")

            Else

                cmd = New MySqlCommand("SELECT receipt_no, service_name, paynarration, identifier, amount_paid, pay_option, date_act, payment_status,  ifnull(TransactionId,receipt_no) TransactionId,ifnull(AccountNumber,'0') AccountNumber FROM allpayments  WHERE service_name like @servicename and date_act >= @startdate and date_act <= @enddate and payment_status <> 'confirmed'  order by date_act desc  ")

            End If
        End If

        Try
            cmd.CommandType = CommandType.Text
            cmd.Parameters.AddWithValue("@servicename", Servicename)
            cmd.Parameters.AddWithValue("@startdate", startDate)
            cmd.Parameters.AddWithValue("@enddate", EndDate)
            cmd.Connection = con
            Dim sda As New MySqlDataAdapter(cmd)
            sda.Fill(ds)
            Return ds
        Catch ex As Exception
            Return Nothing
        End Try

        Return ds
    End Function

    Public Function InAppNotificationFetch(ByVal notificatioId As Integer) As DataSet
        Try
            Dim params() As SqlParameter = {New SqlParameter("@NotifiationId", notificatioId)}
            Return SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_InApp_Notification_Fetch", params)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return Nothing
        Finally
            cn.Close()
        End Try
    End Function
    Public Function InAppNotificationDelete(ByVal notificatioId As Integer) As Boolean
        Try
            Dim params() As SqlParameter = {New SqlParameter("@NotifiationId", notificatioId)}
            SqlHelper.ExecuteNonQuery(cn, CommandType.StoredProcedure, "ADM_InApp_Notification_Delete", params)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function

    Public Function InAppNotificationInsert(ByVal _inappNotifObj As InappNotifObj) As Boolean
        Try
            Dim params() As SqlParameter = {
                New SqlParameter("@DateCreated", _inappNotifObj.DateCreated),
                New SqlParameter("@Timestamp", _inappNotifObj.Timestamp),
                New SqlParameter("@NotifMsg", _inappNotifObj.NotifMsg),
                New SqlParameter("@NotifStatus", _inappNotifObj.NotifStatus),
                New SqlParameter("@ValidFrom", _inappNotifObj.ValidFrom),
                New SqlParameter("@ValidEnd", _inappNotifObj.ValidEnd),
                New SqlParameter("@CreatedBy", _inappNotifObj.CreatedBy),
                New SqlParameter("@ApprovedBy", _inappNotifObj.ApprovedBy)
            }
            SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_InApp_Notification_Insert", params)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function
    Public Function InAppNotificationUpdate(ByVal _inappNotifObj As InappNotifObj) As Boolean
        Try
            Dim params() As SqlParameter = {
              New SqlParameter("@NotifMsg", _inappNotifObj.NotifMsg),
              New SqlParameter("@NotifStatus", _inappNotifObj.NotifStatus),
              New SqlParameter("@ValidFrom", _inappNotifObj.ValidFrom),
              New SqlParameter("@ValidEnd", _inappNotifObj.ValidEnd),
              New SqlParameter("@NotificationId", _inappNotifObj.NotificationId)
            }
            SqlHelper.ExecuteDataset(cn, CommandType.StoredProcedure, "ADM_InApp_Notification_Update", params)
            Return True
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + " : " + ex.StackTrace)
            Return False
        Finally
            cn.Close()
        End Try
    End Function


End Class