<%@ Page Language="VB" %>

<%@ Register Src="~/admin/navtop.ascx" TagPrefix="uc1" TagName="navtop" %>
<%@ Register Src="~/admin/navside.ascx" TagPrefix="uc2" TagName="navside" %>

<script runat="server">

    Dim DAL As New DAL_P4P_WalletTransactions

    Protected Sub FetchDetails()
        Try
            Clear_All_Fields()
            tbDetails.Visible = False

            ltrInfo.Text = ""
            divInfo.Attributes("Style") = "DISPLAY:none"

            Dim TheID As String = Request.QueryString("id")
            If IsNumeric(TheID) = False Then
                tbDetails.Visible = False
                ltrInfo.Text = "Invalid request."
                divInfo.Attributes("Style") = "DISPLAY:block"
                Exit Sub
            End If


            'Get Dataset
            Dim ds As DataSet = DAL.P4P_WalletTransactions_Fetch(TheID)
            If ds.Tables(0).Rows.Count > 0 Then
                Clear_All_Fields()
                Dim _P4P_WalletTransactionsInfo As New P4P_WalletTransactionsInfo
                With _P4P_WalletTransactionsInfo

                    Dim DateCreated As String = ds.Tables(0).Rows(0).Item("DateCreated").ToString
                    Dim ApplicationName As String = ds.Tables(0).Rows(0).Item("ApplicationName").ToString
                    Dim CustomerName As String = ds.Tables(0).Rows(0).Item("CustomerName").ToString
                    Dim MerchantName As String = ds.Tables(0).Rows(0).Item("MerchantName").ToString
                    Dim WalletTransactionType As String = ds.Tables(0).Rows(0).Item("PaymentMethod").ToString
                    Dim WalletFundMode As String = ds.Tables(0).Rows(0).Item("WalletFundMode").ToString
                    Dim TransactionAmount As String = ds.Tables(0).Rows(0).Item("TransactionAmount").ToString
                    Dim PreviousWalletBalance As String = ds.Tables(0).Rows(0).Item("PreviousWalletBalance").ToString
                    Dim NewWalletBalance As String = ds.Tables(0).Rows(0).Item("NewWalletBalance").ToString
                    Dim Narration As String = ds.Tables(0).Rows(0).Item("Narration").ToString
                    Dim PaymentInfo1 As String = ds.Tables(0).Rows(0).Item("Bankname").ToString
                    Dim PaymentInfo2 As String = ds.Tables(0).Rows(0).Item("BankingSlip").ToString


                    If DateCreated <> "" Then lblDate.Text = Format(CDate(DateCreated), "dd-MMM-yyyy | hh:mm:ss tt")
                    If ApplicationName <> "" Then lblApplication.Text = ApplicationName
                    If CustomerName <> "" Then lblName.Text = CustomerName
                    If MerchantName <> "" Then lblName.Text = MerchantName

                    If WalletTransactionType <> "" Then lblWalletTransactionType.Text = WalletTransactionType
                    If WalletTransactionType <> "" Then lblWalletTransactionType.CssClass = APP_BLL.EvalWalletTransactionTypeClass(WalletTransactionType)
                    If WalletFundMode <> "" Then lblWalletFundMode.Text = WalletFundMode
                    If TransactionAmount <> "" Then lblTransactionAmount.Text = FormatNumber(TransactionAmount, 2)
                    If PreviousWalletBalance <> "" Then lblPreviousWalletBalance.Text = FormatNumber(PreviousWalletBalance, 2)
                    If NewWalletBalance <> "" Then lblNewWalletBalance.Text = FormatNumber(NewWalletBalance, 2)
                    If Narration <> "" Then lblNarration.Text = Narration
                    If PaymentInfo1 <> "" Then lblinfo1.Text = PaymentInfo1
                    If PaymentInfo1 <> "" Then lblinfo2.Text = PaymentInfo2

                    If (LCase(WalletTransactionType)).Contains("bank") Or (LCase(WalletTransactionType)).Contains("slip") Then
                        divpayInfo.Attributes("Style") = "DISPLAY:block"
                        lblinfo1lbl.Text = "Bank Name :"
                        lblinfo2lbl.Text = "Bank Slip Number :"
                    ElseIf (LCase(WalletTransactionType)).Contains("card") Then
                        divpayInfo.Attributes("Style") = "DISPLAY:block"
                        lblinfo1lbl.Text = "Card Type :"
                        lblinfo2lbl.Text = "Ref Number :"
                    ElseIf (LCase(WalletTransactionType)).Contains("online") Then
                        divpayInfo.Attributes("Style") = "DISPLAY:block"
                        lblinfo1lbl.Text = "Agency Name :"
                        lblinfo2lbl.Text = "Ref Number :"
                    ElseIf (LCase(WalletTransactionType)).Contains("direct") Or (LCase(WalletTransactionType)).Contains("debit") Then

                        divpayInfo.Attributes("Style") = "DISPLAY:block"
                        lblinfo1lbl.Text = "Channel name :"
                        lblinfo2lbl.Text = "Ref Number :"
                        Dim transref As String = PaymentInfo2
                        Dim PAYMENT As New DAL_ADM_BankPayments
                        Dim dtpayment As DataTable = PAYMENT.ADM_FetchPayments_Fetch_TranId(transref).Tables(0)

                        If dtpayment.Rows.Count > 0 Then

                            Dim _Adm_bankPaymentDetails As New Adm_bankPaymentDetails
                            With _Adm_bankPaymentDetails
                                divAccount.Attributes("Style") = "DISPLAY:block"
                                divTranDesc.Attributes("Style") = "DISPLAY:block"
                                divbankName.Attributes("Style") = "DISPLAY:block"
                                .accountNumber = dtpayment.Rows(0).Item("accountNumber").ToString
                                .channelName = dtpayment.Rows(0).Item("channelName").ToString
                                .description = dtpayment.Rows(0).Item("description").ToString
                                .payerName = dtpayment.Rows(0).Item("payerName").ToString
                                .payerAccountNumber = dtpayment.Rows(0).Item("payerAccountNumber").ToString
                                .originBankCode = dtpayment.Rows(0).Item("originBankCode").ToString
                                lblpayingAcc.Text = .payerAccountNumber
                                lblpaidAcc.Text = .accountNumber
                                lblDescription.Text = .description
                                lblPayername.Text = .payerName
                                lblbankName.Text = .originBankCode

                            End With
                        Else
                            divAccount.Attributes("Style") = "DISPLAY:none"
                            divTranDesc.Attributes("Style") = "DISPLAY:none"
                            divbankName.Attributes("Style") = "DISPLAY:none"
                        End If


                    Else
                        divpayInfo.Attributes("Style") = "DISPLAY:none"
                    End If

                    tbDetails.Visible = True

                End With

            Else
                'No Data Returned
                tbDetails.Visible = False

                ltrInfo.Text = "No record found."
                divInfo.Attributes("Style") = "DISPLAY:block"
            End If


        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try

    End Sub

    Protected Sub Clear_All_Fields()
        lblDate.Text = "-"
        lblApplication.Text = "-"
        lblName.Text = "-"
        lblWalletTransactionType.Text = "-"
        lblWalletFundMode.Text = "-"
        lblTransactionAmount.Text = "-"
        lblPreviousWalletBalance.Text = "-"
        lblNewWalletBalance.Text = "-"
        lblNarration.Text = "-"
        lblpayingAcc.Text = "-"
        lblpaidAcc.Text = "-"
        lblDescription.Text = "-"
        lblPayername.Text = "-"
        lblbankName.Text = "-"
        divbankName.Attributes("Style") = "DISPLAY:none"
        divAccount.Attributes("Style") = "DISPLAY:none"
        divTranDesc.Attributes("Style") = "DISPLAY:none"
        divpayInfo.Attributes("Style") = "DISPLAY:none"
    End Sub

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            If Not IsPostBack Then

                FetchDetails()
            End If
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
    End Sub

</script>

<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0, minimum-scale=1.0, maximum-scale=1.0, user-scalable=0" />
    <title>Wallet Transaction Details</title>
    <!--=== CSS ===-->
    <!-- Bootstrap -->
    <link href="../bootstrap/css/bootstrap.min.css" rel="stylesheet" type="text/css" />
    <!-- jQuery UI -->
    <!--<link href="../plugins/jquery-ui/jquery-ui-1.10.2.custom.css" rel="stylesheet" type="text/css" />-->
    <!--[if lt IE 9]>
		<link rel="stylesheet" type="text/css" href="../plugins/jquery-ui/jquery.ui.1.10.2.ie.css"/>
	<![endif]-->
    <!-- Theme -->
    <link href="../assets/css/main.css" rel="stylesheet" type="text/css" />
    <link href="../assets/css/plugins.css" rel="stylesheet" type="text/css" />
    <link href="../assets/css/responsive.css" rel="stylesheet" type="text/css" />
    <link href="../assets/css/icons.css" rel="stylesheet" type="text/css" />
    <link rel="stylesheet" href="../assets/css/fontawesome/font-awesome.min.css">
    <!--[if IE 7]>
		<link rel="stylesheet" href="../assets/css/fontawesome/font-awesome-ie7.min.css">
	<![endif]-->
    <!--[if IE 8]>
		<link href="../assets/css/ie8.css" rel="stylesheet" type="text/css" />
	<![endif]-->
    <link href='http://fonts.googleapis.com/css?family=Open+Sans:400,600,700' rel='stylesheet'
        type='text/css'>
    <!--=== JavaScript ===-->

    <script type="text/javascript" src="../assets/js/libs/jquery-1.10.2.min.js"></script>

    <script type="text/javascript" src="../plugins/jquery-ui/jquery-ui-1.10.2.custom.min.js"></script>

    <script type="text/javascript" src="../bootstrap/js/bootstrap.min.js"></script>

    <script type="text/javascript" src="../assets/js/libs/lodash.compat.min.js"></script>

    <!-- HTML5 shim, for IE6-8 support of HTML5 elements -->
    <!--[if lt IE 9]>
		<script src="../assets/js/libs/html5shiv.js"></script>
	<![endif]-->
    <!-- Smartphone Touch Events -->

    <script type="text/javascript" src="../plugins/touchpunch/jquery.ui.touch-punch.min.js"></script>

    <script type="text/javascript" src="../plugins/event.swipe/jquery.event.move.js"></script>

    <script type="text/javascript" src="../plugins/event.swipe/jquery.event.swipe.js"></script>

    <!-- General -->

    <script type="text/javascript" src="../assets/js/libs/breakpoints.js"></script>

    <script type="text/javascript" src="../plugins/respond/respond.min.js"></script>

    <!-- Polyfill for min/max-width CSS3 Media Queries (only for IE8) -->

    <script type="text/javascript" src="../plugins/cookie/jquery.cookie.min.js"></script>

    <script type="text/javascript" src="../plugins/slimscroll/jquery.slimscroll.min.js"></script>

    <script type="text/javascript" src="../plugins/slimscroll/jquery.slimscroll.horizontal.min.js"></script>

    <!-- Page specific plugins -->
    <!-- Charts -->

    <script type="text/javascript" src="../plugins/sparkline/jquery.sparkline.min.js"></script>

    <script type="text/javascript" src="../plugins/daterangepicker/moment.min.js"></script>

    <script type="text/javascript" src="../plugins/daterangepicker/daterangepicker.js"></script>

    <script type="text/javascript" src="../plugins/blockui/jquery.blockUI.min.js"></script>

    <!-- Forms -->

    <script type="text/javascript" src="../plugins/uniform/jquery.uniform.min.js"></script>

    <!-- Styled radio and checkboxes -->

    <script type="text/javascript" src="../plugins/select2/select2.min.js"></script>

    <!-- Styled select boxes -->

    <script type="text/javascript" src="../plugins/fileinput/fileinput.js"></script>

    <!-- Form Validation -->

    <script type="text/javascript" src="../plugins/validation/jquery.validate.min.js"></script>

    <script type="text/javascript" src="../plugins/validation/additional-methods.min.js"></script>

    <!-- Noty -->

    <script type="text/javascript" src="../plugins/noty/jquery.noty.js"></script>

    <script type="text/javascript" src="../plugins/noty/layouts/top.js"></script>

    <script type="text/javascript" src="../plugins/noty/themes/default.js"></script>

    <!-- App -->

    <script type="text/javascript" src="../assets/js/app.js"></script>

    <script type="text/javascript" src="../assets/js/plugins.js"></script>

    <script type="text/javascript" src="../assets/js/plugins.form-components.js"></script>

    <script>
        $(document).ready(function () {
            "use strict";

            App.init(); // Init layout and core plugins
            Plugins.init(); // Init all plugins
            FormComponents.init(); // Init all form-specific plugins

        });
    </script>

    <!-- Demo JS -->

    <script type="text/javascript" src="../assets/js/custom.js"></script>

    <script type="text/javascript" src="../assets/js/demo/form_validation.js"></script>

</head>
<body>
    <form id="form1" class="row-border" runat="server">
        <asp:ScriptManager ID="ScriptManager1" runat="server">
        </asp:ScriptManager>
        <uc1:navtop runat="server" ID="Navtop1" />
        <div id="container">
            <uc2:navside runat="server" ID="Navside1" />
            <div id="content">
                <div class="container">
                    <!-- Breadcrumbs line -->
                    <div class="crumbs">
                        <ul id="breadcrumbs" class="breadcrumb">
                            <li><i class="icon-home"></i><a href="default.aspx">Dashboard</a> </li>
                            <li><i class="icon-folder-open"></i><a href="WalletTransactionReports.aspx">Wallet Transaction Report</a></li>
                            <li class="current">Details</li>
                        </ul>
                    </div>
                    <!-- /Breadcrumbs line -->
                    <br />
                    <asp:UpdatePanel ID="UpdatePanel1" runat="server">
                        <ContentTemplate>
                            <!--=== Page Content ===-->
                            <div class="row">
                                <div class="col-md-12">
                                    <div class="widget box">
                                        <div class="widget-header">
                                            <h4>
                                                <i class="icon-reorder"></i>Wallet Transaction Details</h4>
                                            <div class="toolbar no-padding">
                                                <div class="btn-group">
                                                    <span class="btn btn-xs"><i class="icon-chevron-left"></i><a onclick="history.go(-1); return false;"
                                                        href="#">Go Back</a></span> <span class="btn btn-xs widget-collapse"><i class="icon-angle-down"></i></span>
                                                </div>
                                            </div>
                                        </div>
                                        <div class="widget-content">
                                            <div class="alert alert-warning fade in" runat="server" id="divInfo" style="display: none">
                                                <strong>
                                                    <asp:Literal ID="ltrInfo" runat="server"></asp:Literal></strong>
                                            </div>
                                            <div runat="server" id="tbDetails" class="form-horizontal row-border">
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Date :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblDate" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Application :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblApplication" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Name :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblName" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Wallet Transaction Type :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblWalletTransactionType" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Wallet Fund Mode :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblWalletFundMode" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Amount (&#8358;):
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblTransactionAmount" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Previous Balance (&#8358;):
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblPreviousWalletBalance" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        New Balance (&#8358;):
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblNewWalletBalance" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Narration :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblNarration" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group" runat="server" id="divpayInfo">
                                                    <label class="col-md-2 control-label">
                                                        <asp:Label ID="lblinfo1lbl" Text="Payment Info :" runat="server"></asp:Label>
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblinfo1" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">

                                                        <asp:Label ID="lblinfo2lbl" Text="Payment Info :" runat="server"></asp:Label>
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblinfo2" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                              
                                                <div class="form-group" runat="server" id="divTranDesc">
                                                    <label class="col-md-2 control-label">
                                                        <asp:Label ID="lbllabeldesc" Text="Description :" runat="server"></asp:Label>
                                                    </label>
                                                    <div class="col-md-6 form-control-static">
                                                        <asp:Label ID="lblDescription" runat="server"></asp:Label>
                                                    </div>
                                                  
                                                </div>
                                               
                                                <div class="form-group" runat="server" id="divAccount">
                                                    <label class="col-md-2 control-label">
                                                        <asp:Label ID="Label1" Text="Paying Account :" runat="server"></asp:Label>
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblpayingAcc" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        <asp:Label ID="Label3" Text="Paid Account :" runat="server"></asp:Label>
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblpaidAcc" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group" runat="server" id="divbankName">
                                                    <label class="col-md-2 control-label">
                                                        <asp:Label ID="Label2" Text="Origin Bank Name :" runat="server"></asp:Label>
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblbankName" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        <asp:Label ID="Label5" Text="Payer Name :" runat="server"></asp:Label>
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblPayername" runat="server"></asp:Label>
                                                    </div>
                                                </div>

                                            </div>
                                        </div>
                                    </div>
                                </div>
                            </div>
                            <!-- /Page Content -->
                        </ContentTemplate>
                    </asp:UpdatePanel>
                </div>
                <!-- /.container -->
            </div>
        </div>
    </form>
</body>
</html>
