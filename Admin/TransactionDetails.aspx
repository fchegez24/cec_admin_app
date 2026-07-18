<%@ Page Language="VB" %>

<%@ Register Src="~/admin/navtop.ascx" TagPrefix="uc1" TagName="navtop" %>
<%@ Register Src="~/admin/navside.ascx" TagPrefix="uc2" TagName="navside" %>

<script runat="server">

    Dim DAL As New DAL_P4P_Transactions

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
            Dim ds As DataSet = DAL.P4P_Transactions_Fetch(TheID)
            If ds.Tables(0).Rows.Count > 0 Then
                Clear_All_Fields()
                Dim _P4P_TransactionsInfo As New P4P_TransactionsInfo
                With _P4P_TransactionsInfo

                    Dim DateCreated As String = ds.Tables(0).Rows(0).Item("DateCreated").ToString
                    Dim ApplicationName As String = ds.Tables(0).Rows(0).Item("ApplicationName").ToString
                    Dim CustomerName As String = ds.Tables(0).Rows(0).Item("CustomerName").ToString
                    Dim MerchantName As String = ds.Tables(0).Rows(0).Item("MerchantName").ToString
                    Dim AccountTypeName As String = ds.Tables(0).Rows(0).Item("AccountTypeName").ToString
                    Dim DiscoName As String = ds.Tables(0).Rows(0).Item("DiscoName").ToString
                    Dim PaymentModeName As String = ds.Tables(0).Rows(0).Item("PaymentMode").ToString
                    Dim TransactionSuccessful As String = ds.Tables(0).Rows(0).Item("TransactionSuccessful").ToString
                    Dim TransactionReference As String = ds.Tables(0).Rows(0).Item("TransactionReference").ToString
                    Dim IPAYVendReference As String = ds.Tables(0).Rows(0).Item("IPAYVendReference").ToString
                    Dim MeterNumber As String = ds.Tables(0).Rows(0).Item("MeterNumber").ToString
                    Dim MeterName As String = ds.Tables(0).Rows(0).Item("MeterName").ToString
                    Dim BSSTToken As String = ds.Tables(0).Rows(0).Item("BSSTToken").ToString
                    Dim BSSTTokenUnits As String = ds.Tables(0).Rows(0).Item("BSSTTokenUnits").ToString
                    Dim STDToken As String = ds.Tables(0).Rows(0).Item("STDToken").ToString
                    Dim STDTokenUnits As String = ds.Tables(0).Rows(0).Item("STDTokenUnits").ToString
                    Dim Amount As String = ds.Tables(0).Rows(0).Item("Amount").ToString
                    Dim Narration As String = ds.Tables(0).Rows(0).Item("Narration").ToString
                    Dim TotalTokenUnits As String = ds.Tables(0).Rows(0).Item("TotalTokenUnits").ToString
                    Dim Arrears As String = ds.Tables(0).Rows(0).Item("Arrears").ToString
                    Dim commission As String = ds.Tables(0).Rows(0).Item("TranCommission").ToString


                    If DateCreated <> "" Then lblDate.Text = Format(CDate(DateCreated), "dd-MMM-yyyy | hh:mm:ss tt")
                    If ApplicationName <> "" Then lblApplication.Text = ApplicationName
                    If CustomerName <> "" Then lblName.Text = CustomerName
                    If MerchantName <> "" Then lblName.Text = MerchantName
                    If AccountTypeName <> "" Then lblAccountType.Text = AccountTypeName
                    If AccountTypeName <> "" Then lblAccountType.CssClass = APP_BLL.EvalInfoClass(AccountTypeName)
                    If Arrears <> "" Then lblArrears.Text = Arrears
                    If commission <> "" Then lblCommission.Text = commission
                    If DiscoName <> "" Then lblDisco.Text = DiscoName
                    If PaymentModeName <> "" Then lblPaymentMode.Text = PaymentModeName
                    If PaymentModeName <> "" Then lblPaymentMode.CssClass = APP_BLL.EvalInfoClass(PaymentModeName)
                    If TransactionSuccessful <> "" Then lblTransactionSuccessful.Text = APP_BLL.EvalSuccessFailed(TransactionSuccessful)
                    If TransactionSuccessful <> "" Then lblTransactionSuccessful.CssClass = APP_BLL.EvalSuccessFailedClass(TransactionSuccessful)
                    If TransactionReference <> "" Then lblTransactionReference.Text = TransactionReference
                    If IPAYVendReference <> "" Then lblIPAYVendReference.Text = IPAYVendReference
                    If MeterNumber <> "" Then lblMeterNumber.Text = MeterNumber
                    If MeterName <> "" Then lblMeterName.Text = MeterName
                    If BSSTToken <> "" Then lblBSSTToken.Text = BSSTToken
                    If Trim(BSSTTokenUnits) <> "" Then lblBSSTTokenUnits.Text = FormatNumber(BSSTTokenUnits, 2)
                    If Trim(STDToken) <> "" Then lblSTDToken.Text = STDToken
                    If Trim(STDTokenUnits) <> "" Then lblSTDTokenUnits.Text = FormatNumber(STDTokenUnits, 2)
                    If Trim(Amount) <> "" Then lblAmount.Text = FormatNumber(Amount, 2)
                    If TotalTokenUnits <> "" Then lblTotalTokenUnits.Text = FormatNumber(TotalTokenUnits, 2)
                    If Narration <> "" Then lblNarration.Text = Narration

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
        lblTotalTokenUnits.Text = "-"
        lblDate.Text = "-"
        lblApplication.Text = "-"
        lblAccountType.Text = "-"
        lblName.Text = "-"
        lblDisco.Text = "-"
        lblPaymentMode.Text = "-"
        lblTransactionSuccessful.Text = "-"
        lblTransactionReference.Text = "-"
        lblIPAYVendReference.Text = "-"
        lblMeterNumber.Text = "-"
        lblMeterName.Text = "-"
        lblBSSTToken.Text = "-"
        lblBSSTTokenUnits.Text = "-"
        lblSTDToken.Text = "-"
        lblSTDTokenUnits.Text = "-"
        lblAmount.Text = "-"
        lblNarration.Text = "-"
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
    <title>Transaction Details</title>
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
                            <li><i class="icon-folder-open"></i><a href="TransactionReport.aspx">Transaction Report</a></li>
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
                                                <i class="icon-reorder"></i>Transaction Details</h4>
                                            <div class="toolbar no-padding">
                                                <div class="btn-group">
                                                    <span class="btn btn-xs"><i class="icon-chevron-left"></i><a onclick="history.go(-1); return false;"
                                                        href="#">Go Back</a></span> <span class="btn btn-xs widget-collapse"><i class="icon-angle-down">
                                                        </i></span>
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
                                                        Transaction Status :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblTransactionSuccessful" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Application :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblApplication" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Disco :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblDisco" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Account Type :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblAccountType" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Name :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblName" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Amount (&#8358;):
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblAmount" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Payment Mode :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblPaymentMode" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Balance (&#8358;):
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblArrears" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Commission (&#8358;):
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblCommission" Font-Bold="True"  runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Transaction Reference :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblTransactionReference" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        IPAYVend Reference :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblIPAYVendReference" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Meter Number :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblMeterNumber" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Meter Name :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblMeterName" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        BSST Token Units :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblBSSTTokenUnits" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        BSST Token :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblBSSTToken" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        STD Token Units :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblSTDTokenUnits" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        STD Token :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblSTDToken" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Total Token Units :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblTotalTokenUnits" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Narration :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblNarration" runat="server"></asp:Label>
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
