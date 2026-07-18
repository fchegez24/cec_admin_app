<%@ Page Language="VB" %>

<%@ Register Src="~/admin/navtop.ascx" TagPrefix="uc1" TagName="navtop" %>
<%@ Register Src="~/admin/navside.ascx" TagPrefix="uc2" TagName="navside" %>

<script runat="server">

    Dim DAL As New DAL_ADM_Merchants
    Dim DAL1 As New DAL_P4P_Transactions
    Dim DAL2 As New DAL_P4P_WalletTransactions

    Protected Sub Load_GridView_WalletTransactions() 'for initial gridview loading
        Dim TheID As String = Request.QueryString("id")
        Try
            'Clear the GridView
            Repeater2.DataSource = Nothing
            Repeater2.DataBind()

            'Get Dataset
            Dim ds As DataSet = DAL2.P4P_WalletTransactions_FetchByMerchantID(TheID)
            Dim dt As DataTable = ds.Tables(0)
            Dim dt1 As DataTable = ds.Tables(1)

            If dt.Rows.Count > 0 Then
                'Bind Dataset to Gridview
                Repeater2.DataSource = dt
                Repeater2.DataBind()
            Else
                'No Data Returned              
            End If

            'If dt1.Rows.Count > 0 Then

            '    lblTransactionAmount.Text = FormatNumber(dt1.Rows(0).Item("SumTransactionAmount").ToString, 2)
            '    lblPreviousWalletBalance.Text = FormatNumber(dt1.Rows(0).Item("SumPreviousWalletBalance").ToString, 2)
            '    lblNewWalletBalance.Text = FormatNumber(dt1.Rows(0).Item("SumNewWalletBalance").ToString, 2)

            'Else

            '    lblTransactionAmount.Text = "-"
            '    lblPreviousWalletBalance.Text = "-"
            '    lblNewWalletBalance.Text = "-"

            'End If

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try

    End Sub

    Protected Sub Load_GridView() 'for initial gridview loading
        Dim TheID As String = Request.QueryString("id")
        Try
            'Clear the GridView
            Repeater1.DataSource = Nothing
            Repeater1.DataBind()

            'Get Dataset
            Dim ds As DataSet = DAL1.P4P_Transactions_FetchByMerchantID(TheID)
            Dim dt As DataTable = ds.Tables(0)
            Dim dt1 As DataTable = ds.Tables(1)

            If dt.Rows.Count > 0 Then
                'Bind Dataset to Gridview
                Repeater1.DataSource = dt
                Repeater1.DataBind()
            Else
                'No Data Returned              
            End If

            If dt1.Rows.Count > 0 Then

                lblAmount.Text = FormatNumber(dt1.Rows(0).Item("SumAmount").ToString, 2)

            Else

                lblAmount.Text = "-"

            End If

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try

    End Sub

    Protected Sub FetchDetails()
        Try
            Clear_All_Fields()
            Dim TheID As Integer = Request.QueryString("id")

            Dim ds As DataSet = DAL.ADM_Merchants_Fetch(TheID)
            If ds.Tables(0).Rows.Count > 0 Then
                Clear_All_Fields()
                Dim _ADM_MerchantsInfo As New ADM_MerchantsInfo
                With _ADM_MerchantsInfo

                    Dim StateName As String = ds.Tables(0).Rows(0).Item("StateName").ToString
                    .MerchantName = ds.Tables(0).Rows(0).Item("MerchantName").ToString
                    .MerchantCode = ds.Tables(0).Rows(0).Item("MerchantCode").ToString
                    .MerchantEmail = ds.Tables(0).Rows(0).Item("MerchantEmail").ToString
                    .MerchantPhone = ds.Tables(0).Rows(0).Item("MerchantPhone").ToString

                    Dim MerchantBalance As String = ds.Tables(0).Rows(0).Item("MerchantBalance").ToString
                    Dim MerchantActive As String = ds.Tables(0).Rows(0).Item("MerchantActive").ToString
                    Dim MerchantDueCommision As String = ds.Tables(0).Rows(0).Item("UnPaidCommission").ToString
                    Dim PaidCommission As String = ds.Tables(0).Rows(0).Item("PaidCommission").ToString
                    Dim managedAcc As String = ds.Tables(0).Rows(0).Item("ManagedAcc").ToString
                    Dim indcashoffice As String = ds.Tables(0).Rows(0).Item("IndcashOffice").ToString
                    Dim cashofficename As String = ds.Tables(0).Rows(0).Item("serviceCenterName").ToString
                    Dim OpayWalletBalance As String = ds.Tables(0).Rows(0).Item("OpayWalletBalance").ToString
                    Dim OpaydepositCode As String = ds.Tables(0).Rows(0).Item("OpaydepositCode").ToString
                    Dim UseOpayWallet As String = ds.Tables(0).Rows(0).Item("UseOpayWallet").ToString
                    Dim OpayBranchId As String = ds.Tables(0).Rows(0).Item("TransMerchantId").ToString

                    ''If indcashoffice.ToUpper = "TRUE" Then indcashoffice = "1" Else indcashoffice = "0"
                    If StateName <> "" Then lblState.Text = StateName
                    If .MerchantName <> "" Then lblMerchantName.Text = .MerchantName
                    If .MerchantCode <> "" Then lblMerchantCode.Text = .MerchantCode
                    If .MerchantEmail <> "" Then lblMerchantEmail.Text = .MerchantEmail
                    If .MerchantPhone <> "" Then lblMerchantPhone.Text = .MerchantPhone
                    If MerchantBalance <> "" Then lblBalance.Text = FormatNumber(MerchantBalance, 2)
                    If MerchantActive <> "" Then lblActive.Text = APP_BLL.EvalYesNo(MerchantActive)
                    If MerchantActive <> "" Then lblActive.CssClass = APP_BLL.EvalYesNoClass(MerchantActive)
                    If managedAcc <> "" Then lblmngAccNo.Text = managedAcc
                    If MerchantDueCommision <> "" Then lblTotalCommsion.Text = FormatNumber(MerchantDueCommision, 2)
                    If PaidCommission <> "" Then lblcomm.Text = PaidCommission
                    'If cashofficename <> "" Then lblCashOffice.Text = cashofficename
                    'If indcashoffice <> "" Then lblIndcashOffice.Text = APP_BLL.EvalYesNo(indcashoffice)
                    'If indcashoffice <> "" Then lblIndcashOffice.CssClass = APP_BLL.EvalYesNoClass(indcashoffice)
                    'If OpayWalletBalance <> "" Then lblopayBal.Text = FormatNumber(OpayWalletBalance, 2)
                    'If OpaydepositCode <> "" Then lblopayAcc.Text = OpaydepositCode
                    'If UseOpayWallet <> "" Then lblUseOpayWallet.Text = APP_BLL.EvalOnOff(UseOpayWallet)
                    'If UseOpayWallet <> "" Then lblUseOpayWallet.CssClass = APP_BLL.EvalOnOffClass(UseOpayWallet)
                    'If OpayBranchId <> "" Then lblBranchId.Text = OpayBranchId

                End With

            Else
                'No Data Returned
            End If


        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try

    End Sub

    Protected Sub Clear_All_Fields()

        lblState.Text = "-"
        lblMerchantName.Text = "-"
        lblMerchantCode.Text = "-"
        lblMerchantEmail.Text = "-"
        lblMerchantPhone.Text = "-"
        lblActive.Text = "-"
        lblBalance.Text = "-"
        lblTotalCommsion.Text = "0.0"
        lblmngAccNo.Text = "-"
        ''lblCashOffice.Text = "-"
        ''lblIndcashOffice.Text = "-"
        ''lblopayBal.text = "_"
        ''lblopayAcc.Text = "-"
        ''lblBranchId.Text = "-"
        ''lblUseOpayWallet.Text = "-"
    End Sub

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            If Not IsPostBack Then
                Load_GridView()
                Load_GridView_WalletTransactions()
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
    <title>Merchant Details</title>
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
                            <li><i class="icon-folder-open"></i><a href="Clients.aspx">Clients</a></li>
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
                                                <i class="icon-reorder"></i>Merchant Details</h4>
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
                                                        Client Name:
                                                   
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblMerchantName" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Client Code :
                                                   
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblMerchantCode" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Client Email :
                                                   
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblMerchantEmail" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Client Phone :
                                                   
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblMerchantPhone" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        State :
                                                   
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblState" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Balance (&#8358;) :
                                                   
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblBalance" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                 <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Managed Account :
                                                   
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblmngAccNo" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Unpaid Commission (&#8358;) :
                                                   
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblTotalCommsion" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
                                                </div> 
                                             <%--     <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        In cash office :                                                  
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblIndcashOffice" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Cash Office Name :                                                   
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblCashOffice" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
                                                </div> --%>
                                               <%-- <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Total Sales :                                                   
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblSales" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Cummarative Comm (&#8358;) :
                                                   
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblCumCom" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
                                                </div> --%>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Active? :
                                                   
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblActive" runat="server" Font-Bold="True"></asp:Label>
                                                    </div>

                                                     <label class="col-md-2 control-label">
                                                        Paid Commission(&#8358;)  :                                                  
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblcomm" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>

                                                      
                                                </div>
                                                <%--<div class="form-group"  >
                                                    <label class="col-md-2 control-label" >
                                                        Opay Account :                                                
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblopayAcc" runat="server" Font-Bold="True"></asp:Label>
                                                    </div>

                                                     <label class="col-md-2 control-label">
                                                        Opay balance(&#8358;)  :                                                  
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblopayBal" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>

                                                      
                                                </div>--%>

                                                 <%--<div class="form-group"  >
                                                    <label class="col-md-2 control-label" >
                                                        Opay Branch Id :                                                
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblBranchId" runat="server" Font-Bold="True"></asp:Label>
                                                    </div>

                                                     <label class="col-md-2 control-label">
                                                        Ind UseOpayWallet :                                                  
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblUseOpayWallet" Font-Bold="True" runat="server"></asp:Label>

                                                    </div>

                                                      
                                                </div>--%>

                                                
                                            </div>
                                        </div>
                                    </div>
                                </div>
                            </div>
                            <!-- /Page Content -->
                            <div class="row">
                                <div class="col-md-12">
                                    <div class="widget box">
                                        <div class="widget-header">
                                            <h4>
                                                <i class="icon-reorder"></i>Transactions</h4>
                                            <div class="toolbar no-padding">
                                                <div class="btn-group">
                                                    <span class="btn btn-xs widget-collapse"><i class="icon-angle-down"></i></span>
                                                </div>
                                            </div>
                                        </div>
                                        <div class="widget-content">
                                            <div class="panel-collapse collapse in">
                                                <div class="panel-body no-padding">
                                                    <table class="table table-striped table-bordered table-hover datatable">
                                                        <thead>
                                                            <tr>
                                                                <th class="align-center">S/N</th>
                                                                <th>Date</th>
                                                                <th>Disco</th>
                                                                <%--<th>
                                                                        Type</th>
                                                                    <th>
                                                                        Name</th>--%>
                                                                <th>Transaction Ref.</th>
                                                                <th>Meter No.</th>
                                                                <th class="align-right">Token Units
                                                                </th>
                                                                <th class="align-right">Amount (&#8358;)</th>
                                                                <th>Pay. Mode</th>
                                                                <th class="align-center">Status</th>
                                                                <th class="align-center">Actions</th>
                                                            </tr>
                                                        </thead>
                                                        <tbody>
                                                            <asp:Repeater ID="Repeater1" runat="server">
                                                                <ItemTemplate>
                                                                    <tr>
                                                                        <td class="align-center">
                                                                            <%#Container.ItemIndex + 1%>
                                                                        </td>
                                                                        <td nowrap="nowrap">
                                                                            <asp:Literal ID="Literal3" runat="server" Text='<%# Format(Eval("DateCreated"),"dd-MMM-yyyy, hh:mm tt") %>'></asp:Literal>
                                                                        </td>
                                                                        <td>
                                                                            <asp:Label ID="Label2" runat="server" Font-Bold="True" Text='<%# Eval("DiscoCode")%>'></asp:Label>
                                                                        </td>
                                                                        <%--<td>
                                                                                <asp:Label ID="Label9" runat="server" CssClass='<%# APP_BLL.EvalInfoClass(Eval("AccountTypeName")) %>'
                                                                                    Text='<%# Eval("AccountTypeName")%>'></asp:Label>
                                                                            </td>
                                                                            <td>
                                                                                <asp:Label ID="Label1" runat="server" Text='<%# Eval("CustomerName")%>'></asp:Label>
                                                                                <asp:Label ID="Label3" runat="server" Text='<%# Eval("MerchantName")%>'></asp:Label>
                                                                            </td>--%>
                                                                        <td>
                                                                            <asp:Label ID="Label4" runat="server" Text='<%# Eval("TransactionReference")%>'></asp:Label>
                                                                        </td>
                                                                        <td>
                                                                            <asp:Label ID="Label5" runat="server" Text='<%# Eval("MeterNumber")%>'></asp:Label>
                                                                        </td>
                                                                        <td class="align-right">
                                                                            <asp:Label ID="Label7" runat="server" Font-Bold="True" Text='<%# FormatNumber(Eval("TotalTokenUnits"),2)%>'></asp:Label>
                                                                        </td>
                                                                        <td class="align-right">
                                                                            <asp:Label ID="Label6" runat="server" Font-Bold="True" Text='<%# FormatNumber(Eval("Amount"),2)%>'></asp:Label>
                                                                        </td>
                                                                        <td>
                                                                            <asp:Label ID="Label8" runat="server" CssClass='<%# APP_BLL.EvalInfoClass(Eval("PaymentMode")) %>'
                                                                                Text='<%# Eval("PaymentMode")%>'></asp:Label>
                                                                        </td>
                                                                        <td class="align-center">
                                                                            <asp:Label ID="lblSuccess" runat="server" Font-Bold="True" CssClass='<%# APP_BLL.EvalSuccessFailedClass(Eval("TransactionSuccessful")) %>'
                                                                                Text='<%# APP_BLL.EvalSuccessFailed(Eval("TransactionSuccessful"))%>'></asp:Label>
                                                                        </td>
                                                                        <td class="align-center">
                                                                            <a href='<%# "TransactionDetails.aspx?id=" & Eval("TransactionID") %>'>
                                                                                <asp:Image ID="Image1" class="bs-tooltip" title="View Details" runat="server" AlternateText="View Details"
                                                                                    ImageUrl="~/App_Images/view.png" ImageAlign="AbsMiddle" /></a>
                                                                        </td>
                                                                    </tr>
                                                                </ItemTemplate>
                                                            </asp:Repeater>
                                                        </tbody>
                                                        <tfoot>
                                                            <tr>
                                                                <th class="text-right" style="background-color: Black; color: White;"></th>
                                                                <th class="text-right" style="background-color: Black; color: White;"></th>
                                                                <td class="text-left" style="background-color: Black; color: White;"></td>
                                                                <td class="text-left" style="background-color: Black; color: White;"></td>
                                                                <td class="text-left" style="background-color: Black; color: White;"></td>
                                                                <th class="text-right" style="background-color: Black; color: White;">
                                                                    <b>TOTAL : </b>
                                                                </th>
                                                                <th class="text-right" style="background-color: Black; color: White;">
                                                                    <asp:Label ID="lblAmount" Font-Bold="True" runat="server"></asp:Label>
                                                                </th>
                                                                <td class="text-left" style="background-color: Black; color: White;"></td>
                                                                <td class="text-left" style="background-color: Black; color: White;"></td>
                                                                <td class="text-left" style="background-color: Black; color: White;"></td>
                                                            </tr>
                                                        </tfoot>
                                                    </table>
                                                </div>
                                            </div>
                                        </div>
                                    </div>
                                </div>
                            </div>
                            <div class="row">
                                <div class="col-md-12">
                                    <div class="widget box">
                                        <div class="widget-header">
                                            <h4>
                                                <i class="icon-reorder"></i>Wallet Transactions</h4>
                                            <div class="toolbar no-padding">
                                                <div class="btn-group">
                                                    <span class="btn btn-xs widget-collapse"><i class="icon-angle-down"></i></span>
                                                </div>
                                            </div>
                                        </div>
                                        <div class="widget-content">
                                            <div class="panel-collapse collapse in">
                                                <div class="panel-body no-padding">

                                                    <table class="table table-striped table-bordered table-hover datatable">
                                                        <thead>
                                                            <tr>
                                                                <th class="align-center">S/N</th>
                                                                <th>Date</th>
                                                                <th>Transaction Type</th>
                                                                <th>Wallet Fund Mode</th>
                                                                <th class="align-right">Amount (&#8358;)</th>
                                                                <th class="align-right">Previous Balance (&#8358;)</th>
                                                                <th class="align-right">New Balance (&#8358;)</th>
                                                                <th class="align-center">Actions</th>
                                                            </tr>
                                                        </thead>
                                                        <tbody>
                                                            <asp:Repeater ID="Repeater2" runat="server">
                                                                <ItemTemplate>
                                                                    <tr>
                                                                        <td class="align-center">
                                                                            <%#Container.ItemIndex + 1%>
                                                                        </td>
                                                                        <td nowrap="nowrap">
                                                                            <asp:Literal ID="Literal3" runat="server" Text='<%# Format(Eval("DateCreated"),"dd-MMM-yyyy, hh:mm tt") %>'></asp:Literal>
                                                                        </td>
                                                                        <td>
                                                                            <asp:Label ID="Label2" runat="server" Font-Bold="True" Text='<%# Eval("WalletTransactionType")%>' CssClass='<%# APP_BLL.EvalWalletTransactionTypeClass(Eval("WalletTransactionType"))%>'></asp:Label>
                                                                        </td>
                                                                        <td>
                                                                            <asp:Label ID="Label4" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("WalletFundMode"))%>'></asp:Label>
                                                                        </td>
                                                                        <td class="align-right">
                                                                            <asp:Label ID="Label6" runat="server" Font-Bold="True" Text='<%# FormatNumber(Eval("TransactionAmount"),2)%>'></asp:Label>
                                                                        </td>
                                                                        <td class="align-right">
                                                                            <asp:Label ID="Label3" runat="server" Font-Bold="True" Text='<%# FormatNumber(Eval("PreviousWalletBalance"),2)%>'></asp:Label>
                                                                        </td>
                                                                        <td class="align-right">
                                                                            <asp:Label ID="Label9" runat="server" Font-Bold="True" Text='<%# FormatNumber(Eval("NewWalletBalance"),2)%>'></asp:Label>
                                                                        </td>
                                                                        <td class="align-center">
                                                                            <a href='<%# "WalletTransactionDetails.aspx?id=" & Eval("WalletTransactionID") %>'>
                                                                                <asp:Image ID="Image1" class="bs-tooltip" title="View Details" runat="server" AlternateText="View Details"
                                                                                    ImageUrl="~/App_Images/view.png" ImageAlign="AbsMiddle" /></a>
                                                                        </td>
                                                                    </tr>
                                                                </ItemTemplate>
                                                            </asp:Repeater>
                                                        </tbody>
                                                        <%--<tfoot>
                                                            <tr>
                                                                <th class="text-right" style="background-color: Black; color: White;">
                                                                </th>
                                                                <td class="text-left" style="background-color: Black; color: White;">
                                                                </td>
                                                                <th class="text-right" style="background-color: Black; color: White;">
                                                                    <b>TOTAL : </b>
                                                                </th>
                                                                <th class="text-right" style="background-color: Black; color: White;">
                                                                    <asp:Label ID="lblTransactionAmount" Font-Bold="True" runat="server"></asp:Label>
                                                                </th>
                                                                <th class="text-right" style="background-color: Black; color: White;">
                                                                    <asp:Label ID="lblPreviousWalletBalance" Font-Bold="True" runat="server"></asp:Label>
                                                                </th>
                                                                <th class="text-right" style="background-color: Black; color: White;">
                                                                    <asp:Label ID="lblNewWalletBalance" Font-Bold="True" runat="server"></asp:Label>
                                                                </th>
                                                                <td class="text-left" style="background-color: Black; color: White;">
                                                                </td>
                                                            </tr>
                                                        </tfoot>--%>
                                                    </table>
                                                </div>
                                            </div>
                                        </div>
                                    </div>
                                </div>
                            </div>
                        </ContentTemplate>
                    </asp:UpdatePanel>
                </div>
                <!-- /.container -->
            </div>
        </div>
    </form>
</body>
</html>
