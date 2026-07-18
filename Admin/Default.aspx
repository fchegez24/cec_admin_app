<%@ Page Language="VB" %>

<%@ Register Src="~/admin/navtop.ascx" TagPrefix="uc1" TagName="navtop" %>
<%@ Register Src="~/admin/navside.ascx" TagPrefix="uc2" TagName="navside" %>

<script runat="server">

    Protected Sub Load_GridView_WalletTransactions() 'for initial gridview loading

        Dim DAL2 As New DAL_P4P_WalletTransactions
        Try
            'Clear the GridView
            'rptWalletTrans.DataSource = Nothing
            'rptWalletTrans.DataBind()

            'Get Dataset
            Dim ds As DataSet = DAL2.P4P_WalletTransactions_FetchAll()
            Dim dt As DataTable = ds.Tables(0)
            '' Dim dt1 As DataTable = ds.Tables(1)

            'If dt.Rows.Count > 0 Then
            '    'Bind Dataset to Gridview
            '    rptWalletTrans.DataSource = dt
            '    rptWalletTrans.DataBind()
            'Else
            '    'No Data Returned              
            'End If



        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try

    End Sub

    Public Sub LoadWalletTransactionCountChart(ByVal dt As DataTable)

        Try

            If dt.Rows.Count > 0 Then
                Dim AmChartTransactionCount As String = APP_BLL.Plot_AmCharts_OneLine_Graph(dt, "TheTrandate", "WalletTransactionCount", "No. of Wallet Transactions", "chart_wallet_Transaction_Count")
                ScriptManager.RegisterStartupScript(Me.Page, Page.GetType(), "AmChartwallet_TransactionCount", AmChartTransactionCount, False)

            Else

            End If

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
    End Sub

    Public Sub LoadTransactionCountChart(ByVal dt As DataTable)

        Try

            If dt.Rows.Count > 0 Then
                Dim AmChartTransactionCount As String = APP_BLL.Plot_AmCharts_OneLine_Graph(dt, "TheDate", "TransactionCount", "No. of Transactions", "chart_Transaction_Count")
                ScriptManager.RegisterStartupScript(Me.Page, Page.GetType(), "AmChartTransactionCount", AmChartTransactionCount, False)

            Else

            End If

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
    End Sub

    Public Sub LoadWalletTransactionAmountChart(ByVal dt As DataTable)

        Try

            If dt.Rows.Count > 0 Then
                Dim AmChartTransactionAmount As String = APP_BLL.Plot_AmCharts_OneLine_Graph(dt, "TheTrandate", "WalletAmountTotal", "Wallet Transaction Amount", "chart_wallet_Transaction_Amount")
                ScriptManager.RegisterStartupScript(Me.Page, Page.GetType(), "AmChartwallet_TransactionAmount", AmChartTransactionAmount, False)

            Else

            End If

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
    End Sub

    Public Sub Load_product_Perfomance(ByVal dt As DataTable)
        Try
            If dt.Rows.Count > 0 Then
                Dim AmChartLoadProductPerfomance As String = APP_BLL.Plot_AmChart_PieChart3D(dt, "product_type", "amount", "Product Amount", "chart_product_perfomance")
                ScriptManager.RegisterStartupScript(Me.Page, Page.GetType(), "AmChartLoadProductExpensePerfomance", AmChartLoadProductPerfomance, False)
            Else
            End If
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
    End Sub

    Public Sub Load_service_Perfomance(ByVal dt As DataTable)
        Try
            If dt.Rows.Count > 0 Then
                Dim AmChartLoadServicePerfomance As String = APP_BLL.Plot_AmChart_PieChart3D(dt, "service_type", "amount", "Service Amount", "chart_service_perfomance")
                ScriptManager.RegisterStartupScript(Me.Page, Page.GetType(), "AmChartLoadServiceExpensePerfomance", AmChartLoadServicePerfomance, False)
            Else
            End If
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
    End Sub

    Public Sub Load_custType_Perfomance(ByVal dt As DataTable)
        Try
            If dt.Rows.Count > 0 Then
                Dim AmChartLoadcustTypePerfomance As String = APP_BLL.Plot_AmChart_PieChart3D(dt, "accounttypename", "amount", "Service Amount", "chart_custType_perfomance")
                ScriptManager.RegisterStartupScript(Me.Page, Page.GetType(), "AmChartLoadcustTypePerfomance", AmChartLoadcustTypePerfomance, False)
            Else
            End If
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
    End Sub

    Public Sub LoadTransactionAmountChart(ByVal dt As DataTable)

        Try

            If dt.Rows.Count > 0 Then
                Dim AmChartTransactionAmount As String = APP_BLL.Plot_AmCharts_OneLine_Graph(dt, "TheDate", "AmountTotal", "Transaction Amount", "chart_Transaction_Amount")
                ScriptManager.RegisterStartupScript(Me.Page, Page.GetType(), "AmChartTransactionAmount", AmChartTransactionAmount, False)

            Else

            End If

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
    End Sub

    Public Sub LoadExServiceSummary()
        Try


            Dim DAL As New APP_DAL
            ''  lblproductperfomance.Attributes("Style") = "DISPLAY:none"
            Dim ds As DataSet = DAL.getPaymentms("%", "2020-01-01", Now.Year & "-" & Now.Month.ToString().PadLeft(2, "0") & "-" & Now.Day.ToString().PadLeft(2, "0"), "all")
            Dim dt0 As DataTable = ds.Tables(0)

            RepeaterPayment.DataSource = Nothing
            RepeaterPayment.DataBind()

            If dt0.Rows.Count > 0 Then
                RepeaterPayment.DataSource = dt0
                RepeaterPayment.DataBind()
            Else
            End If

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
    End Sub

    Public Sub LoadElectSummary()
        Try


            Dim DAL As New APP_DAL
            '' divotherserv.Attributes("Style") = "DISPLAY:block"
            'lblCustomers.Text = "-"
            lblMerchants.Text = "-"
            lblTransactions.Text = "-"
            lblTransactionAmount.Text = "-"
            lblTokenUnits.Text = "-"
            lblTxnSuccess.Text = "-"
            lblTxnFailed.Text = "-"
            lblTransactionToday.Text = "-"
            lblTokenUnitToday.Text = "-"

            lblchart_Transaction_Count.Attributes("Style") = "DISPLAY:none"
            lblchart_Transaction_Amount.Attributes("Style") = "DISPLAY:none"
            'lblchart_wallet_Transaction_Count.Attributes("Style") = "DISPLAY:none"
            'lblchart_wallet_Transaction_Amount.Attributes("Style") = "DISPLAY:none"


            Dim ds As DataSet = DAL.STAT_Global_Fetch()
            Dim dt0 As DataTable = ds.Tables(0)
            Dim dt1 As DataTable = ds.Tables(1)
            Dim dt2 As DataTable = ds.Tables(2)
            Dim dt3 As DataTable = ds.Tables(3)
            Dim dt4 As DataTable = ds.Tables(4)
            Dim dt5 As DataTable = ds.Tables(5)
            Dim dt6 As DataTable = ds.Tables(6)
            Dim dt7 As DataTable = ds.Tables(7)
            Dim dt8 As DataTable = ds.Tables(8)
            Dim dt9 As DataTable = ds.Tables(9)
            Dim dt10 As DataTable = ds.Tables(10)
            Dim dt11 As DataTable = ds.Tables(11)
            Dim dt12 As DataTable = ds.Tables(12)




            'lblCustomers.Text = FormatNumber(dt0.Rows(0).Item("TheCount").ToString, 0)
            lblMerchants.Text = FormatNumber(dt1.Rows(0).Item("TheCount").ToString, 0)
            lblTransactions.Text = FormatNumber(dt2.Rows(0).Item("TheCount").ToString, 0)
            lblTransactionAmount.Text = FormatNumber(dt3.Rows(0).Item("TheCount").ToString, 2)
            lblTokenUnits.Text = FormatNumber(dt4.Rows(0).Item("TheCount").ToString, 2)
            '' lblTokenUnits.Text = dt4.Rows(0).Item("TheCount").ToString

            lblTxnSuccess.Text = FormatNumber(dt5.Rows(0).Item("TheCount").ToString, 0)
            lblTxnFailed.Text = FormatNumber(dt6.Rows(0).Item("TheCount").ToString, 0)
            lblTransactionToday.Text = FormatNumber(dt7.Rows(0).Item("TheCount").ToString, 2)
            lblTokenUnitToday.Text = FormatNumber(dt8.Rows(0).Item("TheCount").ToString, 2)

            'Clear the GridView
            rptGridView1.DataSource = Nothing
            rptGridView1.DataBind()
            rptGridView2.DataSource = Nothing
            rptGridView2.DataBind()


            If dt9.Rows.Count > 0 Then
                rptGridView1.DataSource = dt9
                rptGridView1.DataBind()
            Else
            End If

            If dt10.Rows.Count > 0 Then
                LoadTransactionCountChart(dt10)
            Else
                lblchart_Transaction_Count.Attributes("Style") = "DISPLAY:block"
            End If

            If dt10.Rows.Count > 0 Then
                LoadTransactionAmountChart(dt10)
            Else
                lblchart_Transaction_Amount.Attributes("Style") = "DISPLAY:block"
            End If


            rptGridView2.DataSource = dt10
            rptGridView2.DataBind()

            ''''-----------------------------------------------------
            'If dt12.Rows.Count > 0 Then
            '    LoadWalletTransactionCountChart(dt12)
            'Else
            '    lblchart_wallet_Transaction_Count.Attributes("Style") = "DISPLAY:block"
            'End If

            'If dt12.Rows.Count > 0 Then
            '    LoadWalletTransactionAmountChart(dt12)
            'Else
            '    lblchart_wallet_Transaction_Amount.Attributes("Style") = "DISPLAY:block"
            'End If
            'Load_GridView_WalletTransactions()

            'rptWalletData.DataSource = dt12
            'rptWalletData.DataBind()
            ''''-----------------------------------------------------


        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
    End Sub

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            If Not IsPostBack Then
                LoadElectSummary()
                LoadExServiceSummary()
            End If

        Catch ex As Exception

        End Try
    End Sub

</script>

<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0, minimum-scale=1.0, maximum-scale=1.0, user-scalable=0" />
    <title>Dashboard</title>
    <!--=== CSS ===-->
    <!-- Bootstrap -->
    <link href="../bootstrap/css/bootstrap.min.css" rel="stylesheet" type="text/css" />
    <!-- jQuery UI -->
    <!--<link href="plugins/jquery-ui/jquery-ui-1.10.2.custom.css" rel="stylesheet" type="text/css" />-->
    <!--[if lt IE 9]>
		<link rel="stylesheet" type="text/css" href="plugins/jquery-ui/jquery.ui.1.10.2.ie.css"/>
	<![endif]-->
    <!-- Theme -->
    <link href="../assets/css/main.css" rel="stylesheet" type="text/css" />
    <link href="../assets/css/plugins.css" rel="stylesheet" type="text/css" />
    <link href="../assets/css/responsive.css" rel="stylesheet" type="text/css" />
    <link href="../assets/css/icons.css" rel="stylesheet" type="text/css" />
    <link rel="stylesheet" href="../assets/css/fontawesome/font-awesome.min.css">
   
    <!--[if IE 7]>
		<link rel="stylesheet" href="assets/css/fontawesome/font-awesome-ie7.min.css">
	<![endif]-->
    <!--[if IE 8]>
		<link href="assets/css/ie8.css" rel="stylesheet" type="text/css" />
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
		<script src="assets/js/libs/html5shiv.js"></script>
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
    <!--[if lt IE 9]>
		<script type="text/javascript" src="plugins/flot/excanvas.min.js"></script>
	<![endif]-->

    <script type="text/javascript" src="../plugins/sparkline/jquery.sparkline.min.js"></script>

    <script type="text/javascript" src="../plugins/flot/jquery.flot.min.js"></script>

    <script type="text/javascript" src="../plugins/flot/jquery.flot.tooltip.min.js"></script>

    <script type="text/javascript" src="../plugins/flot/jquery.flot.resize.min.js"></script>

    <script type="text/javascript" src="../plugins/flot/jquery.flot.time.min.js"></script>

    <script type="text/javascript" src="../plugins/flot/jquery.flot.growraf.min.js"></script>

    <script type="text/javascript" src="../plugins/easy-pie-chart/jquery.easy-pie-chart.min.js"></script>

    <script type="text/javascript" src="../plugins/daterangepicker/moment.min.js"></script>

    <script type="text/javascript" src="../plugins/daterangepicker/daterangepicker.js"></script>

    <script type="text/javascript" src="../plugins/blockui/jquery.blockUI.min.js"></script>

    <script type="text/javascript" src="../plugins/fullcalendar/fullcalendar.min.js"></script>

    <!-- Noty -->

    <script type="text/javascript" src="../plugins/noty/jquery.noty.js"></script>

    <script type="text/javascript" src="../plugins/noty/layouts/top.js"></script>

    <script type="text/javascript" src="../plugins/noty/themes/default.js"></script>

    <!-- Forms -->

    <script type="text/javascript" src="../plugins/uniform/jquery.uniform.min.js"></script>

    <script type="text/javascript" src="../plugins/select2/select2.min.js"></script>

    <!-- App -->

    <script type="text/javascript" src="../assets/js/app.js"></script>

    <script type="text/javascript" src="../assets/js/plugins.js"></script>

    <script type="text/javascript" src="../assets/js/plugins.form-components.js"></script>

     <script src="../js/amcharts.js" type="text/javascript"></script>
    <script src="../js/serial.js" type="text/javascript"></script>
    <script src="../js/core.js" type="text/javascript"></script>
    <script src="../js/charts.js" type="text/javascript"></script>
    <script src="../js/animated.js" type="text/javascript"></script>

    <script src="https://cdn.amcharts.com/lib/5/index.js"></script>
    <script src="https://cdn.amcharts.com/lib/5/xy.js"></script>
    <script src="https://cdn.amcharts.com/lib/5/themes/Animated.js"></script>

    <script>
        $(document).ready(function () {
            "use strict";

            App.init(); // Init layout and core plugins
            Plugins.init(); // Init all plugins
            FormComponents.init(); // Init all form-specific plugins
        });
    </script>

    <script src="../js/amcharts.js" type="text/javascript"></script>

    <script src="../js/serial.js" type="text/javascript"></script>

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
                            <li class="current"><i class="icon-home"></i><a href="default.aspx">Dashboard</a> </li>
                        </ul>
                    </div>
                    <h5>
                        <b>GENERAL </b>
                    </h5>
                    <div class="row row-bg">
                        <!-- /.col-md-3 -->
                       <%-- <div class="col-sm-6 col-md-2">
                            <div class="statbox widget box box-shadow">
                                <div class="widget-content">
                                    <div class="visual green">
                                        <i class="icon-group"></i>
                                    </div>
                                    <div class="title">
                                        Customers
                                    </div>
                                    <div class="value">
                                        <asp:Label ID="lblCustomers" runat="server" Font-Bold="True"></asp:Label>
                                    </div>
                                </div>
                            </div>                          
                        </div>--%>
                        <!-- /.col-md-3 -->
                        <div class="col-sm-6 col-md-3">
                            <div class="statbox widget box box-shadow">
                                <div class="widget-content">
                                    <div class="visual blue">
                                        <i class="icon-group"></i>
                                    </div>
                                    <div class="title">
                                        Clients
                                    </div>
                                    <div class="value">
                                        <asp:Label ID="lblMerchants" runat="server" Font-Bold="True"></asp:Label>
                                    </div>
                                </div>
                            </div>
                            <!-- /.smallstat -->
                        </div>
                        <div class="col-sm-6 col-md-3">
                            <div class="statbox widget box box-shadow">
                                <div class="widget-content">
                                    <div class="visual purple">
                                        <i class="icon-money"></i>
                                    </div>
                                    <div class="title">
                                        Transactions
                                    </div>
                                    <div class="value">
                                        <asp:Label ID="lblTransactions" runat="server" Font-Bold="True"></asp:Label>
                                    </div>
                                </div>
                            </div>
                            <!-- /.smallstat -->
                        </div>
                        <!-- /.col-md-3 -->
                        <div class="col-sm-6 col-md-3">
                            <div class="statbox widget box box-shadow">
                                <div class="widget-content">
                                    <div class="visual green">
                                        <i class="icon-money"></i>
                                    </div>
                                    <div class="title">
                                        Transaction Amount (ZMW)
                                    </div>
                                    <div class="value">
                                        <asp:Label ID="lblTransactionAmount" runat="server" Font-Bold="True"></asp:Label>
                                    </div>
                                </div>
                            </div>
                            <!-- /.smallstat -->
                        </div>
                        <!-- /.col-md-3 -->
                        <div class="col-sm-6 col-md-3">
                            <div class="statbox widget box box-shadow">
                                <div class="widget-content">
                                    <div class="visual red">
                                        <i class="icon-money"></i>
                                    </div>
                                    <div class="title">
                                        Token Units
                                    </div>
                                    <div class="value">
                                        <asp:Label ID="lblTokenUnits" runat="server" Font-Bold="True"></asp:Label>
                                    </div>
                                </div>
                            </div>
                            <!-- /.smallstat -->
                        </div>
                    </div>
                    <h5>
                        <b>TODAY</b></h5>
                    <div class="row row-bg">
                        <!-- /.col-md-3 -->
                        <!-- /.col-md-3 -->
                        <div class="col-sm-6 col-md-3">
                            <div class="statbox widget box box-shadow">
                                <div class="widget-content">
                                    <div class="visual green">
                                        <i class="icon-money"></i>
                                    </div>
                                    <div class="title">
                                        Transactions (Success)
                                    </div>
                                    <div class="value">
                                        <asp:Label ID="lblTxnSuccess" runat="server" Font-Bold="True"></asp:Label>
                                    </div>
                                </div>
                            </div>
                            <!-- /.smallstat -->
                        </div>
                        <!-- /.col-md-3 -->
                        <div class="col-sm-6 col-md-3">
                            <div class="statbox widget box box-shadow">
                                <div class="widget-content">
                                    <div class="visual red">
                                        <i class="icon-money"></i>
                                    </div>
                                    <div class="title">
                                        Transactions (Failed)
                                    </div>
                                    <div class="value">
                                        <asp:Label ID="lblTxnFailed" runat="server" Font-Bold="True"></asp:Label>
                                    </div>
                                </div>
                            </div>
                            <!-- /.smallstat -->
                        </div>
                        <!-- /.col-md-3 -->
                        <div class="col-sm-6 col-md-3">
                            <div class="statbox widget box box-shadow">
                                <div class="widget-content">
                                    <div class="visual blue">
                                        <i class="icon-money"></i>
                                    </div>
                                    <div class="title">
                                        Transactions Amount (ZMW)
                                   
                                    </div>
                                    <div class="value">
                                        <asp:Label ID="lblTransactionToday" runat="server" Font-Bold="True"></asp:Label>
                                    </div>
                                </div>
                            </div>
                            <!-- /.smallstat -->
                        </div>
                        <!-- /.col-md-3 -->
                        <div class="col-sm-6 col-md-3">
                            <div class="statbox widget box box-shadow">
                                <div class="widget-content">
                                    <div class="visual purple">
                                        <i class="icon-money"></i>
                                    </div>
                                    <div class="title">
                                        Token Units
                                   
                                    </div>
                                    <div class="value">
                                        <asp:Label ID="lblTokenUnitToday" runat="server" Font-Bold="True"></asp:Label>
                                    </div>
                                </div>
                            </div>
                            <!-- /.smallstat -->
                        </div>
                    </div>

                    <div class="row">
                        <div class="col-md-12">
                            <div class="widget box">
                                <div class="widget-header">
                                    <h4><i class="icon-reorder"></i>Transactions</h4>
                                    <div class="toolbar no-padding">
                                        <div class="btn-group">
                                            <span class="btn btn-xs widget-collapse"><i class="icon-angle-down"></i></span>
                                        </div>
                                    </div>
                                </div>
                                <div class="widget-content">
                                    <div class="tabbable box-tabs">
                                        <ul class="nav nav-tabs">
                                            <li><a href="" data-toggle="tab"><b></b></a></li>
                                            <li><a href="#box_tab4" data-toggle="tab"><b>Data</b></a></li>
                                            <li><a href="#box_tab3" data-toggle="tab"><b>Graph (Transaction Count)</b></a></li>
                                            <li><a href="#box_tab2" data-toggle="tab"><b>Graph (Transaction Amount)</b></a></li>
                                            <li><a href="#box_tab5" data-toggle="tab"><b>Service payment</b></a></li>
                                            <li class="active"><a href="#box_tab1" data-toggle="tab"><b>Last 50 Transactions</b></a></li>
                                        </ul>
                                        <div class="tab-content">
                                            <div class="tab-pane active" id="box_tab1">
                                                <table class="table table-striped table-bordered table-hover">
                                                    <thead>
                                                        <tr>
                                                            <th class="align-center">S/N</th>
                                                            <th>Date</th>
                                                            <th>Disco</th>
                                                            <th>Type</th>
                                                            <th>Name</th>
                                                            <%--<th>
                                                                        Transaction Ref.</th>--%>
                                                            <th>Meter No.</th>
                                                            <th>Meter Type.</th>
                                                            <th class="align-right">Token Units
                                                            </th>
                                                            <th class="align-right">Amount (ZMW)</th>
                                                            <th>Pay. Mode</th>
                                                            <th class="align-center">Status</th>
                                                            <th class="align-center">Actions</th>
                                                        </tr>
                                                    </thead>
                                                    <tbody>
                                                        <asp:Repeater ID="rptGridView1" runat="server">
                                                            <ItemTemplate>
                                                                <tr>
                                                                    <td class="align-center">
                                                                        <%#Container.ItemIndex + 1%>
                                                                    </td>
                                                                    <td nowrap="nowrap">
                                                                        <asp:Label ID="Literal3" runat="server" Text='<%# Format(Eval("DateCreated"),"dd-MMM-yyyy, hh:mm tt") %>'></asp:Label>
                                                                    </td>
                                                                    <td>
                                                                        <asp:Label ID="Label2" runat="server" Font-Bold="True" Text='<%# Eval("DiscoCode")%>'></asp:Label>
                                                                    </td>
                                                                    <td>
                                                                        <asp:Label ID="Label9" runat="server" CssClass='<%# APP_BLL.EvalInfoClass(Eval("AccountTypeName")) %>'
                                                                            Text='<%# Eval("AccountTypeName")%>'></asp:Label>
                                                                    </td>
                                                                    <td>
                                                                        <asp:Label ID="Label1" runat="server" Text='<%# Eval("CustomerName")%>'></asp:Label>
                                                                        <asp:Label ID="Label3" runat="server" Text='<%# Eval("MerchantName")%>'></asp:Label>
                                                                    </td>
                                                                    <%--<td>
                                                                                <asp:Label ID="Label4" runat="server" Text='<%# Eval("TransactionReference")%>'></asp:Label>
                                                                            </td>--%>
                                                                    <td>
                                                                        <asp:Label ID="Label5" runat="server" Text='<%# Eval("MeterNumber")%>'></asp:Label>
                                                                    </td>
                                                                    <td>
                                                                        <asp:Label ID="Label12" runat="server" CssClass='<%# APP_BLL.EvalMeterType(Eval("PaymentType")) %>' Font-Bold="true" Text='<%# Eval("PaymentType")%>'></asp:Label>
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
                                                </table>
                                            </div>
                                             <div class="tab-pane active" id="box_tab5">
                                                <table class="table table-striped table-bordered table-hover">
                                                    <thead>
                                                        <tr>
                                                            <th class="align-center">S/N</th>
                                                            <th>Receipt No</th>
                                                            <th>Service</th>
                                                            <th>Payment Id</th>             
                                                            <th class="align-right">Amount (ZMW)</th>
                                                            <th>Pay. Mode</th>
                                                            <th>Date</th>
                                                            <th>Account</th>
                                                            <th class="align-center">Status</th>
                                                          <%--  <th class="align-center">Actions</th>--%>
                                                        </tr>
                                                    </thead>
                                                    <tbody>
                                                        <asp:Repeater ID="RepeaterPayment" runat="server">
                                                            <ItemTemplate>
                                                                <tr>
                                                                    <td class="align-center">
                                                                        <%#Container.ItemIndex + 1%>
                                                                    </td>
                                                                    
                                                                    <td>
                                                                        <asp:Label ID="Label4" runat="server" Font-Bold="True" Text='<%# Eval("receipt_no")%>'></asp:Label>
                                                                    </td>

                                                                    <td>
                                                                        <asp:Label ID="Label10" runat="server" Font-Bold="True" Text='<%# Eval("service_name")%>'></asp:Label>
                                                                    </td>

                                                                    <td>
                                                                        <asp:Label ID="Label11" runat="server" Font-Bold="True" Text='<%# Eval("identifier")%>'></asp:Label>
                                                                    </td>

                                                                     <td class="align-right">
                                                                        <asp:Label ID="Label6" runat="server" Font-Bold="True" Text='<%# FormatNumber(Eval("amount_paid"), 2)%>'></asp:Label>
                                                                    </td>


                                                                     <td>
                                                                        <asp:Label ID="Label8" runat="server" CssClass='<%# APP_BLL.EvalInfoClass(Eval("pay_option")) %>'
                                                                            Text='<%# Eval("pay_option")%>'></asp:Label>
                                                                    </td>

                                                                    <td nowrap="nowrap">
                                                                        <asp:Label ID="Literal3" runat="server" Text='<%# Eval("date_act") %>'></asp:Label>
                                                                    </td>
                                                                    
                                                                    <td>
                                                                        <asp:Label ID="Label2" runat="server" Font-Bold="True" Text='<%# Eval("AccountNumber")%>'></asp:Label>
                                                                    </td>

                                                                    <td class="align-center">
                                                                        <asp:Label ID="Label13" runat="server" Font-Bold="True" CssClass='<%# APP_BLL.EvalSuccessFailedClass(Eval("payment_status")) %>'
                                                                            Text='<%# APP_BLL.EvalSuccessFailed(Eval("payment_status"))%>'></asp:Label>
                                                                    </td>

                                                                   <%-- <td class="align-center">
                                                                        <a href='<%# "TransactionDetails.aspx?id=" & Eval("TransactionID") %>'>
                                                                            <asp:Image ID="Image1" class="bs-tooltip" title="View Details" runat="server" AlternateText="View Details"
                                                                                ImageUrl="~/App_Images/view.png" ImageAlign="AbsMiddle" /></a>
                                                                    </td>--%>
                                                                </tr>
                                                            </ItemTemplate>
                                                        </asp:Repeater>
                                                    </tbody>
                                                </table>
                                            </div>
                                         
                                            <div class="tab-pane" id="box_tab2">
                                                <br />
                                                <div class="alert alert-warning fade in" runat="server" id="lblchart_Transaction_Amount"
                                                    style="display: block; text-align: center;">
                                                    <strong>No data returned!</strong>
                                                </div>
                                                <div runat="server" id="chart_Transaction_Amount" style="width: 100%; height: 400px;">
                                                </div>

                                            </div>
                                            <div class="tab-pane" id="box_tab3">
                                                <br />
                                                <div class="alert alert-warning fade in" runat="server" id="lblchart_Transaction_Count"
                                                    style="display: block; text-align: center;">
                                                    <strong>No data returned!</strong>
                                                </div>
                                                <div runat="server" id="chart_Transaction_Count" style="width: 100%; height: 400px;">
                                                </div>
                                            </div>
                                            <div class="tab-pane" id="box_tab4">
                                                <table class="table table-striped table-bordered table-hover">
                                                    <thead>
                                                        <tr>
                                                            <th class="align-center">S/N</th>
                                                            <th>Date</th>
                                                            <th class="align-center">Total Transaction Count</th>
                                                            <th class="align-right">Total Transaction Amount (ZMW)</th>
                                                        </tr>
                                                    </thead>
                                                    <tbody>
                                                        <asp:Repeater ID="rptGridView2" runat="server">
                                                            <ItemTemplate>
                                                                <tr>
                                                                    <td class="align-center">
                                                                        <%#Container.ItemIndex + 1%>
                                                                    </td>
                                                                    <td nowrap="nowrap">
                                                                        <asp:Literal ID="Literal3" runat="server" Text='<%# Format(Eval("TheDate"), "dd-MMM-yyyy") %>'></asp:Literal>
                                                                    </td>
                                                                    <td class="align-center">
                                                                        <asp:Label ID="Label2" runat="server" Font-Bold="True" Text='<%# FormatNumber(Eval("TransactionCount"), 0) %>'></asp:Label>
                                                                    </td>
                                                                    <td class="align-right">
                                                                        <asp:Label ID="Label6" runat="server" Font-Bold="True" Text='<%# FormatNumber(Eval("AmountTotal"), 2)%>'></asp:Label>
                                                                    </td>
                                                                </tr>
                                                            </ItemTemplate>
                                                        </asp:Repeater>
                                                    </tbody>
                                                </table>
                                            </div>
                                        </div>
                                    </div>
                                    <!-- /.tabbable portlet-tabs -->
                                </div>
                                <!-- /.widget-content -->
                            </div>
                            <!-- /.widget .box -->
                        </div>
                    </div>

                    <%-- <div id="divotherserv" runat="server" style="display:none" class="row">
                        <div class="col-md-12">
                            <div class="widget box">
                                <div class="widget-header">
                                    <h4><i class="icon-reorder"></i>Other Transactions</h4>
                                    <div class="toolbar no-padding">
                                        <div class="btn-group">
                                            <span class="btn btn-xs widget-collapse"><i class="icon-angle-down"></i></span>
                                        </div>
                                    </div>
                                </div>
                                <div class="widget-content">
                                    <div class="tabbable box-tabs">
                                        <ul class="nav nav-tabs">
                                            <li><a href="" data-toggle="tab"><b></b></a></li>
                                            <li><a href="#box_tab24" data-toggle="tab"><b>Data</b></a></li>
                                            <li><a href="#box_tab23" data-toggle="tab"><b>Graph (Transaction Count)</b></a></li>
                                            <li><a href="#box_tab22" data-toggle="tab"><b>Graph (Transaction Amount)</b></a></li>
                                            <li class="active"><a href="#box_tab21" data-toggle="tab"><b>Last 50 Transactions</b></a></li>
                                        </ul>

                                        <div class="tab-content">
                                            <div class="tab-pane active" id="box_tab21">
                                                <table class="table table-striped table-bordered table-hover">
                                                    <thead>
                                                        <tr>
                                                            <th class="align-center">S/N</th>
                                                            <th>Date</th>
                                                            <th>Account Type</th>
                                                            <th>Name</th>
                                                            <th>Product</th>
                                                            <th>Service</th>
                                                            <th class="align-right">Amount (ZMW)</th>
                                                            <th>Account No.</th> 
                                                        
                                                            <th>Pay Mode</th>
                                                            <th>Status</th>
                                                            <th class="align-center">Actions</th>
                                                        </tr>
                                                    </thead>
                                                    <tbody>
                                                        <asp:Repeater ID="rptGridViewEx" runat="server">
                                                            <ItemTemplate>
                                                                <tr>
                                                                    <td class="align-center">
                                                                        <%#Container.ItemIndex + 1%>
                                                                    </td>
                                                                    <td nowrap="nowrap">
                                                                        <asp:Label ID="Literal3" runat="server" Text='<%# Format(Eval("DateCreated"), "dd-MMM-yyyy, hh:mm tt") %>'></asp:Label>
                                                                    </td>
                                                                  
                                                                    <td>
                                                                         <asp:Label ID="Label13" runat="server" Font-Bold="True" Text='<%# Eval("AccountTypeName")%>'></asp:Label>
                                                                    </td>
                                                                    <td>
                                                                        <asp:Label ID="Label1" runat="server" Text='<%# Eval("CustomerName")%>'></asp:Label>
                  
                                                                    </td>
                                                                     <td>
                                                                        <asp:Label ID="Label2" runat="server" Font-Bold="True" Text='<%# Eval("product_type")%>'></asp:Label>
                                                                    </td>
                                                                    <td>
                                                                        <asp:Label ID="Label5" runat="server" Text='<%# Eval("service_type")%>'></asp:Label>
                                                                    </td>
                                                                      <td class="align-right">
                                                                        <asp:Label ID="Label6" runat="server" Font-Bold="True" Text='<%# FormatNumber(Eval("Amount"), 2)%>'></asp:Label>
                                                                    </td>
                                                                    <td>
                                                                       <asp:Label ID="Label14" runat="server" Text='<%# Eval("AccountNo")%>'></asp:Label>
                                                                    </td>
                                                                                                                        
                                                                    <td>
                                                                        <asp:Label ID="Label8" runat="server" CssClass='<%# APP_BLL.EvalInfoClass(Eval("paymentGateWay")) %>'
                                                                            Text='<%# Eval("paymentGateWay")%>'></asp:Label>
                                                                    </td>
                                                                    <td class="align-center">
                                                                        <asp:Label ID="lblSuccess" runat="server" Font-Bold="True" CssClass='<%# APP_BLL.EvalSuccessFailedClass(Eval("TransState")) %>'
                                                                            Text='<%# APP_BLL.EvalSuccessFailed(Eval("TransState"))%>'></asp:Label>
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
                                                </table>
                                            </div>
                                            <div class="tab-pane" id="box_tab22">
                                                <br />
                                                <div class="alert alert-warning fade in" runat="server" id="Div1"
                                                    style="display: block; text-align: center;">
                                                    <strong>No data returned!</strong>
                                                </div>
                                                <div runat="server" id="Div2" style="width: 100%; height: 400px;">
                                                </div>

                                            </div>
                                            <div class="tab-pane"  id="box_tab23">
                                                <br />
                                                <div class="alert alert-warning fade in" runat="server" id="lblproductperfomance"
                                                    style="display: block; text-align: center;">
                                                    <strong>No data returned!</strong>
                                                </div>
                                                <div class="row">
                                                    <div class="col-lg-4" runat="server" id="chart_product_perfomance" style="height: 400px;">
                                                    </div>
                                                     <div class="col-lg-4" runat="server" id="chart_service_perfomance"  style="height: 400px;">
                                                    </div>
                                                     <div class="col-lg-4" runat="server" id="chart_custType_perfomance"  style="height: 400px;">
                                                    </div>
                                                </div>
                                            </div>
                                            <div class="tab-pane" id="box_tab24">
                                                <table class="table table-striped table-bordered table-hover">
                                                    <thead>
                                                        <tr>
                                                            <th class="align-center">S/N</th>
                                                            <th>Date</th>
                                                            <th class="align-center">Product</th>
                                                            <th class="align-center">Total Transaction Count</th>
                                                            <th class="align-right">Total Transaction Amount (ZMW)</th>
                                                        </tr>
                                                    </thead>
                                                    <tbody>
                                                        <asp:Repeater ID="rtpExtransdata" runat="server">
                                                            <ItemTemplate>
                                                                <tr>
                                                                    <td class="align-center">
                                                                        <%#Container.ItemIndex + 1%>
                                                                    </td>
                                                                    <td nowrap="nowrap">
                                                                        <asp:Literal ID="Literal3" runat="server" Text='<%# Format(Eval("TheDate"), "dd-MMM-yyyy") %>'></asp:Literal>
                                                                    </td>
                                                                      <td class="align-center">
                                                                        <asp:Label ID="Label15" runat="server" Font-Bold="True" Text='<%# Eval("product_type") %>'></asp:Label>
                                                                    </td>
                                                                    <td class="align-center">
                                                                        <asp:Label ID="Label2" runat="server" Font-Bold="True" Text='<%# FormatNumber(Eval("TheCount"), 0) %>'></asp:Label>
                                                                    </td>
                                                                    <td class="align-right">
                                                                        <asp:Label ID="Label6" runat="server" Font-Bold="True" Text='<%# FormatNumber(Eval("amount"), 2)%>'></asp:Label>
                                                                    </td>
                                                                </tr>
                                                            </ItemTemplate>
                                                        </asp:Repeater>
                                                    </tbody>
                                                </table>
                                            </div>
                                        </div>
                                    </div>                                 
                                </div>                              
                            </div>                          
                        </div>
                    </div>--%>

                   <%-- <div class="row">
                        <div class="col-md-12">
                            <div class="widget box">
                                <div class="widget-header">
                                    <h4><i class="icon-reorder"></i>Wallet Transaction</h4>
                                    <div class="toolbar no-padding">
                                        <div class="btn-group">
                                            <span class="btn btn-xs widget-collapse"><i class="icon-angle-down"></i></span>
                                        </div>
                                    </div>
                                </div>
                                <div class="widget-content">
                                    <div class="tabbable box-tabs">
                                        <ul class="nav nav-tabs">
                                            <li><a href="" data-toggle="tab"><b></b></a></li>
                                            <li><a href="#box_tab14" data-toggle="tab"><b>Data</b></a></li>
                                            <li><a href="#box_tab13" data-toggle="tab"><b>Graph (50 Wallet Transaction Count)</b></a></li>
                                            <li><a href="#box_tab12" data-toggle="tab"><b>Graph (50 Wallet Transaction Amount)</b></a></li>
                                            <li class="active"><a href="#box_tab11" data-toggle="tab"><b>Last 50 Wallet Transaction</b></a></li>
                                        </ul>
                                        <div class="tab-content">

                                            <div class="tab-pane active" id="box_tab11">
                                                <table class="table table-striped table-bordered table-hover">
                                                    <thead>
                                                        <tr>
                                                            <th class="align-center">S/N</th>
                                                            <th>Date</th>
                                                            <th>Client Type</th>
                                                            <th>Client Name</th>
                                                            <th>Transaction Type</th>
                                                            <th>Wallet Fund Mode</th>
                                                            <th class="align-right">Amount (ZMW)</th>
                                                            <th class="align-right">Previous Balance (ZMW)</th>
                                                            <th class="align-right">New Balance (ZMW)</th>
                                                            <th class="align-center">Actions</th>
                                                        </tr>
                                                    </thead>
                                                    <tbody>
                                                        <asp:Repeater ID="rptWalletTrans" runat="server">
                                                            <ItemTemplate>
                                                                <tr>
                                                                    <td class="align-center">
                                                                        <%#Container.ItemIndex + 1%>
                                                                    </td>
                                                                    <td nowrap="nowrap">
                                                                        <asp:Literal ID="Literal3" runat="server" Text='<%# Format(Eval("DateCreated"), "dd-MMM-yyyy, hh:mm tt") %>'></asp:Literal>
                                                                    </td>
                                                                    <td>
                                                                        <asp:Label ID="Label10" runat="server" Font-Bold="True" Text='<%# Eval("CustType")%>' CssClass='<%# APP_BLL.EvalWalletTransactionTypeClass(Eval("CustType"))%>'></asp:Label>
                                                                    </td>
                                                                    <td>
                                                                        <asp:Label ID="Label11" runat="server" Text='<%# APP_BLL.EvalName(Eval("CustType"), Eval("MerchantName"), Eval("CustomerName"))%>'></asp:Label>
                                                                    </td>
                                                                    <td>
                                                                        <asp:Label ID="Label2" runat="server" Font-Bold="True" Text='<%# Eval("WalletTransactionType")%>' CssClass='<%# APP_BLL.EvalWalletTransactionTypeClass(Eval("WalletTransactionType"))%>'></asp:Label>
                                                                    </td>
                                                                    <td>
                                                                        <asp:Label ID="Label4" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("WalletFundMode"))%>'></asp:Label>
                                                                    </td>
                                                                    <td class="align-right">
                                                                        <asp:Label ID="Label6" runat="server" Font-Bold="True" Text='<%# FormatNumber(Eval("TransactionAmount"), 2)%>'></asp:Label>
                                                                    </td>
                                                                    <td class="align-right">
                                                                        <asp:Label ID="Label3" runat="server" Font-Bold="True" Text='<%# FormatNumber(Eval("PreviousWalletBalance"), 2)%>'></asp:Label>
                                                                    </td>
                                                                    <td class="align-right">
                                                                        <asp:Label ID="Label9" runat="server" Font-Bold="True" Text='<%# FormatNumber(Eval("NewWalletBalance"), 2)%>'></asp:Label>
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
                                                </table>
                                            </div>

                                            <div class="tab-pane" id="box_tab12">
                                                <br />
                                                <div class="alert alert-warning fade in" runat="server" id="lblchart_wallet_Transaction_Amount"
                                                    style="display: block; text-align: center;">
                                                    <strong>No data returned!</strong>
                                                </div>
                                                <div runat="server" id="chart_wallet_Transaction_Amount" style="width: 100%; height: 400px;">
                                                </div>
                                            </div>
                                            <div class="tab-pane" id="box_tab13">
                                                <br />
                                                <div class="alert alert-warning fade in" runat="server" id="lblchart_wallet_Transaction_Count"
                                                    style="display: block; text-align: center;">
                                                    <strong>No data returned!</strong>
                                                </div>
                                                <div runat="server" id="chart_wallet_Transaction_Count" style="width: 100%; height: 400px;">
                                                </div>
                                            </div>
                                            <div class="tab-pane" id="box_tab14">
                                                <table class="table table-striped table-bordered table-hover">
                                                    <thead>
                                                        <tr>
                                                            <th class="align-center">S/N</th>
                                                            <th>Date</th>
                                                            <th class="align-center">Total Transaction Count</th>
                                                            <th class="align-right">Total Transaction Amount (ZMW)</th>
                                                        </tr>
                                                    </thead>
                                                    <tbody>
                                                        <asp:Repeater ID="rptWalletData" runat="server">
                                                            <ItemTemplate>
                                                                <tr>
                                                                    <td class="align-center">
                                                                        <%#Container.ItemIndex + 1%>
                                                                    </td>
                                                                    <td nowrap="nowrap">
                                                                        <asp:Literal ID="Literal3" runat="server" Text='<%# Format(Eval("TheTrandate"), "dd-MMM-yyyy") %>'></asp:Literal>
                                                                    </td>
                                                                    <td class="align-center">
                                                                        <asp:Label ID="Label2" runat="server" Font-Bold="True" Text='<%# FormatNumber(Eval("WalletTransactionCount"), 0) %>'></asp:Label>
                                                                    </td>
                                                                    <td class="align-right">
                                                                        <asp:Label ID="Label6" runat="server" Font-Bold="True" Text='<%# FormatNumber(Eval("WalletAmountTotal"), 2)%>'></asp:Label>
                                                                    </td>
                                                                </tr>
                                                            </ItemTemplate>
                                                        </asp:Repeater>
                                                    </tbody>
                                                </table>
                                            </div>
                                        </div>
                                    </div>                                 
                                </div>                             
                            </div>                          
                        </div>
                    </div>  --%>  
                </div>
            </div>
    </form>
</body>
</html>
