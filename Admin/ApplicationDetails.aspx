<%@ Page Language="VB" %> 

<%@ Register Src="~/admin/navtop.ascx" TagPrefix="uc1" TagName="navtop" %>
<%@ Register Src="~/admin/navside.ascx" TagPrefix="uc2" TagName="navside" %>

<script runat="server">
 
    Dim DAL As New DAL_ADM_Applications
    Dim DAL1 As New DAL_P4P_WalletTransactions
    
    Protected Sub Load_GridView_WalletTransactions() 'for initial gridview loading
        Dim TheID As String = Request.QueryString("id")
        Try
            'Clear the GridView
            Repeater2.DataSource = Nothing
            Repeater2.DataBind()
            
            'Get Dataset
            Dim ds As DataSet = DAL1.P4P_WalletTransactions_FetchByApplicationID(TheID)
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
            Dim ds As DataSet = DAL.ADM_Applications_Fetch(TheID)
            If ds.Tables(0).Rows.Count > 0 Then
                Clear_All_Fields()
                Dim _ADM_ApplicationsInfo As New ADM_ApplicationsInfo
                With _ADM_ApplicationsInfo
                            
                    .ApplicationName = ds.Tables(0).Rows(0).Item("ApplicationName").ToString
                    .ApplicationCode = ds.Tables(0).Rows(0).Item("ApplicationCode").ToString
                    .ApplicationDescription = ds.Tables(0).Rows(0).Item("ApplicationDescription").ToString
                    .ApplicationKey = ds.Tables(0).Rows(0).Item("ApplicationKey").ToString
                    Dim ApplicationBalance As String = ds.Tables(0).Rows(0).Item("ApplicationBalance").ToString
                    Dim ApplicationActive As String = ds.Tables(0).Rows(0).Item("ApplicationActive").ToString
                    
                    
                    
                    If .ApplicationName <> "" Then lblApplication.Text = .ApplicationName
                    If .ApplicationCode <> "" Then lblApplicationCode.Text = .ApplicationCode
                    If .ApplicationDescription <> "" Then lblApplicationDescription.Text = .ApplicationDescription
                    If ApplicationBalance <> "" Then lblBalance.Text = FormatNumber(ApplicationBalance, 2)
                    If .ApplicationKey <> "" Then lblApplicationKey.Text = .ApplicationKey
                   
                    If ApplicationActive <> "" Then lblApplicationActive.Text = APP_BLL.EvalYesNo(ApplicationActive)
                    If ApplicationActive <> "" Then lblApplicationActive.BackColor = APP_BLL.EvalYesNoColor(ApplicationActive)
                    If ApplicationActive <> "" Then lblApplicationActive.ForeColor = System.Drawing.Color.White
                    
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
         
        lblApplication.Text = "-"
        lblApplicationCode.Text = "-"
        lblApplicationDescription.Text = "-"
        lblApplicationKey.Text = "-"
        lblApplicationActive.Text = "-"
        lblBalance.Text = "-"
    End Sub
 
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            If Not IsPostBack Then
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
    <title>Application Details</title>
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
                            <li><i class="icon-folder-open"></i><a href="Applications.aspx">Applications</a></li>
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
                                                <i class="icon-reorder"></i>Application Details</h4>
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
                                                        Application :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblApplication" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Application Code :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblApplicationCode" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Application Key :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblApplicationKey" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Description :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblApplicationDescription" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Balance (&#8358;) :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblBalance" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Active :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblApplicationActive" runat="server" Font-Bold="True"></asp:Label>
                                                    </div>
                                                </div>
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
                                                                <th class="align-center">
                                                                    S/N</th>
                                                                <th>
                                                                    Date</th>
                                                                <th>
                                                                    Transaction Type</th>
                                                                <th>
                                                                    Wallet Fund Mode</th>
                                                                <th class="align-right">
                                                                    Amount (&#8358;)</th>
                                                                <th class="align-right">
                                                                    Previous Balance (&#8358;)</th>
                                                                <th class="align-right">
                                                                    New Balance (&#8358;)</th>
                                                                <th class="align-center">
                                                                    Actions</th>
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
                                                                            <asp:Label ID="Label2" runat="server" Font-Bold="True" Text='<%# Eval("WalletTransactionType")%>'  CssClass='<%# APP_BLL.EvalWalletTransactionTypeClass(Eval("WalletTransactionType"))%>'></asp:Label>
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
