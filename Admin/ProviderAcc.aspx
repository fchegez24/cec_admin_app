<%@ Page Language="VB" %>

<%@ Register Src="~/admin/navtop.ascx" TagPrefix="uc1" TagName="navtop" %>
<%@ Register Src="~/admin/navside.ascx" TagPrefix="uc2" TagName="navside" %>

<script runat="server">

    Dim DAL As New DAL_ADM_Providers

    Protected Sub Load_GridView_Main()
        Try
            'Clear the GridView
            rptGridView1.DataSource = Nothing
            rptGridView1.DataBind()

            'Get Dataset



            Dim dt As DataTable = DAL.ADM_DailyProviderAccStatus().Tables(0)

            If dt.Rows.Count > 0 Then
                'Bind Dataset to Gridview
                rptGridView1.DataSource = dt
                rptGridView1.DataBind()


            Else
                'No Data Returned 
            End If

            Dim dt2 As DataTable = DAL.ADM_PeriodProviderAccStatus(Now.Date, Now.Date).Tables(0)

            If dt2.Rows.Count > 0 Then
                'Bind Dataset to Gridview
                rptGridView2.DataSource = dt2
                rptGridView2.DataBind()


            Else
                'No Data Returned 
            End If


        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)

        End Try

    End Sub





    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            If Not IsPostBack Then
                Load_GridView_Main()
                DAL.GetProviderAccountSummary()
                divViewSuccess.Attributes("Style") = "DISPLAY:none"
                divViewError.Attributes("Style") = "DISPLAY:none"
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
    <title>Provider Wallet</title>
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
    <%--<script type="text/javascript" src="../plugins/validation/jquery.validate.min.js"></script>

    <script type="text/javascript" src="../plugins/validation/additional-methods.min.js"></script>
--%>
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
                            <li class="current">Providers</li>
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
                                                <i class="icon-reorder"></i>Provider Today Account Summary </h4>
                                        </div>
                                        <div class="widget-content">
                                            <div class="alert alert-success fade in" runat="server" id="divViewSuccess" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Success!</strong>
                                                Record successfully deleted.
                                            </div>
                                            <div class="alert alert-danger fade in" runat="server" id="divViewError" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Error!</strong> Some
                                                problems were encountered while executing the requested operation.
                                            </div>
                                            <div class="panel-collapse collapse in">
                                                <div class="panel-body no-padding">
                                                    <table class="table table-striped table-bordered table-hover datatable">
                                                        <thead>
                                                            <tr>
                                                                <th class="align-center">
                                                                    S/N</th>
                                                                <th>
                                                                    Provide Name</th>
                                                                <th class="align-center">
                                                                    Wallet Balance (&#8358;) </th>
                                                                <th class="align-center">
                                                                    Number of Trandaction</th>
                                                                <th class="align-center">
                                                                    Last Update </th>
                                                                <th class="align-center">
                                                                    Actions</th>
                                                            </tr>
                                                        </thead>
                                                        <tbody>
                                                            <asp:Repeater ID="rptGridView1" runat="server" >
                                                                <ItemTemplate>
                                                                    <tr>
                                                                        <td class="align-center">
                                                                            <%#Container.ItemIndex + 1%>
                                                                        </td>
                                                                        <td>
                                                                            <asp:Literal ID="Literal1" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("ProvideName"))%>'></asp:Literal>
                                                                        </td>
                                                                        <td class="align-center">
                                                                            <asp:Literal ID="Literal2" runat="server" Text='<%# APP_BLL.EvalMoney(Eval("WalletBalance"))%>'></asp:Literal>
                                                                        </td>
                                                                        <td class="align-center">
                                                                            <asp:Literal ID="Literal3" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("NoOfTrandaction"))%>'></asp:Literal>
                                                                        </td>
                                                                        <td class="align-center">
                                                                            <asp:Literal ID="Literal4" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("LastUpdate"))%>'></asp:Literal>
                                                                        </td>
                                                                     
                                                                        <td class="align-center">
                                                                            <asp:ImageButton ID="idedit" class="bs-tooltip" title="Edit" runat="server" AlternateText="Edit"
                                                                                CausesValidation="False" ImageUrl="~/App_Images/editicon.png" ImageAlign="AbsMiddle"
                                                                                CommandArgument='<%# Eval("ProvideName") %>' CommandName="Edit" />
                                                                            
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
                         
                              <div class="row">
                                <div class="col-md-12">
                                    <div class="widget box">
                                        <div class="widget-header">
                                            <h4>
                                                <i class="icon-reorder"></i>Provider Daily Account Summary </h4>
                                        </div>
                                        <div class="widget-content">
                                            <div class="alert alert-success fade in" runat="server" id="div1" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Success!</strong>
                                                Record successfully deleted.
                                            </div>
                                            <div class="alert alert-danger fade in" runat="server" id="div2" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Error!</strong> Some
                                                problems were encountered while executing the requested operation.
                                            </div>
                                            <div class="panel-collapse collapse in">
                                                <div class="panel-body no-padding">
                                                    <table class="table table-striped table-bordered table-hover datatable">
                                                        <thead>
                                                            <tr>
                                                                <th class="align-center">
                                                                    S/N</th>
                                                                <th>
                                                                    Provide Name</th>
                                                                <th class="align-center">
                                                                    Wallet Balance (&#8358;) </th>
                                                                <th class="align-center">
                                                                    Number of Trandaction</th>
                                                                <th class="align-center">
                                                                    Last Update </th>
                                                                <th class="align-center">
                                                                    Actions</th>
                                                            </tr>
                                                        </thead>
                                                        <tbody>
                                                            <asp:Repeater ID="rptGridView2" runat="server" >
                                                                <ItemTemplate>
                                                                    <tr>
                                                                        <td class="align-center">
                                                                            <%#Container.ItemIndex + 1%>
                                                                        </td>
                                                                        <td>
                                                                            <asp:Literal ID="Literal1" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("ProvideName"))%>'></asp:Literal>
                                                                        </td>
                                                                        <td class="align-center">
                                                                            <asp:Literal ID="Literal2" runat="server" Text='<%# APP_BLL.EvalMoney(Eval("WalletBalance"))%>'></asp:Literal>
                                                                        </td>
                                                                        <td class="align-center">
                                                                            <asp:Literal ID="Literal3" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("NoOfTrandaction"))%>'></asp:Literal>
                                                                        </td>
                                                                        <td class="align-center">
                                                                            <asp:Literal ID="Literal4" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("LastUpdate"))%>'></asp:Literal>
                                                                        </td>
                                                                     
                                                                        <td class="align-center">
                                                                            <asp:ImageButton ID="idedit" class="bs-tooltip" title="Edit" runat="server" AlternateText="Edit"
                                                                                CausesValidation="False" ImageUrl="~/App_Images/editicon.png" ImageAlign="AbsMiddle"
                                                                                CommandArgument='<%# Eval("ProvideName") %>' CommandName="Edit" />
                                                                            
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
                            <!-- /Page Content -->
                        </ContentTemplate>
                    </asp:UpdatePanel>
                </div>
                <!-- /.container -->
            </div>
        </div>
    </form>

    <script type="text/javascript">
        function pageLoad() {
            var prm = Sys.WebForms.PageRequestManager.getInstance();
            prm.add_initializeRequest(onEachRequest);
        }
    </script>

</body>
</html>
