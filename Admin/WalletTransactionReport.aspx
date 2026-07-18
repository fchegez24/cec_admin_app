<%@ Page Language="VB" %>

<%@ Register Src="~/admin/navtop.ascx" TagPrefix="uc1" TagName="navtop" %>
<%@ Register Src="~/admin/navside.ascx" TagPrefix="uc2" TagName="navside" %>
<%@ Register Assembly="RJS.Web.WebControl.PopCalendar" Namespace="RJS.Web.WebControl"
    TagPrefix="rjs" %>

<script runat="server">

    Dim DAL As New DAL_P4P_WalletTransactions

    Public Sub FetchApplications()   'for loading dropdowns

        Try

            Dim Li As ListItem
            Li = New ListItem
            Li.Value = "0"
            Li.Text = "All"
            drpApplication.AppendDataBoundItems = True
            drpApplication.Items.Clear()
            drpApplication.Items.Add(Li)

            Dim ADM_Applications As New DAL_ADM_Applications
            Dim ds As DataSet = ADM_Applications.ADM_Applications_Fetch(0)
            If Not ds Is Nothing And ds.Tables(0).Rows.Count > 0 Then
                With drpApplication
                    .DataSource = ds.Tables(0)
                    .DataTextField = "ApplicationName"
                    .DataValueField = "ApplicationID"
                    .DataBind()
                End With

            End If

            ds.Dispose()

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try

    End Sub

    Public Sub FetchWalletTransactionTypes()   'for loading dropdowns

        Try

            Dim Li As ListItem
            Li = New ListItem
            Li.Value = "0"
            Li.Text = "All"
            drpWalletTransactionType.AppendDataBoundItems = True
            drpWalletTransactionType.Items.Clear()
            drpWalletTransactionType.Items.Add(Li)

            Dim ADM_WalletTransactionTypes As New DAL_ADM_WalletTransactionTypes
            Dim ds As DataSet = ADM_WalletTransactionTypes.ADM_WalletTransactionTypes_Fetch(0)
            If Not ds Is Nothing And ds.Tables(0).Rows.Count > 0 Then
                With drpWalletTransactionType
                    .DataSource = ds.Tables(0)
                    .DataTextField = "WalletTransactionType"
                    .DataValueField = "WalletTransactionTypeID"
                    .DataBind()
                End With

            End If

            ds.Dispose()

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try

    End Sub

    Public Sub FetchWalletFundModes()   'for loading dropdowns

        Try

            Dim Li As ListItem
            Li = New ListItem
            Li.Value = "0"
            Li.Text = "All"
            drpWalletFundMode.AppendDataBoundItems = True
            drpWalletFundMode.Items.Clear()
            drpWalletFundMode.Items.Add(Li)

            Dim ADM_WalletFundModes As New DAL_ADM_WalletFundModes
            Dim ds As DataSet = ADM_WalletFundModes.ADM_WalletFundModes_Fetch(0)
            If Not ds Is Nothing And ds.Tables(0).Rows.Count > 0 Then
                With drpWalletFundMode
                    .DataSource = ds.Tables(0)
                    .DataTextField = "WalletFundMode"
                    .DataValueField = "WalletFundModeID"
                    .DataBind()
                End With

            End If

            ds.Dispose()

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try

    End Sub
    Public Sub FetchMerchants()   'for loading dropdowns

        Try

            Dim Li As ListItem
            Li = New ListItem
            Li.Value = "0"
            Li.Text = "-- Select --"
            drpMerchant.AppendDataBoundItems = True
            drpMerchant.Items.Clear()
            drpMerchant.Items.Add(Li)

            Dim ADM_Merchants As New DAL_ADM_Merchants
            Dim ds As DataSet = ADM_Merchants.ADM_Merchants_Fetch(0)
            If Not ds Is Nothing And ds.Tables(0).Rows.Count > 0 Then
                With drpMerchant
                    .DataSource = ds.Tables(0)
                    .DataTextField = "MerchantName"
                    .DataValueField = "MerchantID"
                    .DataBind()
                End With

            End If

            ds.Dispose()

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try

    End Sub

    Protected Sub Load_GridView_Main() 'for initial gridview loading
        Try
            Dim MechantName As String = ""
            'Clear the GridView
            rptGridView1.DataSource = Nothing
            rptGridView1.DataBind()
            If drpMerchant.SelectedIndex > 0 Then
                MechantName = drpMerchant.SelectedItem.Text
                txtMerchant.Text = drpMerchant.SelectedItem.Text
            Else
                MechantName = ""
                txtMerchant.Text = ""
            End If

            'Get Dataset 
            Dim ds As DataSet = DAL.P4P_WalletTransactions_Filter(txtDateFrom.Text, txtDateTo.Text, drpApplication.SelectedValue, txtCustomer.Text, MechantName, drpWalletTransactionType.SelectedValue, drpWalletFundMode.SelectedValue)
            'Dim dt1 As DataTable = ds.Tables(1)



            If ds.Tables(0).Rows.Count > 0 Then
                'Bind Dataset to Gridview
                rptGridView1.DataSource = ds.Tables(0)
                rptGridView1.DataBind()

                Session("GridViewExcel") = ds.Tables(0)

                lnkExcel.Visible = True
            Else
                'No Data Returned 

                lnkExcel.Visible = False
            End If


            lblSearchCriteria.Text = " Date : <b>" & Format(CDate(txtDateFrom.Text), "dd-MMM-yyyy") & "</b> to <b>" & Format(CDate(txtDateTo.Text), "dd-MMM-yyyy") & "</b>" & "</b>, Application : <b>" & drpApplication.SelectedItem.Text & "</b>, Customer : <b>" & txtCustomer.Text & "</b>, Merchant : <b>" & txtMerchant.Text & "</b>, Wallet Transaction Type : <b>" & drpWalletTransactionType.SelectedItem.Text & "</b>,  Wallet Fund Mode : <b>" & drpWalletFundMode.SelectedItem.Text & "</b>"
            tbSearch.Visible = False
            tbReport.Visible = True

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)

        End Try

    End Sub


    Protected Sub Button_Command(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.CommandEventArgs)

        Try
            Select Case e.CommandName.ToUpper

                Case "SAVE"
                    Load_GridView_Main()

                Case Else

            End Select
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try

    End Sub

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            If Not IsPostBack Then
                FetchApplications()
                FetchWalletTransactionTypes()
                FetchWalletFundModes()
                FetchMerchants()
                txtDateFrom.Text = Format(Date.Today, "MM/dd/yyyy")
                txtDateTo.Text = Format(Date.Today, "MM/dd/yyyy")

                tbSearch.Visible = True
                tbReport.Visible = False
                rptGridView1.DataSource = Nothing
                rptGridView1.DataBind()

                lnkExcel.Visible = False
            End If

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
    End Sub

    Protected Sub imgExcel_Click(ByVal sender As Object, ByVal e As System.Web.UI.ImageClickEventArgs)
        Try
            DownloadExcel()
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
    End Sub

    Protected Sub lnkExcel_Click(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            DownloadExcel()
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
    End Sub


    Protected Sub DownloadExcel()
        Try

            If Session("GridViewExcel") Is Nothing Then
                Exit Sub
            End If

            Dim dt As DataTable
            dt = CType(Session("GridViewExcel"), DataTable)

            Dim NewDt As New DataTable
            Dim i As Integer = 0
            Dim j As Integer = 0
            NewDt = dt.Clone

            For i = 0 To NewDt.Columns.Count - 1
                NewDt.Columns(i).DataType = Type.GetType("System.String")
            Next

            Dim dPageSize As Integer = dt.Rows.Count

            Dim dStart, dEnd As Integer
            dStart = 0
            dEnd = dPageSize

            For i = dStart To dEnd - 1

                Dim workRow As DataRow
                workRow = NewDt.NewRow()

                For j = 0 To dt.Columns.Count - 1
                    Dim dVal As String = dt.Rows(i).Item(j).ToString

                    workRow(j) = dVal
                Next

                NewDt.Rows.Add(workRow)

            Next


            Dim dColumnNames As New List(Of String)

            For i = 0 To NewDt.Columns.Count - 1
                Dim columnName As String = ""
                columnName = NewDt.Columns(i).ColumnName.ToString

                If Right(columnName, 2) = "ID" Then
                    dColumnNames.Add(columnName)
                End If
            Next

            For i = 0 To dColumnNames.Count - 1
                NewDt.Columns.Remove(dColumnNames.Item(i))
            Next

            'first let's clean up the response.object
            Response.Clear()
            Response.AddHeader("content-disposition", "attachment;filename=Sheet1.xls")
            Response.Charset = ""
            'set the response mime type for excel
            Response.ContentType = "application/vnd.xls"
            'create a string writer
            Dim stringWrite As System.IO.StringWriter = New System.IO.StringWriter
            'create an htmltextwriter which uses the stringwriter
            Dim htmlWrite As System.Web.UI.HtmlTextWriter = New System.Web.UI.HtmlTextWriter(stringWrite)
            'instantiate a datagrid
            Dim gv As System.Web.UI.WebControls.GridView = New System.Web.UI.WebControls.GridView
            'set the datagrid datasource to the dataset passed in
            gv.DataSource = NewDt
            'bind the datagrid
            gv.DataBind()
            'tell the datagrid to render itself to our htmltextwriter
            gv.RenderControl(htmlWrite)
            'all that's left is to output the html
            Response.Write(stringWrite.ToString)
            Response.End()
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
    End Sub

    Protected Sub lnkBack_Click(ByVal sender As Object, ByVal e As System.EventArgs)
        Try

            tbSearch.Visible = True
            tbReport.Visible = False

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
    <title>Wallet Transaction Report</title>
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

    <script type="text/javascript" src="../assets/js/bootstrap-tooltip.js"></script>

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
                            <li class="current">Wallet Transaction Report</li>
                        </ul>
                    </div>
                    <!-- /Breadcrumbs line -->
                    <br />
                    <asp:UpdatePanel ID="UpdatePanel1" runat="server">
                        <ContentTemplate>
                            <!--=== Page Content ===-->
                            <div class="row" runat="server" id="tbSearch">
                                <div class="col-md-12">
                                    <div class="widget box">
                                        <div class="widget-header">
                                            <h4>
                                                <i class="icon-reorder"></i>Search Criteria</h4>
                                        </div>
                                        <div class="widget-content">
                                            <div class="form-horizontal row-border">
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Date From : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:TextBox ID="txtDateFrom" runat="server" class="form-control input-width-80 required"
                                                            ReadOnly="True"></asp:TextBox>
                                                        <rjs:PopCalendar ID="PopCalendar1" runat="server" Control="txtDateFrom" Format="mm dd yyyy"
                                                            Separator="/"></rjs:PopCalendar>
                                                        <asp:RequiredFieldValidator ID="RequiredFieldValidator1" runat="server" CssClass="RequiredFieldValidator"
                                                            ErrorMessage="Date From is Required" ControlToValidate="txtDateFrom">* Date From is Required</asp:RequiredFieldValidator>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Date To : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:TextBox ID="txtDateTo" runat="server" class="form-control input-width-80 required"
                                                            ReadOnly="True"></asp:TextBox>
                                                        <rjs:PopCalendar ID="PopCalendar2" runat="server" Control="txtDateTo" Format="mm dd yyyy"
                                                            Separator="/"></rjs:PopCalendar>
                                                    </div>
                                                    <asp:RequiredFieldValidator ID="RequiredFieldValidator2" runat="server" CssClass="RequiredFieldValidator"
                                                        ErrorMessage="Date To is Required" ControlToValidate="txtDateTo">* Date To is Required</asp:RequiredFieldValidator>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Application :</label>
                                                    <div class="col-md-4">
                                                        <asp:DropDownList ID="drpApplication" runat="server" class="form-control input-width-80 required">
                                                            <asp:ListItem Value="0">All</asp:ListItem>
                                                        </asp:DropDownList>
                                                    </div>


                                                    <label class="col-md-2 control-label">
                                                        Client Name :</label>
                                                    <div class="col-md-4">
                                                        <asp:DropDownList ID="drpMerchant" runat="server" class="form-control input-width-80 required">
                                                            <asp:ListItem Value="%">All</asp:ListItem>
                                                        </asp:DropDownList>
                                                    </div>

                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label" style="left: 0px; top: 0px">
                                                        Customer :</label>
                                                    <div class="col-md-4">
                                                        <asp:TextBox ID="txtCustomer" runat="server" class="form-control input-width-80 required"></asp:TextBox>
                                                    </div>
                                                    <label class="col-md-2 control-label" style="left: 0px; top: 0px">
                                                        Merchant :</label>
                                                    <div class="col-md-4">
                                                        <asp:TextBox ID="txtMerchant" runat="server" class="form-control input-width-80 required"></asp:TextBox>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Wallet Transaction Type :</label>
                                                    <div class="col-md-4">
                                                        <asp:DropDownList ID="drpWalletTransactionType" runat="server" class="form-control input-width-80 required">
                                                            <asp:ListItem Value="0">All</asp:ListItem>
                                                        </asp:DropDownList>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Wallet Fund Mode :</label>
                                                    <div class="col-md-4">
                                                        <asp:DropDownList ID="drpWalletFundMode" runat="server" class="form-control input-width-80 required">
                                                            <asp:ListItem Value="0">All</asp:ListItem>
                                                        </asp:DropDownList>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                    </label>
                                                    <div class="col-md-10">
                                                        <asp:Button ID="Button1" runat="server" CommandName="SAVE" OnCommand="Button_Command"
                                                            Text="GENERATE" class="btn btn-lg btn-primary btn-notification pull-left" />
                                                        <asp:Button ID="btnUpdate1" runat="server" Text="UPDATE" CommandName="UPDATE" OnCommand="Button_Command"
                                                            class="btn btn-lg btn-primary btn-notification" Visible="False"></asp:Button>
                                                        <asp:Button ID="btnCancel" runat="server" CausesValidation="False" Text="CANCEL"
                                                            CommandName="CLOSE" class="btn btn-lg btn-primary btn-notification" OnCommand="Button_Command"
                                                            Visible="False"></asp:Button>
                                                        <br />
                                                        <br />
                                                        <br />
                                                        <asp:UpdateProgress ID="UpdateProgress3" runat="server" DisplayAfter="3" AssociatedUpdatePanelID="UpdatePanel1">
                                                            <ProgressTemplate>
                                                                <img src="../App_Images/Update.gif" />
                                                                <asp:Label ID="Label1" runat="server" ForeColor="Red" Text="Please wait..."></asp:Label>
                                                            </ProgressTemplate>
                                                        </asp:UpdateProgress>
                                                    </div>
                                                </div>
                                            </div>
                                        </div>
                                    </div>
                                </div>
                            </div>
                            <div class="row" runat="server" id="tbReport">
                                <div class="col-md-12">
                                    <div class="widget box">
                                        <div class="widget-header">
                                            <h4>
                                                <i class="icon-reorder"></i>Wallet Transaction Report</h4>
                                            <div class="toolbar no-padding">
                                                <div class="btn-group">
                                                    <span class="btn btn-xs"><i class="icon-chevron-left"></i>
                                                        <asp:LinkButton ID="lnkbtn" runat="server" OnClick="lnkBack_Click">Back To Search Criteria</asp:LinkButton></span>
                                                    <span class="btn btn-xs"><i class="icon-list"></i>
                                                        <asp:LinkButton ID="lnkExcel" OnClick="lnkExcel_Click" runat="server">Export To Excel</asp:LinkButton></span>
                                                    <span class="btn btn-xs widget-collapse"><i class="icon-angle-down"></i></span>
                                                </div>
                                            </div>
                                        </div>
                                        <div class="widget-content">
                                            <table cellspacing="0" cellpadding="4" width="100%" border="0">
                                                <tbody>
                                                    <tr>
                                                        <td style="padding-bottom: 5px; width: 50%" valign="top" nowrap align="left">
                                                        </td>
                                                        <td style="width: 50%; text-align: right" class="fbModuleTextGray" valign="top">
                                                        </td>
                                                    </tr>
                                                    <tr>
                                                        <td style="padding-bottom: 5px" valign="top" nowrap align="left" colspan="2">
                                                            <hr />
                                                        </td>
                                                    </tr>
                                                    <tr>
                                                        <td style="padding-bottom: 5px" valign="top" nowrap align="left" colspan="2">
                                                            <asp:Label ID="lblSearchCriteriaCaption" runat="server" Font-Bold="True" Text="Showing reports for :  "></asp:Label><br />
                                                            <asp:Label ID="lblSearchCriteria" runat="server"></asp:Label></td>
                                                    </tr>
                                                    <tr>
                                                        <td style="padding-bottom: 5px" valign="top" nowrap align="left" colspan="2">
                                                            <hr />
                                                        </td>
                                                    </tr>
                                                </tbody>
                                            </table>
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
                                                                    Name</th>
                                                                <th>
                                                                    Txn. Type</th>
                                                                <th>
                                                                    Fund Mode</th>
                                                                <th class="align-right">
                                                                    Amount (&#8358;)</th>
                                                                <th class="align-right">
                                                                    Prev. Bal. (&#8358;)</th>
                                                                <th class="align-right">
                                                                    New Bal. (&#8358;)</th>
                                                                <th class="align-center">
                                                                    Actions</th>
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
                                                                            <asp:Literal ID="Literal3" runat="server" Text='<%# Format(Eval("DateCreated"),"dd-MMM-yyyy, hh:mm tt") %>'></asp:Literal>
                                                                        </td>
                                                                        <td>
                                                                            <asp:Label ID="Label4" runat="server" Text='<%# Eval("ApplicationName")%>'></asp:Label>/<asp:Label ID="Label1" runat="server" Text='<%# Eval("CustomerName")%>'></asp:Label><asp:Label ID="Label8" runat="server" Text='<%# Eval("MerchantName")%>'></asp:Label>
                                                                        </td>
                                                                        <td>
                                                                            <asp:Label ID="Label2" runat="server" Text='<%# Eval("WalletTransactionType")%>'
                                                                                CssClass='<%# APP_BLL.EvalWalletTransactionTypeClass(Eval("WalletTransactionType"))%>'></asp:Label>
                                                                        </td>
                                                                        <td>
                                                                            <asp:Label ID="Label7" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("WalletFundMode"))%>'></asp:Label>
                                                                        </td>
                                                                        <td class="align-right">
                                                                            <asp:Label ID="Label6" runat="server" Font-Bold="True" Text='<%# FormatNumber(Eval("TransactionAmount"),2)%>'></asp:Label>
                                                                        </td>
                                                                        <td class="align-right">
                                                                            <asp:Label ID="Label3" runat="server" Font-Bold="True" Text='<%# FormatNumber(Eval("PreviousWalletBalance"),2)%>'></asp:Label>
                                                                        </td>
                                                                        <td class="align-right">
                                                                            <asp:Label ID="Label5" runat="server" Font-Bold="True" Text='<%# FormatNumber(Eval("NewWalletBalance"),2)%>'></asp:Label>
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
                                            </div>
                                        </div>
                                    </div>
                                </div>
                            </div>
                            <!-- /Page Content -->
                        </ContentTemplate>
                        <Triggers>
                            <asp:PostBackTrigger ControlID="lnkExcel" />
                        </Triggers>
                    </asp:UpdatePanel>
                </div>
                <!-- /.container -->
            </div>
        </div>
    </form>
    <%--
    <script type="text/javascript">
        function pageLoad() {
            var prm = Sys.WebForms.PageRequestManager.getInstance();
            prm.add_initializeRequest(onEachRequest);
        }
    </script>--%>
</body>
</html>
