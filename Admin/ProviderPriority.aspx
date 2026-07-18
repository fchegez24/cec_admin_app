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
            Dim dt As DataTable = DAL.ProviderStaControlFetch().Tables(0)

            If dt.Rows.Count > 0 Then
                'Bind Dataset to Gridview
                rptGridView1.DataSource = dt
                rptGridView1.DataBind()

            Else
                'No Data Returned 

            End If


        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)

        End Try

    End Sub

    Protected Sub Clear_All_Fields()
        drpDisco.SelectedIndex = 0
        drpPriority.SelectedIndex = 0
        drpProviders.SelectedIndex = 0
        dropMeterType.SelectedIndex = 0
        chkAdminActive.Checked = False
        chkProvideActive.Checked = False
    End Sub


    Public Sub FetchProvider()   'for loading dropdowns

        Try

            Dim Li As ListItem
            Li = New ListItem
            Li.Value = "0"
            Li.Text = "-- Select --"
            drpProviders.AppendDataBoundItems = True
            drpProviders.Items.Clear()
            drpProviders.Items.Add(Li)

            Dim AdmiProvides As New DAL_ADM_Providers
            Dim ds As DataSet = AdmiProvides.ADM_Provider_Fetch(0)
            If Not ds Is Nothing And ds.Tables(0).Rows.Count > 0 Then
                With drpProviders
                    .DataSource = ds.Tables(0)
                    .DataTextField = "ProviderName"
                    .DataValueField = "ProviderCode"
                    .DataBind()
                End With

            End If
            ds.Dispose()
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try

    End Sub

    Public Sub FetchDisco()   'for loading dropdowns

        Try

            Dim Li As ListItem
            Li = New ListItem
            Li.Value = "0"
            Li.Text = "-- Select --"
            drpDisco.AppendDataBoundItems = True
            drpDisco.Items.Clear()
            drpDisco.Items.Add(Li)

            Dim AdmDisco As New DAL_ADM_Discos
            Dim ds As DataSet = AdmDisco.ADM_Discos_Fetch(0)
            If Not ds Is Nothing And ds.Tables(0).Rows.Count > 0 Then
                With drpDisco
                    .DataSource = ds.Tables(0)
                    .DataTextField = "DiscoName"
                    .DataValueField = "DiscoCode"
                    .DataBind()
                End With

            End If
            ds.Dispose()
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try

    End Sub



    Protected Sub Button_Command(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.CommandEventArgs)

        divAddSuccess.Attributes("Style") = "DISPLAY:none"
        divAddUpdate.Attributes("Style") = "DISPLAY:none"
        divAddError.Attributes("Style") = "DISPLAY:none"

        Try
            Select Case e.CommandName.ToUpper


                Case "SAVE"
                    Dim _providerControl As New providerControl
                    With _providerControl
                        .AdminSwitch = chkAdminActive.Checked
                        .IndActive = chkProvideActive.Checked
                        .Priority = drpPriority.SelectedItem.Value
                        .Provide = drpProviders.SelectedItem.Value
                        .Disco = drpDisco.SelectedItem.Value
                        .meterType = dropMeterType.SelectedItem.Value
                        .RequestProcs = 0
                        .FailedProcs = 0
                        .AutoSwitchState = 1
                        .LastUpdate = Now.Date
                    End With

                    'Add/Insert Data
                    If DAL.ProviderStaControlInsert(_providerControl) Then
                        divAddSuccess.Attributes("Style") = "DISPLAY:block"
                        divAddUpdate.Attributes("Style") = "DISPLAY:none"
                        divAddError.Attributes("Style") = "DISPLAY:none"
                        Load_GridView_Main()
                        Clear_All_Fields()
                    Else
                        divAddSuccess.Attributes("Style") = "DISPLAY:none"
                        divAddUpdate.Attributes("Style") = "DISPLAY:none"
                        divAddError.Attributes("Style") = "DISPLAY:block"
                    End If



                Case "UPDATE"
                    Dim _providerControl As New providerControl
                    With _providerControl
                        .AdminSwitch = chkAdminActive.Checked
                        .IndActive = chkProvideActive.Checked
                        .Priority = drpPriority.SelectedItem.Value
                        .Provide = drpProviders.SelectedItem.Value
                        .Disco = drpDisco.SelectedItem.Value
                        .meterType = dropMeterType.SelectedItem.Value
                        .AutoSwitchState = 1
                        .LastUpdate = Now.Date
                    End With



                    'Update Data
                    If DAL.ProviderStaControlUpdate(_providerControl) Then
                        divAddSuccess.Attributes("Style") = "DISPLAY:none"
                        divAddUpdate.Attributes("Style") = "DISPLAY:block"
                        divAddError.Attributes("Style") = "DISPLAY:none"
                        Load_GridView_Main()
                        Clear_All_Fields()

                        btnSave1.Visible = True
                        btnUpdate1.Visible = False
                        btnCancel.Visible = False
                    Else
                        divAddSuccess.Attributes("Style") = "DISPLAY:none"
                        divAddUpdate.Attributes("Style") = "DISPLAY:none"
                        divAddError.Attributes("Style") = "DISPLAY:block"
                    End If


                Case "CLOSE"

                    Clear_All_Fields()
                    btnSave1.Visible = True
                    btnUpdate1.Visible = False
                    btnCancel.Visible = False

                    divAddSuccess.Attributes("Style") = "DISPLAY:none"
                    divAddUpdate.Attributes("Style") = "DISPLAY:none"
                    divAddError.Attributes("Style") = "DISPLAY:none"

                    divViewSuccess.Attributes("Style") = "DISPLAY:none"
                    divViewError.Attributes("Style") = "DISPLAY:none"

                Case Else

            End Select
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)


        End Try

    End Sub


    Protected Sub rptGridView1_ItemCommand(ByVal source As Object, ByVal e As System.Web.UI.WebControls.RepeaterCommandEventArgs)
        Try
            divViewSuccess.Attributes("Style") = "DISPLAY:none"
            divViewError.Attributes("Style") = "DISPLAY:none"

            Select Case e.CommandName.ToUpper

                Case "EDIT" 'For Gridview Edit

                    Dim ControlId As Integer = e.CommandArgument
                    Session("UpdateID") = ControlId

                    btnSave1.Visible = False
                    btnUpdate1.Visible = True

                    Dim dt As DataTable = DAL.ProviderStaControlFetchById(ControlId).Tables(0)
                    If dt.Rows.Count > 0 Then
                        Clear_All_Fields()
                        Dim _providerControl As New providerControl
                        With _providerControl


                            .AdminSwitch = dt.Rows(0).Item("AdminSwitch").ToString
                            .IndActive = dt.Rows(0).Item("IndActive").ToString
                            .Disco = dt.Rows(0).Item("Disco").ToString
                            .Priority = dt.Rows(0).Item("Priority").ToString
                            .Provide = dt.Rows(0).Item("Provide").ToString
                            .meterType = dt.Rows(0).Item("meterType").ToString

                            dropMeterType.SelectedValue = .meterType
                            drpProviders.SelectedValue = .Provide
                            drpDisco.SelectedValue = .Disco
                            drpPriority.SelectedValue = .Priority
                            chkProvideActive.Checked = .IndActive
                            chkAdminActive.Checked = .AdminSwitch


                        End With

                    Else
                        'No Data Returned
                    End If

                    btnSave1.Visible = False
                    btnUpdate1.Visible = True
                    btnCancel.Visible = True




                Case "DELETE" 'For Gridview Delete



                Case Else


            End Select
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)


        End Try

    End Sub


    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            If Not IsPostBack Then
                Load_GridView_Main()
                FetchDisco()
                FetchProvider()

                divAddSuccess.Attributes("Style") = "DISPLAY:none"
                divAddUpdate.Attributes("Style") = "DISPLAY:none"
                divAddError.Attributes("Style") = "DISPLAY:none"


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
    <title>Provider Priority</title>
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
                            <li class="current">provide</li>
                        </ul>
                    </div>
                    <!-- /Breadcrumbs line -->
                    <br />

                    <!--=== Page Content ===-->
                     <asp:UpdatePanel ID="UpdatePanel1" UpdateMode="Always" runat="server">
                                <ContentTemplate>
                    <div class="row">
                        <div class="col-md-12">                           
                                    <div class="widget box">
                                        <div class="widget-header">
                                            <h4>
                                                <i class="icon-reorder"></i>Provider Control</h4>
                                        </div>
                                        <div class="widget-content">
                                            <div class="alert alert-success fade in" runat="server" id="divAddSuccess" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Success!</strong>
                                                Record successfully added.
                                            </div>
                                            <div class="alert alert-success fade in" runat="server" id="divAddUpdate" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Success!</strong>
                                                Record successfully updated.
                                            </div>
                                            <div class="alert alert-danger fade in" runat="server" id="divAddError" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Error!</strong> Some
                                                problems were encountered while executing the requested operation.
                                            </div>
                                            <div class="form-horizontal row-border">
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Disco : <span class="required">*</span></label>
                                                    <div class="col-md-2">
                                                        <asp:DropDownList ID="drpDisco" runat="server" class="form-control input-width-80 required">
                                                            <asp:ListItem Value="0">-- Select --</asp:ListItem>
                                                        </asp:DropDownList><asp:RequiredFieldValidator ID="RequiredFieldValidator1" runat="server"
                                                            CssClass="RequiredFieldValidator" ControlToValidate="drpDisco" ErrorMessage="State is Required"
                                                            InitialValue="0">Disco is required</asp:RequiredFieldValidator>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Provider : <span class="required">*</span></label>
                                                    <div class="col-md-2">
                                                        <asp:DropDownList ID="drpProviders" runat="server" class="form-control input-width-80 required">
                                                            <asp:ListItem Value="0">-- Select --</asp:ListItem>
                                                        </asp:DropDownList><asp:RequiredFieldValidator ID="RequiredFieldValidator2" runat="server"
                                                            CssClass="RequiredFieldValidator" ControlToValidate="drpProviders" ErrorMessage="State is Required"
                                                            InitialValue="0">Must Select A provider</asp:RequiredFieldValidator>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Meter Type : <span class="required">*</span></label>
                                                    <div class="col-md-2">
                                                        <asp:DropDownList ID="dropMeterType" runat="server" class="form-control input-width-80 required">
                                                            <asp:ListItem Value="0">-- Select --</asp:ListItem>
                                                            <asp:ListItem Value="All">Prepaid and postpaid</asp:ListItem>
                                                            <asp:ListItem Value="prepaid">prepaid</asp:ListItem>
                                                            <asp:ListItem Value="postpaid">postpaid</asp:ListItem>
                                                        </asp:DropDownList><asp:RequiredFieldValidator ID="RequiredFieldValidator3" runat="server"
                                                            CssClass="RequiredFieldValidator" ControlToValidate="dropMeterType" ErrorMessage="Must Select A Meter Type"
                                                            InitialValue="0">Must Select A Meter Type</asp:RequiredFieldValidator>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-1 control-label">
                                                        Priority : <span class="required">*</span></label>
                                                    <div class="col-md-3">
                                                        <asp:DropDownList ID="drpPriority" runat="server" class="form-control input-width-80 required">
                                                            <asp:ListItem Value="0">-- Select --</asp:ListItem>
                                                            <asp:ListItem Value="10">Extra High Priority</asp:ListItem>
                                                            <asp:ListItem Value="8">High Priority</asp:ListItem>
                                                            <asp:ListItem Value="6">Medium</asp:ListItem>
                                                            <asp:ListItem Value="4">Low Priority</asp:ListItem>
                                                            <asp:ListItem Value="2">Extreamly Low Priority</asp:ListItem>
                                                        </asp:DropDownList><asp:RequiredFieldValidator ID="RequiredFieldValidator4" runat="server"
                                                            CssClass="RequiredFieldValidator" ControlToValidate="drpPriority" ErrorMessage="Priority Level Must be set"
                                                            InitialValue="0">Priority Level Must be set</asp:RequiredFieldValidator>
                                                    </div>

                                                    <label class="col-md-2 control-label">
                                                        Active? : <span class="required"></span>
                                                    </label>
                                                    <div class="col-md-2">
                                                        <asp:CheckBox ID="chkProvideActive" runat="server"></asp:CheckBox>
                                                    </div>

                                                    <label class="col-md-2 control-label">
                                                        AdminOverRide? : <span class="required"></span>
                                                    </label>
                                                    <div class="col-md-2">
                                                        <asp:CheckBox ID="chkAdminActive" runat="server"></asp:CheckBox>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                    </label>
                                                    <div class="col-md-10">
                                                        <asp:Button ID="btnSave1" runat="server" CommandName="SAVE" OnCommand="Button_Command"
                                                            Text="SAVE" class="btn btn-lg btn-primary btn-notification pull-left" />
                                                        <asp:Button ID="btnUpdate1" runat="server" Text="UPDATE" CommandName="UPDATE" OnCommand="Button_Command"
                                                            class="btn btn-lg btn-primary btn-notification" Visible="False"></asp:Button>
                                                        <asp:Button ID="btnCancel" runat="server" CausesValidation="False" Text="CANCEL"
                                                            CommandName="CLOSE" class="btn btn-lg btn-primary btn-notification" OnCommand="Button_Command"
                                                            Visible="False"></asp:Button>
                                                        <br />
                                                        <br />
                                                        <br />
                                                        <asp:UpdateProgress ID="UpdateProgress1" runat="server" DisplayAfter="3" AssociatedUpdatePanelID="UpdatePanel1">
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
                                    <!-- /Page Content -->
                                </ContentTemplate>                              
                            </asp:UpdatePanel>
                        </div>
                    </div>
                    <div class="row">
                        <div class="col-md-12">
                            <div class="widget box">
                                <div class="widget-header">
                                    <h4>
                                        <i class="icon-reorder"></i>Providers Preferences</h4>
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
                                                        <th class="align-center">S/N</th>
                                                        <th>Disco</th>
                                                        <th class="align-left">Provider</th>
                                                        <th class="align-left">Meter Type</th>
                                                        <th class="align-left">Priority</th>
                                                        <th class="align-center">Active</th>
                                                        <th class="align-left">No of Request</th>
                                                        <th class="align-left">No Failed Request</th>
                                                        <th class="align-left">Last Update</th>
                                                        <th class="align-center">Auto Switch</th>
                                                        <th class="align-center">Admin Overide</th>
                                                        <th class="align-center">Actions</th>
                                                    </tr>
                                                </thead>
                                                <tbody>
                                                    <asp:Repeater ID="rptGridView1" runat="server" OnItemCommand="rptGridView1_ItemCommand">
                                                        <ItemTemplate>
                                                            <tr>
                                                                <td class="align-center">
                                                                    <%#Container.ItemIndex + 1%>
                                                                </td>
                                                                <td>
                                                                    <asp:Literal ID="Literal1" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("Disco"))%>'></asp:Literal>
                                                                </td>
                                                                <td class="align-center">
                                                                    <asp:Literal ID="Literal2" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("Provide"))%>'></asp:Literal>
                                                                </td>
                                                                <td class="align-center">
                                                                    <asp:Literal ID="Literal7" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("meterType"))%>'></asp:Literal>
                                                                </td>
                                                                <td class="align-center">
                                                                    <asp:Literal ID="Literal3" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("Priority"))%>'></asp:Literal>
                                                                </td>
                                                                <td class="align-center">
                                                                    <asp:Label ID="lblBankActive" runat="server" CssClass='<%# APP_BLL.EvalYesNoClass(Eval("IndActive")) %>'
                                                                        Text='<%# APP_BLL.EvalYesNo(Eval("IndActive")) %>' Font-Bold="True" ForeColor="White"></asp:Label>
                                                                </td>
                                                                <td class="align-center">
                                                                    <asp:Literal ID="Literal4" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("RequestProcs"))%>'></asp:Literal>
                                                                </td>
                                                                <td class="align-center">
                                                                    <asp:Literal ID="Literal5" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("FailedProcs"))%>'></asp:Literal>
                                                                </td>
                                                                <td class="align-center">
                                                                    <asp:Literal ID="Literal6" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("LastUpdate"))%>'></asp:Literal>
                                                                </td>
                                                                <td class="align-center">
                                                                    <asp:Label ID="Label2" runat="server" CssClass='<%# APP_BLL.EvalYesNoClass(Eval("AutoSwitchState")) %>'
                                                                        Text='<%# APP_BLL.EvalYesNo(Eval("AutoSwitchState")) %>' Font-Bold="True" ForeColor="White"></asp:Label>
                                                                </td>
                                                                <td class="align-center">
                                                                    <asp:Label ID="Label3" runat="server" CssClass='<%# APP_BLL.EvalYesNoClass(Eval("AdminSwitch")) %>'
                                                                        Text='<%# APP_BLL.EvalYesNo(Eval("AdminSwitch")) %>' Font-Bold="True" ForeColor="White"></asp:Label>
                                                                </td>
                                                                <td class="align-center">
                                                                    <asp:ImageButton ID="idedit" class="bs-tooltip" title="Edit" runat="server" AlternateText="Edit"
                                                                        CausesValidation="False" ImageUrl="~/App_Images/editicon.png" ImageAlign="AbsMiddle"
                                                                        CommandArgument='<%# Eval("ControlId") %>' CommandName="Edit" />
                                                                    <asp:ImageButton ID="iddelete" class="bs-tooltip" title="Delete" runat="server" AlternateText="Delete"
                                                                        ImageAlign="AbsMiddle" ImageUrl="~/App_Images/deleteicon.png" CausesValidation="False"
                                                                        CommandName="Delete" CommandArgument='<%# Eval("ControlId") %>' ToolTip="Delete"></asp:ImageButton>
                                                                    <ajaxToolkit:ConfirmButtonExtender ID="ConfirmButtonExtender1" runat="server" ConfirmOnFormSubmit="True"
                                                                        ConfirmText="Are you sure you want to delete this record?" TargetControlID="idDelete">
                                                                    </ajaxToolkit:ConfirmButtonExtender>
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
