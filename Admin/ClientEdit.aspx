<%@ Page Language="VB" %>

<%@ Register Src="~/admin/navtop.ascx" TagPrefix="uc1" TagName="navtop" %>
<%@ Register Src="~/admin/navside.ascx" TagPrefix="uc2" TagName="navside" %>

<script runat="server">

    Dim DAL As New DAL_ADM_Merchants

    Public Sub FetchStates()   'for loading dropdowns

        Try

            Dim Li As ListItem
            Li = New ListItem
            Li.Value = "0"
            Li.Text = "-- Select --"
            drpState.AppendDataBoundItems = True
            drpState.Items.Clear()
            drpState.Items.Add(Li)

            Dim ADM_States As New DAL_ADM_States
            Dim ds As DataSet = ADM_States.ADM_States_Fetch(0)
            If Not ds Is Nothing And ds.Tables(0).Rows.Count > 0 Then
                With drpState
                    .DataSource = ds.Tables(0)
                    .DataTextField = "StateName"
                    .DataValueField = "StateID"
                    .DataBind()
                End With

            End If
            ds.Dispose()

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try

    End Sub

    '' Public Sub FetchAedcAreas()   'for loading dropdowns
    ''
    ''     Try
    ''
    ''         Dim Li As ListItem
    ''         Li = New ListItem
    ''         Li.Value = "0"
    ''         Li.Text = "-- Select --"
    ''         drpAreacode.AppendDataBoundItems = True
    ''         drpAreacode.Items.Clear()
    ''         drpAreacode.Items.Add(Li)
    ''
    ''         Dim ADM_Merchant As New DAL_ADM_Merchants
    ''         Dim ds As DataSet = ADM_Merchant.ADM_AedcArea_Fetch()
    ''         If Not ds Is Nothing And ds.Tables(0).Rows.Count > 0 Then
    ''             With drpAreacode
    ''                 .DataSource = ds.Tables(0)
    ''                 .DataTextField = "areaname"
    ''                 .DataValueField = "areacode"
    ''                 .DataBind()
    ''             End With
    ''
    ''         End If
    ''         ds.Dispose()
    ''
    ''     Catch ex As Exception
    ''         APP_BLL.WriteLog(ex.Message + ex.StackTrace)
    ''     End Try
    ''
    '' End Sub

    ''Public Sub FetchAedcOffices(ByVal areacode As String)
    ''    Try
    ''        Dim Li As ListItem
    ''        Li = New ListItem
    ''        Li.Value = "0"
    ''        Li.Text = "-- Select --"
    ''        drpcashOffice.AppendDataBoundItems = True
    ''        drpcashOffice.Items.Clear()
    ''        drpcashOffice.Items.Add(Li)
    ''        Dim ADM_Merchant As New DAL_ADM_Merchants
    ''        Dim ds As DataSet = ADM_Merchant.ADM_AedcCashOffice_Fetch(areacode)
    ''        If Not ds Is Nothing And ds.Tables(0).Rows.Count > 0 Then
    ''            With drpcashOffice
    ''                .DataSource = ds.Tables(0)
    ''                .DataTextField = "serviceCenterName"
    ''                .DataValueField = "serviceCenterCode"
    ''                .DataBind()
    ''            End With
    ''        End If
    ''        ds.Dispose()
    ''    Catch ex As Exception
    ''        APP_BLL.WriteLog(ex.Message + ex.StackTrace)
    ''    End Try
    ''
    ''End Sub

    Protected Sub LoadControls()
        FetchStates()
        '' FetchAedcAreas()
        '' FetchAedcOffices("0")
        FetchMerchants()
        FetchDetails()
    End Sub

    Public Sub FetchMerchants()   'for loading dropdowns

        Try

            Dim Li As ListItem
            Li = New ListItem
            Li.Value = "0"
            Li.Text = "-- Select --"
            drpSuperMerchant.AppendDataBoundItems = True
            drpSuperMerchant.Items.Clear()
            drpSuperMerchant.Items.Add(Li)

            Dim ADM_Merchant As New DAL_ADM_Merchants
            Dim ds As DataSet = ADM_Merchant.ADM_SuperMerchant_Fetch(0)
            If Not ds Is Nothing And ds.Tables(0).Rows.Count > 0 Then
                With drpSuperMerchant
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

    Protected Sub Clear_All_Fields()
        '' drpcashOffice.SelectedIndex = 0
        '' drpAreacode.SelectedIndex = 0
        '' drpcashOffice.Enabled = False
        ''drpAreacode.Enabled = False

        drpState.SelectedIndex = 0
        '' drpAreacode.SelectedIndex = 0
        '' drpcashOffice.SelectedIndex = 0
        drpSuperMerchant.SelectedIndex = 0
        txtMerchantName.Text = ""
        txtMerchantEmail.Text = ""
        txtMerchantPhone.Text = ""
        txtMerchantCommission.Text = ""
        chkActive.Checked = False
        ''chkindcashOffice.Checked = False
    End Sub

    Protected Sub Button_Command(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.CommandEventArgs)

        divAddSuccess.Attributes("Style") = "DISPLAY:none"
        divAddUpdate.Attributes("Style") = "DISPLAY:none"
        divAddError.Attributes("Style") = "DISPLAY:none"

        Try
            Select Case e.CommandName.ToUpper


                Case "UPDATE"
                    Dim _ADM_MerchantsInfo As New ADM_MerchantsInfo
                    With _ADM_MerchantsInfo
                        .MerchantID = Session("UpdateID")
                        .StateID = drpState.SelectedValue
                        .MerchantName = txtMerchantName.Text
                        .MerchantEmail = txtMerchantEmail.Text
                        .MerchantPhone = txtMerchantPhone.Text
                        .MerchantActive = chkActive.Checked
                        .IndSuper = chkIsSuperMerchant.Checked
                        .ParentMerchantId = drpSuperMerchant.SelectedValue
                        .MerchantComm = txtMerchantCommission.Text
                        .IndcashOffice = 0
                        .CollectionOffoce = 0
                        .Areacode = 0
                        .CreatedBy = Session("UserID")
                        .UseOpayWallet = chkUseOpayWallet.Checked
                    End With

                    '' If chkindcashOffice.Checked = True Then
                    ''     If drpcashOffice.SelectedIndex = 0 Or drpAreacode.SelectedIndex = 0 Then
                    ''         divAddSuccess.Attributes("Style") = "DISPLAY:none"
                    ''         divAddError.Attributes("Style") = "DISPLAY:Block"
                    ''         lblerror.Text = "Cash office and area must be selected for cash office merchant"
                    ''         Exit Sub
                    ''     End If
                    '' End If
                    'Update Data
                    If DAL.ADM_Merchants_Update(_ADM_MerchantsInfo) Then
                        Clear_All_Fields()

                        btnUpdate1.Visible = False

                        Session("UpdateSuccess") = "True"
                        Response.Redirect("Clients.aspx", True)
                    Else

                        Session("UpdateSuccess") = "False"
                        Response.Redirect("Clients.aspx", True)
                    End If

                Case "CLOSE"

                    Response.Redirect("Clients.aspx", True)

                Case Else

            End Select
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try

    End Sub

    Protected Sub FetchDetails()

        Try
            Dim EditID As Integer = Request.QueryString("id")
            Session("UpdateID") = EditID
            btnUpdate1.Visible = True

            Dim dt As DataTable = DAL.ADM_Merchants_Fetch(EditID).Tables(0)
            If dt.Rows.Count > 0 Then
                Clear_All_Fields()
                Dim _ADM_MerchantsInfo As New ADM_MerchantsInfo
                With _ADM_MerchantsInfo

                    .StateID = dt.Rows(0).Item("StateID").ToString
                    .MerchantName = dt.Rows(0).Item("MerchantName").ToString
                    .MerchantEmail = dt.Rows(0).Item("MerchantEmail").ToString
                    .MerchantPhone = dt.Rows(0).Item("MerchantPhone").ToString
                    .MerchantActive = dt.Rows(0).Item("MerchantActive").ToString
                    .MerchantComm = dt.Rows(0).Item("MerchantComm").ToString
                    .ParentMerchantId = dt.Rows(0).Item("ParentMerchantId").ToString
                    .IndSuper = dt.Rows(0).Item("IndSuper").ToString
                    .Areacode = dt.Rows(0).Item("Areacode").ToString
                    .CollectionOffoce = dt.Rows(0).Item("serviceCenterCode").ToString
                    .IndcashOffice = dt.Rows(0).Item("IndcashOffice").ToString
                    .UseOpayWallet = dt.Rows(0).Item("UseOpayWallet").ToString
                    ''drpAreacode.SelectedValue = .Areacode
                    ''drpcashOffice.SelectedValue = .CollectionOffoce
                    drpState.SelectedValue = .StateID
                    txtMerchantName.Text = .MerchantName
                    txtMerchantEmail.Text = .MerchantEmail
                    txtMerchantPhone.Text = .MerchantPhone
                    chkActive.Checked = .MerchantActive
                    '' chkindcashOffice.Checked = .IndcashOffice
                    chkIsSuperMerchant.Checked = .IndSuper
                    chkUseOpayWallet.Checked = .UseOpayWallet
                    drpSuperMerchant.SelectedValue = .ParentMerchantId
                    txtMerchantCommission.Text = FormatNumber(.MerchantComm, 2)
                    txtMerchantCommission.Enabled = False
                    '' txtBackId.Text = .bankdepoId
                    ''If .IndcashOffice = "1" Then
                    ''    drpcashOffice.Enabled = True
                    ''    drpAreacode.Enabled = True
                    ''End If
                    If .IndSuper = 1 Then
                        drpSuperMerchant.Enabled = False
                        drpSuperMerchant.SelectedIndex = 0
                    Else
                        drpSuperMerchant.Enabled = True
                    End If
                End With

            Else
                'No Data Returned
            End If

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)


        End Try

    End Sub


    Protected Sub chkIsSuperMerchant_CheckedChanged(sender As Object, e As EventArgs)
        If chkIsSuperMerchant.Checked = True Then
            drpSuperMerchant.Enabled = False
            drpSuperMerchant.SelectedIndex = 0
        Else
            drpSuperMerchant.Enabled = True
        End If
    End Sub


    '' Protected Sub chkindcashOffice_CheckedChanged(sender As Object, e As EventArgs)
    ''     If chkindcashOffice.Checked = False Then
    ''         drpcashOffice.SelectedIndex = 0
    ''         drpAreacode.SelectedIndex = 0
    ''         drpcashOffice.Enabled = False
    ''         drpAreacode.Enabled = False
    ''     Else
    ''         drpcashOffice.Enabled = True
    ''         drpAreacode.Enabled = True
    ''     End If
    '' End Sub

    ''Protected Sub drpAreacodeSelectedIndexChanged(sender As Object, e As EventArgs)
    ''    Dim areacode As String = drpAreacode.SelectedValue
    ''    FetchAedcOffices(areacode)
    ''End Sub


    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            If Not IsPostBack Then
                Clear_All_Fields()
                LoadControls()
                drpSuperMerchant.Enabled = False
                lblerror.Text = " Some problems were encountered while executing the requested operation."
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
    <title>Edit Merchant</title>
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
    <%--
    <script type="text/javascript" src="../plugins/validation/jquery.validate.min.js"></script>

    <script type="text/javascript" src="../plugins/validation/additional-methods.min.js"></script>--%>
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
                            <li class="current">Edit Client</li>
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
                                                <i class="icon-reorder"></i>Edit Merchant</h4>
                                            <div class="toolbar no-padding">
                                                <div class="btn-group">
                                                    <span class="btn btn-xs"><i class="icon-list"></i><a href="Clients.aspx">View All</a></span>
                                                    <span class="btn btn-xs widget-collapse"><i class="icon-angle-down"></i></span>
                                                </div>
                                            </div>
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
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Error!</strong>
                                                   <asp:Label ID="lblerror" runat="server" Text=""></asp:Label>
                                           
                                            </div>
                                            <div class="form-horizontal row-border">
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Client Name : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:TextBox ID="txtMerchantName" runat="server" class="form-control input-width-80 required"></asp:TextBox><asp:RequiredFieldValidator
                                                            ID="RequiredFieldValidator2" runat="server" CssClass="RequiredFieldValidator"
                                                            ControlToValidate="txtMerchantName" ErrorMessage="Merchant Name is Required">Merchant Name is Required</asp:RequiredFieldValidator>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Client Email : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:TextBox ID="txtMerchantEmail" runat="server" class="form-control input-width-80 required"></asp:TextBox>
                                                        <asp:RequiredFieldValidator ID="RequiredFieldValidator7" runat="server" CssClass="RequiredFieldValidator"
                                                            ControlToValidate="txtMerchantEmail" ErrorMessage="Merchant Email is Required">Merchant Email is Required</asp:RequiredFieldValidator>
                                                        <asp:RegularExpressionValidator ID="RegularExpressionValidator2" runat="server" CssClass="RequiredFieldValidator"
                                                            ErrorMessage="Invalid Email." ControlToValidate="txtMerchantEmail" ValidationExpression="\w+([-+.']\w+)*@\w+([-.]\w+)*\.\w+([-.]\w+)*">Invalid Email</asp:RegularExpressionValidator>
                                                    </div>
                                                </div>

                                              <%--  <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Cash office Mechant? : <span class="required"></span>
                                                    </label>
                                                    <div class="col-md-1">
                                                        <asp:CheckBox ID="chkindcashOffice"  AutoPostBack="true" OnCheckedChanged="chkindcashOffice_CheckedChanged" runat="server"></asp:CheckBox>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Area name : <span class="required">*</span></label>
                                                    <div class="col-md-2">
                                                        <asp:DropDownList ID="drpAreacode" AutoPostBack="true" OnSelectedIndexChanged = "drpAreacodeSelectedIndexChanged" runat="server" class="form-control input-width-80 required">
                                                            <asp:ListItem Value="0">-- Select --</asp:ListItem>
                                                        </asp:DropDownList>
                                                      
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Office name : <span class="required">*</span></label>
                                                    <div class="col-md-2">
                                                        <asp:DropDownList ID="drpcashOffice" AutoPostBack="true" runat="server" class="form-control input-width-80 required">
                                                            <asp:ListItem Value="0">-- Select --</asp:ListItem>
                                                        </asp:DropDownList>
                                                        
                                                    </div>
                                                </div>--%>

                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Client Phone : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:TextBox ID="txtMerchantPhone" runat="server" class="form-control input-width-80 required"></asp:TextBox><asp:RequiredFieldValidator
                                                            ID="RequiredFieldValidator6" runat="server" CssClass="RequiredFieldValidator"
                                                            ControlToValidate="txtMerchantPhone" ErrorMessage="Merchant Phone is Required">Merchant Phone is Required</asp:RequiredFieldValidator>
                                                        <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender1" runat="server"
                                                            ValidChars="1234567890" FilterType="Custom" TargetControlID="txtMerchantPhone">
                                                        </ajaxToolkit:FilteredTextBoxExtender>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        State : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:DropDownList ID="drpState" runat="server" class="form-control input-width-80 required">
                                                            <asp:ListItem Value="0">-- Select --</asp:ListItem>
                                                        </asp:DropDownList><asp:RequiredFieldValidator ID="RequiredFieldValidator1" runat="server"
                                                            CssClass="RequiredFieldValidator" ControlToValidate="drpState" ErrorMessage="State is Required"
                                                            InitialValue="0">State is Required</asp:RequiredFieldValidator>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Client Commission % : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:TextBox ID="txtMerchantCommission" runat="server" class="form-control input-width-80 required"></asp:TextBox>
                                                        <asp:RegularExpressionValidator ID="myRegex" runat="server" ControlToValidate="txtMerchantCommission" ValidationExpression="^[0-9]{1,3}(\.[0-9]{0,2})?$" ErrorMessage=" Allowed only 2 Decimal Places." ValidationGroup="temp" />
                                                        <asp:RangeValidator ID="myrange" runat="server" ControlToValidate="txtMerchantCommission" MaximumValue="100" MinimumValue="1" ValidationGroup="temp" ErrorMessage="Enter value between 1 to 100." SetFocusOnError="True" Type="Double" Display="Dynamic"></asp:RangeValidator>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Active? : <span class="required"></span>
                                                    </label>
                                                    <div class="col-md-4">
                                                        <asp:CheckBox ID="chkActive" runat="server"></asp:CheckBox>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        IsSuperClient? : <span class="required"></span>
                                                    </label>
                                                    <div class="col-md-4">
                                                        <asp:UpdatePanel ID="UpdatePanel4" UpdateMode="Conditional" ChildrenAsTriggers="true" runat="server">
                                                            <ContentTemplate>
                                                                <asp:CheckBox ID="chkIsSuperMerchant" Checked="true" runat="server" AutoPostBack="true" OnCheckedChanged="chkIsSuperMerchant_CheckedChanged"></asp:CheckBox>
                                                            </ContentTemplate>
                                                        </asp:UpdatePanel>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Parent Client : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:UpdatePanel ID="UpdatePanel2" UpdateMode="Conditional" ChildrenAsTriggers="true" runat="server">
                                                            <ContentTemplate>
                                                                <asp:DropDownList ID="drpSuperMerchant" runat="server" Enable="False" class="form-control input-width-80 required"></asp:DropDownList>
                                                            </ContentTemplate>
                                                        </asp:UpdatePanel>
                                                    </div>
                                                </div>

                                                <div class="form-group">
                                                    <%-- <label class="col-md-2 control-label">
                                                         : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:DropDownList ID="DropDownList1" runat="server" class="form-control input-width-80 required">
                                                            <asp:ListItem Value="0">-- Select --</asp:ListItem>
                                                        </asp:DropDownList><asp:RequiredFieldValidator ID="RequiredFieldValidator4" runat="server"
                                                            CssClass="RequiredFieldValidator" ControlToValidate="drpState" ErrorMessage="State is Required"
                                                            InitialValue="0">State is Required</asp:RequiredFieldValidator>
                                                    </div>--%>
                                                    <label class="col-md-2 control-label">
                                                        Bank Deposit Id  <span class="required"></span>
                                                    </label>
                                                    <div class="col-md-4">
                                                        <asp:TextBox ID="txtBackId" runat="server" class="form-control input-width-80 required"></asp:TextBox>

                                                    </div>

                                                     <label class="col-md-2 control-label">
                                                        Use OpayWallet? : <span class="required"></span>
                                                    </label>
                                                    <div class="col-md-4">
                                                        <asp:CheckBox ID="chkUseOpayWallet" runat="server"></asp:CheckBox>
                                                    </div>

                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                    </label>
                                                    <div class="col-md-10">
                                                        <asp:Button ID="btnUpdate1" runat="server" Text="UPDATE" CommandName="UPDATE" OnCommand="Button_Command"
                                                            class="btn btn-lg btn-primary btn-notification" Visible="False"></asp:Button>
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
