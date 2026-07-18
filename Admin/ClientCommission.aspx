<%@ Page Language="VB" %>

<%@ Register Src="~/admin/navtop.ascx" TagPrefix="uc1" TagName="navtop" %>
<%@ Register Src="~/admin/navside.ascx" TagPrefix="uc2" TagName="navside" %>
<%@ Register Assembly="RJS.Web.WebControl.PopCalendar" Namespace="RJS.Web.WebControl" TagPrefix="rjs" %>
<script runat="server">

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            If Not IsPostBack Then
                FetchMerchants()
                FetchDiscos()
                Load_GridView_Main()
                divAddSuccess.Attributes("Style") = "DISPLAY:none"
                divAddUpdate.Attributes("Style") = "DISPLAY:none"
                divAddError.Attributes("Style") = "DISPLAY:none"
                divInfo.Attributes("Style") = "DISPLAY:none"
            End If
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
            drpMechant.AppendDataBoundItems = True
            drpMechant.Items.Clear()
            drpMechant.Items.Add(Li)

            Dim ADM_MERC As New DAL_ADM_Merchants
            Dim ds As DataSet = ADM_MERC.ADM_Merchants_Fetch(0)
            If Not ds Is Nothing And ds.Tables(0).Rows.Count > 0 Then
                With drpMechant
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

    Public Sub FetchDiscos()   'for loading dropdowns
        Try
            Dim Li As ListItem
            Li = New ListItem
            Li.Value = "0"
            Li.Text = "-- Select --"
            drpDisco.AppendDataBoundItems = True
            drpDisco.Items.Clear()
            drpDisco.Items.Add(Li)

            Dim ADM_MERC As New DAL_ADM_Merchants
            Dim ds As DataSet = ADM_MERC.ADM_Discos_Fetch(0)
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



    Protected Sub Load_GridView_Main()

        Try
            'Clear the GridView

            rptGridView1.DataSource = Nothing
            rptGridView1.DataBind()
            Dim DAL As New DAL_ADM_Merchants
            'Get Dataset
            Dim dt As DataTable = DAL.ADM_MerchantComm_Fetch(0, 0).Tables(0)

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


    Protected Sub Button_Command(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.CommandEventArgs)

        divAddSuccess.Attributes("Style") = "DISPLAY:none"
        divAddUpdate.Attributes("Style") = "DISPLAY:none"
        divAddError.Attributes("Style") = "DISPLAY:none"
        divInfo.Attributes("Style") = "DISPLAY:none"
        Dim NotificationId As Long = 0
        Try
            Select Case e.CommandName.ToUpper
                Case "SAVE_COMMISSION"
                    Dim DAL As New DAL_ADM_Merchants
                    Dim _ADM_MerchantComm As New ADM_MerchantComm
                    If drpMeterType.SelectedValue = "0" Then
                        lblinfo.Text = "Meter Type must be specified"
                        divInfo.Attributes("Style") = "DISPLAY:block"
                        Exit Sub
                    End If
                    If (CDec(txtCommision.Text) > 100 Or CDec(txtCommision.Text) < 0) Then
                        lblinfo.Text = "Invalid range of commission. it must be value less than 100 and more than 0"
                        divInfo.Attributes("Style") = "DISPLAY:block"
                        Exit Sub
                    End If
                    If (CDec(txtComCap.Text) < 0) Then
                        lblinfo.Text = "Commission Cap can not be less than zero"
                        divInfo.Attributes("Style") = "DISPLAY:block"
                        Exit Sub
                    End If
                    If (chkIndActive.Checked = False) Then
                        lblinfo.Text = "Please not the settings you just save are Status Inactive"
                        divInfo.Attributes("Style") = "DISPLAY:block"

                    End If

                    Try

                        _ADM_MerchantComm.Active = chkIndActive.Checked
                        _ADM_MerchantComm.Commission = txtCommision.Text
                        _ADM_MerchantComm.CommissionCap = txtComCap.Text
                        _ADM_MerchantComm.Disco = drpDisco.SelectedItem.Value
                        _ADM_MerchantComm.Merchantid = drpMechant.SelectedItem.Value
                        _ADM_MerchantComm.MeterType = drpMeterType.SelectedItem.Value
                        _ADM_MerchantComm.ValidFrom = txtDateFrom.Text
                        _ADM_MerchantComm.ValidTo = txtDateTo.Text
                        If DAL.ADM_MerchantComm_Insert(_ADM_MerchantComm) Then
                            divAddSuccess.Attributes("Style") = "DISPLAY:block"
                            divAddUpdate.Attributes("Style") = "DISPLAY:none"
                            divAddError.Attributes("Style") = "DISPLAY:none"
                        Else
                            divAddSuccess.Attributes("Style") = "DISPLAY:none"
                            divAddUpdate.Attributes("Style") = "DISPLAY:none"
                            divAddError.Attributes("Style") = "DISPLAY:block"
                        End If
                        Load_GridView_Main()
                        Clear_All_Fields()
                    Catch ex As Exception
                        APP_BLL.WriteLog(ex.Message + ex.StackTrace)
                    End Try


            End Select
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
    End Sub


    Protected Sub Clear_All_Fields()
        txtComCap.Text = ""
        txtCommision.Text = ""
        txtDateFrom.Text = Now.Date
        txtDateTo.Text = Now.Date
        chkIndActive.Checked = False
        drpDisco.SelectedValue = 0
        drpMechant.SelectedValue = 0
        drpMeterType.SelectedValue = 0
    End Sub


    Protected Sub rptGridView1_ItemCommand(ByVal source As Object, ByVal e As System.Web.UI.WebControls.RepeaterCommandEventArgs)
        Try
            divAddSuccess.Attributes("Style") = "DISPLAY:none"
            divAddError.Attributes("Style") = "DISPLAY:none"
            Dim DAL As New DAL_ADM_Merchants
            Select Case e.CommandName.ToUpper

                Case "EDIT" 'For Gridview Edit
                    Dim ComId As Long = e.CommandArgument
                    Session("UpdateID") = ComId
                    'btnUpdate1.Visible = True
                    Dim dt As DataTable = DAL.ADM_MerchantComm_Fetch(ComId, 0).Tables(0)
                    If dt.Rows.Count > 0 Then
                        Clear_All_Fields()
                        Dim _ADM_MerchantComm As New ADM_MerchantComm
                        With _ADM_MerchantComm
                            .Merchantid = CLng(dt.Rows(0).Item("MerchantID").ToString)
                            .Active = CBool(dt.Rows(0).Item("Active").ToString)
                            .DiscoName = CStr(dt.Rows(0).Item("DiscoName").ToString)
                            .Disco = CStr(dt.Rows(0).Item("Disco").ToString)
                            .CommissionCap = CDec(dt.Rows(0).Item("CommissionCap").ToString)
                            .Commission = CDec(dt.Rows(0).Item("Commission").ToString)
                            .Merchantid = CInt(dt.Rows(0).Item("Merchantid").ToString)
                            .MerchantName = CStr(dt.Rows(0).Item("MerchantName").ToString)
                            .MeterType = CStr(dt.Rows(0).Item("MeterType").ToString)
                            .ValidFrom = CDate(dt.Rows(0).Item("ValidFrom").ToString)
                            .ValidTo = CDate(dt.Rows(0).Item("ValidTo").ToString)

                            txtComCap.Text = .CommissionCap
                            txtCommision.Text = .Commission
                            txtDateFrom.Text = .ValidFrom.ToString("yyyy-MM-dd") ''CDate(.ValidFrom.ToString)
                            txtDateTo.Text = .ValidTo.ToString("yyyy-MM-dd") ''CDate(.ValidTo.ToString)
                            chkIndActive.Checked = .Active
                            drpDisco.SelectedValue = .Disco
                            drpMechant.SelectedValue = .Merchantid
                            drpMeterType.SelectedValue = .MeterType
                        End With
                    Else
                        'No Data Returned
                    End If





            End Select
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
    <title>Commission Management</title>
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
                            <li class="current">Details</li>
                        </ul>
                    </div>
                    <!-- /Breadcrumbs line -->
                    <br />
                    <asp:UpdatePanel ID="UpdatePanel1" runat="server">
                        <ContentTemplate>

                            <div class="row">
                                <div class="col-md-12">
                                    <div class="widget box">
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
                                        <div class="alert alert-warning fade in" runat="server" id="divInfo" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong> <asp:label ID="lblinfo" runat="server"></asp:label></strong>
                                            </div>
                                        <div class="widget-header">
                                            <h4>
                                                <i class="icon-reorder"></i>Manage Commission</h4>
                                            <div class="toolbar no-padding">
                                                <div class="btn-group">
                                                </div>
                                            </div>
                                        </div>
                                        <div class="widget-content">
                                           
                                            <div runat="server" id="tbDetails" class="form-horizontal row-border">
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Disco:
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                        <asp:DropDownList ID="drpDisco" runat="server" class="form-control input-width-80">
                                                             <asp:ListItem Value="0">-- Select --</asp:ListItem>
                                                            
                                                        </asp:DropDownList></div>
                                                    <label class="col-md-2 control-label">
                                                        MeterType :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                     <asp:DropDownList ID="drpMeterType" runat="server" class="form-control input-width-80">
                                                            <asp:ListItem Value="0">-- Select --</asp:ListItem>
                                                          <asp:ListItem Value="prepaid">prepaid</asp:ListItem>
                                                             <asp:ListItem Value="postpaid">postpaid</asp:ListItem>
                                                        </asp:DropDownList>    </div>
                                                    <label class="col-md-2 control-label">
                                                        Merchant :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                          <asp:DropDownList ID="drpMechant" runat="server" class="form-control input-width-80">
                                                            <asp:ListItem Value="0">-- Select --</asp:ListItem>
                                                        </asp:DropDownList>
                                                        </div>
                                                   
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Commission (%) :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                     <asp:TextBox ID="txtCommision"   runat ="server"  ></asp:TextBox>
                                                        <asp:RegularExpressionValidator ID="RegularExpressionValidator1" ForeColor="red" ValidationExpression="^(?=.*\d)\d{0,2}(?:\.\d{0,2})?$" ControlToValidate="txtCommision" runat="server" ErrorMessage="accept only numbers between 0 to 99.99"></asp:RegularExpressionValidator>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Valid From :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                          <asp:TextBox ID="txtDateFrom" TextMode="Date" height="30px" runat="server"  ></asp:TextBox>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Valid To :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                          <asp:TextBox ID="txtDateTo" TextMode="Date"  height="30px" runat="server"  ></asp:TextBox>
                                                    </div>

                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Commission Cap :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                        <asp:TextBox ID="txtComCap" TextMode="Number" runat="server"  ></asp:TextBox>
                                                        </div>
                                                    <label class="col-md-2 control-label">
                                                        Active :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">

                                                        <asp:CheckBox ID="chkIndActive" runat="server" />
                                                    </div>
                                                   
                                                    
                                                    <div class="col-md-4 form-control-static">

                                                         <asp:Button ID="Save" runat="server" Text="SAVE " CommandName="SAVE_COMMISSION" OnCommand="Button_Command"
                                                            class="btn btn-lg btn-primary btn-notification" Visible="true"></asp:Button>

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
                                            <div class="btn-group col-md-11">
                                            <h4>
                                                <i class="icon-reorder"></i>Commission Settings</h4>
                                                </div>
                                            
                                            <div class="toolbar no-padding col-md-1 ">
                                   
                                                <div class="btn-group"  style="align-items:flex-end">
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
                                                                <th>Disco</th>
                                                                <th>Meter Type</th>
                                                                <th>Merchant </th>
                                                                <th class="align-right">Commission
                                                                </th>
                                                                <th class="align-right">Commission cap</th>
                                                                <th>valid From</th>
                                                                <th>valid to</th>
                                                                <th>Active</th>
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
                                                                            <asp:Literal ID="Literal3" runat="server" Text='<%# Eval("Disco") %>'></asp:Literal>
                                                                        </td>
                                                                        <td>
                                                                            <asp:Label ID="Label2" runat="server" Text='<%# Eval("MeterType")%>'></asp:Label>
                                                                        </td>

                                                                        <td>
                                                                            <asp:Label ID="Label4" runat="server" Font-Bold="true" Text='<%# Eval("MerchantName")%>'></asp:Label>
                                                                        </td>
                                                                        <td>
                                                                            <asp:Label ID="Label5" runat="server" Text='<%# Eval("Commission")%>'></asp:Label>
                                                                        </td>
                                                                        <td>
                                                                            <asp:Label ID="Label7" runat="server" Text='<%# Eval("CommissionCap")%>'></asp:Label>
                                                                        </td>
                                                                        <td>
                                                                            <asp:Label ID="Label1" runat="server" Text='<%# Eval("ValidFrom")%>'></asp:Label>
                                                                        </td>
                                                                          <td>
                                                                            <asp:Label ID="Label3" runat="server" Text='<%# Eval("ValidTo")%>'></asp:Label>
                                                                        </td>
                                                                        
                                                                        <td>
                                                                            <asp:Label ID="Label8" runat="server" CssClass='<%# APP_BLL.EvalYesNo(Eval("Active")) %>'
                                                                                Text='<%# Eval("Active")%>'></asp:Label>
                                                                        </td>

                                                                        <td class="align-center">
                                                                            <asp:ImageButton ID="idedit" class="bs-tooltip" title="Edit" runat="server" AlternateText="Edit"
                                                                                CausesValidation="False" ImageUrl="~/App_Images/editicon.png" ImageAlign="AbsMiddle"
                                                                                CommandArgument='<%# Eval("ComId") %>' CommandName="Edit" />

                                                                        </td>
                                                                    </tr>
                                                                </ItemTemplate>
                                                            </asp:Repeater>
                                                        </tbody>
                                                        <%--                                                        <tfoot>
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
                                                            </tr>
                                                        </tfoot>--%>
                                                    </table>
                                                </div>
                                            </div>
                                        </div>
                                    </div>
                                </div>
                            </div>
                            <!--=== Page Content ===-->

                        </ContentTemplate>
                    </asp:UpdatePanel>
                </div>
                <!-- /.container -->
            </div>
        </div>
    </form>
</body>
</html>
