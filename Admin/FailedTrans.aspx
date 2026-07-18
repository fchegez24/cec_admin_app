<%@ Page Language="VB" %>

<%@ Register Src="~/admin/navtop.ascx" TagPrefix="uc1" TagName="navtop" %>
<%@ Register Src="~/admin/navside.ascx" TagPrefix="uc2" TagName="navside" %>
<%@ Register Assembly="RJS.Web.WebControl.PopCalendar" Namespace="RJS.Web.WebControl" TagPrefix="rjs" %>
<script runat="server">

    Dim DAL As New DAL_CUS_Customers


    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            If Not IsPostBack Then
                txtDateFrom.Text = Now.Date.AddDays(-1)
                txtdateTo.Text = Now.Date
                Load_GridView_Main()
                FetchMerchants()
                drpMerchant.Enabled = False
                lblVIdType.Text = " CustID"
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


    Protected Sub Load_GridView_Main()
        Try
            'Clear the GridView
            Dim ismerchant As Integer = 0
            Dim mechantid As Integer = 0
            Dim FecthDateFrom As Date = CDate(txtDateFrom.Text)
            Dim FecthDateTo As Date = CDate(txtdateTo.Text)
            Dim MeterNo As String = CStr(txtMeterNo.Text)
            Dim RefNo As String = CStr(txtRefNo.Text)
            rptGridView1.DataSource = Nothing
            rptGridView1.DataBind()

            ''If drpIsMerchant.SelectedItem.Value = 2 Then
            ismerchant = 1
            'Else
            'ismerchant = 0
            'End If

            If Trim(MeterNo) = "" Then
                MeterNo = "%"
            End If

            If Trim(RefNo) = "" Then
                RefNo = "0"
            End If

            If ismerchant = 1 Then
                If drpMerchant.SelectedIndex < 1 Then
                    mechantid = 0
                Else
                    mechantid = drpMerchant.SelectedItem.Value
                End If
            Else
                mechantid = 0
            End If

            'Get Dataset

            Dim dt As DataTable = DAL.P4P_Transaction_Progress_FailedByDate(FecthDateFrom, FecthDateTo, ismerchant, mechantid, MeterNo, RefNo).Tables(0)



            ''Dim dt As DataTable = DAL.P4P_Transaction_Progress_FailedAll().Tables(0)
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
        lblAmount.Text = ""
        lblVIdType.Text = " Customer Id"
        lblVendorId.Text = " "
        lblDisco.Text = " "
        LblEmail.Text = " "
        lblMeterNumber.Text = " "
        lblMeterType.Text = " "
        '' lblPayChannel.Text = " "
        LblPaymentMode.Text = " "
        lblPhone.Text = " "
        lblTranRef.Text = " "
        '' LblName.Text = " "
    End Sub


    Protected Sub rptGridView1_ItemCommand(ByVal source As Object, ByVal e As System.Web.UI.WebControls.RepeaterCommandEventArgs)
        Try
            ''divAddSuccess.Attributes("Style") = "DISPLAY:none"
            ''divAddError.Attributes("Style") = "DISPLAY:none"
            lblError.Text = " "
            Select Case e.CommandName.ToUpper
                Case "DELETE"
                    Dim TranRef As String = e.CommandArgument
                    Session("TranRef") = TranRef
                    DAL.Delete_Transaction_Progress(TranRef)

                Case "DETAIL"
                    Dim TranRef As String = e.CommandArgument
                    Session("TranRef") = TranRef
                    Dim dt As DataTable = DAL.WS_API_CUS_Transaction_Progress_FetchByRef(TranRef).Tables(0)
                    divdetail.Attributes("Style") = "DISPLAY:block"
                    If dt.Rows.Count > 0 Then
                        Clear_All_Fields()
                        Dim _transaction_Progress As New Transaction_Progress
                        With _transaction_Progress
                            .amount = dt.Rows(0).Item("amount").ToString
                            .customerID = dt.Rows(0).Item("customerID").ToString
                            .disco = dt.Rows(0).Item("disco").ToString
                            .email = dt.Rows(0).Item("email").ToString
                            .Ind_payment = dt.Rows(0).Item("Status").ToString
                            .Merchantid = dt.Rows(0).Item("Merchantid").ToString
                            .meterNumber = dt.Rows(0).Item("meterNo").ToString
                            .meterType = dt.Rows(0).Item("meterType").ToString
                            .name = dt.Rows(0).Item("name").ToString
                            .PaymentChannel = dt.Rows(0).Item("PaymentChannel").ToString
                            .paymentMode = dt.Rows(0).Item("paymentMODE").ToString
                            .phonenumber = dt.Rows(0).Item("phone").ToString
                            ''.ReError = dt.Rows(0).Item("ReError").ToString
                            .transactionID = dt.Rows(0).Item("trans_id").ToString
                            .transactionReference = dt.Rows(0).Item("trans_ref").ToString
                            lblAmount.Text = "(ZMW) " & .amount
                            If .customerID = 0 Then
                                lblVIdType.Text = "Client Id"
                                lblVendorId.Text = .Merchantid
                            Else
                                lblVIdType.Text = "Customer Id"
                                lblVendorId.Text = .customerID
                            End If
                            lblDisco.Text = .disco
                            LblEmail.Text = .email
                            lblMeterNumber.Text = .meterNumber
                            lblMeterType.Text = .meterType
                            ''lblPayChannel.Text = .PaymentChannel
                            LblPaymentMode.Text = .paymentMode
                            lblPhone.Text = .phonenumber
                            lblTranRef.Text = .transactionReference
                            '' LblName.Text = .name
                        End With

                    Else
                        'No Data Returned
                    End If
                Case "PROCESS"
                    Dim TranRef As String = e.CommandArgument
                    Session("TranRef") = TranRef
                    Dim dt As DataTable = DAL.WS_API_CUS_Transaction_Progress_FetchByRef(TranRef).Tables(0)
                    Dim _JSON_P4PGenerateTokenWebResponse As New JSON_P4PGenerateTokenWebResponse
                    lblError.Text = " "
                    If dt.Rows.Count > 0 Then
                        Clear_All_Fields()
                        Dim _JSON_P4PGenerateTokenWeb As New JSON_P4PGenerateTokenWeb
                        With _JSON_P4PGenerateTokenWeb
                            .Amount = dt.Rows(0).Item("amount").ToString
                            .Customerid = dt.Rows(0).Item("customerID").ToString
                            .Disco = dt.Rows(0).Item("disco").ToString
                            .Email = dt.Rows(0).Item("email").ToString
                            .Merchantid = dt.Rows(0).Item("Merchantid").ToString
                            .Meternumber = dt.Rows(0).Item("meterNo").ToString
                            .Metertype = dt.Rows(0).Item("meterType").ToString
                            .Name = dt.Rows(0).Item("name").ToString
                            .paymentGateway = dt.Rows(0).Item("PaymentChannel").ToString
                            .PaymentMode = dt.Rows(0).Item("paymentMODE").ToString
                            .Phone = dt.Rows(0).Item("phone").ToString
                            .transactionID = dt.Rows(0).Item("trans_id").ToString
                            .Trans_ref_orig = dt.Rows(0).Item("trans_ref").ToString

                            .Apikey = "SoUrXu1w4z7C9FbIeKhNkQmTpVsYv2xA8D0GcJfLiOkRnUqWtZ"



                            lblAmount.Text = "(ZMW) " & .Amount
                            If .Customerid = 0 Then
                                lblVIdType.Text = "Client Id"
                                lblVendorId.Text = .Merchantid
                            Else
                                lblVIdType.Text = "Client Id"
                                lblVendorId.Text = .Customerid
                            End If
                            lblDisco.Text = .Disco
                            LblEmail.Text = .Email
                            lblMeterNumber.Text = .Meternumber
                            lblMeterType.Text = .Metertype
                            ''lblPayChannel.Text = .PaymentChannel
                            LblPaymentMode.Text = .PaymentMode
                            lblPhone.Text = .Phone
                            lblTranRef.Text = .Trans_ref_orig
                            ''LblName.Text = .Name
                            divdetail.Attributes("Style") = "DISPLAY:block"
                            ''UpdatePanel1.Update()
                            _JSON_P4PGenerateTokenWebResponse = DAL.ReprocessTransaction(_JSON_P4PGenerateTokenWeb)


                            If _JSON_P4PGenerateTokenWebResponse.statuscode <> "00" Then
                                lblError.Text = _JSON_P4PGenerateTokenWebResponse.statusmessage
                            Else
                                If _JSON_P4PGenerateTokenWeb.Metertype.ToUpper = "PREPAID" Then
                                    If Not _JSON_P4PGenerateTokenWebResponse.token.stdtoken Is Nothing Then
                                        Dim dispStr As String = "Generated Token" & "<b>" & _JSON_P4PGenerateTokenWebResponse.token.stdtoken & "</b>"
                                        lblError.Text = dispStr
                                    Else
                                        lblError.Text = _JSON_P4PGenerateTokenWebResponse.statusmessage
                                    End If
                                Else
                                    lblError.Text = _JSON_P4PGenerateTokenWebResponse.statusmessage
                                End If
                            End If
                        End With

                    Else
                        'No Data Returned
                    End If
                    '' Load_GridView_Main()
            End Select
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)


        End Try

    End Sub

    Protected Sub Button_Command(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.CommandEventArgs)

        Try
            Select Case e.CommandName.ToUpper

                Case "LOAD"
                    Load_GridView_Main()

                Case Else

            End Select
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try

    End Sub

    Protected Sub drpIsMerchant_SelectedIndexChanged(sender As Object, e As EventArgs)
        If drpIsMerchant.SelectedItem.Value = 2 Then
            drpMerchant.Enabled = True
        Else
            drpMerchant.Enabled = False
        End If
    End Sub

</script>

<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml">

<head>
    <meta  charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0, minimum-scale=1.0, maximum-scale=1.0, user-scalable=0" />
    <title>Failed Transactions</title>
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
    <link href='https://fonts.googleapis.com/css?family=Open+Sans:400,600,700' rel='stylesheet'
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

    <script type="text/javascript" src="../plugins/bootstrap-switch/bootstrap-switch.min.js"></script>

    <!-- DataTables -->

    <script type="text/javascript" src="../plugins/datatables/jquery.dataTables.min.js"></script>

    <script type="text/javascript" src="../plugins/datatables/tabletools/TableTools.min.js"></script>

    <!-- optional -->

    <script type="text/javascript" src="../plugins/datatables/colvis/ColVis.min.js"></script>

    <!-- optional -->

    <script type="text/javascript" src="../plugins/datatables/columnfilter/jquery.dataTables.columnFilter.js"></script>

    <!-- optional -->

    <script type="text/javascript" src="../plugins/datatables/DT_bootstrap.js"></script>

    <!-- Form Validation -->

    <script type="text/javascript" src="../plugins/validation/jquery.validate.min.js"></script>

    <script type="text/javascript" src="../plugins/validation/additional-methods.min.js"></script>

    <!-- Noty -->

    <script type="text/javascript" src="../plugins/noty/jquery.noty.js"></script>

    <script type="text/javascript" src="../plugins/noty/layouts/top.js"></script>

    <script type="text/javascript" src="../plugins/noty/themes/default.js"></script>

    <!-- Pickers -->

    <script type="text/javascript" src="../plugins/pickadate/picker.js"></script>

    <script type="text/javascript" src="../plugins/pickadate/picker.date.js"></script>

    <script type="text/javascript" src="../plugins/pickadate/picker.time.js"></script>

    <script type="text/javascript" src="../plugins/bootstrap-colorpicker/bootstrap-colorpicker.min.js"></script>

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

    <script type="text/javascript" src="../assets/js/demo/form_components.js"></script>

    <script>
        function showdtaild() {
            document.getElementById('divdetail').style.display = "block";
        }
    </script>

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
                    <asp:UpdatePanel ID="UpdatePanel1" UpdateMode="Always"  runat="server">
                        <ContentTemplate>
                            <div class="row">
                                <div class="col-md-12">
                                    <div class="widget-content">
                                        <div class="form-horizontal row-border">
                                            <div class="form-group">
                                                <label class="col-md-1 control-label">
                                                    From : <span class="required">*</span></label>
                                                <div class="col-md-2">
                                                    <asp:TextBox ID="txtDateFrom" runat="server" class="form-control input-width-80 required"
                                                        ReadOnly="True"></asp:TextBox>
                                                    <rjs:PopCalendar ID="PopCalendar1" runat="server" Control="txtDateFrom" Format="mm dd yyyy"
                                                        Separator="/"></rjs:PopCalendar>
                                                    <asp:RequiredFieldValidator ID="RequiredFieldValidator1" runat="server" CssClass="RequiredFieldValidator"
                                                        ErrorMessage="Transaction date is Required" ControlToValidate="txtDateFrom">* Date From is Required</asp:RequiredFieldValidator>
                                                </div>

                                                <label class="col-md-1 control-label">
                                                    To : <span class="required">*</span></label>
                                                <div class="col-md-2">
                                                    <asp:TextBox ID="txtdateTo" runat="server" class="form-control input-width-80 required"
                                                        ReadOnly="True"></asp:TextBox>
                                                    <rjs:PopCalendar ID="PopCalendar2" runat="server" Control="txtdateTo" Format="mm dd yyyy"
                                                        Separator="/"></rjs:PopCalendar>
                                                    <asp:RequiredFieldValidator ID="RequiredFieldValidator2" runat="server" CssClass="RequiredFieldValidator"
                                                        ErrorMessage="Transaction date is Required" ControlToValidate="txtdateTo">* Date From is Required</asp:RequiredFieldValidator>
                                                </div>


                                                <label class="col-md-1 control-label">
                                                    Acc Type : <span class="required">*</span></label>
                                                <div class="col-md-2">
                                                    <asp:DropDownList ID="drpIsMerchant" runat="server" AutoPostBack="true" OnSelectedIndexChanged="drpIsMerchant_SelectedIndexChanged" class="form-control  input-width-80 required">
                                                        <asp:ListItem Value="0">All</asp:ListItem>
                                                        <asp:ListItem Value="2">Client</asp:ListItem>
                                                    <%--    <asp:ListItem Value="1">Customer</asp:ListItem>--%>
                                                    </asp:DropDownList>

                                                </div>


                                                <label class="col-md-1 control-label">
                                                    Client : <span class="required">*</span></label>
                                                <div class="col-md-2">
                                                    <asp:DropDownList ID="drpMerchant" runat="server" class="form-control input-width-80 required">
                                                        <asp:ListItem Value="%">All</asp:ListItem>
                                                    </asp:DropDownList>

                                                </div>



                                            </div>
                                        </div>
                                    </div>
                                </div>
                                <div class="col-md-12">
                                    <div class="widget-content">
                                        <div class="form-horizontal row-border">
                                            <div class="form-group">


                                                <label class="col-md-2 control-label">
                                                    Meter Number : </label>
                                                <div class="col-md-2">
                                                    <asp:TextBox ID="txtMeterNo" runat="server" class="form-control input-width-80 required"></asp:TextBox>
                                                </div>



                                                <label class="col-md-2 control-label">
                                                    Trans ref : </label>
                                                <div class="col-md-4">

                                                    <asp:TextBox ID="txtRefNo" runat="server" class="form-control input-width-80 required"></asp:TextBox>
                                                </div>


                                                <div class="col-md-2">
                                                    <asp:Button ID="Button1" runat="server" CausesValidation="False" Text="LOAD"
                                                        CommandName="LOAD" class="btn btn-lg btn-primary btn-notification" OnCommand="Button_Command"
                                                        Visible="TRUE"></asp:Button>

                                                </div>
                                            </div>
                                        </div>
                                    </div>
                                </div>
                            </div>
                            <!-- /Page Content -->

                            <!-- /Page Content -->
                            <div class="row" id="divdetail" runat="server" style="display: none">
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
                                        <div class="widget-header">
                                            <h4>
                                                <i class="icon-reorder"></i>Transaction Details</h4>
                                            <div class="toolbar no-padding">
                                                <div class="btn-group">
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
                                                    <label class="col-md-1 control-label">
                                                        Number:
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                        <asp:Label ID="lblMeterNumber" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-1 control-label">
                                                        Type :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                        <asp:Label ID="lblMeterType" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-1 control-label">
                                                        Disco :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                        <asp:Label ID="lblDisco" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-1 control-label">
                                                        Amount :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                        <asp:Label ID="lblAmount" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        <asp:Label ID="lblVIdType" Font-Bold="True" runat="server"></asp:Label>
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                        <asp:Label ID="lblVendorId" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Email :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                        <asp:Label ID="LblEmail" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Phone :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                        <asp:Label ID="lblPhone" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
                                                    <%-- <label class="col-md-1 control-label">
                                                        Name :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                        <asp:Label ID="LblName" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>--%>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Pay Mode :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                        <asp:Label ID="LblPaymentMode" runat="server" Font-Bold="True"></asp:Label>
                                                    </div>
                                                    <%--  <label class="col-md-2 control-label">
                                                        Pay Channel :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                        <asp:Label ID="lblPayChannel" runat="server" Font-Bold="True"></asp:Label>
                                                    </div>--%>
                                                    <label class="col-md-2 control-label">
                                                        Tran Ref :
                                                    </label>
                                                    <div class="col-md-3 form-control-static">
                                                        <asp:Label ID="lblTranRef" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>


                                                </div>


                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Report Error :
                                                    </label>
                                                    <div class="col-md-10 form-control-static">
                                                        <asp:Label ID="lblError" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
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
                            <!-- /Page Content -->
                            <div class="row" id="divitem" runat="server">
                                <div class="col-md-12">
                                    <div class="widget box">
                                        <div class="widget-header">
                                            <div class="btn-group col-md-9">
                                                <h4>
                                                    <i class="icon-reorder"></i>Failed Transactions</h4>
                                            </div>
                                        </div>
                                        <div class="widget-content">
                                            <div class="alert alert-success fade in"  runat="server" id="divViewUpdate" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Success!</strong>
                                                Record successfully updated.
                                            </div>
                                            <div class="alert alert-success fade in" runat="server" id="divViewSuccess" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Success!</strong>
                                                Record successfully deleted.
                                            </div>
                                            <div class="alert alert-danger fade in" runat="server" id="divViewError" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Error!</strong> Some
                                                problems were encountered while executing the requested operation.
                                            </div>
                                            <div class="alert alert-success fade in" runat="server" id="divViewEmailed" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Success!</strong>
                                                Password successfully emailed.
                                            </div>
                                            <div class="alert alert-danger fade in" runat="server" id="divViewNotFound" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Error!</strong> Email
                                                not found. 
                                            </div>
                                            <div class="widget-content" style="overflow-x: scroll">
                                                <div class="panel-collapse collapse in">
                                                    <div class="panel-body no-padding">
                                                        <table class="table table-striped table-bordered table-hover datatable">
                                                            <thead>
                                                                <tr>
                                                                    <th class="align-center">S/N</th>
                                                                    <th>Meter Number</th>
                                                                    <th>Meter Type</th>
                                                                    <th>Trans Ref</th>
                                                                    <th>Amount (ZMW)</th>
                                                                    <th>Disco</th>
                                                                    <th>Payment Mode</th>
                                                                    <th>Payment Channel</th>
                                                                    <th>Trans Date</th>
                                                                    <th>Client Id</th>
                                                                  <%--  <th>Customer Id</th>--%>
                                                                    <th>Action</th>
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
                                                                                <asp:Label ID="Label2" runat="server" Text='<%# Eval("meterNo")%>'></asp:Label>
                                                                            </td>
                                                                            <td>
                                                                                <asp:Label ID="Label3" runat="server" CssClass='<%#APP_BLL.EvalMeterType(Eval("meterType"))%>' Text='<%# Eval("meterType")%>'></asp:Label>
                                                                            </td>
                                                                            <td>
                                                                                <asp:Label ID="Label10" runat="server" Text='<%# Eval("trans_ref")%>'></asp:Label>
                                                                            </td>
                                                                            <td>
                                                                                <asp:Label ID="Label4" runat="server" Text='<%# APP_BLL.EvalMoney(Eval("Amount"))%>'></asp:Label>

                                                                            </td>
                                                                            <td>
                                                                                <asp:Label ID="Label5" runat="server" Text='<%# Eval("disco")%>'></asp:Label>
                                                                            </td>
                                                                            <td>
                                                                                <asp:Label ID="Label7" runat="server" CssClass='<%#APP_BLL.EvalInfoClass(Eval("PaymentMode")) %>' Text='<%# Eval("PaymentMode")%>'></asp:Label>
                                                                            </td>
                                                                            <td>
                                                                                <asp:Label ID="Label1" runat="server" Text='<%# Eval("PaymentChannel")%>'></asp:Label>
                                                                            </td>
                                                                            <td>
                                                                                <asp:Label ID="Label9" runat="server" Text='<%# APP_BLL.EvalDateTime(Eval("dateCreated"))%>'></asp:Label>
                                                                            </td>
                                                                            <td>
                                                                                <asp:Label ID="Label6" runat="server" Text='<%# Eval("merchantid")%>'></asp:Label>
                                                                            </td>
                                                                            <%--<td>
                                                                                <asp:Label ID="Label8" runat="server" Text='<%# Eval("customerid")%>'></asp:Label>
                                                                            </td>--%>

                                                                            <td nowrap="nowrap" class="align-center">
                                                                                <asp:ImageButton ID="idview" class="bs-tooltip" title="View Details" runat="server" AlternateText="View Details"
                                                                                    CausesValidation="False" ImageUrl="~/App_Images/view.png" ImageAlign="AbsMiddle"
                                                                                    CommandArgument='<%# Eval("trans_ref") %>' CommandName="Detail" />

                                                                                <asp:ImageButton ID="idproc" class="bs-tooltip" title="Process Transaction" runat="server" onclientclick="showdtaild()" AlternateText="Process Transaction"
                                                                                    CausesValidation="False" ImageUrl="~/App_Images/icon_solutions_16px.gif" ImageAlign="AbsMiddle"
                                                                                    CommandArgument='<%# Eval("trans_ref") %>' CommandName="Process" />
                                                                                <asp:ImageButton ID="iddelete" class="bs-tooltip" title="Delete Transaction" runat="server" AlternateText="Delete Transaction"
                                                                                    CausesValidation="False" ImageUrl="~/App_Images/deleteicon.png" ImageAlign="AbsMiddle"
                                                                                    CommandArgument='<%# Eval("trans_ref") %>' CommandName="Delete" />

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
