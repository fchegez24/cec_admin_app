<%@ Page Language="VB" %>

<%@ Register Src="~/admin/navtop.ascx" TagPrefix="uc1" TagName="navtop" %>
<%@ Register Src="~/admin/navside.ascx" TagPrefix="uc2" TagName="navside" %>
<%@ Register Assembly="RJS.Web.WebControl.PopCalendar" Namespace="RJS.Web.WebControl" TagPrefix="rjs" %>
<script runat="server">

    Dim DAL As New DAL_ADM_BankPayments


    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            If Not IsPostBack Then
                FetchMerchants()
                Load_GridView_Main("NotApplied")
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

    Protected Sub Load_GridView_Main(ByVal Status As String)
        Try
            'Clear the GridView

            rptGridView1.DataSource = Nothing
            rptGridView1.DataBind()

            'Get Dataset
            Dim dt As DataTable = DAL.ADM_FetchPayments_Fetch(Status).Tables(0)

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

    Protected Sub drpStatus_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            Load_GridView_Main(drpStatus.SelectedValue)
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
    End Sub

    Protected Sub Button_Command(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.CommandEventArgs)

        divAddSuccess.Attributes("Style") = "DISPLAY:none"
        divAddUpdate.Attributes("Style") = "DISPLAY:none"
        divAddError.Attributes("Style") = "DISPLAY:none"
        Dim NotificationId As Long = 0
        Try
            Select Case e.CommandName.ToUpper


                Case "APPLY_PAYMENT"
                    NotificationId = Session("UpdateID")
                    'btnUpdate1.Visible = True
                    Dim dt As DataTable = DAL.ADM_FetchPayments_Fetch(NotificationId).Tables(0)
                    If drpMechant.SelectedIndex > 0 Then
                        If dt.Rows.Count > 0 Then

                            Dim _Adm_bankPaymentDetails As New Adm_bankPaymentDetails
                            With _Adm_bankPaymentDetails
                                .accountNumber = dt.Rows(0).Item("accountNumber").ToString
                                .acctType = dt.Rows(0).Item("acctType").ToString
                                .aggregatorId = dt.Rows(0).Item("aggregatorId").ToString
                                .amount = dt.Rows(0).Item("amount").ToString
                                .channelName = dt.Rows(0).Item("channelName").ToString
                                .dateCreated = dt.Rows(0).Item("dateCreated").ToString
                                .effectiveDate = dt.Rows(0).Item("effectiveDate").ToString
                                .description = dt.Rows(0).Item("description").ToString
                                .id = dt.Rows(0).Item("BankID").ToString
                                .originBankCode = dt.Rows(0).Item("originBankCode").ToString
                                .originBankName = dt.Rows(0).Item("originBankCode").ToString
                                .payerAccountNumber = dt.Rows(0).Item("payerAccountNumber").ToString
                                .payerName = dt.Rows(0).Item("payerName").ToString
                                .sourcePtid = dt.Rows(0).Item("sourcePtid").ToString
                                .transactionId = dt.Rows(0).Item("transactionId").ToString
                                .channelName = dt.Rows(0).Item("channelName").ToString
                                .notificationId = dt.Rows(0).Item("NotiFicationID").ToString
                                .MerchantID = drpMechant.SelectedValue
                            End With
                            Dim MechantID As Long = ApplyPAyment(_Adm_bankPaymentDetails, drpMechant.SelectedValue)

                            If MechantID > 0 Then
                                DAL.WS_BPAY_Notification_update(_Adm_bankPaymentDetails, "Applied", MechantID, NotificationId)
                                Clear_All_Fields()
                            End If

                        Else
                            'No Data Returned
                        End If
                    End If

            End Select
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
    End Sub


    Protected Sub Clear_All_Fields()
        drpStatus.SelectedValue = 0
        drpMechant.SelectedValue = 0
        lblaccountNumber.Text = " "
        lblacctType.Text = " "
        lblAmount.Text = " "
        lblBankName.Text = " "
        lblchannelName.Text = " "
        lbldateCreated.Text = " "
        lbldescription.Text = " "
        lbleffectiveDate.Text = " "
        lbloriginBankCode.Text = " "
        lblpayerAccountNumber.Text = " "
        lblpayerName.Text = " "
        lblsourcePtid.Text = " "
        lbltransactionId.Text = " "
    End Sub


    Protected Sub rptGridView1_ItemCommand(ByVal source As Object, ByVal e As System.Web.UI.WebControls.RepeaterCommandEventArgs)
        Try
            divAddSuccess.Attributes("Style") = "DISPLAY:none"
            divAddError.Attributes("Style") = "DISPLAY:none"

            Select Case e.CommandName.ToUpper

                Case "EDIT" 'For Gridview Edit
                    Dim NotificationId As Long = e.CommandArgument
                    Session("UpdateID") = NotificationId
                    'btnUpdate1.Visible = True
                    Dim dt As DataTable = DAL.ADM_FetchPayments_Fetch(NotificationId).Tables(0)
                    If dt.Rows.Count > 0 Then
                        Clear_All_Fields()
                        Dim _Adm_bankPaymentDetails As New Adm_bankPaymentDetails
                        With _Adm_bankPaymentDetails
                            .accountNumber = dt.Rows(0).Item("accountNumber").ToString
                            .acctType = dt.Rows(0).Item("acctType").ToString
                            .aggregatorId = dt.Rows(0).Item("aggregatorId").ToString
                            .amount = dt.Rows(0).Item("amount").ToString
                            .channelName = dt.Rows(0).Item("channelName").ToString
                            .dateCreated = dt.Rows(0).Item("dateCreated").ToString
                            .effectiveDate = dt.Rows(0).Item("effectiveDate").ToString
                            .description = dt.Rows(0).Item("description").ToString
                            .id = dt.Rows(0).Item("BankID").ToString
                            .originBankCode = dt.Rows(0).Item("originBankCode").ToString
                            .originBankName = dt.Rows(0).Item("originBankCode").ToString
                            .payerAccountNumber = dt.Rows(0).Item("payerAccountNumber").ToString
                            .payerName = dt.Rows(0).Item("payerName").ToString
                            .sourcePtid = dt.Rows(0).Item("sourcePtid").ToString
                            .transactionId = dt.Rows(0).Item("transactionId").ToString
                            .channelName = dt.Rows(0).Item("channelName").ToString
                            .notificationId = dt.Rows(0).Item("NotiFicationID").ToString
                            .MerchantID = CLng(dt.Rows(0).Item("MerchantID").ToString)

                            lblaccountNumber.Text = .accountNumber
                            lblacctType.Text = .acctType
                            lblAmount.Text = .amount
                            lblBankName.Text = .originBankName
                            lblchannelName.Text = .channelName
                            lbldateCreated.Text = .dateCreated
                            lbldescription.Text = .description
                            lbleffectiveDate.Text = .effectiveDate
                            lbloriginBankCode.Text = .originBankCode
                            lblpayerAccountNumber.Text = .payerAccountNumber
                            lblpayerName.Text = .payerName
                            lblsourcePtid.Text = .sourcePtid
                            lbltransactionId.Text = .transactionId
                            drpMechant.SelectedValue = .MerchantID

                            If .MerchantID > 0 Then
                                drpMechant.Enabled = False
                                btnUpdate1.Visible = False
                            Else
                                drpMechant.Enabled = True
                                btnUpdate1.Visible = True
                            End If

                        End With
                    Else
                        'No Data Returned
                    End If





            End Select
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)


        End Try

    End Sub


    Public Function ApplyPAyment(ByVal BPAY_Notification As Adm_bankPaymentDetails, ByVal MerchantId As Long) As Integer
        Dim DAL As New DAL_ADM_Merchants
        Dim _ADM_MerchantsInfo As New ADM_MerchantsInfo
        Dim _ADM_MerchantsPayment As New ADM_MerchantsPayment

        _ADM_MerchantsInfo = FetchMerchants(MerchantId)


        If Not _ADM_MerchantsInfo.MerchantID = 0 Then
            merchantId = _ADM_MerchantsInfo.MerchantID
            With _ADM_MerchantsPayment
                .PaymentMethodCode = 7
                .PaymentMethod = "Direct Debit"
                .BankName = BPAY_Notification.originBankCode
                .BankSlipNo = BPAY_Notification.transactionId
            End With

            With _ADM_MerchantsInfo
                .MerchantBalance = BPAY_Notification.amount
                _ADM_MerchantsInfo.merchantPayment = _ADM_MerchantsPayment
                .CreatedBy = 0
            End With

            If Not DAL.ADM_Merchants_UpdateBalance(_ADM_MerchantsInfo) Then
                merchantId = 0
            End If
        End If
        Return merchantId
    End Function

    Public Function FetchMerchants(ByVal MechantId As String) As ADM_MerchantsInfo
        Dim DAL As New DAL_ADM_Merchants
        Dim _ADM_MerchantsInfo As New ADM_MerchantsInfo

        Try

            Dim dt As DataTable = DAL.ADM_Merchants_Fetch(MechantId).Tables(0)
            If dt.Rows.Count > 0 Then
                With _ADM_MerchantsInfo
                    .MerchantID = dt.Rows(0).Item("MerchantID").ToString
                    .StateID = dt.Rows(0).Item("StateID").ToString
                    .MerchantName = dt.Rows(0).Item("MerchantName").ToString
                    .MerchantEmail = dt.Rows(0).Item("MerchantEmail").ToString
                    .MerchantPhone = dt.Rows(0).Item("MerchantPhone").ToString
                    .MerchantActive = dt.Rows(0).Item("MerchantActive").ToString
                    .MerchantComm = dt.Rows(0).Item("MerchantComm").ToString
                    .ParentMerchantId = dt.Rows(0).Item("ParentMerchantId").ToString
                    .IndSuper = dt.Rows(0).Item("IndSuper").ToString

                End With

            End If

            dt.Dispose()

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
        Return _ADM_MerchantsInfo
    End Function

</script>

<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0, minimum-scale=1.0, maximum-scale=1.0, user-scalable=0" />
    <title>Bank Payment</title>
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
                            <!-- /Page Content -->
                          <%--  <div class="row" runat="server" id="tbSearch">
                                <div class="col-md-12">
                                    <div class="widget box">
                                        <div class="widget-header">
                                            <h4>
                                                <i class="icon-reorder"></i>Search Criteria
                                            </h4>
                                        </div>
                                        <div class="widget-content">
                                            <div class="form-horizontal row-border">
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Date From : <span class="required">*</span></label>
                                                    <div class="col-md-2">
                                                        <asp:TextBox ID="txtDateFrom" runat="server" class="form-control input-width-80 required"
                                                            ReadOnly="True"></asp:TextBox>
                                                        <rjs:PopCalendar ID="PopCalendar1" runat="server" Control="txtDateFrom" Format="mm dd yyyy"
                                                            Separator="/"></rjs:PopCalendar>
                                                        <asp:RequiredFieldValidator ID="RequiredFieldValidator1" runat="server" CssClass="RequiredFieldValidator"
                                                            ErrorMessage="Date From is Required" ControlToValidate="txtDateFrom">* Date From is Required</asp:RequiredFieldValidator>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Date To : <span class="required">*</span></label>
                                                    <div class="col-md-2">
                                                        <asp:TextBox ID="txtDateTo" runat="server" class="form-control input-width-80 required"
                                                            ReadOnly="True"></asp:TextBox>
                                                        <rjs:PopCalendar ID="PopCalendar2" runat="server" Control="txtDateTo" Format="mm dd yyyy"
                                                            Separator="/"></rjs:PopCalendar>
                                                        <asp:RequiredFieldValidator ID="RequiredFieldValidator2" runat="server" CssClass="RequiredFieldValidator"
                                                            ErrorMessage="Date To is Required" ControlToValidate="txtDateTo">* Date To is Required</asp:RequiredFieldValidator>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Application :</label>
                                                    <div class="col-md-2">
                                                        <asp:DropDownList ID="drpStatus2" runat="server" AutoPostBack="true"    OnSelectedIndexChanged="drpStatus_SelectedIndexChanged" class="form-control input-width-80 required">
                                                             <asp:ListItem Value="0">All</asp:ListItem>
                                                             <asp:ListItem Value="Applied">Identified</asp:ListItem>
                                                             <asp:ListItem Value="NotApplied">Not Identified</asp:ListItem>
                                                        </asp:DropDownList>
                                                    </div>
                                                </div>


                                            </div>
                                        </div>
                                    </div>
                                </div>
                            </div>--%>
                            <!-- /Page Content -->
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
                                        <div class="widget-header">
                                            <h4>
                                                <i class="icon-reorder"></i>Bank Payments Details</h4>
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
                                                    <label class="col-md-2 control-label">
                                                        Transaction Id:
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                        <asp:Label ID="lbltransactionId" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Deposit Account :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                        <asp:Label ID="lblaccountNumber" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Amount (&#8358;):
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                        <asp:Label ID="lblAmount" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Account Type :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                        <asp:Label ID="lblacctType" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Transaction Date :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                        <asp:Label ID="lbldateCreated" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Effective Date :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                        <asp:Label ID="lbleffectiveDate" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Pay Account :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">

                                                        <asp:Label ID="lblpayerAccountNumber" runat="server" Font-Bold="True"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Payer Name :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">

                                                        <asp:Label ID="lblpayerName" runat="server" Font-Bold="True"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Source Pt :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                        <asp:Label ID="lblsourcePtid" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>


                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Bank Code :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                        <asp:Label ID="lbloriginBankCode" runat="server" Font-Bold="True"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Bank Name :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                        <asp:Label ID="lblBankName" runat="server" Font-Bold="True"></asp:Label>
                                                    </div>

                                                    <label class="col-md-2 control-label">
                                                        Mechant : <span class="required">*</span></label>
                                                    <div class="col-md-2">
                                                        <asp:DropDownList ID="drpMechant" runat="server" class="form-control input-width-80">
                                                            <asp:ListItem Value="0">-- Select --</asp:ListItem>
                                                        </asp:DropDownList>

                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Description :
                                                    </label>
                                                    <div class="col-md-10 form-control-static">
                                                        <asp:Label ID="lbldescription" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>

                                                </div>

                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Payment Channel :
                                                    </label>
                                                    <div class="col-md-9 form-control-static">
                                                        <asp:Label ID="lblchannelName" runat="server" Font-Bold="True"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                     <label class="col-md-2 control-label">
                                                        
                                                    </label>
                                                    <div class="col-md-10">
                                                        <asp:RequiredFieldValidator ID="RequiredFieldValidator3" runat="server" InitialValue="0"
                                                            ErrorMessage="Merchant is Required" ControlToValidate="drpMechant">Merchant is Required</asp:RequiredFieldValidator>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                    </label>
                                                    <div class="col-md-10">

                                                        <asp:Button ID="btnUpdate1" runat="server" Text="APPLY PAYMENT" CommandName="APPLY_PAYMENT" OnCommand="Button_Command"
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
                                            <div class="btn-group col-md-9">
                                            <h4>
                                                <i class="icon-reorder"></i>Direct Debit Transactions</h4>
                                                </div>
                                             <div class="btn-group col-md-2 ">
                                             <asp:DropDownList ID="drpStatus" runat="server" AutoPostBack="true"    OnSelectedIndexChanged="drpStatus_SelectedIndexChanged" class="form-control input-width-80 required">
                                                             <asp:ListItem Value="0">All</asp:ListItem>
                                                             <asp:ListItem Value="Applied">Identified</asp:ListItem>
                                                             <asp:ListItem Value="NotApplied">Not Identified</asp:ListItem>
                                                        </asp:DropDownList>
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
                                                                <th>Transaction Ref</th>
                                                                <th>Paid Account</th>
                                                                <th>Amount (&#8358;)</th>
                                                                <th class="align-right">Bank Code
                                                                </th>
                                                                <th class="align-right">Payer Acc</th>
                                                                <th>Pay Name</th>
                                                                <th class="align-center">Channel</th>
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
                                                                            <asp:Literal ID="Literal3" runat="server" Text='<%# Eval("transactionId") %>'></asp:Literal>
                                                                        </td>
                                                                        <td>
                                                                            <asp:Label ID="Label2" runat="server" Text='<%# Eval("accountNumber")%>'></asp:Label>
                                                                        </td>

                                                                        <td>
                                                                            <asp:Label ID="Label4" runat="server" Font-Bold="true" Text='<%# Eval("Amount")%>'></asp:Label>
                                                                        </td>
                                                                        <td>
                                                                            <asp:Label ID="Label5" runat="server" Text='<%# Eval("originBankCode")%>'></asp:Label>
                                                                        </td>
                                                                        <td>
                                                                            <asp:Label ID="Label7" runat="server" Text='<%# Eval("payerAccountNumber")%>'></asp:Label>
                                                                        </td>
                                                                        <td>
                                                                            <asp:Label ID="Label1" runat="server" Text='<%# Eval("payerName")%>'></asp:Label>
                                                                        </td>
                                                                        <td>
                                                                            <asp:Label ID="Label8" runat="server" CssClass='<%# APP_BLL.EvalInfoClass(Eval("channelName")) %>'
                                                                                Text='<%# Eval("channelName")%>'></asp:Label>
                                                                        </td>

                                                                        <td class="align-center">
                                                                            <asp:ImageButton ID="idedit" class="bs-tooltip" title="Edit" runat="server" AlternateText="Edit"
                                                                                CausesValidation="False" ImageUrl="~/App_Images/editicon.png" ImageAlign="AbsMiddle"
                                                                                CommandArgument='<%# Eval("NotiFicationID") %>' CommandName="Edit" />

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
