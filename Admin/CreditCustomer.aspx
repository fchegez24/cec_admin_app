<%@ Page Language="VB" %>

<%@ Register Src="~/admin/navtop.ascx" TagPrefix="uc1" TagName="navtop" %>
<%@ Register Src="~/admin/navside.ascx" TagPrefix="uc2" TagName="navside" %> 

<script runat="server"> 

    Dim DAL As New DAL_CUS_Customers
    Dim PAYmNT As New DAL_ADM_PaymentModes
    Dim BANK As New DAL_ADM_Banks

    Public Sub FetchPaymentMethod()   'for loading dropdowns

        Try

            Dim Li As ListItem
            Li = New ListItem
            Li.Value = "0"
            Li.Text = "-- Select --"
            drpPaymentMethod.AppendDataBoundItems = True
            drpPaymentMethod.Items.Clear()
            drpPaymentMethod.Items.Add(Li)

            Dim ADM_Merchants As New DAL_ADM_Merchants
            Dim ds As DataSet = PAYmNT.ADM_PaymentModes_Fetch(0)
            If Not ds Is Nothing And ds.Tables(0).Rows.Count > 0 Then
                With drpPaymentMethod
                    .DataSource = ds.Tables(0)
                    .DataTextField = "PaymentMode"
                    .DataValueField = "PaymentModeID"
                    .DataBind()
                End With

            End If

            ds.Dispose()

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try

    End Sub

    Public Sub LoadInit()
        FetchCustomers()
        FetchPaymentMethod()
        FetchbankS()
    End Sub

    Public Sub FetchbankS()   'for loading dropdowns

        Try

            Dim Li As ListItem
            Li = New ListItem
            Li.Value = "0"
            Li.Text = "-- Select --"
            drpBanks.AppendDataBoundItems = True
            drpBanks.Items.Clear()
            drpBanks.Items.Add(Li)


            Dim ds As DataSet = BANK.ADM_Banks_Fetch(0)
            If Not ds Is Nothing And ds.Tables(0).Rows.Count > 0 Then
                With drpBanks
                    .DataSource = ds.Tables(0)
                    .DataTextField = "BankName"
                    .DataValueField = "BankID"
                    .DataBind()
                End With

            End If

            ds.Dispose()

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try

    End Sub


    Public Sub FetchCustomers()   'for loading dropdowns

        Try

            Dim Li As ListItem
            Li = New ListItem
            Li.Value = "0"
            Li.Text = "-- Select --"
            drpCustomer.AppendDataBoundItems = True
            drpCustomer.Items.Clear()
            drpCustomer.Items.Add(Li)

            Dim CUS_Customers As New DAL_CUS_Customers
            Dim ds As DataSet = CUS_Customers.CUS_Customers_Fetch(0)
            If Not ds Is Nothing And ds.Tables(0).Rows.Count > 0 Then
                With drpCustomer
                    .DataSource = ds.Tables(0)
                    .DataTextField = "CustomerName"
                    .DataValueField = "CustomerID"
                    .DataBind()
                End With

            End If

            ds.Dispose()

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try

    End Sub
    Protected Sub Clear_All_Fields()
        drpCustomer.SelectedValue = 0
        txtCreditAmount.Text = ""
        lblCurrentBalance.Text = "-"
    End Sub

    Protected Sub Button_Command(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.CommandEventArgs)

        divAddSuccess.Attributes("Style") = "DISPLAY:none"
        divAddError.Attributes("Style") = "DISPLAY:none"
        divInUse.Attributes("Style") = "DISPLAY:none"

        Try
            Select Case e.CommandName.ToUpper


                Case "SAVE"

                    Dim str_Type As String = ""
                    Dim str_refNo As String = ""


                    If (LCase(drpPaymentMethod.SelectedItem.Text)).Contains("cash") Then
                        divBank.Attributes("Style") = "DISPLAY:none"
                        divOnline.Attributes("Style") = "DISPLAY:none"
                        str_Type = " "
                        str_refNo = ""
                    ElseIf (LCase(drpPaymentMethod.SelectedItem.Text)).Contains("card") Or (LCase(drpPaymentMethod.SelectedItem.Text)).Contains("online") Then

                        If drpCardType.SelectedValue = 0 Or Trim(txtRefNo.Text) = "" Then
                            lblInfo.Text = "Card  Details Missing"
                            divAddSuccess.Attributes("Style") = "DISPLAY:none"
                            divAddError.Attributes("Style") = "DISPLAY:none"
                            divInUse.Attributes("Style") = "DISPLAY:Block"
                            Exit Sub
                        Else
                            str_Type = drpCardType.SelectedItem.Text
                            str_refNo = txtRefNo.Text
                        End If

                    ElseIf (LCase(drpPaymentMethod.SelectedItem.Text)).Contains("bank") Or (LCase(drpPaymentMethod.SelectedItem.Text)).Contains("slip") Then
                        If drpBanks.SelectedValue = 0 Or Trim(txtBankSlipNo.Text) = "" Then
                            lblInfo.Text = "Banking Details Missing"
                            divAddSuccess.Attributes("Style") = "DISPLAY:none"
                            divAddError.Attributes("Style") = "DISPLAY:none"
                            divInUse.Attributes("Style") = "DISPLAY:Block"
                            Exit Sub
                        Else
                            str_Type = drpBanks.SelectedItem.Text
                            str_refNo = txtBankSlipNo.Text
                        End If
                    End If

                    Dim _CUS_CustomersInfo As New CUS_CustomersInfo


                    Dim _ADM_MerchantsPayment As New ADM_MerchantsPayment

                    With _ADM_MerchantsPayment
                        .PaymentMethodCode = drpPaymentMethod.SelectedValue
                        .PaymentMethod = drpPaymentMethod.SelectedItem.Text
                        .BankName = str_Type
                        .BankSlipNo = str_refNo
                    End With

                    With _CUS_CustomersInfo
                        .CustomerID = drpCustomer.SelectedValue
                        .CustomerBalance = txtCreditAmount.Text
                        .merchantPayment = _ADM_MerchantsPayment
                        .CreatedBy = Session("UserID")
                    End With


                    'Add/Insert Data
                    If DAL.CUS_Customers_UpdateBalance(_CUS_CustomersInfo) Then
                        divAddSuccess.Attributes("Style") = "DISPLAY:block"
                        divAddError.Attributes("Style") = "DISPLAY:none"

                        APP_BLL.SendEmail_CreditCustomer(drpCustomer.SelectedItem.Text, txtCreditAmount.Text, Session("CustomerEmail"))
                        Clear_All_Fields()

                    Else
                        divAddSuccess.Attributes("Style") = "DISPLAY:none"
                        divAddError.Attributes("Style") = "DISPLAY:block"
                    End If

                Case Else

            End Select
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try

    End Sub

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            If Not IsPostBack Then
                LoadInit()
                lblCurrentBalance.Text = "-"
            End If

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
    End Sub

    Protected Sub drpPaymentMethod_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            If (LCase(drpPaymentMethod.SelectedItem.Text)).Contains("cash") Then
                divBank.Attributes("Style") = "DISPLAY:none"
                divOnline.Attributes("Style") = "DISPLAY:none"
            ElseIf (LCase(drpPaymentMethod.SelectedItem.Text)).Contains("card") Or (LCase(drpPaymentMethod.SelectedItem.Text)).Contains("online") Then
                divOnline.Attributes("Style") = "DISPLAY:block"
                divBank.Attributes("Style") = "DISPLAY:none"
            ElseIf (LCase(drpPaymentMethod.SelectedItem.Text)).Contains("bank") Or (LCase(drpPaymentMethod.SelectedItem.Text)).Contains("slip") Then
                divBank.Attributes("Style") = "DISPLAY:block"
                divOnline.Attributes("Style") = "DISPLAY:none"
            End If
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
    End Sub

    Protected Sub drpCustomer_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs)
        Try

            If drpCustomer.SelectedValue = "0" Then
                lblCurrentBalance.Text = "-"
            Else
                FetchCurrentBalance()
            End If

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
    End Sub
    Protected Sub FetchCurrentBalance()
        Try
            lblCurrentBalance.Text = "-"

            'Get Dataset       
            Dim DAL2 As New DAL_CUS_Customers
            Dim ds As DataSet = DAL2.CUS_Customers_Fetch(drpCustomer.SelectedValue)
            If ds.Tables(0).Rows.Count > 0 Then

                Dim CustomerBalance As String = ds.Tables(0).Rows(0).Item("CustomerBalance").ToString
                Dim CustomerEmail As String = ds.Tables(0).Rows(0).Item("CustomerEmail").ToString
                Session("CustomerEmail") = CustomerEmail

                If CustomerBalance <> "" Then lblCurrentBalance.Text = FormatNumber(CustomerBalance, 2)

            Else
                'No Data Returned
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
    <title>Credit Customer</title>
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
                            <li class="current">Credit Customer</li>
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
                                                <i class="icon-reorder"></i>Credit Customer</h4>
                                            <div class="toolbar no-padding">
                                                <%--<div class="btn-group">
                                                    <span class="btn btn-xs"><i class="icon-list"></i><a href="Customers.aspx">View All</a></span>
                                                    <span class="btn btn-xs widget-collapse"><i class="icon-angle-down"></i></span>
                                                </div>--%>
                                            </div>
                                        </div>
                                        <div class="widget-content">
                                            <div class="alert alert-success fade in" runat="server" id="divAddSuccess" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Success!</strong>
                                                Customer account credited
                                            </div>
                                            <div class="alert alert-danger fade in" runat="server" id="divAddError" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Error!</strong> Some
                                                problems were encountered while executing the requested operation.
                                            </div>
                                            <div class="alert alert-danger fade in" runat="server" id="divInUse" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Error!</strong>
                                                <asp:Label ID="lblInfo" runat="server" Text=""></asp:Label>
                                            </div>
                                            <div class="form-horizontal row-border">
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Customer : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:DropDownList ID="drpCustomer" runat="server" class="form-control input-width-80 required"
                                                            AutoPostBack="True" OnSelectedIndexChanged="drpCustomer_SelectedIndexChanged">
                                                            <asp:ListItem Value="0">-- Select --</asp:ListItem>
                                                        </asp:DropDownList><asp:RequiredFieldValidator ID="RequiredFieldValidator1" runat="server"
                                                            CssClass="RequiredFieldValidator" ControlToValidate="drpCustomer" ErrorMessage="Customer is Required"
                                                            InitialValue="0">Customer is Required</asp:RequiredFieldValidator>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Current Balance (&#8358;) :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblCurrentBalance" runat="server" Font-Bold="true"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Credit Amount : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:TextBox ID="txtCreditAmount" runat="server" class="form-control input-width-80 required"></asp:TextBox><asp:RequiredFieldValidator
                                                            ID="RequiredFieldValidator6" runat="server" CssClass="RequiredFieldValidator"
                                                            ControlToValidate="txtCreditAmount" ErrorMessage="Credit Amount is Required">Credit Amount is Required</asp:RequiredFieldValidator>
                                                        <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender1" runat="server"
                                                            ValidChars="1234567890" FilterType="Custom" TargetControlID="txtCreditAmount">
                                                        </ajaxToolkit:FilteredTextBoxExtender>
                                                    </div>

                                                     <label class="col-md-2 control-label">
                                                        Payment Option : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:DropDownList ID="drpPaymentMethod" runat="server" class="form-control input-width-80 required"
                                                            AutoPostBack="True" OnSelectedIndexChanged="drpPaymentMethod_SelectedIndexChanged">
                                                            <asp:ListItem Value="0">-- Select --</asp:ListItem>
                                                           
                                                        </asp:DropDownList>
                                                        <asp:RequiredFieldValidator ID="RequiredFieldValidator2" runat="server"
                                                            CssClass="RequiredFieldValidator" ControlToValidate="drpPaymentMethod" ErrorMessage="Payment Method Required"
                                                            InitialValue="0">Payment Method Required</asp:RequiredFieldValidator>
                                                    </div>

                                                </div>

                                                  <div runat="server" class="form-group" id="divBank" style="display: none" >
                                                    <label class="col-md-2 control-label">
                                                        Bank Name : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                       <asp:DropDownList ID="drpBanks" runat="server" class="form-control input-width-80 required"
                                                            AutoPostBack="True" OnSelectedIndexChanged="drpPaymentMethod_SelectedIndexChanged">
                                                            <asp:ListItem Value="0">-- Select --</asp:ListItem>    
                                                            </asp:DropDownList>
                                                    </div>
                                                     <label class="col-md-2 control-label">
                                                        Bank Slip Number : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:TextBox ID="txtBankSlipNo" runat="server" class="form-control input-width-80 required"></asp:TextBox>                                               
                                                    </div>
                                                </div>

                                                    <div runat="server" class="form-group" id="divOnline" style="display: none" >
                                                    <label class="col-md-2 control-label">
                                                        CardType : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                       <asp:DropDownList ID="drpCardType" runat="server" class="form-control input-width-80 required"
                                                            AutoPostBack="false" >
                                                            <asp:ListItem Value="0">-- Select --</asp:ListItem> 
                                                            <asp:ListItem Value="1">VISA   CARD</asp:ListItem>
                                                            <asp:ListItem Value="2">MASTER CARD</asp:ListItem>
                                                            <asp:ListItem Value="3">CREDIT CARD</asp:ListItem>
                                                            </asp:DropDownList>
                                                    </div>
                                                     <label class="col-md-2 control-label">
                                                        Card Trans RefNo : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:TextBox ID="txtRefNo" runat="server" class="form-control input-width-80 required"></asp:TextBox>                                               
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
