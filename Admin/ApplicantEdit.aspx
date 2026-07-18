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

    Protected Sub LoadControls()
        FetchStates()
        FetchDetails()
    End Sub



    Protected Sub Clear_All_Fields()
        drpState.SelectedIndex = 0
        txtApplicantName.Text = ""
        txtApplicantEmail.Text = ""
        txtApplicantPhone.Text = ""
        drpStatus.SelectedIndex = 0
    End Sub

    Protected Sub Button_Command(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.CommandEventArgs)

        divAddSuccess.Attributes("Style") = "DISPLAY:none"
        divAddUpdate.Attributes("Style") = "DISPLAY:none"
        divAddError.Attributes("Style") = "DISPLAY:none"
        Dim AplicantID As Integer = Session("AplicantID")


        Try
            Select Case e.CommandName.ToUpper


                Case "UPDATE"
                    Dim _ADM_ApplicantInfo As New ADM_ApplicantInfo
                    With _ADM_ApplicantInfo
                        .ApplicantName = Trim(txtApplicantName.Text)
                        .ApplicantEmail = Trim(txtApplicantEmail.Text)
                        .ApplicantPhone = Trim(txtApplicantPhone.Text)
                        .ApplicantDescription = ""
                        .ApplicantState = drpState.SelectedValue
                        .ApplicantID = AplicantID
                        .ACreatedBy = Session("UserID")
                        .ADateCreated = Now.Date
                        .ApplicationStatus = drpStatus.SelectedValue
                    End With

                    'Update Data
                    If DAL.ADM_MerchantsApplicant_Update(_ADM_ApplicantInfo) Then
                        Clear_All_Fields()

                        btnUpdate1.Visible = False

                        Session("UpdateSuccess") = "True"
                        Response.Redirect("Applicants.aspx", True)
                    Else

                        Session("UpdateSuccess") = "False"
                        Response.Redirect("Applicants.aspx", True)
                    End If

                Case "CLOSE"

                    Response.Redirect("Applicants.aspx", True)

                Case Else

            End Select
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)


        End Try

    End Sub

    Protected Sub Enroll()
        Dim dt As DataTable = DAL.ADM_Merchants_CheckIfEnrolled(txtApplicantEmail.Text).Tables(0)
        Dim AplicantID As Integer = Session("AplicantID")
        If dt.Rows.Count > 0 Then
            'exists 

            If dt.Rows(0).Item("MerchantEmail").ToString = txtApplicantEmail.Text Then
                lblInfo.Text = "The Merchant Email <b>(" & txtApplicantEmail.Text & ")</b> is already in use."

                divAddSuccess.Attributes("Style") = "DISPLAY:none"
                divAddError.Attributes("Style") = "DISPLAY:none"
                divInUse.Attributes("Style") = "DISPLAY:block"
                Exit Sub
            End If


            Exit Sub
        Else
            'does not exist, proceed to save
        End If

        Dim _ADM_ApplicantInfo As New ADM_ApplicantInfo
        With _ADM_ApplicantInfo
            .ApplicantName = Trim(txtApplicantName.Text)
            .ApplicantEmail = Trim(txtApplicantEmail.Text)
            .ApplicantPhone = Trim(txtApplicantPhone.Text)
            .ApplicantDescription = ""
            .ApplicantState = drpState.SelectedValue
            .ApplicantID = AplicantID
            .ACreatedBy = Session("UserID")
            .ADateCreated = Now.Date
            .ApplicationStatus = 4
        End With

        'Update Data




        Dim UserPassword As String = APP_BLL.RandomPassword()
        Dim _ADM_MerchantsInfo As New ADM_MerchantsInfo
        With _ADM_MerchantsInfo
            .StateID = drpState.SelectedValue
            .MerchantName = txtApplicantName.Text
            .MerchantEmail = txtApplicantEmail.Text
            .MerchantPhone = txtApplicantPhone.Text
            .MerchantComm = 0
            .IndSuper = 1
            .ParentMerchantId = 0
            .MerchantBalance = 0
            .Password = APP_BLL.MD5_Pwd(UserPassword)
            .MerchantActive = 1
            .CreatedBy = Session("UserID")
        End With


        'Add/Insert Data
        If DAL.ADM_Merchants_Insert(_ADM_MerchantsInfo) Then
            divAddSuccess.Attributes("Style") = "DISPLAY:block"
            divAddUpdate.Attributes("Style") = "DISPLAY:none"
            divAddError.Attributes("Style") = "DISPLAY:none"
            DAL.ADM_MerchantsApplicant_Update(_ADM_ApplicantInfo)
            APP_BLL.SendEmail_MerchantAdd(txtApplicantName.Text, txtApplicantEmail.Text, UserPassword)
            Response.Redirect("Applicants.aspx", True)
            Clear_All_Fields()

        Else
            divAddSuccess.Attributes("Style") = "DISPLAY:none"
            divAddUpdate.Attributes("Style") = "DISPLAY:none"
            divAddError.Attributes("Style") = "DISPLAY:block"
        End If
    End Sub

    Protected Sub FetchDetails()

        Try

            Dim AplicantID As Integer = Request.QueryString("id")
            Session("AplicantID") = AplicantID

            btnUpdate1.Visible = True

            Dim dt As DataTable = DAL.ADM_Merchants_Applicant_Fetch(AplicantID).Tables(0)
            If dt.Rows.Count > 0 Then
                Clear_All_Fields()
                Dim _ADM_ApplicantInfo As New ADM_ApplicantInfo
                With _ADM_ApplicantInfo

                    .ApplicantState = dt.Rows(0).Item("StateID").ToString
                    .ApplicantName = dt.Rows(0).Item("AplicantName").ToString
                    .ApplicantEmail = dt.Rows(0).Item("AplicantEmail").ToString
                    .ApplicantPhone = dt.Rows(0).Item("AplicantPhone").ToString
                    .ApplicantDescription = " "
                    .ApplicantID = dt.Rows(0).Item("AplicantID").ToString

                    drpState.SelectedValue = .ApplicantState
                    txtApplicantName.Text = .ApplicantName
                    txtApplicantEmail.Text = .ApplicantEmail
                    txtApplicantPhone.Text = .ApplicantPhone

                End With

            Else
                'No Data Returned
            End If

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)


        End Try

    End Sub

    Protected Sub drpStatus_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs)
        Try

            If drpStatus.SelectedValue = 4 Then
                Enroll()
            End If

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
    End Sub

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            If Not IsPostBack Then
                LoadControls()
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
                            <li class="current">Update Merchant Application State</li>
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
                                                <i class="icon-reorder"></i>Edit Application State</h4>
                                            <div class="toolbar no-padding">
                                                <div class="btn-group">
                                                    <span class="btn btn-xs"><i class="icon-list"></i><a href="Applicants.aspx">View All</a></span>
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
                                                        Applicant Name : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:TextBox ID="txtApplicantName" runat="server" class="form-control input-width-80 required"></asp:TextBox><asp:RequiredFieldValidator
                                                            ID="RequiredFieldValidator2" runat="server" CssClass="RequiredFieldValidator"
                                                            ControlToValidate="txtApplicantName" ErrorMessage="Applicant Name is Required">Applicant Name is Required</asp:RequiredFieldValidator>
                                                    </div> 
                                                    <label class="col-md-2 control-label">
                                                        Applicant Email : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:TextBox ID="txtApplicantEmail" runat="server" class="form-control input-width-80 required"></asp:TextBox>
                                                        <asp:RequiredFieldValidator ID="RequiredFieldValidator7" runat="server" CssClass="RequiredFieldValidator"
                                                            ControlToValidate="txtApplicantEmail" ErrorMessage="Merchant Email is Required">Applicant Email is Required</asp:RequiredFieldValidator>
                                                        <asp:RegularExpressionValidator ID="RegularExpressionValidator2" runat="server" CssClass="RequiredFieldValidator"
                                                            ErrorMessage="Invalid Email." ControlToValidate="txtApplicantEmail" ValidationExpression="\w+([-+.']\w+)*@\w+([-.]\w+)*\.\w+([-.]\w+)*">Invalid Email</asp:RegularExpressionValidator>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Applicant Phone : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:TextBox ID="txtApplicantPhone" runat="server" class="form-control input-width-80 required"></asp:TextBox><asp:RequiredFieldValidator
                                                            ID="RequiredFieldValidator6" runat="server" CssClass="RequiredFieldValidator"
                                                            ControlToValidate="txtApplicantPhone" ErrorMessage="Applicant Phone is Required">Applicant Phone is Required</asp:RequiredFieldValidator>
                                                        <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender1" runat="server"
                                                            ValidChars="1234567890" FilterType="Custom" TargetControlID="txtApplicantPhone">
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
                                                        State : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:DropDownList ID="drpStatus" runat="server"  AutoPostBack="True" OnSelectedIndexChanged="drpStatus_SelectedIndexChanged" class="form-control input-width-80 required">
                                                             <asp:ListItem Value="-1">--Select Status--</asp:ListItem>
                                                            <asp:ListItem Value="0">Active Pending</asp:ListItem>
                                                            <asp:ListItem Value="1">Contacted Successfuly </asp:ListItem>                                                         
                                                            <asp:ListItem Value="2">Contacted Not Reachable </asp:ListItem>
                                                            <asp:ListItem Value="3">Rejected</asp:ListItem>
                                                            <asp:ListItem Value="4">Enroll</asp:ListItem>
                                                        </asp:DropDownList><asp:RequiredFieldValidator ID="RequiredFieldValidator3" runat="server"
                                                            CssClass="RequiredFieldValidator" ControlToValidate="drpStatus" ErrorMessage="drpStatus is Required"
                                                            InitialValue="-1">Status change is Required</asp:RequiredFieldValidator>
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
