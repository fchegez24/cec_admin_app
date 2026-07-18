<%@ Page Language="VB" %>

<%@ Register Src="~/admin/navtop.ascx" TagPrefix="uc1" TagName="navtop" %>
<%@ Register Src="~/admin/navside.ascx" TagPrefix="uc2" TagName="navside" %>

<script runat="server">
  
    Protected Sub btnChange_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnChange.Click
    
        divAddSuccess.Attributes("Style") = "DISPLAY:none"
        divAddError.Attributes("Style") = "DISPLAY:none"
        divAddInvalid.Attributes("Style") = "DISPLAY:none"
        
        Try
            Dim DAL As New DAL_SYS_Users
      
            divAddSuccess.Attributes("Style") = "DISPLAY:none"
            divAddError.Attributes("Style") = "DISPLAY:none"
            divAddInvalid.Attributes("Style") = "DISPLAY:none"

            'Login User
            Dim _SYS_UsersInfo As New SYS_UsersInfo
            With _SYS_UsersInfo
                .UserPassword = APP_BLL.MD5_Pwd(txtCurrentPassword.Text)
                .UserID = Session("UserID")
                
                Dim dt As DataTable = DAL.SYS_Users_CheckPassword(_SYS_UsersInfo).Tables(0)
                If dt.Rows.Count > 0 Then
                    .UserPassword = APP_BLL.MD5_Pwd(txtPassword.Text)

                    If DAL.SYS_Users_UpdatePassword(_SYS_UsersInfo) = True Then
                        
                        divAddSuccess.Attributes("Style") = "DISPLAY:block"
                        divAddError.Attributes("Style") = "DISPLAY:none"
                        divAddInvalid.Attributes("Style") = "DISPLAY:none"
                         
                    Else
                        divAddSuccess.Attributes("Style") = "DISPLAY:none"
                        divAddError.Attributes("Style") = "DISPLAY:block"
                        divAddInvalid.Attributes("Style") = "DISPLAY:none"
                    End If
                Else
                    'No Data Returned
                    
                    divAddSuccess.Attributes("Style") = "DISPLAY:none"
                    divAddError.Attributes("Style") = "DISPLAY:none"
                    divAddInvalid.Attributes("Style") = "DISPLAY:block"
                     
                End If

            End With
   
        Catch exc As Exception
            'Write Error into log File
            APP_BLL.WriteLog(exc.Message + exc.StackTrace)
        End Try
    End Sub
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            divAddSuccess.Attributes("Style") = "DISPLAY:none"
            divAddError.Attributes("Style") = "DISPLAY:none"
            divAddInvalid.Attributes("Style") = "DISPLAY:none"
        Catch exc As Exception
            'Write Error into log File
            APP_BLL.WriteLog(exc.Message + exc.StackTrace)
        End Try
    End Sub
</script>

<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0, minimum-scale=1.0, maximum-scale=1.0, user-scalable=0" />
    <title>Change Password</title>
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
                            <li class="current">Change Password</li>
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
                                                <i class="icon-reorder"></i>Change Password</h4>
                                            <div class="toolbar no-padding">
                                                <div class="btn-group"><%--
                                                    <span class="btn btn-xs"><i class="icon-list"></i><a href="Departments.aspx">View All</a></span>--%>
                                                    <span class="btn btn-xs widget-collapse"><i class="icon-angle-down"></i></span>
                                                </div>
                                            </div>
                                        </div>
                                        <div class="widget-content">
                                            <div class="alert alert-success fade in" runat="server" id="divAddSuccess" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Success!</strong>
                                                Password successfully changed.
                                            </div>
                                            <div class="alert alert-danger fade in" runat="server" id="divAddError" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Error!</strong> Some
                                                problems were encountered while executing the requested operation.
                                            </div>
                                            <div class="alert alert-danger fade in" runat="server" id="divAddInvalid" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Error!</strong> Invalid
                                                current password.
                                            </div>
                                            <div class="form-horizontal row-border">
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Current Password : <span class="required">*</span></label>
                                                    <div class="col-md-6">
                                                        <asp:TextBox ID="txtCurrentPassword" runat="server" class="form-control input-width-xlarge2 required"
                                                            TextMode="Password" ValidationGroup="Change"></asp:TextBox>
                                                    <asp:RequiredFieldValidator
                                                        runat="server" ControlToValidate="txtCurrentPassword" CssClass="RequiredFieldValidator"
                                                        ErrorMessage="Current Password is required" SetFocusOnError="True" ValidationGroup="Change">Current Password is required</asp:RequiredFieldValidator>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Password : <span class="required">*</span></label>
                                                    <div class="col-md-6">
                                                        <asp:TextBox ID="txtPassword" runat="server" class="form-control input-width-xlarge2 required"
                                                            TextMode="Password" ValidationGroup="Change"></asp:TextBox>
                                                        <asp:RequiredFieldValidator
                                                        runat="server" ControlToValidate="txtPassword" CssClass="RequiredFieldValidator"
                                                        ErrorMessage="Password is required" SetFocusOnError="True" ValidationGroup="Change">Password is required</asp:RequiredFieldValidator>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Confirm Password :<span class="required">*</span></label>
                                                    <div class="col-md-6">
                                                        <asp:TextBox ID="txtConfirmPassword" runat="server" class="form-control input-width-xlarge2 required" TextMode="Password"
                                                                ValidationGroup="Change"></asp:TextBox>
                                                            <asp:RequiredFieldValidator runat="server" ControlToValidate="txtConfirmPassword"
                                                                CssClass="RequiredFieldValidator" ErrorMessage="Confirm Password  is required"
                                                                SetFocusOnError="True" ValidationGroup="Change">Confirm Password  is required</asp:RequiredFieldValidator>
                                                        </div>
                                                </div>
                                                            <asp:CompareValidator ID="CompareValidator1" runat="server" ControlToCompare="txtPassword"
                                                                ControlToValidate="txtConfirmPassword" CssClass="RequiredFieldValidator" ErrorMessage="Password and Confirm Password do NOT match!!"
                                                                 ValidationGroup="Change">Password and Confirm Password do NOT match!!</asp:CompareValidator>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                    </label>
                                                    <div class="col-md-10">
                                                                <asp:Button ID="btnChange" runat="server" class="btn btn-lg btn-primary btn-notification pull-left" Text="Change Password"
                                                                    ValidationGroup="Change"/> <br /> <br /> <br />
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

    <script type="text/javascript">
        function pageLoad() {
            var prm = Sys.WebForms.PageRequestManager.getInstance();
            prm.add_initializeRequest(onEachRequest);
        }
    </script>
</body>
</html>