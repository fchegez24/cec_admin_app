<%@ Page Language="VB" %>

<%@ Register Src="~/admin/navtop.ascx" TagPrefix="uc1" TagName="navtop" %>
<%@ Register Src="~/admin/navside.ascx" TagPrefix="uc2" TagName="navside" %>

<script runat="server">

    Dim DAL As New DAL_SYS_Users

    Protected Sub Clear_All_Fields()
        txtFullname.Text = ""
        txtEmail.Text = ""
        chkActive.Checked = False
        drpRole.SelectedValue = 0
    End Sub

    Public Sub FetchRoles()

        Dim DAL_SYS As New DAL_SYS_Roles
        Try

            Dim Li As ListItem
            Li = New ListItem
            Li.Value = "0"
            Li.Text = "-- Select --"
            drpRole.AppendDataBoundItems = True
            drpRole.Items.Clear()
            drpRole.Items.Add(Li)

            Dim ADM_States As New DAL_ADM_States
            Dim ds As DataSet = DAL_SYS.SYS_Roles_Fetch(0)
            If Not ds Is Nothing And ds.Tables(0).Rows.Count > 0 Then

                Dim dataView As DataView = ds.Tables(0).DefaultView
                dataView.RowFilter = "RoleActive=1"
                With drpRole
                    .DataSource = dataView ''ds.Tables(0)
                    .DataTextField = "RoleName"
                    .DataValueField = "RoleID"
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
        divAddError.Attributes("Style") = "DISPLAY:none"

        Try
            Select Case e.CommandName.ToUpper


                Case "SAVE"
                    Dim dt As DataTable = DAL.SYS_Users_CheckIfExists(txtEmail.Text).Tables(0)
                    If dt.Rows.Count > 0 Then
                        'exists    
                        If dt.Rows(0).Item("UserEmail").ToString = txtEmail.Text Then
                            lblInfo.Text = "The email <b>(" & txtEmail.Text & ")</b> is already in use by another user."

                            divAddSuccess.Attributes("Style") = "DISPLAY:none"
                            divAddError.Attributes("Style") = "DISPLAY:none"
                            divInUse.Attributes("Style") = "DISPLAY:block"
                            Exit Sub
                        End If

                        Exit Sub
                    Else
                        'does not exist, proceed to save
                    End If
                    Dim UserPassword As String = APP_BLL.RandomPassword()
                    Dim _SYS_UsersInfo As New SYS_UsersInfo
                    With _SYS_UsersInfo
                        .RoleID = drpRole.SelectedItem.Value
                        .Fullname = txtFullname.Text
                        .UserPassword = APP_BLL.MD5_Pwd(UserPassword)
                        .UserEmail = txtEmail.Text.ToLower
                        .Active = chkActive.Checked
                        .CreatedBy = Session("UserID")
                    End With


                    'Add/Insert Data
                    If DAL.SYS_Users_Insert_Admin(_SYS_UsersInfo) Then
                        divAddSuccess.Attributes("Style") = "DISPLAY:block"
                        divAddError.Attributes("Style") = "DISPLAY:none"
                        divInUse.Attributes("Style") = "DISPLAY:none"

                        APP_BLL.SendEmail_NewUser(_SYS_UsersInfo.UserEmail, _SYS_UsersInfo.Fullname, UserPassword)
                        Clear_All_Fields()

                    Else
                        divAddSuccess.Attributes("Style") = "DISPLAY:none"
                        divAddError.Attributes("Style") = "DISPLAY:block"
                        divInUse.Attributes("Style") = "DISPLAY:none"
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
                divAddSuccess.Attributes("Style") = "DISPLAY:none"
                divAddError.Attributes("Style") = "DISPLAY:none"
                divInUse.Attributes("Style") = "DISPLAY:none"
                FetchRoles()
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
    <title>Add User</title>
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
                            <li class="current">Add User</li>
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
                                                <i class="icon-reorder"></i>Add User</h4>
                                            <div class="toolbar no-padding">
                                                <div class="btn-group">
                                                    <span class="btn btn-xs"><i class="icon-list"></i><a href="Users.aspx">View All</a></span>
                                                    <span class="btn btn-xs widget-collapse"><i class="icon-angle-down"></i></span>
                                                </div>
                                            </div>
                                        </div>
                                        <div class="widget-content">
                                            <div class="alert alert-success fade in" runat="server" id="divAddSuccess" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Success!</strong>
                                                Record successfully added.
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
                                                <%--
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Role : <span class="required">*</span></label>
                                                        <div class="col-md-4">
                                                            <asp:DropDownList ID="drpRole" runat="server" class="form-control input-width-80 required">
                                                                <asp:ListItem Value="0">-- Select --</asp:ListItem>
                                                            </asp:DropDownList>
                                                            <asp:RequiredFieldValidator ID="RequiredFieldValidator1" runat="server"  InitialValue="0" ErrorMessage="Role is Required"
                                                                ControlToValidate="drpRole">Role is Required</asp:RequiredFieldValidator>
                                                        </div>
                                                    <label class="col-md-2 control-label">
                                                        Company :</label>
                                                        <div class="col-md-4">
                                                            <asp:DropDownList ID="drpCompany" runat="server" class="form-control required input-width-80">
                                                                <asp:ListItem Value="0">-- Select --</asp:ListItem>
                                                            </asp:DropDownList>
                                                        </div>
                                                </div>
                                                    --%>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Full name : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:TextBox ID="txtFullname" runat="server" class="form-control input-width-80 required"></asp:TextBox>
                                                        <asp:RequiredFieldValidator ID="RequiredFieldValidator2" runat="server"  CssClass="RequiredFieldValidator"
                                                            ErrorMessage="Fullname is Required" ControlToValidate="txtFullname">Fullname is Required</asp:RequiredFieldValidator>
                                                    </div> 
                                                    <label class="col-md-2 control-label">
                                                        Email : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:TextBox ID="txtEmail" runat="server" class="form-control input-width-80 required"></asp:TextBox>
                                                        <asp:RequiredFieldValidator ID="RequiredFieldValidator4" runat="server"  CssClass="RequiredFieldValidator"
                                                            ErrorMessage="Email is Required" ControlToValidate="txtEmail">Email is Required</asp:RequiredFieldValidator><asp:RegularExpressionValidator ID="RegularExpressionValidator1"
                                                                runat="server" CssClass="RequiredFieldValidator" ErrorMessage="Invalid Email."
                                                                ControlToValidate="txtEmail" ValidationExpression="\w+([-+.']\w+)*@\w+([-.]\w+)*\.\w+([-.]\w+)*">Invalid Email</asp:RegularExpressionValidator>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                     <label class="col-md-2 control-label">
                                                        Role : <span class="required">*</span></label>
                                                        <div class="col-md-4">
                                                            <asp:DropDownList ID="drpRole" runat="server" class="form-control input-width-80 required">
                                                                <asp:ListItem Value="0">-- Select --</asp:ListItem>
                                                            </asp:DropDownList>
                                                            <asp:RequiredFieldValidator ID="RequiredFieldValidator1" runat="server"  InitialValue="0" ErrorMessage="Role is Required"
                                                                ControlToValidate="drpRole">Role is Required</asp:RequiredFieldValidator>
                                                        </div>
                                                        <label class="col-md-2 control-label">
                                                            Active? :</label>
                                                        <div class="col-md-4">
                                                            <asp:CheckBox ID="chkActive" runat="server"></asp:CheckBox>
                                                        </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                    </label>
                                                    <div class="col-md-10">
                                                        <asp:Button ID="btnSave1" runat="server" class="btn btn-lg btn-primary btn-notification pull-left"
                                                            Text="SAVE" CommandName="SAVE" OnCommand="Button_Command"></asp:Button>
                                                        <br />
                                                        <br />
                                                        <br />
                                                        <asp:UpdateProgress ID="UpdateProgress1" runat="server" AssociatedUpdatePanelID="UpdatePanel1"
                                                            DisplayAfter="5">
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
