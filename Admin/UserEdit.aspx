<%@ Page Language="VB" %>

<%@ Register Src="~/admin/navtop.ascx" TagPrefix="uc1" TagName="navtop" %>
<%@ Register Src="~/admin/navside.ascx" TagPrefix="uc2" TagName="navside" %>

<script runat="server">

    Dim DAL As New DAL_SYS_Users


    Protected Sub Clear_All_Fields()
        txtFullname.Text = ""
        txtEmail.Text = ""
        chkActive.Checked = False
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
        Try
            Select Case e.CommandName.ToUpper


                Case "UPDATE"
                    Dim _SYS_UsersInfo As New SYS_UsersInfo
                    With _SYS_UsersInfo
                        .UserID = Session("UpdateID")
                        .RoleID = drpRole.SelectedItem.Value
                        .Fullname = txtFullname.Text
                        .UserEmail = txtEmail.Text.ToLower
                        .Active = chkActive.Checked
                        .CreatedBy = Session("UserID")
                    End With


                    'Update Data
                    If DAL.SYS_Users_Update_Admin(_SYS_UsersInfo) Then
                        Clear_All_Fields()

                        Session("UpdateSuccess") = "True"
                        Response.Redirect("Users.aspx", True)

                        btnUpdate1.Visible = False
                    Else
                        Session("UpdateSuccess") = "False"
                        Response.Redirect("Users.aspx", True)
                    End If


                Case "CLOSE"
                    Response.Redirect("Users.aspx", True)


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

            Dim ds As DataSet = DAL.SYS_Users_Fetch(EditID)
            If ds.Tables(0).Rows.Count > 0 Then
                Clear_All_Fields()
                Dim _SYS_UsersInfo As New SYS_UsersInfo
                With _SYS_UsersInfo

                    .Fullname = ds.Tables(0).Rows(0).Item("Fullname").ToString
                    .UserEmail = ds.Tables(0).Rows(0).Item("UserEmail").ToString
                    .RoleID = ds.Tables(0).Rows(0).Item("RoleID").ToString
                    .Active = ds.Tables(0).Rows(0).Item("Active").ToString


                    txtFullname.Text = .Fullname
                    txtEmail.Text = .UserEmail
                    chkActive.Checked = .Active
                    drpRole.SelectedValue = .RoleID

                End With

            Else
                'No Data Returned
            End If

            btnUpdate1.Visible = True

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)


        End Try

    End Sub



    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            If Not IsPostBack Then
                FetchRoles()
                FetchDetails()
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
    <title>Edit User</title>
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
                            <li class="current">Edit User</li>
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
                                                <i class="icon-reorder"></i>Edit User</h4>
                                            <div class="toolbar no-padding">
                                                <div class="btn-group">
                                                    <span class="btn btn-xs"><i class="icon-chevron-left"></i><a onclick="history.go(-1); return false;"
                                                        href="#">Go Back</a></span> <span class="btn btn-xs widget-collapse"><i class="icon-angle-down">
                                                        </i></span>
                                                </div>
                                            </div>
                                        </div>
                                        <div class="widget-content">
                                            <div class="form-horizontal row-border"><%--
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Role : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:DropDownList ID="drpRole" runat="server" class="form-control input-width-80 required">
                                                            <asp:ListItem Value="0">-- Select --</asp:ListItem>
                                                        </asp:DropDownList><asp:RequiredFieldValidator ID="RequiredFieldValidator1" runat="server"
                                                             InitialValue="0" ErrorMessage="Role is Required" ControlToValidate="drpRole">Role is Required</asp:RequiredFieldValidator>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Company :</label>
                                                    <div class="col-md-4">
                                                        <asp:DropDownList ID="drpCompany" runat="server" class="form-control required input-width-80">
                                                            <asp:ListItem Value="0">-- Select --</asp:ListItem>
                                                        </asp:DropDownList>
                                                    </div>
                                                </div>--%>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Full name : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:TextBox ID="txtFullname" runat="server" class="form-control input-width-80 required"></asp:TextBox><asp:RequiredFieldValidator
                                                            ID="RequiredFieldValidator2" runat="server"  CssClass="RequiredFieldValidator"
                                                            ErrorMessage="Fullname is Required" ControlToValidate="txtFullname">Fullname is Required</asp:RequiredFieldValidator>
                                                    </div> 
                                                    <label class="col-md-2 control-label">
                                                        Email : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:TextBox ID="txtEmail" runat="server" class="form-control input-width-80 required"></asp:TextBox>
                                                        <asp:RequiredFieldValidator ID="RequiredFieldValidator4" runat="server" 
                                                            CssClass="RequiredFieldValidator" ErrorMessage="Email is Required" ControlToValidate="txtEmail">Email is Required</asp:RequiredFieldValidator>
                                                        <asp:RegularExpressionValidator ID="RegularExpressionValidator1" runat="server" CssClass="RequiredFieldValidator"
                                                            ErrorMessage="Invalid Email." ControlToValidate="txtEmail" ValidationExpression="\w+([-+.']\w+)*@\w+([-.]\w+)*\.\w+([-.]\w+)*">Invalid Email</asp:RegularExpressionValidator>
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
                                                        Active :</label>
                                                    <div class="col-md-4">
                                                        <asp:CheckBox ID="chkActive" runat="server" />
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                    </label>
                                                    <div class="col-md-10">
                                                        <asp:Button ID="btnUpdate1" runat="server" class="btn btn-lg btn-primary btn-notification pull-left"
                                                            CommandName="UPDATE" OnCommand="Button_Command" Text="UPDATE"></asp:Button>
                                                        <br />
                                                        <br />
                                                        <br />
                                                        <asp:UpdateProgress ID="UpdateProgress1" runat="server" DisplayAfter="3" AssociatedUpdatePanelID="UpdatePanel1">
                                                            <ProgressTemplate>
                                                                <img src="../App_Images/Update.gif" />
                                                                <asp:Label ID="Label1" runat="server" ForeColor="Red" Text="Please wait..."></asp:Label>
                                                            </ProgressTemplate>
                                                        </asp:UpdateProgress>
                                                        <ajaxToolkit:ConfirmButtonExtender ID="ConfirmButtonExtender2" runat="server" TargetControlID="btnUpdate1"
                                                            ConfirmOnFormSubmit="True" ConfirmText="Are you sure you want to update this record?">
                                                        </ajaxToolkit:ConfirmButtonExtender>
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
