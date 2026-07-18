<%@ Page Language="VB" %>

<script runat="server">

    Dim DAL As New DAL_SYS_Users
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs)
        Try

            If Not IsPostBack Then
                ClearFields()
            End If

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
    End Sub

    Protected Sub ClearFields()
        txtEmail.Text = String.Empty
        txtPassword.Text = String.Empty
    End Sub

    Protected Sub btnAdd_Click(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            lblInfo.Text = ""
            lblInfo.CssClass = ""

            'Login User
            Dim _SYS_UsersInfo As New SYS_UsersInfo
            With _SYS_UsersInfo

                .UserPassword = APP_BLL.MD5_Pwd(txtPassword.Text)
                .UserEmail = txtEmail.Text

                Dim ds As DataSet = DAL.SYS_Users_Login(_SYS_UsersInfo)
                Dim dt As DataTable = ds.Tables(0)
                'Dim dt1 As DataTable = ds.Tables(1)
                If dt.Rows.Count > 0 Then

                    If dt.Rows(0).Item("Active").ToString = "False" Then
                        'Active is zero
                        lblInfo.Visible = True
                        lblInfo.Text = " <img src=App_Images/exclamation-red.png style=vertical-align:middle /> <b>" & "User account deactivated." & "</b>"
                        lblInfo.CssClass = "notification note-error"

                    ElseIf dt.Rows(0).Item("Active").ToString = "True" Then

                        Session("UserEmail") = txtEmail.Text
                        Session("UserID") = dt.Rows(0).Item("UserID").ToString

                        Dim PasswordReset As String = dt.Rows(0).Item("PasswordReset").ToString
                        If PasswordReset = "1" Or PasswordReset.ToUpper = "TRUE" Then
                            Response.Redirect("ResetPassword.aspx", True)
                            Exit Sub
                        End If

                        Session("RoleName") = dt.Rows(0).Item("RoleName").ToString
                        Session("RoleID") = dt.Rows(0).Item("RoleID").ToString
                        Session("Fullname") = dt.Rows(0).Item("Fullname").ToString
                        Session("UserEmail") = dt.Rows(0).Item("UserEmail").ToString
                        Session("Active") = dt.Rows(0).Item("Active").ToString

                        Response.Redirect("~/admin/default.aspx")
                    End If


                Else
                    'No Data Returned
                    lblInfo.Visible = True
                    lblInfo.Text = " <img src=App_Images/exclamation-red.png style=vertical-align:middle /> <b>" & "Invalid login." & "</b>"
                    lblInfo.CssClass = "notification note-error"
                End If

            End With

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
    End Sub

</script>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head id="Head1" runat="server">
    <meta http-equiv="Content-Type" content="text/html; charset=UTF-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1.0, minimum-scale=1.0, maximum-scale=1.0, user-scalable=0" />
    <title>Login</title>
    <!--=== CSS ===-->
    <!-- Bootstrap -->
    <link href="bootstrap/css/bootstrap.min.css" rel="stylesheet" type="text/css" />
    <!-- Theme -->
    <link href="assets/css/main.css" rel="stylesheet" type="text/css" />
    <link href="assets/css/plugins.css" rel="stylesheet" type="text/css" />
    <link href="assets/css/responsive.css" rel="stylesheet" type="text/css" />
    <link href="assets/css/icons.css" rel="stylesheet" type="text/css" />
    <!-- Login -->
    <link href="assets/css/login.css" rel="stylesheet" type="text/css" />
    <link rel="stylesheet" href="assets/css/fontawesome/font-awesome.min.css">
    <!--[if IE 7]>
		<link rel="stylesheet" href="assets/css/fontawesome/font-awesome-ie7.min.css">
	<![endif]-->
    <!--[if IE 8]>
		<link href="assets/css/ie8.css" rel="stylesheet" type="text/css" />
	<![endif]-->
    <link href='http://fonts.googleapis.com/css?family=Open+Sans:400,600,700' rel='stylesheet'
        type='text/css'>
    <!--=== JavaScript ===-->

    <script type="text/javascript" src="assets/js/libs/jquery-1.10.2.min.js"></script>

    <script type="text/javascript" src="bootstrap/js/bootstrap.min.js"></script>

    <script type="text/javascript" src="assets/js/libs/lodash.compat.min.js"></script>

    <!-- HTML5 shim, for IE6-8 support of HTML5 elements -->
    <!--[if lt IE 9]>
		<script src="assets/js/libs/html5shiv.js"></script>
	<![endif]-->
    <!-- Beautiful Checkboxes -->

    <script type="text/javascript" src="plugins/uniform/jquery.uniform.min.js"></script>

    <!-- Form Validation -->

    <script type="text/javascript" src="plugins/validation/jquery.validate.min.js"></script>

    <!-- Slim Progress Bars -->

    <script type="text/javascript" src="plugins/nprogress/nprogress.js"></script>

    <!-- App -->

    <script type="text/javascript" src="assets/js/login.js"></script>

    <script>
	$(document).ready(function(){
		"use strict";

		Login.init(); // Init login JavaScript
	});
	</script>

</head>
<body class="login">
    <form id="form1" runat="server">
        <!-- Logo -->
        <div class="logo">
            <strong>cec admin</strong>
        </div>
        <!-- /Logo -->
        <!-- Login Box -->
        <div class="box">
            <div class="content">
                <!-- Login Formular -->
                 <!-- Title -->
                    <h3 class="form-title">
                        Sign In to your Account</h3>
                    <!-- Input Fields -->
                    <div class="form-group">
                        <div class="input-icon">
                            <i class="icon-user"></i>
                            <asp:TextBox ID="txtEmail" CssClass="form-control" placeholder="Email Address" runat="server"></asp:TextBox><asp:RequiredFieldValidator
                                ID="RequiredFieldValidator2" runat="server" ControlToValidate="txtEmail" ErrorMessage="Please enter your email"
                                Font-Bold="True"></asp:RequiredFieldValidator><asp:RegularExpressionValidator ID="RegularExpressionValidator1" runat="server" ControlToValidate="txtEmail"
                            ErrorMessage="Invalid Email" Font-Bold="True" ValidationExpression="\w+([-+.']\w+)*@\w+([-.]\w+)*\.\w+([-.]\w+)*">Invalid Email</asp:RegularExpressionValidator>
                        </div>
                    </div>
                    <div class="form-group">
                        <div class="input-icon">
                            <i class="icon-lock"></i>
                            <asp:TextBox ID="txtPassword" CssClass="form-control" runat="server" placeholder="Password"
                                TextMode="Password"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator1"
                                    runat="server" ControlToValidate="txtPassword" ErrorMessage="Please enter your password"
                                    Font-Bold="True"></asp:RequiredFieldValidator>
                        </div>
                    </div>
                    <!-- /Input Fields -->
                    <!-- Form Actions -->
                    <div class="form-actions">
                        <asp:Button ID="btnAdd" runat="server" Text="Sign In" CssClass="submit btn btn-primary pull-right"
                            OnClick="btnAdd_Click" />
                        <asp:Label ID="lblInfo" runat="server"></asp:Label>
                    </div>
                <!-- /Login Formular -->
            </div>
            <!-- /.content -->
            <!-- Forgot Password Form -->
            <%--<div class="inner-box">
                <div class="content">
                    <!-- Link as Toggle Button -->
                    <a href="SignUp.aspx" class="forgot-password-link-">Employer Signup</a>
                </div>
                <!-- /.content -->
            </div>--%>
            <div class="inner-box">
                <div class="content">
                    <!-- Link as Toggle Button -->
                    <a href="forgotpassword.aspx" class="forgot-password-link-">Forgot Password?</a>
                </div>
                <!-- /.content -->
            </div>
            <!-- /Forgot Password Form -->
        </div>
        <!-- /Login Box -->
    </form>
</body>
</html>
