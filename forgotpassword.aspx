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
        txtEmail.Text = "" 
    End Sub

    Protected Sub btnForgotPassword_Click(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            lblInfo.Text = ""
            lblInfo.CssClass = ""
            Dim EmailAddress As String = txtEmail.Text
            
            'Get Password 
            Dim dt As DataTable = DAL.SYS_Users_ForgotPassword(EmailAddress).Tables(0)
            If dt.Rows.Count > 0 Then
                'email found
                Dim Fullname As String = dt.Rows(0).Item("Fullname").ToString
                Dim UserPassword As String = APP_BLL.RandomPassword()
                Dim HashedPassword = APP_BLL.MD5_Pwd(UserPassword)
                
                'update hashed pwd                
                If DAL.SYS_Users_NewPassword(txtEmail.Text, HashedPassword) Then
                    
                        
                Else
                    lblInfo.Text = APP_BLL.ErrorMessage("Some problems were encountered while executing the requested operation.", "error")
                    lblInfo.CssClass = "notification note-error"
                End If
                 
                APP_BLL.SendEmail_ForgotPassword(EmailAddress, Fullname, UserPassword)
                lblInfo.Text = " <img src=App_Images/tick.png style=vertical-align:middle /> <b>" & "Password successfully emailed." & "</b>"
                lblInfo.CssClass = "notification note-success"
            Else
                'email not found
                lblInfo.Visible = True
                lblInfo.Text = " <img src=App_Images/exclamation-red.png style=vertical-align:middle /> <b>" & "Email not found." & "</b>"
                lblInfo.CssClass = "notification note-error"
            End If

              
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
    <title>Forgot Password</title>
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
                    Forgot Password</h3>
                <!-- Input Fields -->
                <div class="form-group">
                    <div class="input-icon">
                        <i class="icon-envelope"></i>
                        <asp:TextBox ID="txtEmail" runat="server" CssClass="form-control" placeholder="Email"></asp:TextBox>
                        <asp:RequiredFieldValidator ID="RequiredFieldValidator2" runat="server" ControlToValidate="txtEmail"
                            ErrorMessage="Please enter your email" Font-Bold="True">Please enter your email</asp:RequiredFieldValidator>
                        <asp:RegularExpressionValidator ID="RegularExpressionValidator1" runat="server" ControlToValidate="txtEmail"
                            ErrorMessage="Invalid Email" Font-Bold="True" ValidationExpression="\w+([-+.']\w+)*@\w+([-.]\w+)*\.\w+([-.]\w+)*">Invalid Email</asp:RegularExpressionValidator>
                        <br />
                        <asp:Label ID="lblInfo" runat="server"></asp:Label>
                    </div>
                </div>
                <!-- /Input Fields -->
                <!-- Form Actions -->
                <div class="form-actions">
                    <asp:Button ID="btnForgotPassword" runat="server" Text="Reset Password" CssClass="submit btn btn-primary pull-right"
                        OnClick="btnForgotPassword_Click" />
                </div>
                <!-- /Login Formular -->
            </div>
            <!-- /.content -->
            <!-- Forgot Password Form -->
            <div class="inner-box">
                <div class="content">
                    <!-- Link as Toggle Button -->
                    <a href="default.aspx" class="forgot-password-link-">&larr; Back to Login</a>
                </div>
                <!-- /.content -->
            </div>
            <!-- /Forgot Password Form -->
        </div>
        <!-- /Login Box -->
    </form>
</body>
</html>
