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
        txtCurrentPassword.Text = ""
        txtPassword.Text = ""
        txtConfirmPassword.Text = ""
    End Sub

    Protected Sub btnChangePassword_Click(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            lblInfo.Text = ""
            lblInfo.CssClass = ""
             
            'Login User
            Dim _SYS_UsersInfo As New SYS_UsersInfo
            With _SYS_UsersInfo
                .UserPassword = APP_BLL.MD5_Pwd(txtCurrentPassword.Text)
                .UserID = Session("UserID")
                
                Dim dt As DataTable = DAL.SYS_Users_CheckPassword(_SYS_UsersInfo).Tables(0)
                If dt.Rows.Count > 0 Then
                    .UserPassword = APP_BLL.MD5_Pwd(txtPassword.Text)
                    Session("ResetPassword") = APP_BLL.MD5_Pwd(txtPassword.Text)

                    If DAL.SYS_Users_UpdatePassword(_SYS_UsersInfo) = True Then
                        lblInfo.Text = " <img src=App_Images/tick.png style=vertical-align:middle /> <b>" & "Password successfully changed. Please proceed to login." & "</b>"
                        lblInfo.CssClass = "notification note-success"
                        
                        Auto_Login(Session("UserEmail"), Session("ResetPassword"))
                        
                    Else
                        
                        lblInfo.Text = " <img src=App_Images/exclamation-red.png style=vertical-align:middle /> <b>" & "Some problems were encountered while executing the requested operation." & "</b>"
                        lblInfo.CssClass = "notification note-error"
                    End If
                Else
                    'No Data Returned
                    lblInfo.Text = " <img src=App_Images/exclamation-red.png style=vertical-align:middle /> <b>" & "Invalid current password." & "</b>"
                    lblInfo.CssClass = "notification note-error"
                End If

            End With
   
            
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
 
    End Sub
 
    
    Protected Sub Auto_Login(ByVal LoginEmail As String, ByVal LoginPassword As String)
        Try
            lblInfo.Text = ""
            lblInfo.CssClass = ""
            
            'Login User
            Dim _SYS_UsersInfo As New SYS_UsersInfo
            With _SYS_UsersInfo
                .UserPassword = LoginPassword
                .UserEmail = LoginEmail
 
                Dim dt As DataTable = DAL.SYS_Users_Login(_SYS_UsersInfo).Tables(0)
                If dt.Rows.Count > 0 Then
                    
                    If dt.Rows(0).Item("Active").ToString = "False" Then
                        'Active is zero
                        lblInfo.Visible = True
                        lblInfo.Text = " <img src=App_Images/exclamation-red.png style=vertical-align:middle /> <b>" & "User account deactivated." & "</b>"
                        lblInfo.CssClass = "notification note-error"
                        
                    ElseIf dt.Rows(0).Item("PFAActive").ToString = "False" Then
                        'Active is zero
                        lblInfo.Visible = True
                        lblInfo.Text = " <img src=App_Images/exclamation-red.png style=vertical-align:middle /> <b>" & "PFA deactivated." & "</b>"
                        lblInfo.CssClass = "notification note-error"
                        
                    ElseIf dt.Rows(0).Item("PFCActive").ToString = "False" Then
                        'Active is zero
                        lblInfo.Visible = True
                        lblInfo.Text = " <img src=App_Images/exclamation-red.png style=vertical-align:middle /> <b>" & "PFC deactivated." & "</b>"
                        lblInfo.CssClass = "notification note-error"
                        
                    ElseIf dt.Rows(0).Item("EmployerActive").ToString = "False" Then
                        'Active is zero
                        lblInfo.Visible = True
                        lblInfo.Text = " <img src=App_Images/exclamation-red.png style=vertical-align:middle /> <b>" & "Employer deactivated." & "</b>"
                        lblInfo.CssClass = "notification note-error"
                         
                    ElseIf dt.Rows(0).Item("Active").ToString = "True" Then
                        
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
                               
                        
                        Session("PFAID") = dt.Rows(0).Item("PFAID").ToString
                        Session("PFAName") = dt.Rows(0).Item("PFAName").ToString
                        Session("PFACode") = dt.Rows(0).Item("PFACode").ToString
                        
                        Session("PFCID") = dt.Rows(0).Item("PFCID").ToString
                        Session("PFCName") = dt.Rows(0).Item("PFCName").ToString
                        
                        Session("EmployerID") = dt.Rows(0).Item("EmployerID").ToString
                        Session("EmployerName") = dt.Rows(0).Item("EmployerName").ToString
                        Session("EmployerEmail") = dt.Rows(0).Item("EmployerEmail").ToString
  
                        Session("EmployerPFAID") = dt.Rows(0).Item("EmployerPFAID").ToString
                        
                        Session("MandateGenerated") = dt.Rows(0).Item("MandateGenerated").ToString
                        Session("MandateActivated") = dt.Rows(0).Item("MandateActivated").ToString
                        Dim MandateGenerated As String = dt.Rows(0).Item("MandateGenerated").ToString
                        Dim MandateActivated As String = dt.Rows(0).Item("MandateActivated").ToString
                          
                        If MandateGenerated = "0" Or MandateGenerated.ToUpper = "FALSE" Then
                    
                            Session("AdjustMandateLabel") = "Generate Mandate"
                     
                        ElseIf MandateActivated = "0" Or MandateActivated.ToUpper = "FALSE" Then
                     
                            Session("AdjustMandateLabel") = "Adjust Mandate"
                     
                        End If
                        
                        
                        Dim PFAID As String = dt.Rows(0).Item("PFAID").ToString
                        Dim PFCID As String = dt.Rows(0).Item("PFCID").ToString
                        Dim EmployerID As String = dt.Rows(0).Item("EmployerID").ToString
                        
                        If PFAID <> "" And PFAID <> "0" Then
                            Response.Redirect("~/PFA/default.aspx")
                            
                        ElseIf PFCID <> "" And PFCID <> "0" Then
                            Response.Redirect("~/PFC/default.aspx")
                       
                        ElseIf EmployerID <> "" And EmployerID <> "0" Then
                            
                            Session("PFAID") = Session("EmployerPFAID")
                            Response.Redirect("~/Employer/default.aspx")
                        
                        ElseIf Session("RoleID") = "1" Then
                      
                            Response.Redirect("~/admin/default.aspx")
                        
                        ElseIf Session("RoleID") = "2" Then
                      
                            Response.Redirect("~/pencom/default.aspx")
                        End If
                        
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
    <title>Change Password</title>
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
                        Change Password</h3>
                    <!-- Input Fields -->
                    <div class="form-group">
                        <div class="input-icon">
                            <i class="icon-lock"></i>
                            <asp:TextBox ID="txtCurrentPassword" runat="server" CssClass="form-control" TextMode="Password" placeholder="Current Password"></asp:TextBox>
                            <asp:RequiredFieldValidator ID="RequiredFieldValidator4" runat="server" ControlToValidate="txtCurrentPassword"
                            ErrorMessage="Please enter your current password." Font-Bold="True">Please enter your current password.</asp:RequiredFieldValidator>
                        </div>
                    </div>
                    <div class="form-group">
                        <div class="input-icon">
                            <i class="icon-lock"></i>
                            <asp:TextBox ID="txtPassword" runat="server" CssClass="form-control" TextMode="Password" placeholder="New Password"></asp:TextBox>
                            <asp:RequiredFieldValidator ID="RequiredFieldValidator5" runat="server" ControlToValidate="txtPassword"
                            ErrorMessage="Please enter your new password." Font-Bold="True">Please enter your new password.</asp:RequiredFieldValidator>
                        </div>
                    </div>
                    <div class="form-group">
                        <div class="input-icon">
                            <i class="icon-lock"></i>
                            <asp:TextBox ID="txtConfirmPassword" runat="server" CssClass="form-control" TextMode="Password" placeholder="Confirm Password"></asp:TextBox>
                            <asp:RequiredFieldValidator ID="RequiredFieldValidator1" runat="server" ControlToValidate="txtConfirmPassword"
                            ErrorMessage="Please re-enter your new password." Font-Bold="True">Please re-enter your new password.</asp:RequiredFieldValidator>
                            <asp:CompareValidator ID="CompareValidator2" runat="server" ControlToCompare="txtPassword"
                                ControlToValidate="txtConfirmPassword" CssClass="RequiredFieldValidator" 
                                ErrorMessage="Password and Confirm Password do NOT match!!"></asp:CompareValidator>
                        <br /><asp:Label ID="lblInfo" runat="server"></asp:Label>
                        </div>
                    </div>
                    <!-- /Input Fields -->
                    <!-- Form Actions -->
                    <div class="form-actions">
                        <asp:Button ID="btnChangePassword" runat="server" Text="Change Password" CssClass="submit btn btn-primary pull-right" OnClick="btnChangePassword_Click" />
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
