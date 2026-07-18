<%@ Control Language="VB" ClassName="navtop" %>

<script runat="server">

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            If Not IsPostBack Then

                'Super Admin
                lblUsername.Text = Session("Fullname")
                lblRoleName.Text = Session("RoleName")
                mnAdmin.Visible = True

            End If

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
    End Sub

    Protected Sub btnLogout_Click(ByVal sender As Object, ByVal e As System.EventArgs)
        Session("UserID") = ""
        Session.Clear()
        Session.Abandon()
        Response.Redirect("~/Admin/logout.aspx", True)

    End Sub

    Protected Sub Page_Init(ByVal sender As Object, ByVal e As System.EventArgs)

        If Session("UserID") Is Nothing Or Session("UserID") = "" Then
            Session.Clear()
            Session.Abandon()
            Response.Redirect("~/Admin/logout.aspx", True)

            Exit Sub

        Else
        End If


        If Not IsPostBack Then

            Dim url As String
            url = Request.ServerVariables("url")

            If url.Contains("PageDenied.aspx") Or url.Contains("PageUnavailable.aspx") Or url.Contains("customererver.aspx") Then

            ElseIf url.Contains("Redirects") Then


            ElseIf url.ToUpper.Contains("DEFAULT.ASPX") Or url.ToUpper.Contains("CHANGEPASSWORD.ASPX") Then

            Else
                Get_PageAccess()
            End If

        End If


    End Sub


    Protected Sub Get_PageAccess()

        Try

            Dim CurrentPage As String()
            CurrentPage = Split(Request.ServerVariables("url"), "/")
            'If CurrentPage.GetUpperBound(0) = 4 Then
            '    Session("PageFile") = CurrentPage(CurrentPage.GetUpperBound(0))
            'Else
            Session("PageFile") = CurrentPage(CurrentPage.GetUpperBound(0))
            'End If

            If Session("RoleID") <> "" Then

                Dim DAL As New APP_DAL
                Dim ds As DataSet = DAL.Page_Access(Session("RoleID"), Session("PageFile"))
                Dim dt As New DataTable
                dt = ds.Tables(0)

                If dt.Rows.Count > 0 Then

                    Session("PageID") = CStr(dt.Rows(0).Item("PageID"))
                    Session("AccessView") = CStr(dt.Rows(0).Item("AccessView"))

                    Session("PageDescription") = CStr(dt.Rows(0).Item("PageDescription"))
                    Session("PageTitle") = CStr(dt.Rows(0).Item("PageTitle"))
                    Session("PageIsAvailable") = CStr(dt.Rows(0).Item("PageIsAvailable"))

                    If Session("PageIsAvailable") = "False" Then
                        'Page is Unavailable. Redirect to Redirects/PageUnavailable.aspx 
                        Response.Redirect("~/Admin/PageUnavailable.aspx", True)

                    ElseIf Session("AccessView") = "False" Then
                        'Page is Unavailable. Redirect to Redirects/PageUnavailable.aspx 
                        Response.Redirect("~/Admin/PageDenied.aspx", True)

                    End If

                Else
                    'Page Denied
                    Response.Redirect("~/Admin/PageDenied.aspx", True)

                End If
            Else
                'Page Denied

                Response.Redirect("~/Admin/PageDenied.aspx", True)
            End If

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try

    End Sub

</script>

<!-- Header -->
<header class="header navbar navbar-fixed-top" role="banner">
<!-- Top Navigation Bar -->
<div class="container">
    <!-- Only visible on smartphones, menu toggle -->
    <ul class="nav navbar-nav">
        <li class="nav-toggle"><a href="javascript:void(0);" title=""><i class="icon-reorder">
        </i></a></li>
    </ul>
    <!-- Logo -->
    <a class="navbar-brand" href="default.aspx"> 
        <strong>Admin</strong> </a>
    <!-- /logo -->
    <!-- Top Left Menu -->
    <ul class="nav navbar-nav navbar-left hidden-xs hidden-sm"> 
        <li><a id="A100" runat="server"  href="~/Admin/default.aspx">Home </a></li>
        
        <li id="mnAdmin" runat="server" class="dropdown"><a href="#" class="dropdown-toggle"
            data-toggle="dropdown">Super Admin <i class="icon-caret-down small"></i></a>
            <ul class="dropdown-menu"> 
                <li><a id="A3" runat="server" href="~/Admin/Roles.aspx"><i class="icon-cog"></i>Roles</a></li> 
                <li><a id="A32" runat="server" href="~/Admin/Users.aspx"><i class="icon-cog"></i>Users</a></li>
                <li><a id="A4" runat="server" href="~/Admin/RolesAccess.aspx"><i class="icon-cog"></i>Role Access</a></li>
            </ul>
        </li>
    </ul>
    <ul class="nav navbar-nav navbar-right">
        <!-- User Login Dropdown -->
        <li class="dropdown user"><a href="#" class="dropdown-toggle" data-toggle="dropdown">
            <i class="icon-male"></i><span class="username">
                <asp:Label ID="lblUsername" runat="server"></asp:Label></span> <i class="icon-caret-down small">
                </i></a>
            <ul class="dropdown-menu">
                <li><a href="#"><i class="icon-user"></i>
                    <asp:Label ID="lblRoleName" runat="server"></asp:Label>
                </a></li>
                <li class="divider"></li> 
                <li><a runat="server" href="~/Admin/ChangePassword.aspx"><i class="icon-lock"></i>Change Password</a></li>
                <li class="divider"></li>
                <li><asp:LinkButton ID="btnLogout" runat="server" ValidationGroup="Logout" CausesValidation="False" OnClick="btnLogout_Click"><i class="icon-key"></i>Logout</asp:LinkButton></li>
            </ul>
        </li>
        <!-- /user login dropdown -->
    </ul>
    <!-- /Top Right Menu -->
</div>
</header>
<!-- /.header -->
