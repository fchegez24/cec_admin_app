<%@ Page Language="VB" %>

<%@ Register Src="~/admin/navtop.ascx" TagPrefix="uc1" TagName="navtop" %>
<%@ Register Src="~/admin/navside.ascx" TagPrefix="uc2" TagName="navside" %>

<script runat="server">
 
    Dim DAL As New DAL_SYS_RolesAccess
   
    Protected Sub Load_GridView_Main()
        Try
            'Clear the GridView
            GridView1.DataSource = Nothing
            GridView1.DataBind() 
        
            'Get Dataset
            Dim dt As DataTable = DAL.SYS_RolesAccess_Fetch_ByRoleID(drpRole.SelectedValue).Tables(0)

            If dt.Rows.Count > 0 Then
                'Bind Dataset to Gridview
                GridView1.DataSource = dt
                GridView1.DataBind()
                'GridView1.SelectedIndex = -1
                Session("GridView1_RolesAccess") = dt
                'tbDetails.Visible = True
                divDetails.Attributes("Style") = "DISPLAY:block"
            
            Else
                'No Data Returned 
                Session("GridView1_RolesAccess") = dt
                'tbDetails.Visible = True
                divDetails.Attributes("Style") = "DISPLAY:block"
            End If
            
            lblCount.Text = dt.Rows.Count
            
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
            
            
        End Try

    End Sub
   
    Protected Sub Button_Command(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.CommandEventArgs)
        'EDIT, DELETE, SAVE, UPDATE, SEARCH 
        
        divSuccess.Attributes("Style") = "DISPLAY:none"
        divAddError.Attributes("Style") = "DISPLAY:none"
                 
        Try
            Select Case e.CommandName.ToUpper
                            
                Case "SAVE"
                  
                    Dim DeleteID As Integer = drpRole.SelectedValue

                    'Delete
                    If DAL.SYS_RolesAccess_Delete_ByRoleID(DeleteID) Then
                    Else
                    End If

                    Dim i As Integer
                    For i = 0 To GridView1.Rows.Count - 1
                        Dim chkAccessView As CheckBox = CType(GridView1.Rows(i).FindControl("AccessView"), CheckBox)
                        
                        If chkAccessView.Checked = False Then

                            'Skip

                        Else

                            'Add 
                            Dim _SYS_RolesAccessInfo As New SYS_RolesAccessInfo
                            With _SYS_RolesAccessInfo
                                .RoleID = drpRole.SelectedValue
                                .PageID = GridView1.DataKeys(i).Value
                                .AccessView = chkAccessView.Checked
                                .CreatedBy = Session("UserID")
                            End With

                            If DAL.SYS_RolesAccess_Insert(_SYS_RolesAccessInfo) Then

                            Else
                                divSuccess.Attributes("Style") = "DISPLAY:none"
                                divAddError.Attributes("Style") = "DISPLAY:block"
                                Exit Sub
                            End If
                        End If

                    Next

                    divSuccess.Attributes("Style") = "DISPLAY:block"
                    divAddError.Attributes("Style") = "DISPLAY:none"
                    Load_GridView_Main()
                                     
                Case Else
                        
            End Select
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
            
            
        End Try
             
    End Sub
    
    Public Sub FetchRoles()

        Try
            'Get Dataset
            Dim SYS_Roles As New DAL_SYS_Roles
            Dim ds As DataSet = SYS_Roles.SYS_Roles_Fetch(0)
            Dim Li As ListItem
            Li = New ListItem
            Li.Value = "0"
            Li.Text = "-- Select --"
            drpRole.AppendDataBoundItems = True
            drpRole.Items.Clear()  'Clear the DropDown
            drpRole.Items.Add(Li)

            If Not ds Is Nothing And ds.Tables(0).Rows.Count > 0 Then
                With drpRole
                    .DataSource = ds.Tables(0)
                    .DataTextField = "RoleName"
                    .DataValueField = "RoleID"
                    .DataBind()
                    .SelectedIndex = 0
                End With
            End If
            ds.Dispose()

        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try

    End Sub
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            If Not IsPostBack Then
                FetchRoles()
                divDetails.Attributes("Style") = "DISPLAY:none"
                'tbDetails.Visible = False
            End If
          
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
            
            
        End Try
    End Sub
   
    Protected Sub drpRole_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            
            'lblInfo.Text = ""
            'lblInfo.CssClass = ""
            
            If drpRole.SelectedValue = "0" Then
                GridView1.DataSource = Nothing
                GridView1.DataBind()
                GridView1.Visible = False

                lblCount.Text = 0

            Else
                GridView1.Visible = True
                Load_GridView_Main()
            End If
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
            
        End Try
    End Sub

    Protected Sub chkCheckAll_CheckedChanged(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            If chkCheckAll.Checked = True Then
                Dim i As Integer
                For i = 0 To GridView1.Rows.Count - 1
                    Dim chkAccessView As CheckBox = CType(GridView1.Rows(i).FindControl("AccessView"), CheckBox)
                    chkAccessView.Checked = True
                Next
            Else
                Dim i As Integer
                For i = 0 To GridView1.Rows.Count - 1
                    Dim chkAccessView As CheckBox = CType(GridView1.Rows(i).FindControl("AccessView"), CheckBox)
                    chkAccessView.Checked = False
                Next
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
    <title>Role Access</title>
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
    <%--<script type="text/javascript" src="../plugins/validation/jquery.validate.min.js"></script>

    <script type="text/javascript" src="../plugins/validation/additional-methods.min.js"></script>
--%>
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

    <link href="../assets/img/logo.png" rel="shortcut-icon" type="x-image" />
    <link href="../assets/img/logo.png" rel="shortcut-icon" type="x-image" />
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
                    <div class="crumbs">
                        <ul id="breadcrumbs" class="breadcrumb">
                            <li><i class="icon-home"></i><a href="default.aspx">Dashboard</a> </li>
                            <li class="current">Access Control</li>
                        </ul>
                    </div>
                    <br />
                    <asp:UpdatePanel ID="UpdatePanel1" runat="server">
                        <ContentTemplate>
                            <div class="row">
                                <div class="col-md-12">
                                    <div class="widget box">
                                        <div class="widget-header">
                                            <h4>
                                                <i class="icon-reorder"></i>Configure Role Access</h4>
                                        </div>
                                        <div class="widget-content">
                                            <div class="alert alert-success fade in" runat="server" id="divSuccess" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Role Access Sucessfully
                                                    Configured</strong>
                                            </div>
                                            <div class="alert alert-danger fade in" runat="server" id="divAddError" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Error!</strong> Some
                                                problems were encountered while executing the requested operation.
                                            </div>
                                            <div class="form-horizontal row-border">
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Role : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:DropDownList ID="drpRole" runat="server" class="form-control input-width-80 required"
                                                            AutoPostBack="True" OnSelectedIndexChanged="drpRole_SelectedIndexChanged">
                                                            <asp:ListItem Value="0">-- Select --</asp:ListItem>
                                                        </asp:DropDownList><asp:RequiredFieldValidator ID="RequiredFieldValidator1" runat="server"
                                                             ControlToValidate="drpRole" ErrorMessage="Role is Required"
                                                            InitialValue="0">Role is Required</asp:RequiredFieldValidator>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                    </label>
                                                    <div class="col-md-10">
                                                        <asp:Button ID="btnSave1" runat="server" CommandName="SAVE" OnCommand="Button_Command"
                                                            Text="SAVE ROLE ACCESS" class="btn btn-lg btn-primary btn-notification pull-left"
                                                            Width="170px" />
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
                        </ContentTemplate>
                    </asp:UpdatePanel>
                    <asp:UpdatePanel ID="UpdatePanel4" runat="server">
                        <ContentTemplate>
                            <div runat="server" id="divDetails" style="display: none" class="row">
                                <div class="col-md-12">
                                    <div class="widget box">
                                        <div class="widget-header">
                                            <h4>
                                                <i class="icon-reorder"></i>Existing Role Access</h4>
                                            
                                            <div class="toolbar no-padding">
                                                <span class="btn btn-xs">
                                                    <asp:CheckBox ID="chkCheckAll" runat="server" AutoPostBack="True" OnCheckedChanged="chkCheckAll_CheckedChanged"
                                                        Text="Check All" /></span> <span class="btn btn-xs"><i class="icon-list"></i>&nbsp;
                                                            Records:
                                                            <asp:Label ID="lblCount" runat="server" Font-Bold="True" CssClass=" ">0</asp:Label></span>
                                                <div class="btn-group">
                                                </div>
                                            </div>
                                        </div>
                                        <div class="widget-content">
                                            <div class="panel-collapse collapse in">
                                                <div class="panel-body no-padding">
                                                    <table style="width: 100%">
                                                        <tr>
                                                            <td align="left" style="width: 100%" valign="top">
                                                                <asp:GridView ID="GridView1" runat="server" CssClass="table table-bordered table-striped  table-hover" GridLines="None"
                                                                    AutoGenerateColumns="False" DataKeyNames="PageID" Width="100%">
                                                                    <Columns>
                                                                        <asp:TemplateField HeaderText="S/N">
                                                                            <ItemTemplate>
                                                                                <%# Container.DataItemIndex + 1 %>
                                                                            </ItemTemplate>
                                                                            <HeaderStyle HorizontalAlign="Center"></HeaderStyle>
                                                                            <ItemStyle HorizontalAlign="Center" Width="50px"></ItemStyle>
                                                                        </asp:TemplateField>
                                                                        <asp:BoundField DataField="PageTitle" HeaderText="Page Title">
                                                                            <HeaderStyle HorizontalAlign="Left"></HeaderStyle>
                                                                            <ItemStyle HorizontalAlign="Left"></ItemStyle>
                                                                        </asp:BoundField>
                                                                        <asp:TemplateField HeaderText="Grant Access">
                                                                            <ItemTemplate>
                                                                                <asp:CheckBox ID="AccessView" runat="server" Checked='<%# Eval("AccessView") %>'
                                                                                    Enabled="true" />
                                                                                &nbsp;
                                                                            </ItemTemplate>
                                                                            <HeaderStyle HorizontalAlign="Left"></HeaderStyle>
                                                                            <ItemStyle HorizontalAlign="Left"></ItemStyle>
                                                                        </asp:TemplateField>
                                                                    </Columns>
                                                                    <EmptyDataTemplate>
                                                                        <div align="center" style="text-align: center" class="notification note-info">
                                                                            <p>
                                                                                <br />
                                                                                <img src="../App_Images/information-balloon.png" style="vertical-align: middle" />
                                                                                <strong>No data returned</strong>
                                                                            </p>
                                                                        </div>
                                                                    </EmptyDataTemplate> 
                                                                </asp:GridView>
                                                            </td>
                                                        </tr>
                                                        <tr>
                                                            <td align="left" style="width: 100%" valign="top">
                                                                <table cellspacing="0" cellpadding="4" width="100%" border="0">
                                                                    <tbody>
                                                                        <tr>
                                                                            <td valign="top" nowrap="nowrap" align="center" colspan="2">
                                                                                <asp:UpdateProgress ID="UpdateProgress4" runat="server" DisplayAfter="5" AssociatedUpdatePanelID="UpdatePanel4">
                                                                                    <ProgressTemplate>
                                                                                        <img src="../App_Images/Update.gif" />
                                                                                        <asp:Label ID="lblDeleteProgress" runat="server" ForeColor="Red" Text="Please wait..."></asp:Label>
                                                                                    </ProgressTemplate>
                                                                                </asp:UpdateProgress>
                                                                            </td>
                                                                        </tr>
                                                                    </tbody>
                                                                </table>
                                                            </td>
                                                        </tr>
                                                    </table>
                                                </div>
                                            </div>
                                        </div>
                                    </div>
                                </div>
                            </div>
                            </div>
                        </ContentTemplate>
                    </asp:UpdatePanel>
                </div>
                <!-- /.container -->
            </div>
        </div>
    </form>
</body>
</html>
