<%@ Page Language="VB" %>

<%@ Register Src="~/admin/navtop.ascx" TagPrefix="uc1" TagName="navtop" %>
<%@ Register Src="~/admin/navside.ascx" TagPrefix="uc2" TagName="navside" %>
<%@ Register Assembly="RJS.Web.WebControl.PopCalendar" Namespace="RJS.Web.WebControl"
    TagPrefix="rjs" %>
<script runat="server">

    Dim DAL As New APP_DAL

    Protected Sub Load_GridView_Main()
        Try
            'Clear the GridView
            rptGridView1.DataSource = Nothing
            rptGridView1.DataBind()

            'Get Dataset
            Dim dt As DataTable = DAL.InAppNotificationFetch(0).Tables(0)

            If dt.Rows.Count > 0 Then
                'Bind Dataset to Gridview
                rptGridView1.DataSource = dt
                rptGridView1.DataBind()

            Else
                'No Data Returned 

            End If


        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)

        End Try

    End Sub

    Protected Sub Clear_All_Fields()
        txtNotificationMessage.Text = " "
        txtStartdate.Text = Now.Date
        txtEnddate.Text = Now.Date
        chkIndActive.Checked = False
    End Sub




    Protected Sub Button_Command(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.CommandEventArgs)

        Dim msgStamp As String = ""

        msgStamp = Now.Year & Now.Month & Now.Day & Now.Hour & Now.Minute & Now.Second

        divAddSuccess.Attributes("Style") = "DISPLAY:none"
        divAddUpdate.Attributes("Style") = "DISPLAY:none"
        divAddError.Attributes("Style") = "DISPLAY:none"
        If Trim(txtNotificationMessage.Text) <> "" Then
            Try
                Select Case e.CommandName.ToUpper
                    Case "SAVE"
                        Dim _inappNotifObj As New InappNotifObj
                        With _inappNotifObj
                            .ApprovedBy = Session("UserID")
                            .CreatedBy = Session("UserID")
                            .DateCreated = Now.Date
                            .NotifMsg = txtNotificationMessage.Text
                            .NotifStatus = chkIndActive.Checked
                            .Timestamp = msgStamp
                            .ValidEnd = txtEnddate.Text
                            .ValidFrom = txtStartdate.Text
                        End With

                        'Add/Insert Data
                        If DAL.InAppNotificationInsert(_inappNotifObj) Then
                            divAddSuccess.Attributes("Style") = "DISPLAY:block"
                            divAddUpdate.Attributes("Style") = "DISPLAY:none"
                            divAddError.Attributes("Style") = "DISPLAY:none"
                            Load_GridView_Main()
                            Clear_All_Fields()
                        Else
                            divAddSuccess.Attributes("Style") = "DISPLAY:none"
                            divAddUpdate.Attributes("Style") = "DISPLAY:none"
                            divAddError.Attributes("Style") = "DISPLAY:block"
                        End If

                    Case "UPDATE"
                        Dim _inappNotifObj As New InappNotifObj
                        With _inappNotifObj
                            .ApprovedBy = Session("UserID")
                            .CreatedBy = Session("UserID")
                            .DateCreated = Now.Date
                            .NotifMsg = txtNotificationMessage.Text
                            .NotifStatus = chkIndActive.Checked
                            .ValidEnd = txtEnddate.Text
                            .ValidFrom = txtStartdate.Text
                            .NotificationId = Session("NotificationId")
                        End With



                        'Update Data
                        If DAL.InAppNotificationUpdate(_inappNotifObj) Then
                            divAddSuccess.Attributes("Style") = "DISPLAY:none"
                            divAddUpdate.Attributes("Style") = "DISPLAY:block"
                            divAddError.Attributes("Style") = "DISPLAY:none"
                            Load_GridView_Main()
                            Clear_All_Fields()

                            btnSave.Visible = True
                            btnUpdate1.Visible = False
                            btnCancel.Visible = False
                        Else
                            divAddSuccess.Attributes("Style") = "DISPLAY:none"
                            divAddUpdate.Attributes("Style") = "DISPLAY:none"
                            divAddError.Attributes("Style") = "DISPLAY:block"
                        End If


                    Case "CLOSE"

                        Clear_All_Fields()
                        btnSave.Visible = True
                        btnUpdate1.Visible = False
                        btnCancel.Visible = False

                        divAddSuccess.Attributes("Style") = "DISPLAY:none"
                        divAddUpdate.Attributes("Style") = "DISPLAY:none"
                        divAddError.Attributes("Style") = "DISPLAY:none"

                        divViewSuccess.Attributes("Style") = "DISPLAY:none"
                        divViewError.Attributes("Style") = "DISPLAY:none"

                    Case Else

                End Select
            Catch ex As Exception
                APP_BLL.WriteLog(ex.Message + ex.StackTrace)


            End Try
        End If
    End Sub


    Protected Sub rptGridView1_ItemCommand(ByVal source As Object, ByVal e As System.Web.UI.WebControls.RepeaterCommandEventArgs)
        Try
            divViewSuccess.Attributes("Style") = "DISPLAY:none"
            divViewError.Attributes("Style") = "DISPLAY:none"

            Select Case e.CommandName.ToUpper

                Case "EDIT" 'For Gridview Edit

                    Dim NotificationId As Integer = e.CommandArgument
                    Session("NotificationId") = NotificationId

                    btnSave.Visible = False
                    btnUpdate1.Visible = True

                    Dim dt As DataTable = DAL.InAppNotificationFetch(NotificationId).Tables(0)
                    If dt.Rows.Count > 0 Then
                        Clear_All_Fields()
                        Dim _inappNotifObj As New InappNotifObj
                        With _inappNotifObj
                            .ApprovedBy = dt.Rows(0).Item("ApprovedBy").ToString
                            .CreatedBy = dt.Rows(0).Item("CreatedBy").ToString
                            .DateCreated = dt.Rows(0).Item("DateCreated").ToString
                            .NotificationId = dt.Rows(0).Item("NotificationId").ToString
                            .NotifMsg = dt.Rows(0).Item("NotifMsg").ToString
                            .NotifStatus = CBool(dt.Rows(0).Item("NotifStatus").ToString)
                            .Timestamp = dt.Rows(0).Item("Timestamp").ToString
                            .ValidEnd = CDate(dt.Rows(0).Item("ValidEnd").ToString)
                            .ValidFrom = CDate(dt.Rows(0).Item("ValidFrom").ToString)

                            txtEnddate.Text = .ValidEnd
                            txtStartdate.Text = .ValidFrom
                            txtNotificationMessage.Text = .NotifMsg
                            chkIndActive.Checked = .NotifStatus
                        End With

                    Else
                        'No Data Returned
                    End If

                    btnSave.Visible = False
                    btnUpdate1.Visible = True
                    btnCancel.Visible = True

                Case "DELETE" 'For Gridview Delete
                    Dim NotificationId As Integer = e.CommandArgument
                    Session("NotificationId") = NotificationId
                    DAL.InAppNotificationDelete(NotificationId)
                    Load_GridView_Main()
                Case Else


            End Select
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)


        End Try

    End Sub


    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            If Not IsPostBack Then
                Load_GridView_Main()
                txtStartdate.Text = Now.Date
                txtEnddate.Text = Now.Date.AddDays(10)

                divAddSuccess.Attributes("Style") = "DISPLAY:none"
                divAddUpdate.Attributes("Style") = "DISPLAY:none"
                divAddError.Attributes("Style") = "DISPLAY:none"
                divViewSuccess.Attributes("Style") = "DISPLAY:none"
                divViewError.Attributes("Style") = "DISPLAY:none"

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
    <title>Provider Priority</title>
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
                            <li class="current">Notifiation</li>
                        </ul>
                    </div>
                    <!-- /Breadcrumbs line -->
                    <br />

                    <!--=== Page Content ===-->
                     <asp:UpdatePanel ID="UpdatePanel1" UpdateMode="Conditional" ChildrenAsTriggers="true" runat="server">
                                <ContentTemplate>
                    <div class="row">
                        <div class="col-md-12">                           
                                    <div class="widget box">
                                        <div class="widget-header">
                                            <h4>
                                                <i class="icon-reorder"></i>Provider Control</h4>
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
                                            <div class="form-horizontal row-border">
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Start date : <span class="required">*</span></label>
                                                    <div class="col-md-2">
                                                     <asp:TextBox ID="txtStartdate" runat="server" class="form-control input-width-80 required"
                                                            ReadOnly="True"></asp:TextBox>
                                                        <rjs:PopCalendar ID="PopCalendar1" runat="server" Control="txtStartdate" Format="mm dd yyyy"
                                                            Separator="/"></rjs:PopCalendar>
                                                        <asp:RequiredFieldValidator ID="RequiredFieldValidator1" runat="server" CssClass="RequiredFieldValidator"
                                                            ErrorMessage="Date From is Required" ControlToValidate="txtStartdate">* Date From is Required</asp:RequiredFieldValidator>
                                           
                                                        </div>
                                                    <label class="col-md-2 control-label">
                                                        End Date : <span class="required">*</span></label>
                                                    <div class="col-md-2">
                                                         <asp:TextBox ID="txtEnddate" runat="server" class="form-control input-width-80 required"
                                                            ReadOnly="True"></asp:TextBox>
                                                        <rjs:PopCalendar ID="PopCalendar2" runat="server" Control="txtEnddate" Format="mm dd yyyy"
                                                            Separator="/"></rjs:PopCalendar>
                                                        <asp:RequiredFieldValidator ID="RequiredFieldValidator2" runat="server" CssClass="RequiredFieldValidator"
                                                            ErrorMessage="Date End is Required" ControlToValidate="txtEnddate">* Date End  is Required</asp:RequiredFieldValidator>
                                           
                                                        </div>
                                                    <label class="col-md-2 control-label">
                                                        Active? : <span class="required">*</span></label>
                                                    <div class="col-md-2">
                                                        <asp:CheckBox ID="chkIndActive" Checked="true" runat="server" AutoPostBack="true"  />                                       
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                   <label class="col-md-2 control-label">
                                                        Notification Message :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:TextBox ID="txtNotificationMessage" Width="90%" runat="server" TextMode="MultiLine" Font-Bold="True"></asp:TextBox>
                                                    </div>
                                                </div>
                                                  <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                    </label>
                                                    <div class="col-md-10">
                                                        <asp:Button ID="btnSave" runat="server" CommandName="SAVE" OnCommand="Button_Command"
                                                            Text="SAVE" class="btn btn-lg btn-primary btn-notification pull-left" />
                                                        <asp:Button ID="btnUpdate1" runat="server" Text="UPDATE" CommandName="UPDATE" OnCommand="Button_Command"
                                                            class="btn btn-lg btn-primary btn-notification" Visible="False"></asp:Button>
                                                        <asp:Button ID="btnCancel" runat="server" CausesValidation="False" Text="CANCEL"
                                                            CommandName="CLOSE" class="btn btn-lg btn-primary btn-notification" OnCommand="Button_Command"
                                                            Visible="False"></asp:Button>
                                                        <br />
                                                        <br />
                                                        <br />
                                                       <%-- <asp:UpdateProgress ID="UpdateProgress1" runat="server" DisplayAfter="3" AssociatedUpdatePanelID="UpdatePanel1">
                                                            <ProgressTemplate>
                                                                <img src="../App_Images/Update.gif" />
                                                                <asp:Label ID="Label1" runat="server" ForeColor="Red" Text="Please wait..."></asp:Label>
                                                            </ProgressTemplate>
                                                        </asp:UpdateProgress>--%>
                                                    </div>
                                                </div>
                                           
                                            </div>
                                        </div>
                                    </div>
                                    <!-- /Page Content -->
                              
                        </div>
                    </div>
                    <div class="row">
                        <div class="col-md-12">
                            <div class="widget box">
                                <div class="widget-header">
                                    <h4>
                                        <i class="icon-reorder"></i>Providers Preferences</h4>
                                </div>
                                <div class="widget-content">
                                    <div class="alert alert-success fade in" runat="server" id="divViewSuccess" style="display: none">
                                        <i class="icon-remove close" data-dismiss="alert"></i><strong>Success!</strong>
                                        Record successfully deleted.
                                    </div>
                                    <div class="alert alert-danger fade in" runat="server" id="divViewError" style="display: none">
                                        <i class="icon-remove close" data-dismiss="alert"></i><strong>Error!</strong> Some
                                                problems were encountered while executing the requested operation.
                                    </div>
                                    <div class="panel-collapse collapse in">
                                        <div class="panel-body no-padding">
                                            <table class="table table-striped table-bordered table-hover datatable">
                                                <thead>

                                                    <tr>
                                                        <th class="align-center">S/N</th>
                                                        <th>DateCreated</th>
                                                        <th class="align-left">Timestamp</th>
                                                        <th class="align-left">NotifMsg</th>
                                                        <th class="align-left">ValidFrom</th>
                                                        <th class="align-left">ValidEnd</th>                                                       
                                                        <th class="align-center">NotifStatus</th>
                                                        <th class="align-left">CreatedBy</th>
                                                        <th class="align-left">ApprovedBy</th>           
                                                        <th class="align-center">Actions</th>
                                                    </tr>
                                                </thead>
                                                <tbody>
                                                    <asp:Repeater ID="rptGridView1" runat="server" OnItemCommand="rptGridView1_ItemCommand">
                                                        <ItemTemplate>
                                                            <tr>
                                                                <td class="align-center">
                                                                    <%#Container.ItemIndex + 1%>
                                                                </td>
                                                                <td>
                                                                    <asp:Literal ID="Literal1" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("DateCreated"))%>'></asp:Literal>
                                                                </td>
                                                                <td class="align-center">
                                                                    <asp:Literal ID="Literal2" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("Timestamp"))%>'></asp:Literal>
                                                                </td>
                                                                <td class="align-center">
                                                                    <asp:Literal ID="Literal6" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("NotifMsg"))%>'></asp:Literal>
                                                                </td>
                                                                <td class="align-center">
                                                                    <asp:Literal ID="Literal7" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("ValidFrom"))%>'></asp:Literal>
                                                                </td>
                                                                <td class="align-center">
                                                                    <asp:Literal ID="Literal3" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("ValidEnd"))%>'></asp:Literal>
                                                                </td>
                                                                <td class="align-center">
                                                                    <asp:Label ID="lblBankActive" runat="server" CssClass='<%# APP_BLL.EvalYesNoClass(Eval("NotifStatus")) %>'
                                                                        Text='<%# APP_BLL.EvalYesNo(Eval("NotifStatus")) %>' Font-Bold="True" ForeColor="White"></asp:Label>
                                                                </td>
                                                                <td class="align-center">
                                                                    <asp:Literal ID="Literal4" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("CreatedBy"))%>'></asp:Literal>
                                                                </td>
                                                                <td class="align-center">
                                                                    <asp:Literal ID="Literal5" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("ApprovedBy"))%>'></asp:Literal>
                                                                </td>
                                             
                                                                <td class="align-center">
                                                                    <asp:ImageButton ID="idedit" class="bs-tooltip" title="Edit" runat="server" AlternateText="Edit"
                                                                        CausesValidation="False" ImageUrl="~/App_Images/editicon.png" ImageAlign="AbsMiddle"
                                                                        CommandArgument='<%# Eval("NotificationId") %>' CommandName="Edit" />
                                                                    <asp:ImageButton ID="iddelete" class="bs-tooltip" title="Delete" runat="server" AlternateText="Delete"
                                                                        ImageAlign="AbsMiddle" ImageUrl="~/App_Images/deleteicon.png" CausesValidation="False"
                                                                        CommandName="Delete" CommandArgument='<%# Eval("NotificationId") %>' ToolTip="Delete"></asp:ImageButton>
                                                                    <ajaxToolkit:ConfirmButtonExtender ID="ConfirmButtonExtender1" runat="server" ConfirmOnFormSubmit="True"
                                                                        ConfirmText="Are you sure you want to delete this record?" TargetControlID="idDelete">
                                                                    </ajaxToolkit:ConfirmButtonExtender>
                                                                </td>
                                                            </tr>
                                                        </ItemTemplate>
                                                    </asp:Repeater>
                                                </tbody>
                                            </table>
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

    <script type="text/javascript">
        function pageLoad() {
            var prm = Sys.WebForms.PageRequestManager.getInstance();
            prm.add_initializeRequest(onEachRequest);
        }
    </script>

</body>
</html>
