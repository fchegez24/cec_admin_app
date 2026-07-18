<%@ Page Language="VB" %>

<%@ Register Src="~/admin/navtop.ascx" TagPrefix="uc1" TagName="navtop" %>
<%@ Register Src="~/admin/navside.ascx" TagPrefix="uc2" TagName="navside" %>
<%@ Register Assembly="RJS.Web.WebControl.PopCalendar" Namespace="RJS.Web.WebControl" TagPrefix="rjs" %>

<script runat="server">

    Dim DAL As New DAL_CUS_Customers

    Protected Sub Load_GridView_Main() 'for initial gridview loading
        Try
            'Clear the GridView
            rptGridView1.DataSource = Nothing
            rptGridView1.DataBind()
            Dim FecthDateTo As Date = CDate(txtDateTo.Text)
            Dim FecthDateFrom As Date = CDate(txtDateFrom.Text)
            Dim status As Integer = 0
            If chkActive.Checked = True Then
                status = 1
            Else
                status = 0
            End If
            'Get Dataset
            Dim dt As DataTable = DAL.CUS_Customers_FetchByDateAndStatus(status, FecthDateFrom, FecthDateTo).Tables(0)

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

    Protected Sub Button_Command(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.CommandEventArgs)

        Try
            Select Case e.CommandName.ToUpper

                Case "LOAD"
                    Load_GridView_Main()

                Case Else

            End Select
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try

    End Sub

    Protected Sub rptGridView1_ItemCommand(ByVal source As Object, ByVal e As System.Web.UI.WebControls.RepeaterCommandEventArgs)
        Try
            divViewSuccess.Attributes("Style") = "DISPLAY:none"
            divViewError.Attributes("Style") = "DISPLAY:none"
            divViewUpdate.Attributes("Style") = "DISPLAY:none"
            divViewEmailed.Attributes("Style") = "DISPLAY:none"
            divViewNotFound.Attributes("Style") = "DISPLAY:none"

            Select Case e.CommandName.ToUpper

                Case "EDIT" 'For Gridview Edit

                    Dim EditID As Integer = e.CommandArgument
                    Response.Redirect("CustomerEdit.aspx?id=" & EditID, True)


                Case "DELETE" 'For Gridview Delete

                    Dim DeleteID As Integer = e.CommandArgument

                    'Do Delete
                    If DAL.CUS_Customers_Delete(DeleteID) Then
                        Load_GridView_Main()
                        divViewSuccess.Attributes("Style") = "DISPLAY:block"
                        divViewError.Attributes("Style") = "DISPLAY:none"
                        divViewUpdate.Attributes("Style") = "DISPLAY:none"
                        divViewEmailed.Attributes("Style") = "DISPLAY:none"
                        divViewNotFound.Attributes("Style") = "DISPLAY:none"
                    Else
                        divViewSuccess.Attributes("Style") = "DISPLAY:none"
                        divViewError.Attributes("Style") = "DISPLAY:block"
                        divViewUpdate.Attributes("Style") = "DISPLAY:none"
                        divViewEmailed.Attributes("Style") = "DISPLAY:none"
                        divViewNotFound.Attributes("Style") = "DISPLAY:none"
                    End If



                Case "RESET" 'For reset password

                    Dim EmailAddress As String = e.CommandArgument

                    'Get Password 
                    Dim dt As DataTable = DAL.CUS_Customers_ForgotPassword(EmailAddress).Tables(0)
                    If dt.Rows.Count > 0 Then
                        'email found
                        Dim CustomerName As String = dt.Rows(0).Item("CustomerName").ToString
                        Dim UserPassword As String = APP_BLL.RandomPassword()
                        Dim HashedPassword As String = APP_BLL.MD5_Pwd(UserPassword)

                        'update hashed pwd
                        If DAL.CUS_Customers_NewPassword(EmailAddress, HashedPassword) Then

                        Else
                            divViewSuccess.Attributes("Style") = "DISPLAY:none"
                            divViewError.Attributes("Style") = "DISPLAY:block"
                            divViewUpdate.Attributes("Style") = "DISPLAY:none"
                            divViewEmailed.Attributes("Style") = "DISPLAY:none"
                            divViewNotFound.Attributes("Style") = "DISPLAY:none"
                            Exit Sub
                        End If

                        APP_BLL.SendEmail_CustomerForgotPassword(EmailAddress, CustomerName, UserPassword)

                        divViewSuccess.Attributes("Style") = "DISPLAY:none"
                        divViewError.Attributes("Style") = "DISPLAY:none"
                        divViewUpdate.Attributes("Style") = "DISPLAY:none"
                        divViewEmailed.Attributes("Style") = "DISPLAY:block"
                        divViewNotFound.Attributes("Style") = "DISPLAY:none"

                    Else

                        divViewSuccess.Attributes("Style") = "DISPLAY:none"
                        divViewError.Attributes("Style") = "DISPLAY:none"
                        divViewUpdate.Attributes("Style") = "DISPLAY:none"
                        divViewEmailed.Attributes("Style") = "DISPLAY:none"
                        divViewNotFound.Attributes("Style") = "DISPLAY:block"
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
                If Session("UpdateSuccess") = "True" Then
                    Session("UpdateSuccess") = ""
                    divViewSuccess.Attributes("Style") = "DISPLAY:none"
                    divViewError.Attributes("Style") = "DISPLAY:none"
                    divViewUpdate.Attributes("Style") = "DISPLAY:block"
                    divViewEmailed.Attributes("Style") = "DISPLAY:none"
                    divViewNotFound.Attributes("Style") = "DISPLAY:none"
                ElseIf Session("UpdateSuccess") = "False" Then
                    Session("UpdateSuccess") = ""
                    divViewSuccess.Attributes("Style") = "DISPLAY:none"
                    divViewError.Attributes("Style") = "DISPLAY:block"
                    divViewUpdate.Attributes("Style") = "DISPLAY:none"
                    divViewEmailed.Attributes("Style") = "DISPLAY:none"
                    divViewNotFound.Attributes("Style") = "DISPLAY:none"
                Else
                    divViewSuccess.Attributes("Style") = "DISPLAY:none"
                    divViewError.Attributes("Style") = "DISPLAY:none"
                    divViewUpdate.Attributes("Style") = "DISPLAY:none"
                    divViewEmailed.Attributes("Style") = "DISPLAY:none"
                    divViewNotFound.Attributes("Style") = "DISPLAY:none"
                    Session("UpdateSuccess") = ""
                End If
                txtDateFrom.Text = Now.Date.AddDays(-30)
                txtDateTo.Text = Now.Date
                Load_GridView_Main()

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
    <title>Customers</title>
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
    <link href='https://fonts.googleapis.com/css?family=Open+Sans:400,600,700' rel='stylesheet'  type='text/css'>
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

    <script type="text/javascript" src="../plugins/bootstrap-switch/bootstrap-switch.min.js"></script>

    <!-- DataTables -->

    <script type="text/javascript" src="../plugins/datatables/jquery.dataTables.min.js"></script>

    <script type="text/javascript" src="../plugins/datatables/tabletools/TableTools.min.js"></script>

    <!-- optional -->

    <script type="text/javascript" src="../plugins/datatables/colvis/ColVis.min.js"></script>

    <!-- optional -->

    <script type="text/javascript" src="../plugins/datatables/columnfilter/jquery.dataTables.columnFilter.js"></script>

    <!-- optional -->

    <script type="text/javascript" src="../plugins/datatables/DT_bootstrap.js"></script>

    <!-- Form Validation -->

    <script type="text/javascript" src="../plugins/validation/jquery.validate.min.js"></script>

    <script type="text/javascript" src="../plugins/validation/additional-methods.min.js"></script>

    <!-- Noty -->

    <script type="text/javascript" src="../plugins/noty/jquery.noty.js"></script>

    <script type="text/javascript" src="../plugins/noty/layouts/top.js"></script>

    <script type="text/javascript" src="../plugins/noty/themes/default.js"></script>

    <!-- Pickers -->

    <script type="text/javascript" src="../plugins/pickadate/picker.js"></script>

    <script type="text/javascript" src="../plugins/pickadate/picker.date.js"></script>

    <script type="text/javascript" src="../plugins/pickadate/picker.time.js"></script>

    <script type="text/javascript" src="../plugins/bootstrap-colorpicker/bootstrap-colorpicker.min.js"></script>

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

    <script type="text/javascript" src="../assets/js/demo/form_components.js"></script>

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
                            <li class="current">Customers</li>
                        </ul>
                    </div>
                    <!-- /Breadcrumbs line -->
                    <br />
                    <asp:UpdatePanel ID="UpdatePanel1" runat="server">
                        <ContentTemplate>
                            <!--=== Page Content ===-->
                            <div class="row">
                                <div class="col-md-12">
                                    <div class="widget-content">
                                        <div class="form-horizontal row-border">
                                            <div class="form-group">
                                                <label class="col-md-1 control-label">
                                                    RegDate From : <span class="required">*</span></label>
                                                <div class="col-md-2">
                                                    <asp:TextBox ID="txtDateFrom" runat="server" class="form-control input-width-80 required"
                                                        ReadOnly="True"></asp:TextBox>
                                                    <rjs:PopCalendar ID="PopCalendar1" runat="server" Control="txtDateFrom" Format="mm dd yyyy"
                                                        Separator="/"></rjs:PopCalendar>
                                                    <asp:RequiredFieldValidator ID="RequiredFieldValidator1" runat="server" CssClass="RequiredFieldValidator"
                                                        ErrorMessage="Transaction date is Required" ControlToValidate="txtDateFrom">* Date From is Required</asp:RequiredFieldValidator>
                                                </div>

                                                <label class="col-md-1 control-label">
                                                    RegDate To : <span class="required">*</span></label>
                                                <div class="col-md-2">
                                                    <asp:TextBox ID="txtDateTo" runat="server" class="form-control input-width-80 required"
                                                        ReadOnly="True"></asp:TextBox>
                                                    <rjs:PopCalendar ID="PopCalendar2" runat="server" Control="txtDateTo" Format="mm dd yyyy"
                                                        Separator="/"></rjs:PopCalendar>
                                                    <asp:RequiredFieldValidator ID="RequiredFieldValidator2" runat="server" CssClass="RequiredFieldValidator"
                                                        ErrorMessage="Transaction date is Required" ControlToValidate="txtDateTo">* Date From is Required</asp:RequiredFieldValidator>
                                                </div>


                                                <label class="col-md-1 control-label">
                                                    Active? : <span class="required"></span>
                                                </label>
                                                <div class="col-md-2">
                                                    <asp:CheckBox ID="chkActive" runat="server"></asp:CheckBox>
                                                </div>


                                                <div class="col-md-2">
                                                    <asp:Button ID="btnLoad" runat="server" CausesValidation="False"  Text="LOAD"
                                                        CommandName="LOAD" class="btn btn-lg btn-primary btn-notification" OnCommand="Button_Command"
                                                        Visible="TRUE"></asp:Button>

                                                </div>
                                            </div>
                                        </div>
                                    </div>
                                </div>
                            </div>
                                         <!--=== Page Content ===-->
                            <div class="row">
                                <div class="col-md-12">
                                    <div class="widget box">
                                        <div class="widget-header">
                                            <h4>
                                                <i class="icon-reorder"></i>Customers</h4>
                                            <div class="toolbar no-padding">
                                                <div class="btn-group">
                                                    <span class="btn btn-xs"><i class="icon-plus"></i><a href="CustomerAdd.aspx">Add Customer</a></span>
                                                    <span class="btn btn-xs widget-collapse"><i class="icon-angle-down"></i></span>
                                                </div>
                                            </div>
                                        </div>
                                        <div class="widget-content">
                                            <div class="alert alert-success fade in" runat="server" id="divViewUpdate" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Success!</strong>
                                                Record successfully updated.
                                            </div>
                                            <div class="alert alert-success fade in" runat="server" id="divViewSuccess" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Success!</strong>
                                                Record successfully deleted.
                                            </div> 
                                            <div class="alert alert-danger fade in" runat="server" id="divViewError" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Error!</strong> Some
                                                problems were encountered while executing the requested operation.
                                            </div>
                                            <div class="alert alert-success fade in" runat="server" id="divViewEmailed" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Success!</strong>
                                                Password successfully emailed.
                                            </div>
                                            <div class="alert alert-danger fade in" runat="server" id="divViewNotFound" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Error!</strong> Email
                                                not found. 
                                            </div>
                                            <div class="widget-content" > 
                                                <div class="panel-collapse collapse in">
                                                    <div class="panel-body no-padding">
                                                        <table class="table table-striped table-bordered table-hover datatable">
                                                          <%--<table class="table">  --%>
                                                            <thead>
                                                                <tr>
                                                                    <th class="align-center">
                                                                        S/N</th>
                                                                    <th>
                                                                        Customer Name</th>
                                                                    <th>
                                                                        Email</th>
                                                                    <th>
                                                                        Phone</th>
                                                                     <th class="align-center">
                                                                         Date Registered </th>
                                                                    <th class="align-right">
                                                                        Balance (&#8358;)</th>
                                                                    <th class="align-center">
                                                                        Active?</th>
                                                                    <th class="align-center">
                                                                        Reset</th>
                                                                    <th class="align-center">
                                                                        Actions</th>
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
                                                                                <asp:Literal ID="Literal2" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("CustomerName"))%>'></asp:Literal>
                                                                            </td>
                                                                            <td>
                                                                                <asp:Literal ID="Literal4" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("CustomerEmail"))%>'></asp:Literal>
                                                                            </td>
                                                                            <td>
                                                                                <asp:Literal ID="Literal1" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("CustomerPhone"))%>'></asp:Literal>
                                                                            </td>
                                                                            <td>
                                                                                <asp:Literal ID="Literal7" runat="server" Text='<%# APP_BLL.EvalDate(Eval("DateCreated"))%>'></asp:Literal>
                                                                            </td>
                                                                            <td class="align-right">
                                                                                <asp:Label ID="Label6" runat="server" Font-Bold="True" Text='<%# FormatNumber(Eval("CustomerBalance"),2)%>'></asp:Label>
                                                                            </td>
                                                                            <td class="align-center">
                                                                                <asp:Label ID="lblActive" runat="server" CssClass='<%# APP_BLL.EvalYesNoClass(Eval("CustomerActive")) %>'
                                                                                    Text='<%# APP_BLL.EvalYesNo(Eval("CustomerActive"))%>'></asp:Label>
                                                                            </td>
                                                                            <td class="align-center">
                                                                                <asp:ImageButton ID="idReset" runat="server" ImageUrl="~/App_Images/password.gif"
                                                                                    ToolTip="Reset" ImageAlign="AbsMiddle" CausesValidation="False" CommandName="Reset"
                                                                                    CommandArgument='<%# Eval("CustomerEmail") %>' AlternateText="Reset"></asp:ImageButton>
                                                                                <ajaxToolkit:ConfirmButtonExtender ID="ConfirmButtonExtenderReset" runat="server"
                                                                                    TargetControlID="idReset" ConfirmText='<%# "Are you sure you want to reset password for : " & Eval("CustomerName") & " ("  & Eval("CustomerEmail") & ")" %>'
                                                                                    ConfirmOnFormSubmit="True">
                                                                                </ajaxToolkit:ConfirmButtonExtender>
                                                                            </td>
                                                                            <td class="align-center">
                                                                                <asp:ImageButton ID="idview" class="bs-tooltip" title="View Details" runat="server"
                                                                                    AlternateText="View Details" PostBackUrl='<%# "CustomerDetails.aspx?id=" & Eval("CustomerID") %>'
                                                                                    CausesValidation="False" ImageUrl="~/App_Images/view.png" ImageAlign="AbsMiddle" />
                                                                                <asp:ImageButton ID="idedit" class="bs-tooltip" title="Edit" runat="server" AlternateText="Edit"
                                                                                    CausesValidation="False" ImageUrl="~/App_Images/editicon.png" ImageAlign="AbsMiddle"
                                                                                    CommandArgument='<%# Eval("CustomerID") %>' CommandName="Edit" />
                                                                                <asp:ImageButton ID="iddelete" class="bs-tooltip" title="Delete" runat="server" AlternateText="Delete"
                                                                                    ImageAlign="AbsMiddle" ImageUrl="~/App_Images/deleteicon.png" CausesValidation="False"
                                                                                    CommandName="Delete" CommandArgument='<%# Eval("CustomerID") %>' ToolTip="Delete">
                                                                                </asp:ImageButton>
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
                                <!-- /Page Content -->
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
