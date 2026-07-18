<%@ Page Language="VB" %>

<%@ Register Src="~/admin/navtop.ascx" TagPrefix="uc1" TagName="navtop" %> 
<%@ Register Src="~/admin/navside.ascx" TagPrefix="uc2" TagName="navside" %>

<script runat="server">
 
    Dim DAL As New DAL_ADM_Applications
    
    Protected Sub Load_GridView_Main() 'for initial gridview loading
        Try
            'Clear the GridView
            rptGridView1.DataSource = Nothing
            rptGridView1.DataBind()
            
            'Get Dataset
            Dim dt As DataTable = DAL.ADM_Applications_Fetch(0).Tables(0)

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
   
    Protected Sub rptGridView1_ItemCommand(ByVal source As Object, ByVal e As System.Web.UI.WebControls.RepeaterCommandEventArgs)
        Try
            divViewSuccess.Attributes("Style") = "DISPLAY:none"
            divViewError.Attributes("Style") = "DISPLAY:none"
            divViewUpdate.Attributes("Style") = "DISPLAY:none"
            
            Select Case e.CommandName.ToUpper
                        
                Case "DELETE" 'For Gridview Delete
            
                    Dim DeleteID As Integer = e.CommandArgument
                    
                    'Do Delete
                    If DAL.ADM_Applications_Delete(DeleteID) Then
                        divViewSuccess.Attributes("Style") = "DISPLAY:block"
                        divViewError.Attributes("Style") = "DISPLAY:none"
                        divViewUpdate.Attributes("Style") = "DISPLAY:none"
                        Load_GridView_Main()
           
                    Else
                        divViewSuccess.Attributes("Style") = "DISPLAY:none"
                        divViewError.Attributes("Style") = "DISPLAY:block"
                        divViewUpdate.Attributes("Style") = "DISPLAY:none"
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
                    divViewSuccess.Attributes("Style") = "DISPLAY:none"
                    divViewError.Attributes("Style") = "DISPLAY:none"
                    divViewUpdate.Attributes("Style") = "DISPLAY:block"
                    Session("UpdateSuccess") = ""
                ElseIf Session("UpdateSuccess") = "False" Then
                    divViewSuccess.Attributes("Style") = "DISPLAY:none"
                    divViewError.Attributes("Style") = "DISPLAY:block"
                    divViewUpdate.Attributes("Style") = "DISPLAY:none"
                    Session("UpdateSuccess") = ""
                Else
                    divViewSuccess.Attributes("Style") = "DISPLAY:none"
                    divViewError.Attributes("Style") = "DISPLAY:none"
                    divViewUpdate.Attributes("Style") = "DISPLAY:none"
                    Session("UpdateSuccess") = ""
                End If
                 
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
    <title>Applications</title>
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
                            <li class="current">Applications</li>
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
                                                <i class="icon-reorder"></i>Applications</h4>
                                            <div class="toolbar no-padding">
                                                <div class="btn-group">
                                                    <span class="btn btn-xs"><i class="icon-plus"></i><a href="ApplicationAdd.aspx">Add
                                                        Application</a></span> <span class="btn btn-xs widget-collapse"><i class="icon-angle-down">
                                                        </i></span>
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
                                            <div class="panel-collapse collapse in">
                                                <div class="panel-body no-padding">
                                                    <table class="table table-striped table-bordered table-hover datatable">
                                                        <thead>
                                                            <tr>
                                                                <th class="align-center">
                                                                    S/N</th>
                                                                <th>
                                                                    Application</th>
                                                                <th>
                                                                    Application Code</th> 
                                                                    <th class="align-right">
                                                                        Balance (&#8358;)</th>
                                                                <th class="align-center">
                                                                    Active?</th>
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
                                                                            <asp:Literal ID="Literal3" runat="server" Text='<%# Eval("ApplicationName")%>'></asp:Literal>
                                                                        </td>
                                                                        <td>
                                                                            <asp:Literal ID="Literal2" runat="server" Text='<%# Eval("ApplicationCode")%>'></asp:Literal>
                                                                        </td>   
                                                                            <td class="align-right">
                                                                                <asp:Label ID="Label6" runat="server" Font-Bold="True" Text='<%# FormatNumber(Eval("ApplicationBalance"),2)%>'></asp:Label>
                                                                            </td>
                                                                        <td class="align-center">
                                                                            <asp:Label ID="lblActive" runat="server" CssClass='<%# APP_BLL.EvalYesNoClass(Eval("ApplicationActive")) %>'
                                                                                Text='<%# APP_BLL.EvalYesNo(Eval("ApplicationActive"))%>'></asp:Label>
                                                                        </td>
                                                                        <td class="align-center">
                                                                           <a href='<%# "ApplicationDetails.aspx?id=" & Eval("ApplicationID") %>'>
                                                                                <asp:Image ID="imgview" class="bs-tooltip" title="View Details" runat="server" AlternateText="View Details"
                                                                                    ImageUrl="~/App_Images/view.png" ImageAlign="AbsMiddle" /></a>
                                                                            <asp:ImageButton ID="idedit" class="bs-tooltip" title="Edit" runat="server" AlternateText="Edit"
                                                                                PostBackUrl='<%# "ApplicationEdit.aspx?id=" & Eval("ApplicationID") %>' CausesValidation="False"
                                                                                ImageUrl="~/App_Images/editicon.png" ImageAlign="AbsMiddle" />
                                                                            <asp:ImageButton ID="iddelete" class="bs-tooltip" title="Delete" runat="server" AlternateText="Delete"
                                                                                ImageAlign="AbsMiddle" ImageUrl="~/App_Images/deleteicon.png" CausesValidation="False"
                                                                                CommandName="Delete" CommandArgument='<%# Eval("ApplicationID") %>' ToolTip="Delete">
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
                        </ContentTemplate>
                    </asp:UpdatePanel>
                </div>
                <!-- /.container -->
            </div>
        </div>
    </form>
</body>
</html>
