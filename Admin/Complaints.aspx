<%@ Page Language="VB" %>

<%@ Register Src="~/admin/navtop.ascx" TagPrefix="uc1" TagName="navtop" %>
<%@ Register Src="~/admin/navside.ascx" TagPrefix="uc2" TagName="navside" %>
<%@ Register Assembly="RJS.Web.WebControl.PopCalendar" Namespace="RJS.Web.WebControl" TagPrefix="rjs" %>
<script runat="server">

    Dim DAL As New DAL_CUS_Customers


    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs)
        Try
            If Not IsPostBack Then
                Load_GridView_Main()

            End If
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try
    End Sub



    Protected Sub Load_GridView_Main()
        Try
            'Clear the GridView

            rptGridView1.DataSource = Nothing
            rptGridView1.DataBind()

            'Get Dataset

            Dim dt As DataTable = DAL.ADM_Complaints_Fetch(0).Tables(0)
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
        lblCmplaindate.Text = ""
        lblName.Text = " "
        LblEmail.Text = " "
        lblCompType.Text = " "
        lblPhone.Text = " "
        txtResolveComme.Text = ""
    End Sub

    Protected Sub Button_Command(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.CommandEventArgs)

        divAddSuccess.Attributes("Style") = "DISPLAY:none"
        divAddUpdate.Attributes("Style") = "DISPLAY:none"
        divAddError.Attributes("Style") = "DISPLAY:none"

        Try
            Select Case e.CommandName.ToUpper


                Case "SUBMIT"

                    Dim _CustomerComplains As New CustomerComplains
                    With _CustomerComplains
                        .ResolutionInfo = txtResolveComme.Text
                        .ComplaintId = Session("ComplaintId")
                        If chkResolved.Checked = True Then
                            .ComplianState = 2
                        Else
                            .ComplianState = 1
                        End If
                        .ResolvedBy = Session("UserID")
                    End With
                    If APP_BLL.SendEmail_ComplainResp(LblEmail.Text, txtResolveComme.Text) Then
                        If DAL.ADM_Complaints_SubmitComment(_CustomerComplains) Then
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
                    Else
                        divAddSuccess.Attributes("Style") = "DISPLAY:none"
                        divAddUpdate.Attributes("Style") = "DISPLAY:none"
                        divAddError.Attributes("Style") = "DISPLAY:block"
                    End If


                Case Else

            End Select
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)


        End Try

    End Sub


    Protected Sub rptGridView1_ItemCommand(ByVal source As Object, ByVal e As System.Web.UI.WebControls.RepeaterCommandEventArgs)
        Try
            divAddSuccess.Attributes("Style") = "DISPLAY:none"
            divAddError.Attributes("Style") = "DISPLAY:none"

            Select Case e.CommandName.ToUpper

                Case "DETAIL"
                    Dim ComplaintId As Integer = e.CommandArgument
                    Session("ComplaintId") = ComplaintId
                    Dim dt As DataTable = DAL.ADM_Complaints_Fetch(ComplaintId).Tables(0)
                    If dt.Rows.Count > 0 Then
                        Clear_All_Fields()
                        Dim _CustomerComplains As New CustomerComplains
                        With _CustomerComplains
                            .AddationallyInfo = dt.Rows(0).Item("AddationallyInfo").ToString
                            .ComplainDate = dt.Rows(0).Item("ComplainDate").ToString
                            .ComplaintId = dt.Rows(0).Item("ComplaintId").ToString
                            .ComplianState = dt.Rows(0).Item("ComplianState").ToString
                            ''.CustomerId = dt.Rows(0).Item("CustomerId").ToString
                            .Email = dt.Rows(0).Item("Email").ToString
                            ''.MerchantId = dt.Rows(0).Item("MerchantId").ToString
                            .Name = dt.Rows(0).Item("Name").ToString
                            .MeterNumber = dt.Rows(0).Item("MeterNumber").ToString
                            .Phone = dt.Rows(0).Item("Phone").ToString
                            .ResolutionDate = dt.Rows(0).Item("ResolutionDate").ToString
                            .ResolutionInfo = dt.Rows(0).Item("ResolutionInfo").ToString
                            .TypeOfComplaint = dt.Rows(0).Item("TypeOfComplaint").ToString



                            LblEmail.Text = .Email
                            lblName.Text = .Name
                            lblPhone.Text = .Phone
                            lblCmplaindate.Text = .ComplainDate
                            lblCompType.Text = .TypeOfComplaint
                            '' LblName.Text = .name
                        End With
                    Else
                        'No Data Returned
                    End If

                Case "CLOSETICKET"
                    Dim ComplaintId As Integer = e.CommandArgument
                    Session("ComplaintId") = ComplaintId
                    If DAL.ADM_Complaints_UpdateStatus(ComplaintId, 3) Then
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

            End Select
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)


        End Try

    End Sub



    Protected Sub chkInprogress_CheckedChanged(sender As Object, e As EventArgs)

        If chkInprogress.Checked = True Then
            chkResolved.Checked = False
        Else
            chkResolved.Checked = True
        End If

    End Sub


    Protected Sub chkResolved_CheckedChanged(sender As Object, e As EventArgs)

        If chkResolved.Checked = True Then
            chkInprogress.Checked = False
        Else
            chkInprogress.Checked = True
        End If
    End Sub
</script>

<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0, minimum-scale=1.0, maximum-scale=1.0, user-scalable=0" />
    <title>Customer Complaints</title>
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

    <script type="text/javascript" src="../plugins/validation/jquery.validate.min.js"></script>

    <script type="text/javascript" src="../plugins/validation/additional-methods.min.js"></script>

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
                            <li class="current">Details</li>
                        </ul>
                    </div>
                    <!-- /Breadcrumbs line -->
                    <br />
                    <asp:UpdatePanel ID="UpdatePanel1" runat="server">
                        <ContentTemplate>
                            <!-- /Page Content -->
                      
                            <!-- /Page Content -->
                            <div class="row">
                                <div class="col-md-12">
                                    <div class="widget box">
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
                                        <div class="widget-header">
                                            <h4>
                                                <i class="icon-reorder"></i>Complaints Details</h4>
                                            <div class="toolbar no-padding">
                                                <div class="btn-group">
                                                </div>
                                            </div>
                                        </div>
                                        <div class="widget-content">
                                            <div class="alert alert-warning fade in" runat="server" id="divInfo" style="display: none">
                                                <strong>
                                                    <asp:Literal ID="ltrInfo" runat="server"></asp:Literal></strong>
                                            </div>
                                            <div runat="server" id="tbDetails" class="form-horizontal row-border">
                                                <div class="form-group">
                                                    <label class="col-md-1 control-label">
                                                        Name:
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                        <asp:Label ID="lblName" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
                                                   
                                                     <label class="col-md-1 control-label">
                                                        Phone :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                        <asp:Label ID="lblPhone" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>

                                                     
                                                    <label class="col-md-2 control-label">
                                                        Email :
                                                    </label>
                                                    <div class="col-md-3 form-control-static">
                                                        <asp:Label ID="LblEmail" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                   
                                                     <label class="col-md-1 control-label">
                                                        Resolved By :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                         <asp:Label ID="lblResolvedby" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-1 control-label">
                                                      Date :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                        <asp:Label ID="lblCmplaindate" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Complain Type :
                                                    </label>
                                                    <div class="col-md-2 form-control-static">
                                                        <asp:Label ID="lblCompType" Font-Bold="True" runat="server"></asp:Label>
                                                    </div>
                                                   
                                                </div>
                                                   
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Resolution Comment :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:TextBox ID="txtResolveComme" Width="90%" runat="server" TextMode="MultiLine" Font-Bold="True"></asp:TextBox>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        In progress :
                                                    </label>
                                                    <div class="col-md-1 form-control-static">
                                                        <asp:CheckBox ID="chkInprogress" Checked="true" runat="server" AutoPostBack="true"  OnCheckedChanged="chkInprogress_CheckedChanged" />
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Resolved :
                                                    </label>
                                                    <div class="col-md-1 form-control-static">
                                                        <asp:CheckBox ID="chkResolved" Checked="false" runat="server" AutoPostBack="true" OnCheckedChanged="chkResolved_CheckedChanged" />
                                                      </div>
                                                </div>
                                              
                                              <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                    </label>
                                                    <div class="col-md-3">
                                                        <asp:Button ID="btnInvest"  runat="server" CommandName="SUBMIT" OnCommand="Button_Command"
                                                            Text="SUBMIT" class="btn btn-lg btn-primary btn-notification pull-left" />
                                                    
                                                  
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
                            <!-- /Page Content -->
                              
                            
                            <div class="row">
                                <div class="col-md-12">
                                    <div class="widget box">
                                        <div class="widget-header">
                                            <div class="btn-group col-md-9">
                                            <h4>
                                                <i class="icon-reorder"></i>Pending Complaints</h4>
                                                </div>
                                        </div>
                                        <div class="widget-content">
                                            <div class="panel-collapse collapse in">
                                                <div class="panel-body no-padding">
                                                    <table class="table table-striped table-bordered table-hover datatable">
                                                        <thead>
                                                            <tr>
                                                                <th width="5%" class="align-center">S/N</th>
                                                                
                                                                <th width="10%">Name</th>
                                                                <th width="10%">Type of Complaint</th>                                                                
                                                                <th width="35%" >Info</th>                                                             
                                                                <th width="10%">Email</th>    
                                                                <th width="10%">Phone</th> 
                                                                <th width="5%">Status</th>
                                                                <th width="5%">Actions</th>
                                                            </tr>
                                                        </thead>
                                                        <tbody>
                                                            <asp:Repeater ID="rptGridView1" runat="server" OnItemCommand="rptGridView1_ItemCommand">
                                                                <ItemTemplate>
                                                                    <tr>
                                                                        <td width="5%" class="align-center">
                                                                            <%#Container.ItemIndex + 1%>
                                                                        </td>                                                                       
                                                                         <td  width="10%">
                                                                            <asp:Label ID="Label3" Width="100%" runat="server" Text='<%# Eval("Name")%>'></asp:Label>
                                                                        </td>                                                                                                                                             
                                                                        <td  width="10%" >
                                                                            <asp:Label ID="Label4" Width="100%" runat="server" Text='<%# Eval("TypeOfComplaint")%>'></asp:Label>
                                                                        </td>
                                                                        <td  width="35%">
                                                                            <asp:Textbox ID="txtInfo" ReadOnly="true"  Width="100%" Wrap="true" runat="server" MaxHeight="10"  TextMode="MultiLine" Text='<%# Eval("AddationallyInfo")%>'></asp:Textbox>
                                                                        </td>
                                                                        <td  width="10%" >
                                                                            <asp:Label ID="Label7" Width="100%" runat="server" Text='<%# Eval("Email")%>'></asp:Label>
                                                                        </td>
                                                                         <td  width="10%" >
                                                                            <asp:Label ID="Label1" Width="100%" runat="server" Text='<%# Eval("Phone")%>'></asp:Label>
                                                                        </td>
                                                                       
                                                                         <td  width="5%" >
                                                                            <asp:Label ID="Label8" Width="100%"  ToolTip='<%# APP_BLL.EvalComplainTip(Eval("ComplianState"))%>' 
                                                                                ForeColor='<%# APP_BLL.EvalComplainNoColor(Eval("ComplianState")) %>' runat="server" Text='<%# APP_BLL.EvalComplainText(Eval("ComplianState"))%>' ></asp:Label>
                                                                        </td>

                                                                        <td width="5%"  class="align-center">
                                                                            <asp:ImageButton ID="idview" class="bs-tooltip" title="View Details" runat="server" AlternateText="View Details"
                                                                                CausesValidation="False" ImageUrl="~/App_Images/view.png" ImageAlign="AbsMiddle"
                                                                                CommandArgument='<%# Eval("ComplaintId") %>' CommandName="Detail" />  
                                                                            
                                                                            <asp:ImageButton ID="idproc" class="bs-tooltip" title="Close Complaint" runat="server" AlternateText="Close Complaint"
                                                                                CausesValidation="False" ImageUrl="~/App_Images/icon_solutions_16px.gif" ImageAlign="AbsMiddle"
                                                                                CommandArgument='<%# Eval("ComplaintId") %>' CommandName="CLOSETICKET" />     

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
                            <!--=== Page Content ===-->

                        </ContentTemplate>
                    </asp:UpdatePanel>
                </div>
                <!-- /.container -->
            </div>
        </div>
    </form>
</body>
</html>
