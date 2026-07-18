<%@ Page Language="VB" %>

<%@ Register Src="~/admin/navtop.ascx" TagPrefix="uc1" TagName="navtop" %>
<%@ Register Src="~/admin/navside.ascx" TagPrefix="uc2" TagName="navside" %>
<%@ Register Assembly="AjaxControlToolkit" Namespace="AjaxControlToolkit" TagPrefix="cc1" %>

<script runat="server">

    Dim DAL As New DAL_ADM_Applications


    Protected Sub Clear_All_Fields()
        txtApplication.Text = ""
        txtApplicationCode.Text = ""
        txtApplicationDescription.Text = ""
        chkApplicationActive.Checked = False
        txtApplicationKey.Text = ""

    End Sub

    Protected Sub Button_Command(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.CommandEventArgs)

        Try
            Select Case e.CommandName.ToUpper



                Case "UPDATE"
                    Dim dt As DataTable = DAL.ADM_Applications_UpdateCheckIfExists(Session("UpdateID"), txtApplication.Text).Tables(0)
                    If dt.Rows.Count > 0 Then
                        'exists   
                        If dt.Rows(0).Item("ApplicationName").ToString = txtApplication.Text Then
                            lblInfo.Text = "The Application <b>(" & txtApplication.Text & ")</b> is already in use."

                            divInUse.Attributes("Style") = "DISPLAY:block"
                            Exit Sub
                        End If

                        Exit Sub
                    Else
                        'does not exist, proceed to save
                    End If

                    Dim _ADM_ApplicationsInfo As New ADM_ApplicationsInfo
                    With _ADM_ApplicationsInfo
                        .ApplicationID = Session("UpdateID")
                        .ApplicationName = txtApplication.Text
                        .ApplicationCode = txtApplicationCode.Text.ToUpper
                        .ApplicationKey = txtApplicationKey.Text
                        .ApplicationDescription = txtApplicationDescription.Text
                        .ApplicationActive = chkApplicationActive.Checked
                        .CreatedBy = Session("UserID")
                    End With


                    'Update Data
                    If DAL.ADM_Applications_Update(_ADM_ApplicationsInfo) Then
                        Clear_All_Fields()

                        btnUpdate1.Visible = False

                        Session("UpdateSuccess") = "True"
                        Response.Redirect("Applications.aspx", True)
                    Else

                        Session("UpdateSuccess") = "False"
                        Response.Redirect("Applications.aspx", True)
                    End If

                Case "CLOSE"

                    Response.Redirect("Applications.aspx", True)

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

            Dim dt As DataTable = DAL.ADM_Applications_Fetch(EditID).Tables(0)
            If dt.Rows.Count > 0 Then
                Clear_All_Fields()
                Dim _ADM_ApplicationsInfo As New ADM_ApplicationsInfo
                With _ADM_ApplicationsInfo

                    .ApplicationName = dt.Rows(0).Item("ApplicationName").ToString
                    .ApplicationCode = dt.Rows(0).Item("ApplicationCode").ToString
                    .ApplicationDescription = dt.Rows(0).Item("ApplicationDescription").ToString
                    .ApplicationKey = dt.Rows(0).Item("ApplicationKey").ToString
                    .ApplicationActive = dt.Rows(0).Item("ApplicationActive").ToString


                    txtApplication.Text = .ApplicationName
                    txtApplicationCode.Text = .ApplicationCode
                    txtApplicationDescription.Text = .ApplicationDescription
                    txtApplicationKey.Text = .ApplicationKey
                    chkApplicationActive.Checked = .ApplicationActive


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
    <title>Update Application</title>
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
                            <li class="current">Update Application</li>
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
                                                <i class="icon-reorder"></i>Update Application</h4>
                                            <div class="toolbar no-padding">
                                                <div class="btn-group">
                                                    <span class="btn btn-xs"><i class="icon-chevron-left"></i><a onclick="history.go(-1); return false;"
                                                        href="#">Go Back</a></span> <span class="btn btn-xs widget-collapse"><i class="icon-angle-down">
                                                        </i></span>
                                                </div>
                                            </div>
                                        </div>
                                        <div class="widget-content">
                                            <div class="alert alert-danger fade in" runat="server" id="divInUse" style="display: none">
                                                <i class="icon-remove close" data-dismiss="alert"></i><strong>Error!</strong>
                                                <asp:Label ID="lblInfo" runat="server" Text=""></asp:Label>
                                            </div>
                                            <div class="form-horizontal row-border">
                                                <div class="form-horizontal row-border">
                                                    <div class="form-group">
                                                        <label class="col-md-2 control-label">
                                                            Application : <span class="required">*</span></label>
                                                        <div class="col-md-4">
                                                            <asp:TextBox ID="txtApplication" runat="server" class="form-control input-width-80 required"></asp:TextBox>
                                                            <asp:RequiredFieldValidator ID="RequiredFieldValidator5" runat="server" ControlToValidate="txtApplication"
                                                                CssClass="RequiredFieldValidator" ErrorMessage="Application is Required" >Application is Required</asp:RequiredFieldValidator>
                                                        </div>
                                                        <label class="col-md-2 control-label">
                                                            Application Code : <span class="required">*</span></label>
                                                        <div class="col-md-4">
                                                            <asp:TextBox ID="txtApplicationCode" runat="server" class="form-control input-width-50 required"></asp:TextBox>
                                                            <asp:RequiredFieldValidator ID="RequiredFieldValidator2" runat="server" ControlToValidate="txtApplicationCode"
                                                                CssClass="RequiredFieldValidator" ErrorMessage="Application Code is Required" >Application Code is Required</asp:RequiredFieldValidator>
                                                        </div>
                                                    </div>
                                                    <div class="form-group">
                                                        <label class="col-md-2 control-label">
                                                            Application Key : <span class="required">*</span></label>
                                                        <div class="col-md-4">
                                                            <asp:TextBox ID="txtApplicationKey" class="form-control input-width-80" Enabled="false"
                                                                runat="server" ForeColor="Green"></asp:TextBox>
                                                        </div>
                                                        <label class="col-md-2 control-label">
                                                            Description : <span class="required">*</span></label>
                                                        <div class="col-md-4">
                                                            <asp:TextBox ID="txtApplicationDescription" runat="server" class="form-control input-width-100 required"
                                                                TextMode="MultiLine"></asp:TextBox>
                                                            <asp:RequiredFieldValidator ID="RequiredFieldValidator3" runat="server" 
                                                                CssClass="RequiredFieldValidator" ErrorMessage="Application Description is Required"
                                                                ControlToValidate="txtApplicationDescription">Application Description is Required</asp:RequiredFieldValidator>
                                                        </div>
                                                    </div> 
                                                    <div class="form-group">
                                                        <label class="col-md-2 control-label">
                                                            Active ? : <span class="required"></span>
                                                        </label>
                                                        <div class="col-md-4">
                                                            <asp:CheckBox ID="chkApplicationActive" runat="server"></asp:CheckBox>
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

    <script type="text/javascript">
        function pageLoad() {
            var prm = Sys.WebForms.PageRequestManager.getInstance();
            prm.add_initializeRequest(onEachRequest);
        }
    </script>

</body>
</html>
