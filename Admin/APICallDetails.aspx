<%@ Page Language="VB" %>

<%@ Register Src="~/admin/navtop.ascx" TagPrefix="uc1" TagName="navtop" %>
<%@ Register Src="~/admin/navside.ascx" TagPrefix="uc2" TagName="navside" %>

<script runat="server"> 
  
    Dim DAL As New DAL_P4P_APICalls
  
    Protected Sub FetchDetails()
        Try
            'Clear_All_Fields()
            tbDetails.Visible = False
            
            ltrInfo.Text = ""
            divInfo.Attributes("Style") = "DISPLAY:none"
            
            Dim TheID As String = Request.QueryString("id")
            If IsNumeric(TheID) = False Then
                tbDetails.Visible = False
                ltrInfo.Text = "Invalid request."
                divInfo.Attributes("Style") = "DISPLAY:block"
                Exit Sub
            End If
            
            
            'Get Dataset      
            Dim ds As DataSet = DAL.P4P_APICalls_Fetch(TheID)
            If ds.Tables(0).Rows.Count > 0 Then
                Clear_All_Fields()
                Dim _P4P_APICallsInfo As New P4P_APICallsInfo
                With _P4P_APICallsInfo
                     
                    
                    
                    Dim DateCreated As String = ds.Tables(0).Rows(0).Item("DateCreated").ToString
                    Dim ApplicationName As String = ds.Tables(0).Rows(0).Item("ApplicationName").ToString
                    Dim APICallID As String = ds.Tables(0).Rows(0).Item("APICallID").ToString
                    Dim TransactionSuccessful As String = ds.Tables(0).Rows(0).Item("TransactionSuccessful").ToString
                    Dim APIType As String = ds.Tables(0).Rows(0).Item("APIType").ToString
                    Dim Narration As String = ds.Tables(0).Rows(0).Item("Narration").ToString
                    Dim StatusCode As String = ds.Tables(0).Rows(0).Item("StatusCode").ToString
                    Dim StatusMessage As String = ds.Tables(0).Rows(0).Item("StatusMessage").ToString
                    Dim RequestJSONString As String = ds.Tables(0).Rows(0).Item("RequestJSONString").ToString
                    Dim ResponseJSONString As String = ds.Tables(0).Rows(0).Item("ResponseJSONString").ToString
                    Dim RequestDate As String = ds.Tables(0).Rows(0).Item("RequestDate").ToString
                    Dim ResponseDate As String = ds.Tables(0).Rows(0).Item("ResponseDate").ToString
                    Dim DurationInSeconds As String = ds.Tables(0).Rows(0).Item("DurationInSeconds").ToString
                    Dim IPAddress As String = ds.Tables(0).Rows(0).Item("IPAddress").ToString
                    
                 
                  
                   
                     
                    If DateCreated <> "" Then lblDateCreated.Text = Format(CDate(DateCreated), "dd-MMM-yyyy | hh:mm:ss tt")
                    If ApplicationName <> "" Then lblApplicatioName.Text = ApplicationName
                    If APICallID <> "" Then lblAPICallID.Text = APICallID
                    If TransactionSuccessful <> "" Then lblTransactionSuccessful.Text = APP_BLL.EvalYesNo(TransactionSuccessful)
                    If TransactionSuccessful <> "" Then lblTransactionSuccessful.BackColor = APP_BLL.EvalYesNoColor(TransactionSuccessful)
                    If TransactionSuccessful <> "" Then lblTransactionSuccessful.ForeColor = System.Drawing.Color.White
                    If APIType <> "" Then lblAPIType.Text = APIType
                    If APIType <> "" Then lblAPIType.CssClass = APP_BLL.EvalInfoClass(APIType)
                    If Narration <> "" Then lblNarration.Text = Narration
                    If StatusCode <> "" Then lblStatusCode.Text = StatusCode
                    If StatusMessage <> "" Then lblStatusMessage.Text = StatusMessage
                    If RequestJSONString <> "" Then txtRequestJSONString.Text = RequestJSONString
                    If ResponseJSONString <> "" Then txtResponseJSONString.Text = ResponseJSONString
                    If RequestDate <> "" Then lblRequestDate.Text = Format(CDate(RequestDate), "dd-MMM-yyyy | hh:mm:ss tt")
                    If ResponseDate <> "" Then lblResponseDate.Text = Format(CDate(ResponseDate), "dd-MMM-yyyy | hh:mm:ss tt")
                    If DurationInSeconds <> "" Then lblDurationInSeconds.Text = DurationInSeconds
                    If IPAddress <> "" Then lblIPAddress.Text = IPAddress
                    
                    tbDetails.Visible = True
                     
                    
                End With

            Else
                'No Data Returned
                tbDetails.Visible = False
                
                ltrInfo.Text = "No record found."
                divInfo.Attributes("Style") = "DISPLAY:block"
            End If
            
             
        Catch ex As Exception
            APP_BLL.WriteLog(ex.Message + ex.StackTrace)
        End Try

    End Sub
   
    Protected Sub Clear_All_Fields()
        
        lblDateCreated.Text = "-"
        lblApplicatioName.Text = "-"
        lblAPICallID.Text = "-"
        lblTransactionSuccessful.Text = "-"
        lblAPIType.Text = "-"
        lblNarration.Text = "-"
        lblStatusCode.Text = "-"
        lblStatusMessage.Text = "-"
        
        txtRequestJSONString.Text = "-"
        txtResponseJSONString.Text = "-" 
        lblRequestDate.Text = "-"
        lblResponseDate.Text = "-"
        lblDurationInSeconds.Text = "-"
        lblIPAddress.Text = "-"
      
 
          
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
    <title>API Call Details</title>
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
                            <li><i class="icon-folder-open"></i><a href="APICallReports.aspx">API Call Report</a></li>
                            <li class="current">Details</li>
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
                                                <i class="icon-reorder"></i>API Call Details</h4>
                                            <div class="toolbar no-padding">
                                                <div class="btn-group">
                                                    <span class="btn btn-xs"><i class="icon-chevron-left"></i><a onclick="history.go(-1); return false;"
                                                        href="#">Go Back</a></span> <span class="btn btn-xs widget-collapse"><i class="icon-angle-down">
                                                        </i></span>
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
                                                    <label class="col-md-2 control-label">
                                                        Date :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblDateCreated" runat="server" Font-Bold="True"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        API Call ID :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblAPICallID" runat="server" Font-Bold="True"></asp:Label>
                                                    </div>
                                                </div> 
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Application :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblApplicatioName" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Transaction Successful? :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblTransactionSuccessful" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        API Type :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblAPIType" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Narration :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblNarration" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Status Code :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblStatusCode" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                       Status Message :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblStatusMessage" runat="server"></asp:Label>
                                                    </div>
                                                </div> 
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Request JSON :
                                                    </label>
                                                    <div class="col-md-10 form-control-static">
                                                        <asp:TextBox ID="txtRequestJSONString" TextMode="MultiLine" Height="150px" Enabled="False"
                                                            runat="server" class="form-control input-width-100 required"></asp:TextBox>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Response JSON :
                                                    </label>
                                                    <div class="col-md-10 form-control-static">
                                                        <asp:TextBox ID="txtResponseJSONString" TextMode="MultiLine" Height="150px" Enabled="False"
                                                            runat="server" class="form-control input-width-100 required"></asp:TextBox>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Request Date :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblRequestDate" runat="server"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Response Date :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblResponseDate" runat="server"></asp:Label>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                      Duration (Seconds) :
                                                    </label>
                                                    <div class="col-md-4 form-control-static"> 
                                                        <asp:Label ID="lblDurationInSeconds" runat="server" Font-Bold="True" ForeColor="Red"></asp:Label> 
                                                        <asp:Label ID="Label2" runat="server" Text="second(s)" Font-Bold="True" ForeColor="Red"></asp:Label>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        IP Address :
                                                    </label>
                                                    <div class="col-md-4 form-control-static">
                                                        <asp:Label ID="lblIPAddress" runat="server"></asp:Label>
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
</body>
</html>
