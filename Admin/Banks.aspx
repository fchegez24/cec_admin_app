<%@ Page Language="VB" %>

<%@ Register Src="~/admin/navtop.ascx" TagPrefix="uc1" TagName="navtop" %>
<%@ Register Src="~/admin/navside.ascx" TagPrefix="uc2" TagName="navside" %>

<script runat="server">
 
    Dim DAL As New DAL_ADM_Banks 
 
    Protected Sub Load_GridView_Main()
        Try
            'Clear the GridView
            rptGridView1.DataSource = Nothing
            rptGridView1.DataBind()
            
            'Get Dataset
            Dim dt As DataTable = DAL.ADM_Banks_Fetch(0).Tables(0)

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
        txtBankName.Text = ""
        txtBankCode.Text = ""
        txtBankCBNCode.Text = ""
        chkBankActive.Checked = False
    End Sub
      
    Protected Sub Button_Command(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.CommandEventArgs)
        
        divAddSuccess.Attributes("Style") = "DISPLAY:none"
        divAddUpdate.Attributes("Style") = "DISPLAY:none"
        divAddError.Attributes("Style") = "DISPLAY:none"
            
        Try
            Select Case e.CommandName.ToUpper
            
                
                Case "SAVE"
                    Dim _ADM_BanksInfo As New ADM_BanksInfo
                    With _ADM_BanksInfo
                        .BankName = txtBankName.Text
                        .BankCode = txtBankCode.Text
                        .BankCBNCode = txtBankCBNCode.Text
                        .BankActive = chkBankActive.Checked
                        .CreatedBy = Session("UserID")
                    End With

                    
                    'Add/Insert Data
                    If DAL.ADM_Banks_Insert(_ADM_BanksInfo) Then
                        divAddSuccess.Attributes("Style") = "DISPLAY:block"
                        divAddUpdate.Attributes("Style") = "DISPLAY:none"
                        divAddError.Attributes("Style") = "DISPLAY:none"
                        APP_BLL.SendEmail_NewBankAdd(txtBankName.Text, txtBankCode.Text)
                        Load_GridView_Main()
                        Clear_All_Fields()
                    Else
                        divAddSuccess.Attributes("Style") = "DISPLAY:none"
                        divAddUpdate.Attributes("Style") = "DISPLAY:none"
                        divAddError.Attributes("Style") = "DISPLAY:block"
                    End If

                     
            
                Case "UPDATE"
                    Dim _ADM_BanksInfo As New ADM_BanksInfo
                    With _ADM_BanksInfo
                        .BankID = Session("UpdateID")
                        .BankName = txtBankName.Text
                        .BankCode = txtBankCode.Text
                        .BankCBNCode = txtBankCBNCode.Text
                        .BankActive = chkBankActive.Checked
                        .CreatedBy = Session("UserID")
                    End With


                    
                    'Update Data
                    If DAL.ADM_Banks_Update(_ADM_BanksInfo) Then
                        divAddSuccess.Attributes("Style") = "DISPLAY:none"
                        divAddUpdate.Attributes("Style") = "DISPLAY:block"
                        divAddError.Attributes("Style") = "DISPLAY:none"
                        Load_GridView_Main()
                        Clear_All_Fields()
            
                        btnSave1.Visible = True
                        btnUpdate1.Visible = False
                        btnCancel.Visible = False
                    Else
                        divAddSuccess.Attributes("Style") = "DISPLAY:none"
                        divAddUpdate.Attributes("Style") = "DISPLAY:none"
                        divAddError.Attributes("Style") = "DISPLAY:block"
                    End If
                    
                    
                Case "CLOSE"
                    
                    Clear_All_Fields()
                    btnSave1.Visible = True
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
             
    End Sub
    

    Protected Sub rptGridView1_ItemCommand(ByVal source As Object, ByVal e As System.Web.UI.WebControls.RepeaterCommandEventArgs)
        Try
            divViewSuccess.Attributes("Style") = "DISPLAY:none"
            divViewError.Attributes("Style") = "DISPLAY:none"
            
            Select Case e.CommandName.ToUpper
                            
                Case "EDIT" 'For Gridview Edit
                
                    Dim EditID As Integer = e.CommandArgument
                    Session("UpdateID") = EditID
                    
                    btnSave1.Visible = False
                    btnUpdate1.Visible = True
                                    
                    Dim dt As DataTable = DAL.ADM_Banks_Fetch(EditID).Tables(0)
                    If dt.Rows.Count > 0 Then
                        Clear_All_Fields()
                        Dim _ADM_BanksInfo As New ADM_BanksInfo
                        With _ADM_BanksInfo
                            
                            
                            .BankActive = dt.Rows(0).Item("BankActive").ToString
                            .BankName = dt.Rows(0).Item("BankName").ToString
                            .BankCode = dt.Rows(0).Item("BankCode").ToString
                            .BankCBNCode = dt.Rows(0).Item("BankCBNCode").ToString
                            
                            txtBankName.Text = .BankName
                            txtBankCode.Text = .BankCode
                            txtBankCBNCode.Text = .BankCBNCode
                            chkBankActive.Checked = .BankActive
                               
                               
                        End With

                    Else
                        'No Data Returned
                    End If
  
                    btnSave1.Visible = False
                    btnUpdate1.Visible = True
                    btnCancel.Visible = True
           
                 
                    
           
                Case "DELETE" 'For Gridview Delete
            
                    Dim DeleteID As Integer = e.CommandArgument
                    
                    'Do Delete
                    If DAL.ADM_Banks_Delete(DeleteID) Then
                        divViewSuccess.Attributes("Style") = "DISPLAY:block"
                        divViewError.Attributes("Style") = "DISPLAY:none"
                        Load_GridView_Main()
                        Clear_All_Fields()
                        btnSave1.Visible = True
                        btnUpdate1.Visible = False
                        btnCancel.Visible = False
           
                    Else
                        divViewSuccess.Attributes("Style") = "DISPLAY:none"
                        divViewError.Attributes("Style") = "DISPLAY:block"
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
                Load_GridView_Main()
                 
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
    <title>Banks</title>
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
                            <li class="current">Banks</li>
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
                                                <i class="icon-reorder"></i>Add Bank</h4>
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
                                                        Bank : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:TextBox ID="txtBankName" runat="server" class="form-control input-width-80 required"></asp:TextBox><asp:RequiredFieldValidator
                                                            ID="RequiredFieldValidator1" runat="server" CssClass="RequiredFieldValidator"
                                                            ControlToValidate="txtBankName" ErrorMessage="Bank is Required"> Bank is Required</asp:RequiredFieldValidator>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Bank Code : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:TextBox ID="txtBankCode" runat="server" class="form-control input-width-50 required"></asp:TextBox><asp:RequiredFieldValidator
                                                            ID="RequiredFieldValidator2" runat="server" CssClass="RequiredFieldValidator"
                                                            ControlToValidate="txtBankCode" ErrorMessage="Bank Code is Required"> Bank Code is Required</asp:RequiredFieldValidator>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                        Bank CBN Code : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:TextBox ID="txtBankCBNCode" runat="server" class="form-control input-width-50 required"></asp:TextBox><asp:RequiredFieldValidator
                                                            ID="RequiredFieldValidator4" runat="server" CssClass="RequiredFieldValidator"
                                                            ControlToValidate="txtBankCBNCode" ErrorMessage="Bank CBN Code is Required">Bank CBN Code is Required</asp:RequiredFieldValidator>
                                                        <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender1" runat="server"
                                                            ValidChars="1234567890" FilterType="Custom" TargetControlID="txtBankCBNCode">
                                                        </ajaxToolkit:FilteredTextBoxExtender>
                                                    </div>
                                                    <label class="col-md-2 control-label">
                                                        Active? : <span class="required"></span>
                                                    </label>
                                                    <div class="col-md-3">
                                                        <asp:CheckBox ID="chkBankActive" runat="server"></asp:CheckBox>
                                                    </div>
                                                </div>
                                                <div class="form-group">
                                                    <label class="col-md-2 control-label">
                                                    </label>
                                                    <div class="col-md-10">
                                                        <asp:Button ID="btnSave1" runat="server" CommandName="SAVE" OnCommand="Button_Command"
                                                            Text="SAVE" class="btn btn-lg btn-primary btn-notification pull-left" />
                                                        <asp:Button ID="btnUpdate1" runat="server" Text="UPDATE" CommandName="UPDATE" OnCommand="Button_Command"
                                                            class="btn btn-lg btn-primary btn-notification" Visible="False"></asp:Button>
                                                        <asp:Button ID="btnCancel" runat="server" CausesValidation="False" Text="CANCEL"
                                                            CommandName="CLOSE" class="btn btn-lg btn-primary btn-notification" OnCommand="Button_Command"
                                                            Visible="False"></asp:Button>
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
                            <div class="row">
                                <div class="col-md-12">
                                    <div class="widget box">
                                        <div class="widget-header">
                                            <h4>
                                                <i class="icon-reorder"></i>Banks</h4>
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
                                                                <th class="align-center">
                                                                    S/N</th>
                                                                <th>
                                                                    Bank</th>
                                                                <th class="align-center">
                                                                    Bank Code</th>
                                                                <th class="align-center">
                                                                    CBN Code</th>
                                                                <th class="align-center">
                                                                    Active</th>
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
                                                                            <asp:Literal ID="Literal1" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("BankName"))%>'></asp:Literal>
                                                                        </td>
                                                                        <td class="align-center">
                                                                            <asp:Literal ID="Literal2" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("BankCode"))%>'></asp:Literal>
                                                                        </td>
                                                                        <td class="align-center">
                                                                            <asp:Literal ID="Literal3" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("BankCBNCode"))%>'></asp:Literal>
                                                                        </td>
                                                                        <td class="align-center">
                                                                            <asp:Label ID="lblBankActive" runat="server" CssClass='<%# APP_BLL.EvalYesNoClass(Eval("BankActive")) %>'
                                                                                Text='<%# APP_BLL.EvalYesNo(Eval("BankActive")) %>' Font-Bold="True" ForeColor="White"></asp:Label>
                                                                        </td>
                                                                        <td class="align-center">
                                                                            <asp:ImageButton ID="idedit" class="bs-tooltip" title="Edit" runat="server" AlternateText="Edit"
                                                                                CausesValidation="False" ImageUrl="~/App_Images/editicon.png" ImageAlign="AbsMiddle"
                                                                                CommandArgument='<%# Eval("BankID") %>' CommandName="Edit" />
                                                                            <asp:ImageButton ID="iddelete" class="bs-tooltip" title="Delete" runat="server" AlternateText="Delete"
                                                                                ImageAlign="AbsMiddle" ImageUrl="~/App_Images/deleteicon.png" CausesValidation="False"
                                                                                CommandName="Delete" CommandArgument='<%# Eval("BankID") %>' ToolTip="Delete"></asp:ImageButton>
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

    <script type="text/javascript">
        function pageLoad() {
            var prm = Sys.WebForms.PageRequestManager.getInstance();
            prm.add_initializeRequest(onEachRequest);
        }
    </script>

</body>
</html>
