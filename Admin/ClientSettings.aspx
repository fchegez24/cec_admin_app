<%@ Page Language="VB" %> 

<%@ Register Src="~/admin/navtop.ascx" TagPrefix="uc1" TagName="navtop" %>
<%@ Register Src="~/admin/navside.ascx" TagPrefix="uc2" TagName="navside" %>

<script runat="server">

    Dim DAL As New DAL_ADM_MerchantSetting

    Public Sub FetchMerchants()   'for loading dropdowns
        Try
            Dim Li As ListItem
            Li = New ListItem
            Li.Value = "0"
            Li.Text = "-- Select --"
            drpMechant.AppendDataBoundItems = True
            drpMechant.Items.Clear()
            drpMechant.Items.Add(Li)

            Dim ADM_MERC As New DAL_ADM_Merchants
            Dim ds As DataSet = ADM_MERC.ADM_Merchants_Fetch(0)
            If Not ds Is Nothing And ds.Tables(0).Rows.Count > 0 Then
                With drpMechant
                    .DataSource = ds.Tables(0)
                    .DataTextField = "MerchantName"
                    .DataValueField = "MerchantID"
                    .DataBind()
                End With
            End If
            ds.Dispose()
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
            Dim dt As DataTable = DAL.ADM_MechantSetting_Fetch(0).Tables(0)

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
        drpMechant.SelectedValue = 0
        drpSetCat.SelectedValue = 0
        txtSettingName.Text = ""
        txtSettingValue.Text = ""
        chkActive.Checked = False
    End Sub

    Protected Sub Button_Command(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.CommandEventArgs)

        divAddSuccess.Attributes("Style") = "DISPLAY:none"
        divAddUpdate.Attributes("Style") = "DISPLAY:none"
        divAddError.Attributes("Style") = "DISPLAY:none"

        Try
            Select Case e.CommandName.ToUpper


                Case "SAVE"
                    Dim _ADM_MerchankSetting As New ADM_MerchankSetting
                    With _ADM_MerchankSetting
                        .MerchantID = drpMechant.SelectedValue
                        .ParamCat = drpSetCat.SelectedItem.Text
                        .ParamName = txtSettingName.Text
                        .ParamValue = txtSettingValue.Text
                        .ParamActive = chkActive.Checked
                        .DateCreated = Now.Date
                        .CreatedBy = Session("UserID")
                    End With


                    'Add/Insert Data
                    If DAL.ADM_MechantSetting_Insert(_ADM_MerchankSetting) Then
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
                    Dim _ADM_MerchankSetting As New ADM_MerchankSetting
                    With _ADM_MerchankSetting
                        .MerchantID = drpMechant.SelectedValue
                        .ParamCat = drpSetCat.SelectedItem.Text
                        .ParamName = txtSettingName.Text
                        .ParamValue = txtSettingValue.Text
                        .ParamActive = chkActive.Checked
                        .DateCreated = Now.Date
                        .CreatedBy = Session("UserID")
                    End With


                    'Update Data
                    If DAL.ADM_MechantSetting_Update(_ADM_MerchankSetting) Then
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
                    Dim SettingID As Integer = e.CommandArgument
                    Session("UpdateID") = SettingID
                    btnSave1.Visible = False
                    btnUpdate1.Visible = True
                    Dim dt As DataTable = DAL.ADM_MechantSetting_Fetch(SettingID).Tables(0)
                    If dt.Rows.Count > 0 Then
                        Clear_All_Fields()
                        Dim _ADM_MerchankSetting As New ADM_MerchankSetting
                        With _ADM_MerchankSetting
                            .SettingID = dt.Rows(0).Item("SettingID").ToString
                            .MerchantID = dt.Rows(0).Item("MerchantID").ToString
                            .ParamCat = dt.Rows(0).Item("ParamCat").ToString
                            .ParamName = dt.Rows(0).Item("ParamName").ToString
                            .ParamValue = dt.Rows(0).Item("ParamValue").ToString
                            .ParamActive = dt.Rows(0).Item("ParamActive").ToString

                            drpMechant.SelectedValue = .MerchantID
                            drpSetCat.SelectedItem.Text = .ParamCat
                            txtSettingName.Text = .ParamName
                            txtSettingValue.Text = .ParamValue
                            chkActive.Checked = .ParamActive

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
                    If DAL.ADM_MechantSetting_Delete(DeleteID) Then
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
                FetchMerchants()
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
    <title>Merchant Settings</title>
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
                            <li class="current">Client Setting</li>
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
                                                <i class="icon-reorder"></i>Add Merchant Setting</h4>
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
                                                        Mechant : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:DropDownList ID="drpMechant" runat="server" class="form-control input-width-80">
                                                            <asp:ListItem Value="0">-- Select --</asp:ListItem>
                                                        </asp:DropDownList>
                                                        <asp:RequiredFieldValidator ID="RequiredFieldValidator3" runat="server" InitialValue="0"
                                                            ErrorMessage="Merchant is Required" ControlToValidate="drpMechant">Merchant is Required</asp:RequiredFieldValidator>
                                                    </div>

                                                    <label class="col-md-2 control-label">
                                                        Setting Category : <span class="required">*</span></label>
                                                    <div class="col-md-4">
                                                        <asp:DropDownList ID="drpSetCat" runat="server" class="form-control input-width-80">
                                                             <asp:ListItem Value="0">-- Select --</asp:ListItem>
                                                             <asp:ListItem Value="1">Bank Identification</asp:ListItem>
                                                             <asp:ListItem Value="2">Merchant Token</asp:ListItem>
                                                            
                                                        </asp:DropDownList>
                                                        <asp:RequiredFieldValidator ID="RequiredFieldValidator4" runat="server" InitialValue="0"
                                                            ErrorMessage="Setting CAtegory is Required" ControlToValidate="drpSetCat">Setting CAtegory is Required</asp:RequiredFieldValidator>
                                                    </div>

                                                   
                                                </div>
                                                <div class="form-group">

                                                     <label class="col-md-2 control-label">
                                                        Setting Name : <span class="required">*</span></label>
                                                    <div class="col-md-2">
                                                        <asp:TextBox ID="txtSettingName" runat="server" class="form-control input-width-80 required"></asp:TextBox>
                                                        <asp:RequiredFieldValidator ID="RequiredFieldValidator2" runat="server" CssClass="RequiredFieldValidator"
                                                            ControlToValidate="txtSettingName" ErrorMessage="Account Name is Required">SettingName is Required</asp:RequiredFieldValidator>
                                                    </div>

                                                    <label class="col-md-2 control-label">
                                                        Setting Value : <span class="required">*</span></label>
                                                    <div class="col-md-2">
                                                        <asp:TextBox ID="txtSettingValue" runat="server" class="form-control input-width-80 required"></asp:TextBox>
                                                        <asp:RequiredFieldValidator ID="RequiredFieldValidator1" runat="server" CssClass="RequiredFieldValidator"
                                                            ControlToValidate="txtSettingValue" ErrorMessage="Setting Value is Required">Setting Value is Required</asp:RequiredFieldValidator>
                                                    </div>
                                                    <label class="col-md-2 control-label" for="chkActive">
                                                        Active ?</label>
                                                    <div class="col-md-2">
                                                        <asp:CheckBox ID="chkActive" runat="server"></asp:CheckBox>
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
                                                <i class="icon-reorder"></i>Merchant Settings</h4>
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
                                                                    Mechant Name</th>
                                                                <th>
                                                                    Setting Category </th>
                                                                <th>
                                                                    Setting Name</th>
                                                                <th>
                                                                    Setting Value</th>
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
                                                                            <asp:Literal ID="Literal3" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("MerchantName"))%>'></asp:Literal>
                                                                        </td>
                                                                        <td>
                                                                            <asp:Literal ID="Literal1" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("ParamCat"))%>'></asp:Literal>
                                                                        </td>
                                                                        <td>
                                                                            <asp:Literal ID="Literal2" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("ParamName"))%>'></asp:Literal>
                                                                        </td>
                                                                         <td>
                                                                            <asp:Literal ID="Literal4" runat="server" Text='<%# APP_BLL.EvalEmpty(Eval("ParamValue"))%>'></asp:Literal>
                                                                        </td>
                                                                        <td class="align-center">
                                                                            <asp:Label ID="lblSettingActive" runat="server" CssClass='<%# APP_BLL.EvalYesNoClass(Eval("ParamActive")) %>'
                                                                                Text='<%# APP_BLL.EvalYesNo(Eval("ParamActive"))%>'></asp:Label>
                                                                        </td>
                                                                        <td class="align-center">
                                                                            <asp:ImageButton ID="idedit" class="bs-tooltip" title="Edit" runat="server" AlternateText="Edit"
                                                                                CausesValidation="False" ImageUrl="~/App_Images/editicon.png" ImageAlign="AbsMiddle"
                                                                                CommandArgument='<%# Eval("SettingID") %>' CommandName="Edit" />
                                                                            <asp:ImageButton ID="iddelete" class="bs-tooltip" title="Delete" runat="server" AlternateText="Delete"
                                                                                ImageAlign="AbsMiddle" ImageUrl="~/App_Images/deleteicon.png" CausesValidation="False"
                                                                                CommandName="Delete" CommandArgument='<%# Eval("SettingID") %>' ToolTip="Delete"></asp:ImageButton>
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
