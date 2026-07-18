<%@ Control Language="VB" ClassName="navside" %>
<div id="sidebar" class="sidebar-fixed">
    <div id="sidebar-content">
        <!--=== Navigation ===-->
        <ul id="nav">
            <li class="current"><a href="default.aspx"><i class="icon-home"></i>Dashboard </a></li>
            <li><a href="javascript:void(0);"><i class="icon-cog"></i>Configurations</a>
                <ul class="sub-menu">
                    <li><a id="A6" runat="server" href="~/admin/Applications.aspx"><i class="icon-cog"></i>Applications</a></li>
                    <li><a id="A8" runat="server" href="~/admin/AccountTypes.aspx"><i class="icon-cog"></i>Account Types</a></li>
<%--                    <li><a id="A14" runat="server" href="~/admin/Banks.aspx"><i class="icon-cog"></i>Banks</a></li>
                    <li><a id="A15" runat="server" href="~/admin/BankAccounts.aspx"><i class="icon-cog"></i>Bank Accounts</a></li>  --%>                 
<%--                    <li><a id="A25" runat="server" href="~/admin/P4P_Providers.aspx"><i class="icon-cog"></i>3rd Party Providers</a></li>--%>
<%--                    <li><a id="A17" runat="server" href="~/admin/Discos.aspx"><i class="icon-cog"></i>Discos</a></li>--%>
                    <li><a id="A22" runat="server" href="~/admin/PaymentModes.aspx"><i class="icon-cog"></i>Payment Modes</a></li>
<%--                    <li><a id="A1" runat="server" href="~/admin/States.aspx"><i class="icon-cog"></i>States</a></li>--%>
                    <li><a id="A3" runat="server" href="~/admin/WalletFundModes.aspx"><i class="icon-cog"></i>Wallet Fund Modes</a></li>
<%--                    <li><a id="A18" runat="server" href="~/admin/MerchantSettings.aspx"><i class="icon-cog"></i>Merchant Identity</a></li>   --%>                
                </ul>
            </li>
           <%-- <li><a href="Merchants.aspx"><i class="icon-group"></i>Merchants</a></li>--%>
        <%--     <li id="Li3" runat="server"><a href="javascript:void(0);"><i class="icon-cog"></i>Merchants Management</a>
                <ul class="sub-menu">
                    <li><a id="A10" runat="server" href="~/admin/Merchants.aspx"><i class="icon-group" ></i>Merchant</a></li>
                    <li><a id="A16" runat="server" href="~/admin/Applicants.aspx"><i class="icon-group"></i>Merchant Application</a></li>
                    <li><a id="A21" runat="server" href="~/admin/MerchantCommission.aspx"><i class="icon-group"></i>Merchant Commission</a></li>                   
                </ul>
            </li>--%>
        <%--    <li id="Li4" runat="server"><a href="javascript:void(0);"><i class="icon-cog"></i>3rd Party Provider</a>
                <ul class="sub-menu">
                    <li><a id="A23" runat="server" href="~/admin/ProviderAcc.aspx"><i class="icon-group" ></i>Provider Account</a></li>
                    <li><a id="A24" runat="server" href="~/admin/ProviderPriority.aspx"><i class="icon-group"></i>Provider Priority</a></li>                                       
                </ul>
            </li>--%>
               <li id="Li5" runat="server"><a href="javascript:void(0);"><i class="icon-headphones"></i>
                Customer Care</a>
                <ul class="sub-menu">
                    <li><a id="A26" runat="server" href="~/admin/FailedTrans.aspx"><i class="icon-xing"></i>Failed Transactions</a></li>
                    <li><a id="A27" runat="server" href="~/admin/Complaints.aspx"><i class="icon-phone"></i>Complaints</a></li>                                       
                   <%-- <li><a id="A28" runat="server" href="~/admin/Notifiation.aspx"><i class="icon-bell-alt"></i>InApp Notifiation</a></li>  --%>
                 </ul>
            </li>
            <li><a href="Clients.aspx"><i class="icon-group"></i>Clients</a></li>
           <%-- <li id="Li2" runat="server"><a href="javascript:void(0);"><i class="icon-money"></i>
                PAYMENTS</a>
                <ul class="sub-menu">
                    <li><a id="A20" runat="server" href="~/admin/Bankpayment.aspx"><i class="icon-money"> </i>Bank Payments</a></li>
                    <li><a id="A4" runat="server" href="~/admin/CreditCustomer.aspx"><i class="icon-money"> </i>Credit Customer</a></li>
                    <li><a id="A5" runat="server" href="~/admin/CreditMerchant.aspx"><i class="icon-money"></i>Credit Merchant</a></li>
                    <li><a id="A7" runat="server" href="~/admin/CreditApplication.aspx"><i class="icon-money"> </i>Credit 3rd Party Application</a></li>                 
                </ul>
            </li>--%>
            <li id="Li1" runat="server"><a href="javascript:void(0);"><i class="icon-filter"></i>
                Reports</a>
                <ul class="sub-menu">
                    <li><a id="A2" runat="server" href="~/admin/TransactionReport.aspx"><i class="icon-filter"></i>Transaction Report</a></li>
                    <li><a id="A9" runat="server" href="~/admin/ServicePaymentReport.aspx"><i class="icon-filter"></i>Service Payment Report</a></li>
<%--                    <li><a id="A11" runat="server" href="~/admin/CustomerReport.aspx"><i class="icon-filter"></i>Customer Report</a></li>
                    <li><a id="A13" runat="server" href="~/admin/MerchantReport.aspx"><i class="icon-filter"></i>Merchant Report</a></li>   --%>                
                    <li><a id="A52" runat="server" href="~/admin/APICallReport.aspx"><i class="icon-filter"> </i>API Call Report</a></li>                 
                </ul>
            </li>
            <li><a href="javascript:void(0);"><i class="icon-filter"></i>Daily Reports</a>
                <ul class="sub-menu">
                    <li><a id="A12" runat="server" href="~/admin/DailySummaryReport.aspx"><i class="icon-filter"></i>Daily Summary Report</a></li> 
                </ul>
            </li>
            <li><a href="javascript:void(0);"><i class="icon-filter"></i>Monthly Reports</a>
                <ul class="sub-menu">                   
                    <li><a id="A19" runat="server" href="~/admin/MonthlySummaryReport.aspx"><i class="icon-filter"></i>Monthly Summary Report</a></li> 
                </ul>
            </li>
        </ul>
        <!-- /Navigation -->
    </div>
    <div id="divider" class="resizeable">
    </div>
</div>
<!-- /Sidebar -->
