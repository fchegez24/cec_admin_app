<?xml version="1.0" encoding="iso-8859-1" ?>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<script runat="server"> 
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs)
        Session("UserID") = ""
        Session.Clear()
        Session.Abandon()
        Response.Redirect("~/default.aspx", True)
    End Sub
</script>

<html xmlns="http://www.w3.org/1999/xhtml">
<head>
    <title>:::: Logging Out</title>   
</head>
<body bgcolor="#FFFFFF">
    <form id="form1" runat="server">
        <center>
            <table class="fbFrame">
                <tr>
                    <td style="width: 800px; height: 18px;">
                        <asp:Image ID="Image1" runat="server" ImageAlign="AbsMiddle" ImageUrl="~/App_Images/Update.gif" />&nbsp;
                        Logging out.....</td>
                </tr>
            </table>
        </center>
    </form>
</body>
</html>
