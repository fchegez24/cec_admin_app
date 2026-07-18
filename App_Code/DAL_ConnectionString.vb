Imports Microsoft.VisualBasic 
Public Class DAL_ConnectionString
    Public Shared Function ConnectionString() As String
        Dim ConnString As String = System.Configuration.ConfigurationManager.ConnectionStrings("AppPay4Power").ConnectionString
        Return ConnString
    End Function

    Public Shared Function ConnecFacilities() As String
        Dim ConnString As String = System.Configuration.ConfigurationManager.ConnectionStrings("FacilitiesConLive").ConnectionString
        Return ConnString
    End Function

End Class