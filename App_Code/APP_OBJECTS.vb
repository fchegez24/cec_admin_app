Imports Microsoft.VisualBasic


#Region "ADM_MerchantRequest Object Class "

Public Class ADM_ApplicantInfo

#Region " Private Variables "

    Private _ApplicantID As Integer
    Private _ApplicantName As String
    Private _ApplicantEmail As String
    Private _ApplicantPhone As String
    Private _ApplicantDescription As String
    Private _ApplicantState As Integer
    Private _ApplicationStatus As Integer
    Private _ApStatus As String
    Private _ACreatedBy As Integer
    Private _ADateCreated As Date

#End Region

#Region " Properties "
    Public Property ApplicantID() As Integer
        Get
            Return _ApplicantID
        End Get
        Set(ByVal Value As Integer)
            _ApplicantID = Value
        End Set
    End Property
    Public Property ApplicationStatus() As Integer
        Get
            Return _ApplicationStatus
        End Get
        Set(ByVal Value As Integer)
            _ApplicationStatus = Value
        End Set
    End Property
    Public Property ApStatus() As String
        Get
            Return _ApStatus
        End Get
        Set(ByVal Value As String)
            _ApStatus = Value
        End Set
    End Property
    Public Property ApplicantName() As String
        Get
            Return _ApplicantName
        End Get
        Set(ByVal Value As String)
            _ApplicantName = Value
        End Set
    End Property
    Public Property ApplicantEmail() As String
        Get
            Return _ApplicantEmail
        End Get
        Set(ByVal Value As String)
            _ApplicantEmail = Value
        End Set
    End Property
    Public Property ApplicantPhone() As String
        Get
            Return _ApplicantPhone
        End Get
        Set(ByVal Value As String)
            _ApplicantPhone = Value
        End Set
    End Property
    Public Property ApplicantDescription() As String
        Get
            Return _ApplicantDescription
        End Get
        Set(ByVal Value As String)
            _ApplicantDescription = Value
        End Set
    End Property
    Public Property ApplicantState() As Integer
        Get
            Return _ApplicantState
        End Get
        Set(ByVal Value As Integer)
            _ApplicantState = Value
        End Set
    End Property
    Public Property ACreatedBy() As Integer
        Get
            Return _ACreatedBy
        End Get
        Set(ByVal Value As Integer)
            _ACreatedBy = Value
        End Set
    End Property
    Public Property ADateCreated() As Date
        Get
            Return _ADateCreated
        End Get
        Set(ByVal Value As Date)
            _ADateCreated = Value
        End Set
    End Property
#End Region

End Class

#End Region
#Region "ADM_Applications Object Class "

Public Class ADM_ApplicationsInfo

#Region " Private Variables "

    Private _ApplicationID As Integer
    Private _ApplicationName As String
    Private _ApplicationCode As String
    Private _ApplicationDescription As String
    Private _ApplicationKey As String
    Private _ApplicationBalance As Double
    Private _ApplicationActive As Boolean
    Private _CreatedBy As Integer
    Private _DateCreated As Date

#End Region

#Region " Properties "
    Public Property ApplicationID() As Integer
        Get
            Return _ApplicationID
        End Get
        Set(ByVal Value As Integer)
            _ApplicationID = Value
        End Set
    End Property

    Public Property ApplicationName() As String
        Get
            Return _ApplicationName
        End Get
        Set(ByVal Value As String)
            _ApplicationName = Value
        End Set
    End Property

    Public Property ApplicationCode() As String
        Get
            Return _ApplicationCode
        End Get
        Set(ByVal Value As String)
            _ApplicationCode = Value
        End Set
    End Property

    Public Property ApplicationDescription() As String
        Get
            Return _ApplicationDescription
        End Get
        Set(ByVal Value As String)
            _ApplicationDescription = Value
        End Set
    End Property

    Public Property ApplicationKey() As String
        Get
            Return _ApplicationKey
        End Get
        Set(ByVal Value As String)
            _ApplicationKey = Value
        End Set
    End Property

    Public Property ApplicationBalance() As Double
        Get
            Return _ApplicationBalance
        End Get
        Set(ByVal Value As Double)
            _ApplicationBalance = Value
        End Set
    End Property

    Public Property ApplicationActive() As Boolean
        Get
            Return _ApplicationActive
        End Get
        Set(ByVal Value As Boolean)
            _ApplicationActive = Value
        End Set
    End Property

    Public Property CreatedBy() As Integer
        Get
            Return _CreatedBy
        End Get
        Set(ByVal Value As Integer)
            _CreatedBy = Value
        End Set
    End Property

    Public Property DateCreated() As Date
        Get
            Return _DateCreated
        End Get
        Set(ByVal Value As Date)
            _DateCreated = Value
        End Set
    End Property

#End Region

End Class

#End Region
#Region "SYS_Roles Object Class "

Public Class SYS_RolesInfo

#Region " Private Variables "

    Private _RoleID As Integer
    Private _RoleName As String
    Private _RoleActive As Boolean
    Private _CreatedBy As Integer
    Private _DateCreated As Date

#End Region

#Region " Properties "
    Public Property RoleID() As Integer
        Get
            Return _RoleID
        End Get
        Set(ByVal Value As Integer)
            _RoleID = Value
        End Set
    End Property

    Public Property RoleName() As String
        Get
            Return _RoleName
        End Get
        Set(ByVal Value As String)
            _RoleName = Value
        End Set
    End Property

    Public Property RoleActive() As Boolean
        Get
            Return _RoleActive
        End Get
        Set(ByVal Value As Boolean)
            _RoleActive = Value
        End Set
    End Property

    Public Property CreatedBy() As Integer
        Get
            Return _CreatedBy
        End Get
        Set(ByVal Value As Integer)
            _CreatedBy = Value
        End Set
    End Property

    Public Property DateCreated() As Date
        Get
            Return _DateCreated
        End Get
        Set(ByVal Value As Date)
            _DateCreated = Value
        End Set
    End Property

#End Region

End Class

#End Region
#Region "SYS_RolesAccess Object Class "

Public Class SYS_RolesAccessInfo

#Region " Private Variables "

    Private _AccessID As Integer
    Private _RoleID As Integer
    Private _PageID As Integer
    Private _AccessView As Boolean
    Private _CreatedBy As Integer
    Private _DateCreated As Date

#End Region

#Region " Properties "
    Public Property AccessID() As Integer
        Get
            Return _AccessID
        End Get
        Set(ByVal Value As Integer)
            _AccessID = Value
        End Set
    End Property

    Public Property RoleID() As Integer
        Get
            Return _RoleID
        End Get
        Set(ByVal Value As Integer)
            _RoleID = Value
        End Set
    End Property

    Public Property PageID() As Integer
        Get
            Return _PageID
        End Get
        Set(ByVal Value As Integer)
            _PageID = Value
        End Set
    End Property

    Public Property AccessView() As Boolean
        Get
            Return _AccessView
        End Get
        Set(ByVal Value As Boolean)
            _AccessView = Value
        End Set
    End Property

    Public Property CreatedBy() As Integer
        Get
            Return _CreatedBy
        End Get
        Set(ByVal Value As Integer)
            _CreatedBy = Value
        End Set
    End Property

    Public Property DateCreated() As Date
        Get
            Return _DateCreated
        End Get
        Set(ByVal Value As Date)
            _DateCreated = Value
        End Set
    End Property

#End Region

End Class

#End Region
#Region "SYS_Users Object Class "

Public Class SYS_UsersInfo

#Region " Private Variables "

    Private _UserID As Integer
    Private _RoleID As Integer
    Private _PFCID As Integer
    Private _PFAID As Integer
    Private _EmployerID As Integer
    Private _UserPassword As String
    Private _Fullname As String
    Private _UserEmail As String
    Private _Active As Boolean
    Private _PasswordReset As Boolean
    Private _CreatedBy As String
    Private _DateCreated As Date
    Private _DateModified As Date

#End Region

#Region " Properties "
    Public Property UserID() As Integer
        Get
            Return _UserID
        End Get
        Set(ByVal Value As Integer)
            _UserID = Value
        End Set
    End Property

    Public Property RoleID() As Integer
        Get
            Return _RoleID
        End Get
        Set(ByVal Value As Integer)
            _RoleID = Value
        End Set
    End Property

    Public Property PFCID() As Integer
        Get
            Return _PFCID
        End Get
        Set(ByVal Value As Integer)
            _PFCID = Value
        End Set
    End Property

    Public Property PFAID() As Integer
        Get
            Return _PFAID
        End Get
        Set(ByVal Value As Integer)
            _PFAID = Value
        End Set
    End Property

    Public Property EmployerID() As Integer
        Get
            Return _EmployerID
        End Get
        Set(ByVal Value As Integer)
            _EmployerID = Value
        End Set
    End Property

    Public Property UserPassword() As String
        Get
            Return _UserPassword
        End Get
        Set(ByVal Value As String)
            _UserPassword = Value
        End Set
    End Property

    Public Property Fullname() As String
        Get
            Return _Fullname
        End Get
        Set(ByVal Value As String)
            _Fullname = Value
        End Set
    End Property

    Public Property UserEmail() As String
        Get
            Return _UserEmail
        End Get
        Set(ByVal Value As String)
            _UserEmail = Value
        End Set
    End Property

    Public Property Active() As Boolean
        Get
            Return _Active
        End Get
        Set(ByVal Value As Boolean)
            _Active = Value
        End Set
    End Property

    Public Property PasswordReset() As Boolean
        Get
            Return _PasswordReset
        End Get
        Set(ByVal Value As Boolean)
            _PasswordReset = Value
        End Set
    End Property

    Public Property CreatedBy() As String
        Get
            Return _CreatedBy
        End Get
        Set(ByVal Value As String)
            _CreatedBy = Value
        End Set
    End Property

    Public Property DateCreated() As Date
        Get
            Return _DateCreated
        End Get
        Set(ByVal Value As Date)
            _DateCreated = Value
        End Set
    End Property

    Public Property DateModified() As Date
        Get
            Return _DateModified
        End Get
        Set(ByVal Value As Date)
            _DateModified = Value
        End Set
    End Property

#End Region

End Class

#End Region
#Region "ADM_Settings Object Class "

Public Class ADM_SettingsInfo

#Region " Private Variables "

    Private _SettingsID As Integer
    Private _SettingName As String
    Private _SettingCode As String
    Private _SettingValue As String
    Private _CreatedBy As Integer
    Private _DateCreated As Date

#End Region

#Region " Properties "
    Public Property SettingsID() As Integer
        Get
            Return _SettingsID
        End Get
        Set(ByVal Value As Integer)
            _SettingsID = Value
        End Set
    End Property

    Public Property SettingName() As String
        Get
            Return _SettingName
        End Get
        Set(ByVal Value As String)
            _SettingName = Value
        End Set
    End Property

    Public Property SettingCode() As String
        Get
            Return _SettingCode
        End Get
        Set(ByVal Value As String)
            _SettingCode = Value
        End Set
    End Property

    Public Property SettingValue() As String
        Get
            Return _SettingValue
        End Get
        Set(ByVal Value As String)
            _SettingValue = Value
        End Set
    End Property

    Public Property CreatedBy() As Integer
        Get
            Return _CreatedBy
        End Get
        Set(ByVal Value As Integer)
            _CreatedBy = Value
        End Set
    End Property

    Public Property DateCreated() As Date
        Get
            Return _DateCreated
        End Get
        Set(ByVal Value As Date)
            _DateCreated = Value
        End Set
    End Property

#End Region

End Class

#End Region
#Region "ADM_Discos Object Class "

Public Class ADM_DiscosInfo

#Region " Private Variables "

    Private _DiscoID As Integer
    Private _DiscoName As String
    Private _DiscoCode As String
    Private _CreatedBy As Integer
    Private _DateCreated As Date

#End Region

#Region " Properties "
    Public Property DiscoID() As Integer
        Get
            Return _DiscoID
        End Get
        Set(ByVal Value As Integer)
            _DiscoID = Value
        End Set
    End Property

    Public Property DiscoName() As String
        Get
            Return _DiscoName
        End Get
        Set(ByVal Value As String)
            _DiscoName = Value
        End Set
    End Property

    Public Property DiscoCode() As String
        Get
            Return _DiscoCode
        End Get
        Set(ByVal Value As String)
            _DiscoCode = Value
        End Set
    End Property

    Public Property CreatedBy() As Integer
        Get
            Return _CreatedBy
        End Get
        Set(ByVal Value As Integer)
            _CreatedBy = Value
        End Set
    End Property

    Public Property DateCreated() As Date
        Get
            Return _DateCreated
        End Get
        Set(ByVal Value As Date)
            _DateCreated = Value
        End Set
    End Property

#End Region

End Class

#End Region
#Region "ADM_MeterTypes Object Class "

Public Class ADM_MeterTypesInfo

#Region " Private Variables "

    Private _MeterTypeID As Integer
    Private _MeterTypeName As String
    Private _MeterTypeCode As String
    Private _CreatedBy As Integer
    Private _DateCreated As Date

#End Region

#Region " Properties "
    Public Property MeterTypeID() As Integer
        Get
            Return _MeterTypeID
        End Get
        Set(ByVal Value As Integer)
            _MeterTypeID = Value
        End Set
    End Property

    Public Property MeterTypeName() As String
        Get
            Return _MeterTypeName
        End Get
        Set(ByVal Value As String)
            _MeterTypeName = Value
        End Set
    End Property

    Public Property MeterTypeCode() As String
        Get
            Return _MeterTypeCode
        End Get
        Set(ByVal Value As String)
            _MeterTypeCode = Value
        End Set
    End Property

    Public Property CreatedBy() As Integer
        Get
            Return _CreatedBy
        End Get
        Set(ByVal Value As Integer)
            _CreatedBy = Value
        End Set
    End Property

    Public Property DateCreated() As Date
        Get
            Return _DateCreated
        End Get
        Set(ByVal Value As Date)
            _DateCreated = Value
        End Set
    End Property

#End Region

End Class

#End Region
#Region "ADM_States Object Class "

Public Class ADM_StatesInfo

#Region " Private Variables "

    Private _StateID As Integer
    Private _StateCode As String
    Private _StateName As String
    Private _StateActive As Boolean
    Private _CreatedBy As Integer
    Private _DateCreated As Date

#End Region

#Region " Properties "
    Public Property StateID() As Integer
        Get
            Return _StateID
        End Get
        Set(ByVal Value As Integer)
            _StateID = Value
        End Set
    End Property

    Public Property StateCode() As String
        Get
            Return _StateCode
        End Get
        Set(ByVal Value As String)
            _StateCode = Value
        End Set
    End Property

    Public Property StateName() As String
        Get
            Return _StateName
        End Get
        Set(ByVal Value As String)
            _StateName = Value
        End Set
    End Property

    Public Property StateActive() As Boolean
        Get
            Return _StateActive
        End Get
        Set(ByVal Value As Boolean)
            _StateActive = Value
        End Set
    End Property

    Public Property CreatedBy() As Integer
        Get
            Return _CreatedBy
        End Get
        Set(ByVal Value As Integer)
            _CreatedBy = Value
        End Set
    End Property

    Public Property DateCreated() As Date
        Get
            Return _DateCreated
        End Get
        Set(ByVal Value As Date)
            _DateCreated = Value
        End Set
    End Property

#End Region

End Class

#End Region
#Region "ADM_AccountTypes Object Class "

Public Class ADM_AccountTypesInfo

#Region " Private Variables "

    Private _AccountTypeID As Integer
    Private _AccountTypeName As String
    Private _AccountTypeCode As String
    Private _AccountTypeActive As Boolean
    Private _CreatedBy As Integer
    Private _DateCreated As Date

#End Region

#Region " Properties "
    Public Property AccountTypeID() As Integer
        Get
            Return _AccountTypeID
        End Get
        Set(ByVal Value As Integer)
            _AccountTypeID = Value
        End Set
    End Property

    Public Property AccountTypeName() As String
        Get
            Return _AccountTypeName
        End Get
        Set(ByVal Value As String)
            _AccountTypeName = Value
        End Set
    End Property

    Public Property AccountTypeCode() As String
        Get
            Return _AccountTypeCode
        End Get
        Set(ByVal Value As String)
            _AccountTypeCode = Value
        End Set
    End Property

    Public Property AccountTypeActive() As Boolean
        Get
            Return _AccountTypeActive
        End Get
        Set(ByVal Value As Boolean)
            _AccountTypeActive = Value
        End Set
    End Property

    Public Property CreatedBy() As Integer
        Get
            Return _CreatedBy
        End Get
        Set(ByVal Value As Integer)
            _CreatedBy = Value
        End Set
    End Property

    Public Property DateCreated() As Date
        Get
            Return _DateCreated
        End Get
        Set(ByVal Value As Date)
            _DateCreated = Value
        End Set
    End Property

#End Region

End Class

#End Region



#Region "ADM_Merchants Object Class "
Public Class ADM_MerchantsPayment
    Private _PaymentMethodCode As Integer
    Private _PaymentMethod As String
    Private _BankName As String
    Private _BankSlipNo As String


    Public Property PaymentMethodCode() As Integer
        Get
            Return _PaymentMethodCode
        End Get
        Set(ByVal Value As Integer)
            _PaymentMethodCode = Value
        End Set
    End Property



    Public Property PaymentMethod() As String
        Get
            Return _PaymentMethod
        End Get
        Set(ByVal Value As String)
            _PaymentMethod = Value
        End Set
    End Property

    Public Property BankName() As String
        Get
            Return _BankName
        End Get
        Set(ByVal Value As String)
            _BankName = Value
        End Set
    End Property

    Public Property BankSlipNo() As String
        Get
            Return _BankSlipNo
        End Get
        Set(ByVal Value As String)
            _BankSlipNo = Value
        End Set
    End Property

End Class
#End Region
#Region "ADM_Merchants Object Class "

Public Class ADM_MerchantsInfo

#Region " Private Variables "

    Private _MerchantID As Integer
    Private _MerchantName As String
    Private _MerchantCode As String
    Private _StateID As Integer
    Private _MerchantEmail As String
    Private _MerchantPhone As String
    Private _MerchantComm As Decimal
    Private _ParentMerchantId As Integer
    Private _IndSuper As Boolean
    Private _MerchantBalance As Double
    Private _Password As String
    Private _PasswordReset As Boolean
    Private _MerchantActive As Boolean
    Private _CreatedBy As Integer
    Private _DateCreated As Date
    Private _areacode As String
    Private _IndcashOffice As String
    Private _collectionOffoce As String
    Private _useOpayWallet As Integer
    Private _merchantPayment As ADM_MerchantsPayment

#End Region

#Region " Properties "
    Public Property merchantPayment() As ADM_MerchantsPayment
        Get
            Return _merchantPayment
        End Get
        Set(ByVal Value As ADM_MerchantsPayment)
            _merchantPayment = Value
        End Set
    End Property

    Public Property MerchantID() As Integer
        Get
            Return _MerchantID
        End Get
        Set(ByVal Value As Integer)
            _MerchantID = Value
        End Set
    End Property

    Public Property IndSuper() As Boolean
        Get
            Return _IndSuper
        End Get
        Set(ByVal Value As Boolean)
            _IndSuper = Value
        End Set
    End Property
    Public Property ParentMerchantId() As Integer
        Get
            Return _ParentMerchantId
        End Get
        Set(ByVal Value As Integer)
            _ParentMerchantId = Value
        End Set
    End Property
    Public Property MerchantName() As String
        Get
            Return _MerchantName
        End Get
        Set(ByVal Value As String)
            _MerchantName = Value
        End Set
    End Property


    Public Property MerchantCode() As String
        Get
            Return _MerchantCode
        End Get
        Set(ByVal Value As String)
            _MerchantCode = Value
        End Set
    End Property

    Public Property StateID() As Integer
        Get
            Return _StateID
        End Get
        Set(ByVal Value As Integer)
            _StateID = Value
        End Set
    End Property

    Public Property MerchantEmail() As String
        Get
            Return _MerchantEmail
        End Get
        Set(ByVal Value As String)
            _MerchantEmail = Value
        End Set
    End Property

    Public Property MerchantPhone() As String
        Get
            Return _MerchantPhone
        End Get
        Set(ByVal Value As String)
            _MerchantPhone = Value
        End Set
    End Property

    Public Property MerchantComm() As Decimal
        Get
            Return _MerchantComm
        End Get
        Set(ByVal Value As Decimal)
            _MerchantComm = Value
        End Set
    End Property

    Public Property MerchantBalance() As Double
        Get
            Return _MerchantBalance
        End Get
        Set(ByVal Value As Double)
            _MerchantBalance = Value
        End Set
    End Property

    Public Property Password() As String
        Get
            Return _Password
        End Get
        Set(ByVal Value As String)
            _Password = Value
        End Set
    End Property

    Public Property PasswordReset() As Boolean
        Get
            Return _PasswordReset
        End Get
        Set(ByVal Value As Boolean)
            _PasswordReset = Value
        End Set
    End Property

    Public Property MerchantActive() As Boolean
        Get
            Return _MerchantActive
        End Get
        Set(ByVal Value As Boolean)
            _MerchantActive = Value
        End Set
    End Property

    Public Property CreatedBy() As Integer
        Get
            Return _CreatedBy
        End Get
        Set(ByVal Value As Integer)
            _CreatedBy = Value
        End Set
    End Property

    Public Property DateCreated() As Date
        Get
            Return _DateCreated
        End Get
        Set(ByVal Value As Date)
            _DateCreated = Value
        End Set
    End Property

    Public Property Areacode As String
        Get
            Return _areacode
        End Get
        Set(value As String)
            _areacode = value
        End Set
    End Property

    Public Property CollectionOffoce As String
        Get
            Return _collectionOffoce
        End Get
        Set(value As String)
            _collectionOffoce = value
        End Set
    End Property

    Public Property IndcashOffice As String
        Get
            Return _IndcashOffice
        End Get
        Set(value As String)
            _IndcashOffice = value
        End Set
    End Property

    Public Property UseOpayWallet As Integer
        Get
            Return _useOpayWallet
        End Get
        Set(value As Integer)
            _useOpayWallet = value
        End Set
    End Property

#End Region

End Class

#End Region
#Region "CUS_Customers Object Class "

Public Class CUS_CustomersInfo

#Region " Private Variables "

    Private _CustomerID As Integer
    Private _CustomerName As String
    Private _CustomerEmail As String
    Private _CustomerPhone As String
    Private _CustomerBalance As Double
    Private _Password As String
    Private _PasswordReset As Boolean
    Private _CustomerActive As Boolean
    Private _CreatedBy As Integer
    Private _DateCreated As Date
    Private _merchantPayment As ADM_MerchantsPayment

#End Region

#Region " Properties "


    Public Property merchantPayment() As ADM_MerchantsPayment
        Get
            Return _merchantPayment
        End Get
        Set(ByVal Value As ADM_MerchantsPayment)
            _merchantPayment = Value
        End Set
    End Property

    Public Property CustomerID() As Integer
        Get
            Return _CustomerID
        End Get
        Set(ByVal Value As Integer)
            _CustomerID = Value
        End Set
    End Property

    Public Property CustomerName() As String
        Get
            Return _CustomerName
        End Get
        Set(ByVal Value As String)
            _CustomerName = Value
        End Set
    End Property

    Public Property CustomerEmail() As String
        Get
            Return _CustomerEmail
        End Get
        Set(ByVal Value As String)
            _CustomerEmail = Value
        End Set
    End Property

    Public Property CustomerPhone() As String
        Get
            Return _CustomerPhone
        End Get
        Set(ByVal Value As String)
            _CustomerPhone = Value
        End Set
    End Property

    Public Property CustomerBalance() As Double
        Get
            Return _CustomerBalance
        End Get
        Set(ByVal Value As Double)
            _CustomerBalance = Value
        End Set
    End Property

    Public Property Password() As String
        Get
            Return _Password
        End Get
        Set(ByVal Value As String)
            _Password = Value
        End Set
    End Property

    Public Property PasswordReset() As Boolean
        Get
            Return _PasswordReset
        End Get
        Set(ByVal Value As Boolean)
            _PasswordReset = Value
        End Set
    End Property

    Public Property CustomerActive() As Boolean
        Get
            Return _CustomerActive
        End Get
        Set(ByVal Value As Boolean)
            _CustomerActive = Value
        End Set
    End Property

    Public Property CreatedBy() As Integer
        Get
            Return _CreatedBy
        End Get
        Set(ByVal Value As Integer)
            _CreatedBy = Value
        End Set
    End Property

    Public Property DateCreated() As Date
        Get
            Return _DateCreated
        End Get
        Set(ByVal Value As Date)
            _DateCreated = Value
        End Set
    End Property

#End Region

End Class

#End Region
#Region "ADM_PaymentModes Object Class "

Public Class ADM_PaymentModesInfo

#Region " Private Variables "

    Private _PaymentModeID As Integer
    Private _PaymentMode As String
    Private _CreatedBy As Integer
    Private _DateCreated As Date

#End Region

#Region " Properties "
    Public Property PaymentModeID() As Integer
        Get
            Return _PaymentModeID
        End Get
        Set(ByVal Value As Integer)
            _PaymentModeID = Value
        End Set
    End Property

    Public Property PaymentMode() As String
        Get
            Return _PaymentMode
        End Get
        Set(ByVal Value As String)
            _PaymentMode = Value
        End Set
    End Property

    Public Property CreatedBy() As Integer
        Get
            Return _CreatedBy
        End Get
        Set(ByVal Value As Integer)
            _CreatedBy = Value
        End Set
    End Property

    Public Property DateCreated() As Date
        Get
            Return _DateCreated
        End Get
        Set(ByVal Value As Date)
            _DateCreated = Value
        End Set
    End Property

#End Region

End Class

#End Region
#Region "ADM_BankAccounts Object Class "

Public Class ADM_BankAccountsInfo

#Region " Private Variables "

    Private _BankAccountID As Integer
    Private _BankID As Integer
    Private _AccountName As String
    Private _AccountNumber As String
    Private _BankAccountActive As Boolean
    Private _CreatedBy As Integer
    Private _DateCreated As Date

#End Region

#Region " Properties "
    Public Property BankAccountID() As Integer
        Get
            Return _BankAccountID
        End Get
        Set(ByVal Value As Integer)
            _BankAccountID = Value
        End Set
    End Property

    Public Property BankID() As Integer
        Get
            Return _BankID
        End Get
        Set(ByVal Value As Integer)
            _BankID = Value
        End Set
    End Property

    Public Property AccountName() As String
        Get
            Return _AccountName
        End Get
        Set(ByVal Value As String)
            _AccountName = Value
        End Set
    End Property

    Public Property AccountNumber() As String
        Get
            Return _AccountNumber
        End Get
        Set(ByVal Value As String)
            _AccountNumber = Value
        End Set
    End Property

    Public Property BankAccountActive() As Boolean
        Get
            Return _BankAccountActive
        End Get
        Set(ByVal Value As Boolean)
            _BankAccountActive = Value
        End Set
    End Property

    Public Property CreatedBy() As Integer
        Get
            Return _CreatedBy
        End Get
        Set(ByVal Value As Integer)
            _CreatedBy = Value
        End Set
    End Property

    Public Property DateCreated() As Date
        Get
            Return _DateCreated
        End Get
        Set(ByVal Value As Date)
            _DateCreated = Value
        End Set
    End Property

#End Region

End Class

#End Region
#Region "ADM_Banks Object Class "

Public Class ADM_BanksInfo

#Region " Private Variables "

    Private _BankID As Integer
    Private _BankName As String
    Private _BankCode As String
    Private _BankCBNCode As String
    Private _BankActive As Boolean
    Private _CreatedBy As Integer
    Private _DateCreated As Date

#End Region

#Region " Properties "
    Public Property BankID() As Integer
        Get
            Return _BankID
        End Get
        Set(ByVal Value As Integer)
            _BankID = Value
        End Set
    End Property

    Public Property BankName() As String
        Get
            Return _BankName
        End Get
        Set(ByVal Value As String)
            _BankName = Value
        End Set
    End Property

    Public Property BankCode() As String
        Get
            Return _BankCode
        End Get
        Set(ByVal Value As String)
            _BankCode = Value
        End Set
    End Property

    Public Property BankCBNCode() As String
        Get
            Return _BankCBNCode
        End Get
        Set(ByVal Value As String)
            _BankCBNCode = Value
        End Set
    End Property

    Public Property BankActive() As Boolean
        Get
            Return _BankActive
        End Get
        Set(ByVal Value As Boolean)
            _BankActive = Value
        End Set
    End Property

    Public Property CreatedBy() As Integer
        Get
            Return _CreatedBy
        End Get
        Set(ByVal Value As Integer)
            _CreatedBy = Value
        End Set
    End Property

    Public Property DateCreated() As Date
        Get
            Return _DateCreated
        End Get
        Set(ByVal Value As Date)
            _DateCreated = Value
        End Set
    End Property

#End Region

End Class

#End Region
#Region "P4P_Transactions Object Class "

Public Class P4P_TransactionsInfo

#Region " Private Variables "

    Private _TransactionID As Integer
    Private _ApplicationID As Integer
    Private _CustomerID As Integer
    Private _DiscoID As Integer
    Private _PaymentModeID As Integer
    Private _TransactionSuccessful As Boolean
    Private _TransactionReference As String
    Private _IPAYVendReference As String
    Private _MeterNumber As String
    Private _MeterName As String
    Private _BSSTToken As String
    Private _BSSTTokenUnits As String
    Private _STDToken As String
    Private _STDTokenUnits As String
    Private _Amount As Double
    Private _Narration As String
    Private _CreatedBy As Integer
    Private _DateCreated As Date

#End Region

#Region " Properties "
    Public Property TransactionID() As Integer
        Get
            Return _TransactionID
        End Get
        Set(ByVal Value As Integer)
            _TransactionID = Value
        End Set
    End Property

    Public Property ApplicationID() As Integer
        Get
            Return _ApplicationID
        End Get
        Set(ByVal Value As Integer)
            _ApplicationID = Value
        End Set
    End Property

    Public Property CustomerID() As Integer
        Get
            Return _CustomerID
        End Get
        Set(ByVal Value As Integer)
            _CustomerID = Value
        End Set
    End Property

    Public Property DiscoID() As Integer
        Get
            Return _DiscoID
        End Get
        Set(ByVal Value As Integer)
            _DiscoID = Value
        End Set
    End Property

    Public Property PaymentModeID() As Integer
        Get
            Return _PaymentModeID
        End Get
        Set(ByVal Value As Integer)
            _PaymentModeID = Value
        End Set
    End Property

    Public Property TransactionSuccessful() As Boolean
        Get
            Return _TransactionSuccessful
        End Get
        Set(ByVal Value As Boolean)
            _TransactionSuccessful = Value
        End Set
    End Property

    Public Property TransactionReference() As String
        Get
            Return _TransactionReference
        End Get
        Set(ByVal Value As String)
            _TransactionReference = Value
        End Set
    End Property

    Public Property IPAYVendReference() As String
        Get
            Return _IPAYVendReference
        End Get
        Set(ByVal Value As String)
            _IPAYVendReference = Value
        End Set
    End Property

    Public Property MeterNumber() As String
        Get
            Return _MeterNumber
        End Get
        Set(ByVal Value As String)
            _MeterNumber = Value
        End Set
    End Property

    Public Property MeterName() As String
        Get
            Return _MeterName
        End Get
        Set(ByVal Value As String)
            _MeterName = Value
        End Set
    End Property

    Public Property BSSTToken() As String
        Get
            Return _BSSTToken
        End Get
        Set(ByVal Value As String)
            _BSSTToken = Value
        End Set
    End Property

    Public Property BSSTTokenUnits() As String
        Get
            Return _BSSTTokenUnits
        End Get
        Set(ByVal Value As String)
            _BSSTTokenUnits = Value
        End Set
    End Property

    Public Property STDToken() As String
        Get
            Return _STDToken
        End Get
        Set(ByVal Value As String)
            _STDToken = Value
        End Set
    End Property

    Public Property STDTokenUnits() As String
        Get
            Return _STDTokenUnits
        End Get
        Set(ByVal Value As String)
            _STDTokenUnits = Value
        End Set
    End Property

    Public Property Amount() As Double
        Get
            Return _Amount
        End Get
        Set(ByVal Value As Double)
            _Amount = Value
        End Set
    End Property

    Public Property Narration() As String
        Get
            Return _Narration
        End Get
        Set(ByVal Value As String)
            _Narration = Value
        End Set
    End Property

    Public Property CreatedBy() As Integer
        Get
            Return _CreatedBy
        End Get
        Set(ByVal Value As Integer)
            _CreatedBy = Value
        End Set
    End Property

    Public Property DateCreated() As Date
        Get
            Return _DateCreated
        End Get
        Set(ByVal Value As Date)
            _DateCreated = Value
        End Set
    End Property

#End Region

End Class

#End Region
#Region "P4P_APICalls Object Class "

Public Class P4P_APICallsInfo

#Region " Private Variables "

    Private _APICallID As Integer
    Private _ApplicationID As Integer
    Private _ApplicationKey As String
    Private _TransactionSuccessful As Boolean
    Private _APITypeID As Integer
    Private _MerchantID As String
    Private _ServiceTypeID As String
    Private _MandateID As String
    Private _RequestID As String
    Private _TransactionRef As String
    Private _Hash As String
    Private _FundingAccount As String
    Private _FundingBankCode As String
    Private _PayerName As String
    Private _PayerEmail As String
    Private _PayerPhone As String
    Private _PayerBankCode As String
    Private _PayerAccount As String
    Private _Amount As String
    Private _StartDate As String
    Private _EndDate As String
    Private _MandateType As String
    Private _MaxNoOfDebits As String
    Private _RemitaStatusCode As String
    Private _RemitaStatus As String
    Private _RemitaMessage As String
    Private _ResponseRequestID As String
    Private _ResponseMandateID As String
    Private _ResponseTransactionRef As String
    Private _ResponseStartDate As String
    Private _ResponseEndDate As String
    Private _ResponseRegistrationDate As String
    Private _ResponseIsActive As String
    Private _RRR As String
    Private _Param1 As String
    Private _Description1 As String
    Private _Param2 As String
    Private _Description2 As String
    Private _Narration As String
    Private _StatusCode As String
    Private _StatusMessage As String
    Private _RequestJSONString As String
    Private _ResponseJSONString As String
    Private _RemitaRequestJSON As String
    Private _RemitaResponseJSON As String
    Private _RequestDate As Date
    Private _ResponseDate As Date
    Private _DurationInSeconds As Integer
    Private _IPAddress As String
    Private _CreatedBy As Integer
    Private _DateCreated As Date

#End Region

#Region " Properties "
    Public Property APICallID() As Integer
        Get
            Return _APICallID
        End Get
        Set(ByVal Value As Integer)
            _APICallID = Value
        End Set
    End Property

    Public Property ApplicationID() As Integer
        Get
            Return _ApplicationID
        End Get
        Set(ByVal Value As Integer)
            _ApplicationID = Value
        End Set
    End Property

    Public Property ApplicationKey() As String
        Get
            Return _ApplicationKey
        End Get
        Set(ByVal Value As String)
            _ApplicationKey = Value
        End Set
    End Property

    Public Property TransactionSuccessful() As Boolean
        Get
            Return _TransactionSuccessful
        End Get
        Set(ByVal Value As Boolean)
            _TransactionSuccessful = Value
        End Set
    End Property

    Public Property APITypeID() As Integer
        Get
            Return _APITypeID
        End Get
        Set(ByVal Value As Integer)
            _APITypeID = Value
        End Set
    End Property

    Public Property MerchantID() As String
        Get
            Return _MerchantID
        End Get
        Set(ByVal Value As String)
            _MerchantID = Value
        End Set
    End Property

    Public Property ServiceTypeID() As String
        Get
            Return _ServiceTypeID
        End Get
        Set(ByVal Value As String)
            _ServiceTypeID = Value
        End Set
    End Property

    Public Property MandateID() As String
        Get
            Return _MandateID
        End Get
        Set(ByVal Value As String)
            _MandateID = Value
        End Set
    End Property

    Public Property RequestID() As String
        Get
            Return _RequestID
        End Get
        Set(ByVal Value As String)
            _RequestID = Value
        End Set
    End Property

    Public Property TransactionRef() As String
        Get
            Return _TransactionRef
        End Get
        Set(ByVal Value As String)
            _TransactionRef = Value
        End Set
    End Property

    Public Property Hash() As String
        Get
            Return _Hash
        End Get
        Set(ByVal Value As String)
            _Hash = Value
        End Set
    End Property

    Public Property FundingAccount() As String
        Get
            Return _FundingAccount
        End Get
        Set(ByVal Value As String)
            _FundingAccount = Value
        End Set
    End Property

    Public Property FundingBankCode() As String
        Get
            Return _FundingBankCode
        End Get
        Set(ByVal Value As String)
            _FundingBankCode = Value
        End Set
    End Property

    Public Property PayerName() As String
        Get
            Return _PayerName
        End Get
        Set(ByVal Value As String)
            _PayerName = Value
        End Set
    End Property

    Public Property PayerEmail() As String
        Get
            Return _PayerEmail
        End Get
        Set(ByVal Value As String)
            _PayerEmail = Value
        End Set
    End Property

    Public Property PayerPhone() As String
        Get
            Return _PayerPhone
        End Get
        Set(ByVal Value As String)
            _PayerPhone = Value
        End Set
    End Property

    Public Property PayerBankCode() As String
        Get
            Return _PayerBankCode
        End Get
        Set(ByVal Value As String)
            _PayerBankCode = Value
        End Set
    End Property

    Public Property PayerAccount() As String
        Get
            Return _PayerAccount
        End Get
        Set(ByVal Value As String)
            _PayerAccount = Value
        End Set
    End Property

    Public Property Amount() As String
        Get
            Return _Amount
        End Get
        Set(ByVal Value As String)
            _Amount = Value
        End Set
    End Property

    Public Property StartDate() As String
        Get
            Return _StartDate
        End Get
        Set(ByVal Value As String)
            _StartDate = Value
        End Set
    End Property

    Public Property EndDate() As String
        Get
            Return _EndDate
        End Get
        Set(ByVal Value As String)
            _EndDate = Value
        End Set
    End Property

    Public Property MandateType() As String
        Get
            Return _MandateType
        End Get
        Set(ByVal Value As String)
            _MandateType = Value
        End Set
    End Property

    Public Property MaxNoOfDebits() As String
        Get
            Return _MaxNoOfDebits
        End Get
        Set(ByVal Value As String)
            _MaxNoOfDebits = Value
        End Set
    End Property

    Public Property RemitaStatusCode() As String
        Get
            Return _RemitaStatusCode
        End Get
        Set(ByVal Value As String)
            _RemitaStatusCode = Value
        End Set
    End Property

    Public Property RemitaStatus() As String
        Get
            Return _RemitaStatus
        End Get
        Set(ByVal Value As String)
            _RemitaStatus = Value
        End Set
    End Property

    Public Property RemitaMessage() As String
        Get
            Return _RemitaMessage
        End Get
        Set(ByVal Value As String)
            _RemitaMessage = Value
        End Set
    End Property

    Public Property ResponseRequestID() As String
        Get
            Return _ResponseRequestID
        End Get
        Set(ByVal Value As String)
            _ResponseRequestID = Value
        End Set
    End Property

    Public Property ResponseMandateID() As String
        Get
            Return _ResponseMandateID
        End Get
        Set(ByVal Value As String)
            _ResponseMandateID = Value
        End Set
    End Property

    Public Property ResponseTransactionRef() As String
        Get
            Return _ResponseTransactionRef
        End Get
        Set(ByVal Value As String)
            _ResponseTransactionRef = Value
        End Set
    End Property

    Public Property ResponseStartDate() As String
        Get
            Return _ResponseStartDate
        End Get
        Set(ByVal Value As String)
            _ResponseStartDate = Value
        End Set
    End Property

    Public Property ResponseEndDate() As String
        Get
            Return _ResponseEndDate
        End Get
        Set(ByVal Value As String)
            _ResponseEndDate = Value
        End Set
    End Property

    Public Property ResponseRegistrationDate() As String
        Get
            Return _ResponseRegistrationDate
        End Get
        Set(ByVal Value As String)
            _ResponseRegistrationDate = Value
        End Set
    End Property

    Public Property ResponseIsActive() As String
        Get
            Return _ResponseIsActive
        End Get
        Set(ByVal Value As String)
            _ResponseIsActive = Value
        End Set
    End Property

    Public Property RRR() As String
        Get
            Return _RRR
        End Get
        Set(ByVal Value As String)
            _RRR = Value
        End Set
    End Property

    Public Property Param1() As String
        Get
            Return _Param1
        End Get
        Set(ByVal Value As String)
            _Param1 = Value
        End Set
    End Property

    Public Property Description1() As String
        Get
            Return _Description1
        End Get
        Set(ByVal Value As String)
            _Description1 = Value
        End Set
    End Property

    Public Property Param2() As String
        Get
            Return _Param2
        End Get
        Set(ByVal Value As String)
            _Param2 = Value
        End Set
    End Property

    Public Property Description2() As String
        Get
            Return _Description2
        End Get
        Set(ByVal Value As String)
            _Description2 = Value
        End Set
    End Property

    Public Property Narration() As String
        Get
            Return _Narration
        End Get
        Set(ByVal Value As String)
            _Narration = Value
        End Set
    End Property

    Public Property StatusCode() As String
        Get
            Return _StatusCode
        End Get
        Set(ByVal Value As String)
            _StatusCode = Value
        End Set
    End Property

    Public Property StatusMessage() As String
        Get
            Return _StatusMessage
        End Get
        Set(ByVal Value As String)
            _StatusMessage = Value
        End Set
    End Property

    Public Property RequestJSONString() As String
        Get
            Return _RequestJSONString
        End Get
        Set(ByVal Value As String)
            _RequestJSONString = Value
        End Set
    End Property

    Public Property ResponseJSONString() As String
        Get
            Return _ResponseJSONString
        End Get
        Set(ByVal Value As String)
            _ResponseJSONString = Value
        End Set
    End Property

    Public Property RemitaRequestJSON() As String
        Get
            Return _RemitaRequestJSON
        End Get
        Set(ByVal Value As String)
            _RemitaRequestJSON = Value
        End Set
    End Property

    Public Property RemitaResponseJSON() As String
        Get
            Return _RemitaResponseJSON
        End Get
        Set(ByVal Value As String)
            _RemitaResponseJSON = Value
        End Set
    End Property

    Public Property RequestDate() As Date
        Get
            Return _RequestDate
        End Get
        Set(ByVal Value As Date)
            _RequestDate = Value
        End Set
    End Property

    Public Property ResponseDate() As Date
        Get
            Return _ResponseDate
        End Get
        Set(ByVal Value As Date)
            _ResponseDate = Value
        End Set
    End Property

    Public Property DurationInSeconds() As Integer
        Get
            Return _DurationInSeconds
        End Get
        Set(ByVal Value As Integer)
            _DurationInSeconds = Value
        End Set
    End Property

    Public Property IPAddress() As String
        Get
            Return _IPAddress
        End Get
        Set(ByVal Value As String)
            _IPAddress = Value
        End Set
    End Property

    Public Property CreatedBy() As Integer
        Get
            Return _CreatedBy
        End Get
        Set(ByVal Value As Integer)
            _CreatedBy = Value
        End Set
    End Property

    Public Property DateCreated() As Date
        Get
            Return _DateCreated
        End Get
        Set(ByVal Value As Date)
            _DateCreated = Value
        End Set
    End Property

#End Region

End Class

#End Region
#Region "P4P_APITypes Object Class "

Public Class P4P_APITypesInfo

#Region " Private Variables "

    Private _APITypeID As Integer
    Private _APIType As String
    Private _CreatedBy As Integer
    Private _DateCreated As Date

#End Region

#Region " Properties "
    Public Property APITypeID() As Integer
        Get
            Return _APITypeID
        End Get
        Set(ByVal Value As Integer)
            _APITypeID = Value
        End Set
    End Property

    Public Property APIType() As String
        Get
            Return _APIType
        End Get
        Set(ByVal Value As String)
            _APIType = Value
        End Set
    End Property

    Public Property CreatedBy() As Integer
        Get
            Return _CreatedBy
        End Get
        Set(ByVal Value As Integer)
            _CreatedBy = Value
        End Set
    End Property

    Public Property DateCreated() As Date
        Get
            Return _DateCreated
        End Get
        Set(ByVal Value As Date)
            _DateCreated = Value
        End Set
    End Property

#End Region

End Class

#End Region
#Region "P4P_WalletTransactions Object Class "

Public Class P4P_WalletTransactionsInfo

#Region " Private Variables "

    Private _WalletTransactionID As Integer
    Private _ApplicationID As Integer
    Private _CustomerID As Integer
    Private _MerchantID As Integer
    Private _WalletTransactionTypeID As Integer
    Private _WalletFundModeID As Integer
    Private _TransactionAmount As Double
    Private _PreviousWalletBalance As Double
    Private _NewWalletBalance As Double
    Private _Narration As String
    Private _CreatedBy As Integer
    Private _DateCreated As Date

#End Region

#Region " Properties "
    Public Property WalletTransactionID() As Integer
        Get
            Return _WalletTransactionID
        End Get
        Set(ByVal Value As Integer)
            _WalletTransactionID = Value
        End Set
    End Property

    Public Property ApplicationID() As Integer
        Get
            Return _ApplicationID
        End Get
        Set(ByVal Value As Integer)
            _ApplicationID = Value
        End Set
    End Property

    Public Property CustomerID() As Integer
        Get
            Return _CustomerID
        End Get
        Set(ByVal Value As Integer)
            _CustomerID = Value
        End Set
    End Property

    Public Property MerchantID() As Integer
        Get
            Return _MerchantID
        End Get
        Set(ByVal Value As Integer)
            _MerchantID = Value
        End Set
    End Property

    Public Property WalletTransactionTypeID() As Integer
        Get
            Return _WalletTransactionTypeID
        End Get
        Set(ByVal Value As Integer)
            _WalletTransactionTypeID = Value
        End Set
    End Property

    Public Property WalletFundModeID() As Integer
        Get
            Return _WalletFundModeID
        End Get
        Set(ByVal Value As Integer)
            _WalletFundModeID = Value
        End Set
    End Property

    Public Property TransactionAmount() As Double
        Get
            Return _TransactionAmount
        End Get
        Set(ByVal Value As Double)
            _TransactionAmount = Value
        End Set
    End Property

    Public Property PreviousWalletBalance() As Double
        Get
            Return _PreviousWalletBalance
        End Get
        Set(ByVal Value As Double)
            _PreviousWalletBalance = Value
        End Set
    End Property

    Public Property NewWalletBalance() As Double
        Get
            Return _NewWalletBalance
        End Get
        Set(ByVal Value As Double)
            _NewWalletBalance = Value
        End Set
    End Property

    Public Property Narration() As String
        Get
            Return _Narration
        End Get
        Set(ByVal Value As String)
            _Narration = Value
        End Set
    End Property

    Public Property CreatedBy() As Integer
        Get
            Return _CreatedBy
        End Get
        Set(ByVal Value As Integer)
            _CreatedBy = Value
        End Set
    End Property

    Public Property DateCreated() As Date
        Get
            Return _DateCreated
        End Get
        Set(ByVal Value As Date)
            _DateCreated = Value
        End Set
    End Property

#End Region

End Class

#End Region
#Region "ADM_WalletFundModes Object Class "

Public Class ADM_WalletFundModesInfo

#Region " Private Variables "

    Private _WalletFundModeID As Integer
    Private _WalletFundMode As String
    Private _CreatedBy As Integer
    Private _DateCreated As Date

#End Region

#Region " Properties "
    Public Property WalletFundModeID() As Integer
        Get
            Return _WalletFundModeID
        End Get
        Set(ByVal Value As Integer)
            _WalletFundModeID = Value
        End Set
    End Property

    Public Property WalletFundMode() As String
        Get
            Return _WalletFundMode
        End Get
        Set(ByVal Value As String)
            _WalletFundMode = Value
        End Set
    End Property

    Public Property CreatedBy() As Integer
        Get
            Return _CreatedBy
        End Get
        Set(ByVal Value As Integer)
            _CreatedBy = Value
        End Set
    End Property

    Public Property DateCreated() As Date
        Get
            Return _DateCreated
        End Get
        Set(ByVal Value As Date)
            _DateCreated = Value
        End Set
    End Property

#End Region

End Class

#End Region
#Region "ADM_WalletTransactionTypes Object Class "

Public Class ADM_WalletTransactionTypesInfo

#Region " Private Variables "

    Private _WalletTransactionTypeID As Integer
    Private _WalletTransactionType As String
    Private _CreatedBy As Integer
    Private _DateCreated As Date

#End Region

#Region " Properties "
    Public Property WalletTransactionTypeID() As Integer
        Get
            Return _WalletTransactionTypeID
        End Get
        Set(ByVal Value As Integer)
            _WalletTransactionTypeID = Value
        End Set
    End Property

    Public Property WalletTransactionType() As String
        Get
            Return _WalletTransactionType
        End Get
        Set(ByVal Value As String)
            _WalletTransactionType = Value
        End Set
    End Property

    Public Property CreatedBy() As Integer
        Get
            Return _CreatedBy
        End Get
        Set(ByVal Value As Integer)
            _CreatedBy = Value
        End Set
    End Property

    Public Property DateCreated() As Date
        Get
            Return _DateCreated
        End Get
        Set(ByVal Value As Date)
            _DateCreated = Value
        End Set
    End Property

#End Region

End Class

#End Region


Public Class ADM_MerchantComm

    Private _ComId As Integer
    Private _Disco As String
    Private _DiscoName As String
    Private _MeterType As String
    Private _Merchantid As Integer
    Private _MerchantName As String
    Private _Commission As Decimal
    Private _CommissionCap As Decimal
    Private _ValidFrom As Date
    Private _ValidTo As Date
    Private _Active As Boolean

    Public Property ComId As Integer
        Get
            Return _ComId
        End Get
        Set(value As Integer)
            _ComId = value
        End Set
    End Property

    Public Property Disco As String
        Get
            Return _Disco
        End Get
        Set(value As String)
            _Disco = value
        End Set
    End Property
    Public Property DiscoName As String
        Get
            Return _DiscoName
        End Get
        Set(value As String)
            _DiscoName = value
        End Set
    End Property


    Public Property MeterType As String
        Get
            Return _MeterType
        End Get
        Set(value As String)
            _MeterType = value
        End Set
    End Property

    Public Property Merchantid As Integer
        Get
            Return _Merchantid
        End Get
        Set(value As Integer)
            _Merchantid = value
        End Set
    End Property
    Public Property MerchantName As String
        Get
            Return _MerchantName
        End Get
        Set(value As String)
            _MerchantName = value
        End Set
    End Property

    Public Property Commission As Decimal
        Get
            Return _Commission
        End Get
        Set(value As Decimal)
            _Commission = value
        End Set
    End Property

    Public Property CommissionCap As Decimal
        Get
            Return _CommissionCap
        End Get
        Set(value As Decimal)
            _CommissionCap = value
        End Set
    End Property

    Public Property ValidFrom As Date
        Get
            Return _ValidFrom
        End Get
        Set(value As Date)
            _ValidFrom = value
        End Set
    End Property

    Public Property ValidTo As Date
        Get
            Return _ValidTo
        End Get
        Set(value As Date)
            _ValidTo = value
        End Set
    End Property

    Public Property Active As Boolean
        Get
            Return _Active
        End Get
        Set(value As Boolean)
            _Active = value
        End Set
    End Property
End Class

Public Class JSON_MerchantsEnrolOpay
    Private _apikey As String
    Private _MerchantName As String
    Private _MerchantEmail As String
    Private _MerchantPhone As String
    Private _MerchantCode As String

    Public Property Apikey As String
        Get
            Return _apikey
        End Get
        Set(value As String)
            _apikey = value
        End Set
    End Property

    Public Property MerchantName As String
        Get
            Return _MerchantName
        End Get
        Set(value As String)
            _MerchantName = value
        End Set
    End Property

    Public Property MerchantEmail As String
        Get
            Return _MerchantEmail
        End Get
        Set(value As String)
            _MerchantEmail = value
        End Set
    End Property

    Public Property MerchantPhone As String
        Get
            Return _MerchantPhone
        End Get
        Set(value As String)
            _MerchantPhone = value
        End Set
    End Property

    Public Property MerchantCode As String
        Get
            Return _MerchantCode
        End Get
        Set(value As String)
            _MerchantCode = value
        End Set
    End Property
End Class


Public Class InappNotifObj
    Private _NotificationId As Integer
    Private _DateCreated As Date
    Private _Timestamp As String
    Private _NotifMsg As String
    Private _ValidFrom As Date
    Private _ValidEnd As Date
    Private _NotifStatus As Integer
    Private _CreatedBy As String
    Private _ApprovedBy As String

    Public Property NotificationId As Integer
        Get
            Return _NotificationId
        End Get
        Set(value As Integer)
            _NotificationId = value
        End Set
    End Property

    Public Property DateCreated As Date
        Get
            Return _DateCreated
        End Get
        Set(value As Date)
            _DateCreated = value
        End Set
    End Property

    Public Property Timestamp As String
        Get
            Return _Timestamp
        End Get
        Set(value As String)
            _Timestamp = value
        End Set
    End Property

    Public Property NotifMsg As String
        Get
            Return _NotifMsg
        End Get
        Set(value As String)
            _NotifMsg = value
        End Set
    End Property



    Public Property NotifStatus As Integer
        Get
            Return _NotifStatus
        End Get
        Set(value As Integer)
            _NotifStatus = value
        End Set
    End Property

    Public Property CreatedBy As String
        Get
            Return _CreatedBy
        End Get
        Set(value As String)
            _CreatedBy = value
        End Set
    End Property

    Public Property ApprovedBy As String
        Get
            Return _ApprovedBy
        End Get
        Set(value As String)
            _ApprovedBy = value
        End Set
    End Property

    Public Property ValidFrom As Date
        Get
            Return _ValidFrom
        End Get
        Set(value As Date)
            _ValidFrom = value
        End Set
    End Property

    Public Property ValidEnd As Date
        Get
            Return _ValidEnd
        End Get
        Set(value As Date)
            _ValidEnd = value
        End Set
    End Property
End Class
Public Class ApicesmsResp
    Private _status As String

    Public Property status As String
        Get
            Return _status
        End Get
        Set(value As String)
            _status = value
        End Set
    End Property
End Class

Public Class Apicesmsapiobj
    Private _to As String
    Private _from As String
    Private _message As String

    Public Property [to] As String
        Get
            Return _to
        End Get
        Set(value As String)
            _to = value
        End Set
    End Property

    Public Property from As String
        Get
            Return _from
        End Get
        Set(value As String)
            _from = value
        End Set
    End Property

    Public Property message As String
        Get
            Return _message
        End Get
        Set(value As String)
            _message = value
        End Set
    End Property
End Class
