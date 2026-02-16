Attribute VB_Name = "Module5"
'Option Explicit
'
'Private Declare Function InternetOpen Lib "wininet.dll" _
'    Alias "InternetOpenA" ( _
'    ByVal sAgent As String, _
'    ByVal lAccessType As Long, _
'    ByVal sProxyName As String, _
'    ByVal sProxyBypass As String, _
'    ByVal lFlags As Long) As Long
'
'Private Declare Function InternetConnect Lib "wininet.dll" _
'    Alias "InternetConnectA" ( _
'    ByVal hInternetSession As Long, _
'    ByVal sServerName As String, _
'    ByVal nServerPort As Integer, _
'    ByVal sUsername As String, _
'    ByVal sPassword As String, _
'    ByVal lService As Long, _
'    ByVal lFlags As Long, _
'    ByVal lContext As Long) As Long
'
'Private Declare Function FtpPutFile Lib "wininet.dll" _
'    Alias "FtpPutFileA" ( _
'    ByVal hFtpSession As Long, _
'    ByVal lpszLocalFile As String, _
'    ByVal lpszRemoteFile As String, _
'    ByVal dwFlags As Long, _
'    ByVal dwContext As Long) As Boolean
'
'Private Declare Function InternetCloseHandle Lib "wininet.dll" _
'    (ByVal hInet As Long) As Integer
'
'Private Const INTERNET_OPEN_TYPE_DIRECT = 1
'Private Const INTERNET_SERVICE_FTP = 1
'Private Const INTERNET_FLAG_PASSIVE = &H8000000
'Private Const FTP_TRANSFER_TYPE_BINARY = &H2


