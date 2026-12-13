Option Strict On
Imports System.IO
Imports System.Security.Cryptography

Public Class FormFile

    ''' <summary>This is the name for the form entry.</summary>
    Public Property FormName() As String

    ''' <summary>This is the content type or MIME type.</summary>
    Public Property ContentType() As String

    ''' <summary>This is the path to the file to be uploaded on the local file system.</summary>
    Public Property LocalFilePath() As String

    ''' <summary>This sets the name that the uploaded file will be called on the remote server.</summary>
    Public Property RemoteFileName() As String
End Class

Public Class NoMimeTypeFoundException
    Inherits Exception

    Public Sub New()
    End Sub

    Public Sub New(message As String)
        MyBase.New(message)
    End Sub

    Public Sub New(message As String, inner As Exception)
        MyBase.New(message, inner)
    End Sub
End Class

Public Class LocalFileAlreadyExistsException
    Inherits Exception

    Public Sub New()
    End Sub

    Public Sub New(message As String)
        MyBase.New(message)
    End Sub

    Public Sub New(message As String, inner As Exception)
        MyBase.New(message, inner)
    End Sub
End Class

Public Class DataMissingException
    Inherits Exception

    Public Sub New()
    End Sub

    Public Sub New(message As String)
        MyBase.New(message)
    End Sub

    Public Sub New(message As String, inner As Exception)
        MyBase.New(message, inner)
    End Sub
End Class

Public Class DataAlreadyExistsException
    Inherits Exception

    Public Sub New()
    End Sub

    Public Sub New(message As String)
        MyBase.New(message)
    End Sub

    Public Sub New(message As String, inner As Exception)
        MyBase.New(message, inner)
    End Sub
End Class

Public Class ProxyConfigurationErrorException
    Inherits Exception

    Public Sub New()
    End Sub

    Public Sub New(message As String)
        MyBase.New(message)
    End Sub

    Public Sub New(message As String, inner As Exception)
        MyBase.New(message, inner)
    End Sub
End Class

Public Class DnsLookupError
    Inherits Exception

    Public Sub New()
    End Sub

    Public Sub New(message As String)
        MyBase.New(message)
    End Sub

    Public Sub New(message As String, inner As Exception)
        MyBase.New(message, inner)
    End Sub
End Class

Public Class NoHTTPServerResponseHeadersFoundException
    Inherits Exception

    Public Sub New()
    End Sub

    Public Sub New(message As String)
        MyBase.New(message)
    End Sub

    Public Sub New(message As String, inner As Exception)
        MyBase.New(message, inner)
    End Sub
End Class

Public Class SslErrorException
    Inherits Exception

    Public Sub New()
    End Sub

    Public Sub New(message As String)
        MyBase.New(message)
    End Sub

    Public Sub New(message As String, inner As Exception)
        MyBase.New(message, inner)
    End Sub
End Class

Public Class CredentialsAlreadySet
    Inherits Exception

    Public Sub New()
    End Sub

    Public Sub New(message As String)
        MyBase.New(message)
    End Sub

    Public Sub New(message As String, inner As Exception)
        MyBase.New(message, inner)
    End Sub
End Class

Public Class HttpProtocolException
    Inherits Exception

    Public Sub New()
    End Sub

    Public Sub New(message As String)
        MyBase.New(message)
    End Sub

    Public Sub New(message As String, inner As Exception)
        MyBase.New(message, inner)
    End Sub

    Public Property HttpStatusCode As Net.HttpStatusCode = Net.HttpStatusCode.NoContent
End Class

Public Class NoSSLCertificateFoundException
    Inherits Exception

    Public Sub New()
    End Sub

    Public Sub New(message As String)
        MyBase.New(message)
    End Sub

    Public Sub New(message As String, inner As Exception)
        MyBase.New(message, inner)
    End Sub
End Class

Class CookieDetails
    Public CookieData As String, cookieDomain As String
    Public cookiePath As String = "/"
End Class

Public Class DownloadStatusDetails
    Public Property RemoteFileSize As Long
    Public Property LocalFileSize As Long
    ' A value of -1 indicates that the response length is unknown.
    Public Property PercentageDownloaded As Short
End Class

Class Credentials
    Public Property StrUser As String
    Public Property StrPasswordInput As String
End Class

' Strongly typed delegates
Public Delegate Sub DownloadStatusUpdaterDelegate(downloadStatusDetails As DownloadStatusDetails)
Public Delegate Sub CustomErrorHandlerDelegate(ex As Exception, thisInstance As HttpHelper)

''' <summary>Allows you to easily POST and upload files to a remote HTTP server without you, the programmer, knowing anything about how it all works. This class does it all for you. It handles adding a User Agent String, additional HTTP Request Headers, string data to your HTTP POST data, and files to be uploaded in the HTTP POST data.</summary>
Public Class HttpHelper
    Private Const classVersion As String = "1.359"

    Private strUserAgentString As String = Nothing
    Private boolUseProxy As Boolean = False
    Private boolUseSystemProxy As Boolean = True
    Private customProxy As Net.IWebProxy = Nothing
    Private httpResponseHeaders As Net.WebHeaderCollection = Nothing
    Private httpDownloadProgressPercentage As Short = 0
    Private remoteFileSizeInput, currentFileSize As Long
    Private httpTimeOut As Integer = 5000
    Private boolUseHTTPCompression As Boolean = True
    Private lastAccessedURL As String = Nothing
    Private lastException As Exception = Nothing
    Private boolRunDownloadStatusUpdatePluginInSeparateThread As Boolean = True
    Private downloadStatusUpdaterTask As Threading.Tasks.Task = Nothing
    Private downloadStatusCancellation As Threading.CancellationTokenSource = Nothing
    Private _intDownloadThreadSleepTime As Integer = 1000
    Private intDownloadBufferSize As Integer = 8191 ' The default is 8192 bytes or 8 KBs.

    Private ReadOnly additionalHTTPHeaders As New Dictionary(Of String, String)(StringComparison.OrdinalIgnoreCase)
    Private ReadOnly httpCookies As New Dictionary(Of String, CookieDetails)(StringComparison.OrdinalIgnoreCase)
    Private ReadOnly postData As New Dictionary(Of String, Object)(StringComparison.OrdinalIgnoreCase)
    Private ReadOnly getData As New Dictionary(Of String, String)(StringComparison.OrdinalIgnoreCase)
    Private downloadStatusDetails As DownloadStatusDetails
    Private credentials As Credentials

    Private sslCertificate As X509Certificates.X509Certificate2
    Private urlPreProcessor As Func(Of String, String)

    Private Const strCRLF As String = vbCrLf

    Private downloadStatusUpdater As DownloadStatusUpdaterDelegate
    Private customErrorHandler As CustomErrorHandlerDelegate

    Public Structure RemoteFileStats
        Public contentLength As Long
        Public contentType As String
        Public headers As Net.WebHeaderCollection
    End Structure

    ''' <summary>Retrieves the downloadStatusDetails data from within the Class instance.</summary>
    ''' <returns>A downloadStatusDetails Object.</returns>
    Public ReadOnly Property GetDownloadStatusDetails As DownloadStatusDetails
        Get
            Return Threading.Volatile.Read(downloadStatusDetails)
        End Get
    End Property

    ''' <summary>Sets the size of the download buffer to hold data in memory during the downloading of a file. The default is 8192 bytes or 8 KBs.</summary>
    Public WriteOnly Property SetDownloadBufferSize As Integer
        Set(value As Integer)
            If value <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(value))
            intDownloadBufferSize = value - 1
        End Set
    End Property

    ''' <summary>This allows you to inject your own error handler for HTTP exceptions into the Class instance.</summary>
    ''' <value>A Lambda</value>
    ''' <example>
    ''' A VB.NET Example...
    ''' httpHelper.setCustomErrorHandler(Function(ByVal ex As Exception, classInstance As httpHelper)
    ''' End Function)
    ''' OR A C# Example...
    ''' httpHelper.setCustomErrorHandler((Exception ex, httpHelper classInstance) => { }
    ''' </example>
    Public WriteOnly Property SetCustomErrorHandler As CustomErrorHandlerDelegate
        Set(value As CustomErrorHandlerDelegate)
            customErrorHandler = value
        End Set
    End Property

    ''' <summary>Adds HTTP Authentication headers to your HTTP Request in this HTTPHelper instance.</summary>
    ''' <param name="strUsernameInput">The username you want to pass to the server.</param>
    ''' <param name="strPassword">The password you want to pass to the server.</param>
    ''' <param name="throwExceptionIfAlreadySet">A Boolean value. This tells the function if it should throw an exception if HTTP Authentication settings have already been set.</param>
    Public Sub SetHTTPCredentials(strUsernameInput As String, strPassword As String, Optional throwExceptionIfAlreadySet As Boolean = True)
        If credentials Is Nothing Then
            credentials = New Credentials() With {.StrUser = strUsernameInput, .StrPasswordInput = strPassword}
        Else
            If throwExceptionIfAlreadySet Then Throw New CredentialsAlreadySet("HTTP Authentication Credentials have already been set for this HTTPHelper Class Instance.")
        End If
    End Sub

    ''' <summary>Sets up a custom proxy configuration for this class instance.</summary>
    ''' <param name="strUsername">The username you want to pass to the server.</param>
    ''' <param name="strPassword">The password you want to pass to the server.</param>
    ''' <param name="strServer">The proxy server's address, usually an IP address.</param>
    ''' <param name="intPort">The proxy port.</param>
    ''' <param name="boolByPassOnLocal">This tells the class instance if it should bypass the proxy for local servers. This is an optional value, by default it is True.</param>
    ''' <exception cref="ProxyConfigurationErrorException">If this function throws a proxyConfigurationError, it means that something went wrong while setting up the proxy configuration for this class instance.</exception>
    Public Sub SetProxy(strServer As String, intPort As Integer, strUsername As String, strPassword As String, Optional boolByPassOnLocal As Boolean = True)
        Try
            customProxy = New Net.WebProxy($"{strServer}:{intPort}", boolByPassOnLocal) With {.Credentials = New Net.NetworkCredential(strUsername, strPassword)}
        Catch ex As UriFormatException
            Throw New ProxyConfigurationErrorException("There was an error setting up the proxy for this class instance.", ex)
        End Try
    End Sub

    ''' <summary>Sets up a custom proxy configuration for this class instance.</summary>
    ''' <param name="boolByPassOnLocal">This tells the class instance if it should bypass the proxy for local servers. This is an optional value, by default it is True.</param>
    ''' <param name="strServer">The proxy server's address, usually an IP address.</param>
    ''' <param name="intPort">The proxy port.</param>
    ''' <exception cref="ProxyConfigurationErrorException">If this function throws a proxyConfigurationError, it means that something went wrong while setting up the proxy configuration for this class instance.</exception>
    Public Sub SetProxy(strServer As String, intPort As Integer, Optional boolByPassOnLocal As Boolean = True)
        Try
            customProxy = New Net.WebProxy($"{strServer}:{intPort}", boolByPassOnLocal)
        Catch ex As UriFormatException
            Throw New ProxyConfigurationErrorException("There was an error setting up the proxy for this class instance.", ex)
        End Try
    End Sub

    ''' <summary>Sets up a custom proxy configuration for this class instance.</summary>
    ''' <param name="boolByPassOnLocal">This tells the class instance if it should bypass the proxy for local servers. This is an optional value, by default it is True.</param>
    ''' <param name="strServer">The proxy server's address, usually an IP address followed up by a ":" followed up by a port number.</param>
    ''' <exception cref="ProxyConfigurationErrorException">If this function throws a proxyConfigurationError, it means that something went wrong while setting up the proxy configuration for this class instance.</exception>
    Public Sub SetProxy(strServer As String, Optional boolByPassOnLocal As Boolean = True)
        Try
            customProxy = New Net.WebProxy(strServer, boolByPassOnLocal)
        Catch ex As UriFormatException
            Throw New ProxyConfigurationErrorException("There was an error setting up the proxy for this class instance.", ex)
        End Try
    End Sub

    ''' <summary>Sets up a custom proxy configuration for this class instance.</summary>
    ''' <param name="boolByPassOnLocal">This tells the class instance if it should bypass the proxy for local servers. This is an optional value, by default it is True.</param>
    ''' <param name="strServer">The proxy server's address, usually an IP address followed up by a ":" followed up by a port number.</param>
    ''' <param name="strUsername">The username you want to pass to the server.</param>
    ''' <param name="strPassword">The password you want to pass to the server.</param>
    ''' <exception cref="ProxyConfigurationErrorException">If this function throws a proxyConfigurationError, it means that something went wrong while setting up the proxy configuration for this class instance.</exception>
    Public Sub SetProxy(strServer As String, strUsername As String, strPassword As String, Optional boolByPassOnLocal As Boolean = True)
        Try
            customProxy = New Net.WebProxy(strServer, boolByPassOnLocal) With {.Credentials = New Net.NetworkCredential(strUsername, strPassword)}
        Catch ex As UriFormatException
            Throw New ProxyConfigurationErrorException("There was an error setting up the proxy for this class instance.", ex)
        End Try
    End Sub

    ''' <summary>Returns the last Exception that occurred within this Class instance.</summary>
    ''' <returns>An Exception Object.</returns>
    Public ReadOnly Property GetLastException As Exception
        Get
            Return lastException
        End Get
    End Property

    ''' <summary>This allows you to set up a function to be run while your HTTP download is being processed. This function can be used to update things on the GUI during a download.</summary>
    ''' <value>A Lambda</value>
    ''' <example>
    ''' A VB.NET Example...
    ''' httpHelper.setDownloadStatusUpdateRoutine(Function(ByVal downloadStatusDetails As downloadStatusDetails)
    ''' End Function)
    ''' OR A C# Example...
    ''' httpHelper.setDownloadStatusUpdateRoutine((downloadStatusDetails downloadStatusDetails) => { })
    ''' </example>
    Public WriteOnly Property SetDownloadStatusUpdateRoutine As DownloadStatusUpdaterDelegate
        Set(value As DownloadStatusUpdaterDelegate)
            downloadStatusUpdater = value
        End Set
    End Property

    ''' <summary>This allows you to set up a Pre-Processor of sorts for URLs in case you need to add things to the beginning or end of URLs.</summary>
    ''' <value>A Lambda</value>
    ''' <example>
    ''' httpHelper.setURLPreProcessor(Function(ByVal strURLInput As String) As String
    '''   If strURLInput.ToLower.StartsWith("http://") = False Then
    '''     strURLInput = "http://" + strURLInput
    '''   End If
    '''   Return strURLInput
    ''' End Function)
    ''' </example>
    Public WriteOnly Property SetURLPreProcessor As Func(Of String, String)
        Set(value As Func(Of String, String))
            urlPreProcessor = value
        End Set
    End Property

    ''' <summary>This wipes out most of the data in this Class instance. Once you have called this function it's recommended to set the name of your class instance to Nothing. For example... httpHelper = Nothing</summary>
    Public Sub Dispose()
        additionalHTTPHeaders.Clear()
        httpCookies.Clear()
        postData.Clear()
        getData.Clear()

        remoteFileSizeInput = 0
        currentFileSize = 0

        sslCertificate = Nothing
        urlPreProcessor = Nothing
        customErrorHandler = Nothing
        downloadStatusUpdater = Nothing
        httpResponseHeaders = Nothing
    End Sub

    ''' <summary>Returns the last accessed URL by this Class instance.</summary>
    ''' <returns>A String.</returns>
    Public ReadOnly Property GetLastAccessedURL As String
        Get
            Return lastAccessedURL
        End Get
    End Property

    ''' <summary>Tells the Class instance if it should use the system proxy.</summary>
    Public WriteOnly Property UseSystemProxy As Boolean
        Set(value As Boolean)
            boolUseSystemProxy = value
        End Set
    End Property

    ''' <summary>Returns diagnostic settings and counts without including request values or credentials.</summary>
    ''' <returns>A String.</returns>
    Public Overrides Function toString() As String
        Dim stringBuilder As New Text.StringBuilder()
        stringBuilder.AppendLine("--== HTTPHelper Class Object ==--")
        stringBuilder.AppendLine($"--== Version: {classVersion} ==--")
        stringBuilder.AppendLine()
        stringBuilder.AppendLine($"GET fields: {getData.Count}")
        stringBuilder.AppendLine($"POST fields: {postData.Count}")
        stringBuilder.AppendLine($"Cookies: {httpCookies.Count}")
        stringBuilder.AppendLine($"Additional HTTP headers: {additionalHTTPHeaders.Count}")

        stringBuilder.AppendLine($"User Agent String: {strUserAgentString}")
        stringBuilder.AppendLine($"Use HTTP Compression: {boolUseHTTPCompression}")
        stringBuilder.AppendLine($"HTTP Time Out: {httpTimeOut}")
        stringBuilder.AppendLine($"Use Proxy: {boolUseProxy}")

        stringBuilder.AppendLine($"HTTP Authentication Enabled: {credentials IsNot Nothing}")

        If lastException IsNot Nothing Then
            stringBuilder.AppendLine($"Last Exception Type: {lastException.GetType().FullName}")
        End If

        Return stringBuilder.ToString.Trim
    End Function

    ''' <summary>This returns the SSL certificate details for the last HTTP request made by this Class instance.</summary>
    ''' <returns>System.Security.Cryptography.X509Certificates.X509Certificate2</returns>
    ''' <exception cref="NoSSLCertificateFoundException">If this function throws a noSSLCertificateFoundException it means that the Class doesn't have an SSL certificate in the memory space of the Class instance. Perhaps the last HTTP request wasn't an HTTPS request.</exception>
    ''' <param name="boolThrowException">An optional parameter that tells the function if it should throw an exception if an SSL certificate isn't found in the memory space of this Class instance.</param>
    Public Function GetCertificateDetails(Optional boolThrowException As Boolean = True) As X509Certificates.X509Certificate2
        If sslCertificate Is Nothing Then
            If boolThrowException Then
                lastException = New NoSSLCertificateFoundException("No valid SSL certificate found for the last HTTP request. Perhaps the last HTTP request wasn't an HTTPS request.")
                Throw lastException
            End If
            Return Nothing
        Else
            Return sslCertificate
        End If
    End Function

    ''' <summary>Gets the current local file's size.</summary>
    ''' <param name="boolHumanReadable">Optional setting, normally set to True. Tells the function if it should transform the Integer representing the file size into a human readable format.</param>
    ''' <returns>Either a String or a Long containing the current local file's size.</returns>
    Public Function GetHTTPDownloadLocalFileSize(Optional boolHumanReadable As Boolean = True) As Object
        If boolHumanReadable Then
            Return FileSizeToHumanReadableFormat(currentFileSize)
        Else
            Return currentFileSize
        End If
    End Function

    ''' <summary>Creates a new instance of the HTTPPost Class. You will need to set things up for the Class instance using the setProxyMode() and setUserAgent() routines.</summary>
    ''' <example>Dim httpPostObject As New Tom.HTTPPost()</example>
    Public Sub New()
    End Sub

    ''' <summary>Creates a new instance of the HTTPPost Class with some required parameters.</summary>
    ''' <param name="strUserAgentStringIN">This set the User Agent String for the HTTP Request.</param>
    ''' <example>Dim httpPostObject As New Tom.HTTPPost("Microsoft .NET")</example>
    Public Sub New(strUserAgentStringIN As String)
        strUserAgentString = strUserAgentStringIN
    End Sub

    ''' <summary>Creates a new instance of the HTTPPost Class with some required parameters.</summary>
    ''' <param name="strUserAgentStringIN">This set the User Agent String for the HTTP Request.</param>
    ''' <param name="boolUseProxyIN">This tells the Class if you're going to be using a Proxy or not.</param>
    ''' <example>Dim httpPostObject As New Tom.HTTPPost("Microsoft .NET", True)</example>
    Public Sub New(strUserAgentStringIN As String, boolUseProxyIN As Boolean)
        strUserAgentString = strUserAgentStringIN
        boolUseProxy = boolUseProxyIN
    End Sub

    ''' <summary>Tells the HTTPPost Class if you want to use a Proxy or not.</summary>
    Public WriteOnly Property SetProxyMode As Boolean
        Set(value As Boolean)
            boolUseProxy = value
        End Set
    End Property

    ''' <summary>Sets a timeout for any HTTP requests in this Class. Normally it's set for 5 seconds. The input is the amount of time in seconds (NOT milliseconds) that you want your HTTP requests to timeout in. The class will translate the seconds to milliseconds for you.</summary>
    ''' <value>The amount of time in seconds (NOT milliseconds) that you want your HTTP requests to timeout in. This function will translate the seconds to milliseconds for you.</value>
    Public WriteOnly Property SetHTTPTimeout As Short
        Set(value As Short)
            httpTimeOut = value * 1000
        End Set
    End Property

    ''' <summary>Tells this Class instance if it should use HTTP compression for transport. Using HTTP Compression can save bandwidth. Normally the Class is setup to use HTTP Compression by default.</summary>
    ''' <value>Boolean value.</value>
    Public WriteOnly Property UseHTTPCompression As Boolean
        Set(value As Boolean)
            boolUseHTTPCompression = value
        End Set
    End Property

    ''' <summary>Sets the User Agent String to be used by the HTTPPost Class.</summary>
    ''' <value>Your User Agent String.</value>
    Public WriteOnly Property SetUserAgent As String
        Set(value As String)
            strUserAgentString = value
        End Set
    End Property

    ''' <summary>This adds a String variable to your POST data.</summary>
    ''' <param name="strName">The form name of the data to post.</param>
    ''' <param name="strValue">The value of the data to post.</param>
    ''' <param name="throwExceptionIfDataAlreadyExists">This tells the function if it should throw an exception if the data already exists in the POST data.</param>
    ''' <exception cref="DataAlreadyExistsException">If this function throws a dataAlreadyExistsException, you forgot to add some data for your POST variable.</exception>
    Public Sub AddPOSTData(strName As String, strValue As String, Optional throwExceptionIfDataAlreadyExists As Boolean = False)
        If String.IsNullOrWhiteSpace(strValue) Then
            lastException = New DataMissingException($"Data was missing for the ""{strName}"" POST variable.")
            Throw lastException
        End If

        If postData.ContainsKey(strName) And throwExceptionIfDataAlreadyExists Then
            lastException = New DataAlreadyExistsException($"The POST data key named ""{strName}"" already exists in the POST data.")
            Throw lastException
        Else
            postData.Remove(strName)
            postData.Add(strName, strValue)
        End If
    End Sub

    ''' <summary>This adds a String variable to your GET data.</summary>
    ''' <param name="strName">The form name of the data to post.</param>
    ''' <param name="strValue">The value of the data to post.</param>
    ''' <exception cref="DataAlreadyExistsException">If this function throws a dataAlreadyExistsException, you forgot to add some data for your POST variable.</exception>
    Public Sub AddGETData(strName As String, strValue As String, Optional throwExceptionIfDataAlreadyExists As Boolean = False)
        If String.IsNullOrWhiteSpace(strValue) Then
            lastException = New DataMissingException($"Data was missing for the ""{strName}"" GET variable.")
            Throw lastException
        End If

        If getData.ContainsKey(strName) And throwExceptionIfDataAlreadyExists Then
            lastException = New DataAlreadyExistsException($"The GET data key named ""{strName}"" already exists in the GET data.")
            Throw lastException
        Else
            getData.Remove(strName)
            getData.Add(strName, strValue)
        End If
    End Sub

    ''' <summary>Allows you to add additional headers to your HTTP Request Headers.</summary>
    ''' <param name="strHeaderName">The name of your new HTTP Request Header.</param>
    ''' <param name="strHeaderContents">The contents of your new HTTP Request Header. Be careful with adding data here, invalid data can cause your HTTP Request to fail thus throwing an httpPostException.</param>
    ''' <param name="urlEncodeHeaderContent">Optional setting, normally set to False. Tells the function if it should URLEncode the HTTP Header Contents before setting it.</param>
    ''' <example>httpPostObject.addHTTPHeader("myheader", "my header value")</example>
    ''' <exception cref="DataAlreadyExistsException">If this function throws an dataAlreadyExistsException, it means that this Class instance already has an Additional HTTP Header of that name in the Class instance.</exception>
    Public Sub AddHTTPHeader(strHeaderName As String, strHeaderContents As String, Optional urlEncodeHeaderContent As Boolean = False)
        If Not DoesAdditionalHeaderExist(strHeaderName) Then
            additionalHTTPHeaders.Add(strHeaderName, If(urlEncodeHeaderContent, Web.HttpUtility.UrlEncode(strHeaderContents), strHeaderContents))
        Else
            lastException = New DataAlreadyExistsException($"The additional HTTP Header named ""{strHeaderName}"" already exists in the Additional HTTP Headers settings for this Class instance.")
            Throw lastException
        End If
    End Sub

    ''' <summary>Allows you to add HTTP cookies to your HTTP Request with a specific path for the cookie.</summary>
    ''' <param name="strCookieName">The name of your cookie.</param>
    ''' <param name="strCookieValue">The value for your cookie.</param>
    ''' <param name="strCookiePath">The path for the cookie.</param>
    ''' <param name="strDomainDomain">The domain for the cookie.</param>
    ''' <param name="urlEncodeHeaderContent">Optional setting, normally set to False. Tells the function if it should URLEncode the cookie contents before setting it.</param>
    ''' <exception cref="DataAlreadyExistsException">If this function throws a dataAlreadyExistsException, it means that the cookie already exists in this Class instance.</exception>
    Public Sub AddHTTPCookie(strCookieName As String, strCookieValue As String, strDomainDomain As String, strCookiePath As String, Optional urlEncodeHeaderContent As Boolean = False)
        If Not DoesCookieExist(strCookieName) Then
            Dim cookieDetails As New CookieDetails With {
                .cookieDomain = strDomainDomain,
                .cookiePath = strCookiePath,
                .CookieData = If(urlEncodeHeaderContent, Web.HttpUtility.UrlEncode(strCookieValue), strCookieValue)
            }

            httpCookies.Add(strCookieName.ToLower, cookieDetails)
        Else
            lastException = New DataAlreadyExistsException($"The HTTP Cookie named ""{strCookieName}"" already exists in the settings for this Class instance.")
            Throw lastException
        End If
    End Sub

    ''' <summary>Allows you to add HTTP cookies to your HTTP Request with a default path of "/".</summary>
    ''' <param name="strCookieName">The name of your cookie.</param>
    ''' <param name="strCookieValue">The value for your cookie.</param>
    ''' <param name="strCookieDomain">The domain for the cookie.</param>
    ''' <param name="urlEncodeHeaderContent">Optional setting, normally set to False. Tells the function if it should URLEncode the cookie contents before setting it.</param>
    ''' <exception cref="DataAlreadyExistsException">If this function throws a dataAlreadyExistsException, it means that the cookie already exists in this Class instance.</exception>
    Public Sub AddHTTPCookie(strCookieName As String, strCookieValue As String, strCookieDomain As String, Optional urlEncodeHeaderContent As Boolean = False)
        If Not DoesCookieExist(strCookieName) Then
            Dim cookieDetails As New CookieDetails With {
                .cookieDomain = strCookieDomain,
                .cookiePath = "/",
                .CookieData = If(urlEncodeHeaderContent, Web.HttpUtility.UrlEncode(strCookieValue), strCookieValue)
            }

            httpCookies.Add(strCookieName.ToLower, cookieDetails)
        Else
            lastException = New DataAlreadyExistsException($"The HTTP Cookie named ""{strCookieName}"" already exists in the settings for this Class instance.")
            Throw lastException
        End If
    End Sub

    ''' <summary>Checks to see if the GET data key exists in this GET data.</summary>
    ''' <param name="strName">The name of the GET data variable you are checking the existance of.</param>
    ''' <returns></returns>
    Public Function DoesGETDataExist(strName As String) As Boolean
        Return getData.ContainsKey(strName)
    End Function

    ''' <summary>Checks to see if the POST data key exists in this POST data.</summary>
    ''' <param name="strName">The name of the POST data variable you are checking the existance of.</param>
    ''' <returns></returns>
    Public Function DoesPOSTDataExist(strName As String) As Boolean
        Return postData.ContainsKey(strName)
    End Function

    ''' <summary>Checks to see if an additional HTTP Request Header has been added to the Class.</summary>
    ''' <param name="strHeaderName">The name of the HTTP Request Header to check the existance of.</param>
    ''' <returns>Boolean value; True if found, False if not found.</returns>
    Public Function DoesAdditionalHeaderExist(strHeaderName As String) As Boolean
        Return additionalHTTPHeaders.ContainsKey(strHeaderName.ToLower)
    End Function

    ''' <summary>Checks to see if a cookie has been added to the Class.</summary>
    ''' <param name="strCookieName">The name of the cookie to check the existance of.</param>
    ''' <returns>Boolean value; True if found, False if not found.</returns>
    Public Function DoesCookieExist(strCookieName As String) As Boolean
        Return httpCookies.ContainsKey(strCookieName.ToLower)
    End Function

    ''' <summary>This adds a file to be uploaded to your POST data.</summary>
    ''' <param name="strFormName">The form name of the data to post.</param>
    ''' <param name="strLocalFilePath">The path to the file you want to upload.</param>
    ''' <param name="strRemoteFileName">This is the name that the uploaded file will be called on the remote server. If set to Nothing the program will fill the name in.</param>
    ''' <param name="strContentType">The Content Type of the file you want to upload. You can leave it blank (or set to Nothing) and the program will try and determine what the MIME type of the file you're attaching is.</param>
    ''' <exception cref="FileNotFoundException">If this function throws a FileNotFoundException, the Class wasn't able to find the file that you're trying to attach to the POST data on the local file system.</exception>
    ''' <exception cref="NoMimeTypeFoundException">If this function throws a noMimeTypeFoundException, the Class wasn't able to automatically determine the MIME type of the file you're trying to attach to the POST data.</exception>
    ''' <example>httpPostObject.addFileToUpload("file", "C:\My File.txt", "My File.txt", Nothing)</example>
    ''' <example>httpPostObject.addFileToUpload("file", "C:\My File.txt", "My File.txt", "text/plain")</example>
    ''' <example>httpPostObject.addFileToUpload("file", "C:\My File.txt", Nothing, Nothing)</example>
    ''' <example>httpPostObject.addFileToUpload("file", "C:\My File.txt", Nothing, "text/plain")</example>
    Public Sub AddFileUpload(strFormName As String, strLocalFilePath As String, strRemoteFileName As String, strContentType As String, Optional throwExceptionIfItemAlreadyExists As Boolean = False)
        Dim fileInfo As New FileInfo(strLocalFilePath)

        If Not fileInfo.Exists Then
            lastException = New FileNotFoundException("Local file not found.", strLocalFilePath)
            Throw lastException
        ElseIf postData.ContainsKey(strFormName) Then
            If throwExceptionIfItemAlreadyExists Then
                lastException = New DataAlreadyExistsException($"The POST data key named ""{strFormName}"" already exists in the POST data.")
                Throw lastException
            Else
                Exit Sub
            End If
        Else
            Dim formFileInstance As New FormFile With {
                .FormName = strFormName,
                .LocalFilePath = strLocalFilePath,
                .RemoteFileName = If(String.IsNullOrWhiteSpace(strRemoteFileName), New FileInfo(strLocalFilePath).Name, strRemoteFileName)
            }

            If String.IsNullOrEmpty(strContentType) Then
                Dim rawRegValue As Object
                Dim regPath As Microsoft.Win32.RegistryKey = Microsoft.Win32.Registry.ClassesRoot.OpenSubKey(fileInfo.Extension.ToLower, False)

                If regPath Is Nothing Then
                    lastException = New NoMimeTypeFoundException($"No MIME Type found for {fileInfo.Extension.ToLower}")
                    Throw lastException
                Else
                    rawRegValue = regPath.GetValue("Content Type", Nothing)

                    If rawRegValue Is Nothing Then
                        lastException = New NoMimeTypeFoundException($"No MIME Type found for {fileInfo.Extension.ToLower}")
                        Throw lastException
                    Else
                        formFileInstance.ContentType = rawRegValue.ToString
                    End If
                End If
            Else
                formFileInstance.ContentType = strContentType
            End If

            postData.Add(strFormName, formFileInstance)
        End If
    End Sub

    ''' <summary>Gets the HTTP Response Headers that were returned by the HTTP Server after the HTTP request.</summary>
    ''' <param name="throwExceptionIfNoHeaders">Optional setting, normally set to False. Tells the function if it should throw an exception if no HTTP Response Headers are contained in this Class instance.</param>
    ''' <returns>A collection of HTTP Response Headers in a Net.WebHeaderCollection object.</returns>
    ''' <exception cref="NoHTTPServerResponseHeadersFoundException">If this function throws a noHTTPServerResponseHeadersFoundException, there are no HTTP Response Headers in this Class instance.</exception>
    Public Function GetHTTPResponseHeaders(Optional throwExceptionIfNoHeaders As Boolean = False) As Net.WebHeaderCollection
        If httpResponseHeaders Is Nothing Then
            If throwExceptionIfNoHeaders Then
                lastException = New NoHTTPServerResponseHeadersFoundException("No HTTP Server Response Headers found.")
                Throw lastException
            Else
                Return Nothing
            End If
        Else
            Return httpResponseHeaders
        End If
    End Function

    ''' <summary>Gets the percentage of the file that's being downloaded from the HTTP Server.</summary>
    ''' <returns>Returns a Short Integer value.</returns>
    Public ReadOnly Property GetHTTPDownloadProgressPercentage As Short
        Get
            Return httpDownloadProgressPercentage
        End Get
    End Property

    ''' <summary>This tells the current HTTPHelper Class Instance if it should run the download update status routine in a separate thread. By default this is enabled.</summary>
    Public Property EnableMultiThreadedDownloadStatusUpdates As Boolean
        Get
            Return boolRunDownloadStatusUpdatePluginInSeparateThread
        End Get
        Set(value As Boolean)
            boolRunDownloadStatusUpdatePluginInSeparateThread = value
        End Set
    End Property

    ''' <summary>Sets the amount of time in miliseconds that the download status updating thread sleeps. The default is 1000 ms or 1 second, perfect for calculating the amount of data downloaded per second.</summary>
    Public WriteOnly Property IntDownloadThreadSleepTime As Integer
        Set(value As Integer)
            _intDownloadThreadSleepTime = value
        End Set
    End Property

    Private Sub DownloadStatusUpdaterThreadSubroutine(callback As DownloadStatusUpdaterDelegate, token As Threading.CancellationToken)
        Try
            While Not token.IsCancellationRequested
                callback(Threading.Volatile.Read(downloadStatusDetails))
                If token.WaitHandle.WaitOne(_intDownloadThreadSleepTime) Then Exit While
            End While
        Catch ex As Exception
            Diagnostics.Debug.WriteLine(ex)
        End Try
    End Sub

    Private Sub UpdateDownloadPercentage()
        If remoteFileSizeInput <= 0 Then
            httpDownloadProgressPercentage = -1
        Else
            Dim percentage As Double = currentFileSize / remoteFileSizeInput * 100
            httpDownloadProgressPercentage = CShort(Math.Min(100, Math.Round(percentage)))
        End If
    End Sub

    Private Sub StoreDownloadStatus()
        Threading.Volatile.Write(downloadStatusDetails, New DownloadStatusDetails With {
            .RemoteFileSize = remoteFileSizeInput,
            .PercentageDownloaded = httpDownloadProgressPercentage,
            .LocalFileSize = currentFileSize
        })
    End Sub

    Private Sub DownloadStatusUpdateInvoker()
        StoreDownloadStatus()

        Dim callback As DownloadStatusUpdaterDelegate = downloadStatusUpdater
        If callback Is Nothing Then Return

        If Not boolRunDownloadStatusUpdatePluginInSeparateThread Then
            callback(GetDownloadStatusDetails)
        ElseIf downloadStatusUpdaterTask Is Nothing Then
            Dim cancellation As New Threading.CancellationTokenSource()
            Try
                Dim token As Threading.CancellationToken = cancellation.Token
                downloadStatusUpdaterTask = Threading.Tasks.Task.Factory.StartNew(
                    Sub() DownloadStatusUpdaterThreadSubroutine(callback, token),
                    Threading.CancellationToken.None,
                    Threading.Tasks.TaskCreationOptions.LongRunning,
                    Threading.Tasks.TaskScheduler.Default)
                downloadStatusCancellation = cancellation
            Catch
                cancellation.Dispose()
                Throw
            End Try
        End If
    End Sub

    Private Sub StopDownloadStatusUpdaterThread()
        If downloadStatusUpdaterTask Is Nothing Then Return

        Dim worker As Threading.Tasks.Task = downloadStatusUpdaterTask
        Dim cancellation As Threading.CancellationTokenSource = downloadStatusCancellation

        downloadStatusUpdaterTask = Nothing
        downloadStatusCancellation = Nothing

        cancellation.Cancel()
        worker.ContinueWith(Sub(completed) cancellation.Dispose(), Threading.Tasks.TaskScheduler.Default)
    End Sub

    ''' <summary>Gets the file size of a file on a remote HTTP server..</summary>
    ''' <param name="fileDownloadURL">The HTTP Path to a file on a remote server to check the size of.</param>
    ''' <param name="throwExceptionIfError">Normally True. If True this function will throw an exception if an error occurs. If set to False, the function simply returns False if an error occurs; this is a much more simpler way to handle errors.</param>
    ''' <exception cref="Net.WebException">If this function throws a Net.WebException then something failed during the HTTP request.</exception>
    ''' <exception cref="Exception">If this function throws a general Exception, something really went wrong; something that the function normally doesn't handle.</exception>
    ''' <exception cref="HttpProtocolException">This exception is thrown if the server responds with an HTTP Error.</exception>
    ''' <exception cref="SslErrorException">If this function throws an sslErrorException, an error occurred while negotiating an SSL connection.</exception>
    ''' <exception cref="DnsLookupError">If this function throws a dnsLookupError exception it means that the domain name wasn't able to be resolved properly.</exception>
    Public Function GetRemoteFileStats(fileDownloadURL As String, ByRef RemoteFileStats As RemoteFileStats, Optional throwExceptionIfError As Boolean = True) As Boolean
        Dim httpWebRequest As Net.HttpWebRequest = Nothing

        Try
            If urlPreProcessor IsNot Nothing Then fileDownloadURL = urlPreProcessor(fileDownloadURL)
            lastAccessedURL = fileDownloadURL

            httpWebRequest = DirectCast(Net.WebRequest.Create(fileDownloadURL), Net.HttpWebRequest)
            httpWebRequest.Method = "HEAD"

            ConfigureProxy(httpWebRequest)
            AddParametersToWebRequest(httpWebRequest)

            RemoteFileStats = New RemoteFileStats

            Using webResponse As Net.WebResponse = httpWebRequest.GetResponse() ' We now get the web response.
                CaptureSSLInfo(fileDownloadURL, httpWebRequest)

                RemoteFileStats.contentLength = webResponse.ContentLength
                RemoteFileStats.contentType = webResponse.ContentType
                RemoteFileStats.headers = webResponse.Headers

                Return True
            End Using

            Return False
        Catch ex As Threading.ThreadAbortException
            httpWebRequest?.Abort()
            Return False
        Catch ex As Exception
            Using errorResponse As Net.WebResponse = TryCast(ex, Net.WebException)?.Response
                lastException = ex

                If Not throwExceptionIfError Then Return False

                If customErrorHandler IsNot Nothing Then
                    customErrorHandler(ex, Me)
                    ' Since we handled the exception with an injected custom error handler, we can now exit the function with the return of a False value.
                    Return False
                End If

                If TypeOf ex Is Net.WebException Then
                    Dim ex2 As Net.WebException = DirectCast(ex, Net.WebException)

                    If ex2.Status = Net.WebExceptionStatus.ProtocolError Then
                        Throw HandleWebExceptionProtocolError(fileDownloadURL, ex2)
                    ElseIf ex2.Status = Net.WebExceptionStatus.TrustFailure Then
                        lastException = New SslErrorException("There was an error establishing an SSL connection.", ex2)
                        Throw lastException
                    ElseIf ex2.Status = Net.WebExceptionStatus.NameResolutionFailure Then
                        Dim strDomainName As String = Text.RegularExpressions.Regex.Match(lastAccessedURL, "(?:http(?:s){0,1}://){0,1}(.*)/", Text.RegularExpressions.RegexOptions.Singleline).Groups(1).Value
                        lastException = New DnsLookupError($"There was an error while looking up the DNS records for the domain name ""{strDomainName}"".", ex2)
                        Throw lastException
                    End If

                    Throw
                End If

                Throw
            End Using
        End Try
    End Function

    ''' <summary>Downloads a file from a web server while feeding back the status of the download. You can find the percentage of the download in the httpDownloadProgressPercentage variable. This function gives you the programmer more control over how HTTP downloads are done. For instance, if you don't want to write the data directly out to disk until the download is complete, this function gives you that ability whereas the downloadFile() function writes the downloaded data directly to disk bypassing system RAM. This is good for those cases you may be writing the data to an SSD in which you only want to write the data to the SSD until the download is known to be successful.</summary>
    ''' <param name="fileDownloadURL">The HTTP Path to a file on a remote server to download.</param>
    ''' <param name="memStream">A writable MemoryStream that receives the completed download and is rewound to position zero. A new stream is returned if the caller passes Nothing.</param>
    ''' <param name="throwExceptionIfError">Normally True. If True this function will throw an exception if an error occurs. If set to False, the function simply returns False if an error occurs; this is a much more simpler way to handle errors.</param>
    ''' <exception cref="Net.WebException">If this function throws a Net.WebException then something failed during the HTTP request.</exception>
    ''' <exception cref="LocalFileAlreadyExistsException">If this function throws a localFileAlreadyExistsException, the path in the local file system already exists.</exception>
    ''' <exception cref="Exception">If this function throws a general Exception, something really went wrong; something that the function normally doesn't handle.</exception>
    ''' <exception cref="HttpProtocolException">This exception is thrown if the server responds with an HTTP Error.</exception>
    ''' <exception cref="SslErrorException">If this function throws an sslErrorException, an error occurred while negotiating an SSL connection.</exception>
    ''' <exception cref="DnsLookupError">If this function throws a dnsLookupError exception it means that the domain name wasn't able to be resolved properly.</exception>
    Public Function DownloadFile(fileDownloadURL As String, ByRef memStream As MemoryStream, Optional throwExceptionIfError As Boolean = True) As Boolean
        Dim httpWebRequest As Net.HttpWebRequest = Nothing
        currentFileSize = 0
        httpDownloadProgressPercentage = 0

        Dim downloaded As New MemoryStream()
        Try
            If urlPreProcessor IsNot Nothing Then fileDownloadURL = urlPreProcessor(fileDownloadURL)
            lastAccessedURL = fileDownloadURL

            ' We create a new data buffer to hold the stream of data from the web server.
            Dim dataBuffer As Byte() = New Byte(intDownloadBufferSize) {}

            httpWebRequest = DirectCast(Net.WebRequest.Create(fileDownloadURL), Net.HttpWebRequest)

            ConfigureProxy(httpWebRequest)
            AddParametersToWebRequest(httpWebRequest)

            Using webResponse As Net.WebResponse = httpWebRequest.GetResponse() ' We now get the web response.
                CaptureSSLInfo(fileDownloadURL, httpWebRequest)

                ' Gets the size of the remote file on the web server.
                remoteFileSizeInput = webResponse.ContentLength

                Using responseStream As Stream = webResponse.GetResponseStream()

                    Dim lngBytesReadFromInternet As Long = responseStream.Read(dataBuffer, 0, dataBuffer.Length) ' Reads some data from the HTTP stream into our data buffer.

                    ' We keep looping until all of the data has been downloaded.
                    While lngBytesReadFromInternet <> 0
                        ' We calculate the current file size by adding the amount of data that we've so far
                        ' downloaded from the server repeatedly to a variable called "currentFileSize".
                        currentFileSize += lngBytesReadFromInternet

                        downloaded.Write(dataBuffer, 0, CInt(lngBytesReadFromInternet))

                        UpdateDownloadPercentage()
                        DownloadStatusUpdateInvoker()

                        lngBytesReadFromInternet = responseStream.Read(dataBuffer, 0, dataBuffer.Length) ' Reads more data into our data buffer.
                    End While
                End Using
            End Using

            downloaded.Position = 0

            If memStream Is Nothing Then
                memStream = downloaded
                downloaded = Nothing
            Else
                If Not memStream.CanWrite Then Throw New NotSupportedException("The destination stream must be writable.")
                Dim length As Integer = CInt(downloaded.Length)
                If memStream.Capacity < length Then memStream.Capacity = length
                memStream.Position = 0
                memStream.Write(downloaded.GetBuffer(), 0, length)
                memStream.SetLength(length)
                memStream.Position = 0
            End If

            httpDownloadProgressPercentage = 100
            StoreDownloadStatus()
            StopDownloadStatusUpdaterThread()

            Return True
        Catch ex As Threading.ThreadAbortException
            StopDownloadStatusUpdaterThread()
            httpWebRequest?.Abort()
            Return False
        Catch ex As Exception
            Using errorResponse As Net.WebResponse = TryCast(ex, Net.WebException)?.Response
                StopDownloadStatusUpdaterThread()

                lastException = ex

                If Not throwExceptionIfError Then Return False

                If customErrorHandler IsNot Nothing Then
                    customErrorHandler(ex, Me)
                    ' Since we handled the exception with an injected custom error handler, we can now exit the function with the return of a False value.
                    Return False
                End If

                If TypeOf ex Is Net.WebException Then
                    Dim ex2 As Net.WebException = DirectCast(ex, Net.WebException)

                    If ex2.Status = Net.WebExceptionStatus.ProtocolError Then
                        Throw HandleWebExceptionProtocolError(fileDownloadURL, ex2)
                    ElseIf ex2.Status = Net.WebExceptionStatus.TrustFailure Then
                        lastException = New SslErrorException("There was an error establishing an SSL connection.", ex2)
                        Throw lastException
                    ElseIf ex2.Status = Net.WebExceptionStatus.NameResolutionFailure Then
                        Dim strDomainName As String = Text.RegularExpressions.Regex.Match(lastAccessedURL, "(?:http(?:s){0,1}://){0,1}(.*)/", Text.RegularExpressions.RegexOptions.Singleline).Groups(1).Value
                        lastException = New DnsLookupError($"There was an error while looking up the DNS records for the domain name ""{strDomainName}"".", ex2)
                        Throw lastException
                    End If

                    Throw
                End If

                Throw
            End Using
        Finally
            downloaded?.Dispose()
        End Try
    End Function

    ''' <summary>Downloads a file from a web server while feeding back the status of the download. You can find the percentage of the download in the httpDownloadProgressPercentage variable.</summary>
    ''' <param name="fileDownloadURL">The HTTP Path to a file on a remote server to download.</param>
    ''' <param name="localFileName">The path in the local file system to which you are saving the file that's being downloaded.</param>
    ''' <param name="throwExceptionIfLocalFileExists">This tells the function if it should throw an Exception if the local file already exists. If False, an existing file is replaced after the download succeeds.</param>
    ''' <param name="throwExceptionIfError">Normally True. If True this function will throw an exception if an error occurs. If set to False, the function simply returns False if an error occurs; this is a much more simpler way to handle errors.</param>
    ''' <exception cref="Net.WebException">If this function throws a Net.WebException then something failed during the HTTP request.</exception>
    ''' <exception cref="LocalFileAlreadyExistsException">If this function throws a localFileAlreadyExistsException, the path in the local file system already exists.</exception>
    ''' <exception cref="Exception">If this function throws a general Exception, something really went wrong; something that the function normally doesn't handle.</exception>
    ''' <exception cref="HttpProtocolException">This exception is thrown if the server responds with an HTTP Error.</exception>
    ''' <exception cref="SslErrorException">If this function throws an sslErrorException, an error occurred while negotiating an SSL connection.</exception>
    ''' <exception cref="DnsLookupError">If this function throws a dnsLookupError exception it means that the domain name wasn't able to be resolved properly.</exception>
    Public Function DownloadFile(fileDownloadURL As String, localFileName As String, throwExceptionIfLocalFileExists As Boolean, Optional throwExceptionIfError As Boolean = True) As Boolean
        Dim temporaryPath As String = Nothing
        Dim httpWebRequest As Net.HttpWebRequest = Nothing

        currentFileSize = 0
        httpDownloadProgressPercentage = 0

        Try
            Dim destination As String = Path.GetFullPath(localFileName)

            If throwExceptionIfLocalFileExists AndAlso File.Exists(destination) Then
                Throw New LocalFileAlreadyExistsException($"The local file found at ""{localFileName}"" already exists.")
            End If

            Dim stagingPath As String = Path.Combine(Path.GetDirectoryName(destination), Path.GetRandomFileName())

            Using fileWriteStream As New FileStream(stagingPath, FileMode.CreateNew, FileAccess.Write, FileShare.None)
                temporaryPath = stagingPath
                If urlPreProcessor IsNot Nothing Then fileDownloadURL = urlPreProcessor(fileDownloadURL)
                lastAccessedURL = fileDownloadURL

                ' We create a new data buffer to hold the stream of data from the web server.
                Dim dataBuffer As Byte() = New Byte(intDownloadBufferSize) {}

                httpWebRequest = DirectCast(Net.WebRequest.Create(fileDownloadURL), Net.HttpWebRequest)

                ConfigureProxy(httpWebRequest)
                AddParametersToWebRequest(httpWebRequest)

                Using webResponse As Net.WebResponse = httpWebRequest.GetResponse() ' We now get the web response.
                    CaptureSSLInfo(fileDownloadURL, httpWebRequest)

                    ' Gets the size of the remote file on the web server.
                    remoteFileSizeInput = webResponse.ContentLength

                    Using responseStream As Stream = webResponse.GetResponseStream()
                        Dim lngBytesReadFromInternet As Long = responseStream.Read(dataBuffer, 0, dataBuffer.Length) ' Reads some data from the HTTP stream into our data buffer.

                        ' We keep looping until all of the data has been downloaded.
                        While lngBytesReadFromInternet <> 0
                            ' We calculate the current file size by adding the amount of data that we've so far
                            ' downloaded from the server repeatedly to a variable called "currentFileSize".
                            currentFileSize += lngBytesReadFromInternet

                            fileWriteStream.Write(dataBuffer, 0, CType(lngBytesReadFromInternet, Integer)) ' Writes the data directly to disk.

                            UpdateDownloadPercentage()
                            DownloadStatusUpdateInvoker()

                            lngBytesReadFromInternet = responseStream.Read(dataBuffer, 0, dataBuffer.Length) ' Reads more data into our data buffer.
                        End While
                    End Using
                End Using

            End Using

            StopDownloadStatusUpdaterThread()

            If Not throwExceptionIfLocalFileExists AndAlso File.Exists(destination) Then
                File.Replace(temporaryPath, destination, Nothing)
            Else
                File.Move(temporaryPath, destination)
            End If

            temporaryPath = Nothing
            httpDownloadProgressPercentage = 100
            StoreDownloadStatus()
            Return True
        Catch ex As Threading.ThreadAbortException
            StopDownloadStatusUpdaterThread()
            httpWebRequest?.Abort()
            Return False
        Catch ex As Exception
            Using errorResponse As Net.WebResponse = TryCast(ex, Net.WebException)?.Response
                StopDownloadStatusUpdaterThread()

                lastException = ex

                If Not throwExceptionIfError Then Return False

                If customErrorHandler IsNot Nothing Then
                    customErrorHandler(ex, Me)
                    ' Since we handled the exception with an injected custom error handler, we can now exit the function with the return of a False value.
                    Return False
                End If

                If TypeOf ex Is Net.WebException Then
                    Dim ex2 As Net.WebException = DirectCast(ex, Net.WebException)

                    If ex2.Status = Net.WebExceptionStatus.ProtocolError Then
                        Throw HandleWebExceptionProtocolError(fileDownloadURL, ex2)
                    ElseIf ex2.Status = Net.WebExceptionStatus.TrustFailure Then
                        lastException = New SslErrorException("There was an error establishing an SSL connection.", ex2)
                        Throw lastException
                    ElseIf ex2.Status = Net.WebExceptionStatus.NameResolutionFailure Then
                        Dim strDomainName As String = Text.RegularExpressions.Regex.Match(lastAccessedURL, "(?:http(?:s){0,1}://){0,1}(.*)/", Text.RegularExpressions.RegexOptions.Singleline).Groups(1).Value
                        lastException = New DnsLookupError($"There was an error while looking up the DNS records for the domain name ""{strDomainName}"".", ex2)
                        Throw lastException
                    End If

                    Throw
                End If

                Throw
            End Using
        Finally
            If temporaryPath IsNot Nothing Then
                Try
                    File.Delete(temporaryPath)
                Catch ex As IOException
                    Diagnostics.Debug.WriteLine(ex.Message)
                Catch ex As UnauthorizedAccessException
                    Diagnostics.Debug.WriteLine(ex.Message)
                End Try
            End If
        End Try
    End Function

    ''' <summary>Performs an HTTP Request for data from a web server.</summary>
    ''' <param name="url">This is the URL that the program will send to the web server in the HTTP request. Do not include any GET variables in the URL, use the addGETData() function before calling this function.</param>
    ''' <param name="httpResponseText">This is a ByRef variable so declare it before passing it to this function, think of this as a pointer. The HTML/text content that the web server on the other end responds with is put into this variable and passed back in a ByRef function.</param>
    ''' <returns>A Boolean value. If the HTTP operation was successful it returns a TRUE value, if not FALSE.</returns>
    ''' <exception cref="Net.WebException">If this function throws a Net.WebException then something failed during the HTTP request.</exception>
    ''' <exception cref="Exception">If this function throws a general Exception, something really went wrong; something that the function normally doesn't handle.</exception>
    ''' <exception cref="HttpProtocolException">This exception is thrown if the server responds with an HTTP Error.</exception>
    ''' <exception cref="SslErrorException">If this function throws an sslErrorException, an error occurred while negotiating an SSL connection.</exception>
    ''' <exception cref="DnsLookupError">If this function throws a dnsLookupError exception it means that the domain name wasn't able to be resolved properly.</exception>
    ''' <example>httpPostObject.getWebData("http://www.myserver.com/mywebpage", httpResponseText)</example>
    ''' <param name="throwExceptionIfError">Normally True. If True this function will throw an exception if an error occurs. If set to False, the function simply returns False if an error occurs; this is a much more simpler way to handle errors.</param>
    ''' <param name="shortRangeTo">This controls how much data is downloaded from the server.</param>
    ''' <param name="shortRangeFrom">This controls how much data is downloaded from the server.</param>
    Public Function GetWebData(url As String, ByRef httpResponseText As String, shortRangeFrom As Short, shortRangeTo As Short, Optional throwExceptionIfError As Boolean = True) As Boolean
        Dim httpWebRequest As Net.HttpWebRequest = Nothing
        httpResponseHeaders = Nothing
        lastException = Nothing

        Try
            If urlPreProcessor IsNot Nothing Then url = urlPreProcessor(url)
            lastAccessedURL = url

            If getData.Count <> 0 Then url &= $"?{GetGETDataString()}"

            httpWebRequest = DirectCast(Net.WebRequest.Create(url), Net.HttpWebRequest)
            httpWebRequest.AddRange(shortRangeFrom, shortRangeTo)

            ConfigureProxy(httpWebRequest)
            AddParametersToWebRequest(httpWebRequest)
            AddPostDataToWebRequest(httpWebRequest)

            Using httpWebResponse As Net.WebResponse = httpWebRequest.GetResponse()
                CaptureSSLInfo(url, httpWebRequest)

                httpResponseText = ReadResponseText(DirectCast(httpWebResponse, Net.HttpWebResponse))
                httpResponseHeaders = httpWebResponse.Headers
                Return True
            End Using
        Catch ex As Exception
            Using errorResponse As Net.WebResponse = TryCast(ex, Net.WebException)?.Response
                If errorResponse IsNot Nothing Then
                    httpResponseHeaders = errorResponse.Headers
                End If

                If ex.GetType.Equals(GetType(Threading.ThreadAbortException)) Then
                    httpWebRequest?.Abort()
                    Return False
                End If

                lastException = ex
                If Not throwExceptionIfError Then Return False

                If customErrorHandler IsNot Nothing Then
                    customErrorHandler(ex, Me)
                    ' Since we handled the exception with an injected custom error handler, we can now exit the function with the return of a False value.
                    Return False
                End If

                If TypeOf ex Is Net.WebException Then
                    Dim ex2 As Net.WebException = DirectCast(ex, Net.WebException)

                    If ex2.Status = Net.WebExceptionStatus.ProtocolError Then
                        Throw HandleWebExceptionProtocolError(url, ex2)
                    ElseIf ex2.Status = Net.WebExceptionStatus.TrustFailure Then
                        lastException = New SslErrorException("There was an error establishing an SSL connection.", ex2)
                        Throw lastException
                    ElseIf ex2.Status = Net.WebExceptionStatus.NameResolutionFailure Then
                        Dim strDomainName As String = Text.RegularExpressions.Regex.Match(lastAccessedURL, "(?:http(?:s){0,1}://){0,1}(.*)/", Text.RegularExpressions.RegexOptions.Singleline).Groups(1).Value
                        lastException = New DnsLookupError($"There was an error while looking up the DNS records for the domain name ""{strDomainName}"".", ex2)
                        Throw lastException
                    End If

                    Throw
                End If

                Throw
            End Using
        End Try
    End Function

    ''' <summary>Performs an HTTP Request for data from a web server.</summary>
    ''' <param name="url">This is the URL that the program will send to the web server in the HTTP request. Do not include any GET variables in the URL, use the addGETData() function before calling this function.</param>
    ''' <param name="httpResponseText">This is a ByRef variable so declare it before passing it to this function, think of this as a pointer. The HTML/text content that the web server on the other end responds with is put into this variable and passed back in a ByRef function.</param>
    ''' <returns>A Boolean value. If the HTTP operation was successful it returns a TRUE value, if not FALSE.</returns>
    ''' <exception cref="Net.WebException">If this function throws a Net.WebException then something failed during the HTTP request.</exception>
    ''' <exception cref="Exception">If this function throws a general Exception, something really went wrong; something that the function normally doesn't handle.</exception>
    ''' <exception cref="HttpProtocolException">This exception is thrown if the server responds with an HTTP Error.</exception>
    ''' <exception cref="SslErrorException">If this function throws an sslErrorException, an error occurred while negotiating an SSL connection.</exception>
    ''' <exception cref="DnsLookupError">If this function throws a dnsLookupError exception it means that the domain name wasn't able to be resolved properly.</exception>
    ''' <example>httpPostObject.getWebData("http://www.myserver.com/mywebpage", httpResponseText)</example>
    ''' <param name="throwExceptionIfError">Normally True. If True this function will throw an exception if an error occurs. If set to False, the function simply returns False if an error occurs; this is a much more simpler way to handle errors.</param>
    Public Function GetWebData(url As String, ByRef httpResponseText As String, Optional throwExceptionIfError As Boolean = True) As Boolean
        Dim httpWebRequest As Net.HttpWebRequest = Nothing

        Try
            If urlPreProcessor IsNot Nothing Then url = urlPreProcessor(url)
            lastAccessedURL = url

            If getData.Count <> 0 Then url &= $"?{GetGETDataString()}"

            httpWebRequest = DirectCast(Net.WebRequest.Create(url), Net.HttpWebRequest)

            ConfigureProxy(httpWebRequest)
            AddParametersToWebRequest(httpWebRequest)
            AddPostDataToWebRequest(httpWebRequest)

            Using httpWebResponse As Net.WebResponse = httpWebRequest.GetResponse()
                CaptureSSLInfo(url, httpWebRequest)

                httpResponseText = ReadResponseText(DirectCast(httpWebResponse, Net.HttpWebResponse))
                httpResponseHeaders = httpWebResponse.Headers
                Return True
            End Using
        Catch ex As Exception
            Using errorResponse As Net.WebResponse = TryCast(ex, Net.WebException)?.Response
                If ex.GetType.Equals(GetType(Threading.ThreadAbortException)) Then
                    httpWebRequest?.Abort()
                    Return False
                End If

                lastException = ex
                If Not throwExceptionIfError Then Return False

                If customErrorHandler IsNot Nothing Then
                    customErrorHandler(ex, Me)
                    ' Since we handled the exception with an injected custom error handler, we can now exit the function with the return of a False value.
                    Return False
                End If

                If TypeOf ex Is Net.WebException Then
                    Dim ex2 As Net.WebException = DirectCast(ex, Net.WebException)

                    If ex2.Status = Net.WebExceptionStatus.ProtocolError Then
                        Throw HandleWebExceptionProtocolError(url, ex2)
                    ElseIf ex2.Status = Net.WebExceptionStatus.TrustFailure Then
                        lastException = New SslErrorException("There was an error establishing an SSL connection.", ex2)
                        Throw lastException
                    ElseIf ex2.Status = Net.WebExceptionStatus.NameResolutionFailure Then
                        Dim strDomainName As String = Text.RegularExpressions.Regex.Match(lastAccessedURL, "(?:http(?:s){0,1}://){0,1}(.*)/", Text.RegularExpressions.RegexOptions.Singleline).Groups(1).Value
                        lastException = New DnsLookupError($"There was an error while looking up the DNS records for the domain name ""{strDomainName}"".", ex2)
                        Throw lastException
                    End If

                    Throw
                End If

                Throw
            End Using
        End Try
    End Function

    ''' <summary>Sends data to a URL of your choosing.</summary>
    ''' <param name="url">This is the URL that the program will send to the web server in the HTTP request. Do not include any GET variables in the URL, use the addGETData() function before calling this function.</param>
    ''' <param name="httpResponseText">This is a ByRef variable so declare it before passing it to this function, think of this as a pointer. The HTML/text content that the web server on the other end responds with is put into this variable and passed back in a ByRef function.</param>
    ''' <returns>A Boolean value. If the HTTP operation was successful it returns a TRUE value, if not FALSE.</returns>
    ''' <exception cref="Net.WebException">If this function throws a Net.WebException then something failed during the HTTP request.</exception>
    ''' <exception cref="DataMissingException">If this function throws an postDataMissingException, the Class has nothing to upload so why continue?</exception>
    ''' <exception cref="Exception">If this function throws a general Exception, something really went wrong; something that the function normally doesn't handle.</exception>
    ''' <exception cref="HttpProtocolException">This exception is thrown if the server responds with an HTTP Error.</exception>
    ''' <exception cref="SslErrorException">If this function throws an sslErrorException, an error occurred while negotiating an SSL connection.</exception>
    ''' <exception cref="DnsLookupError">If this function throws a dnsLookupError exception it means that the domain name wasn't able to be resolved properly.</exception>
    ''' <example>httpPostObject.uploadData("http://www.myserver.com/myscript", httpResponseText)</example>
    ''' <param name="throwExceptionIfError">Normally True. If True this function will throw an exception if an error occurs. If set to False, the function simply returns False if an error occurs; this is a much more simpler way to handle errors.</param>
    Public Function UploadData(url As String, ByRef httpResponseText As String, Optional throwExceptionIfError As Boolean = False) As Boolean
        Dim httpWebRequest As Net.HttpWebRequest = Nothing

        Try
            If urlPreProcessor IsNot Nothing Then url = urlPreProcessor(url)
            lastAccessedURL = url

            If postData.Count = 0 Then
                lastException = New DataMissingException("Your HTTP Request contains no POST data. Please add some data to POST before calling this function.")
                Throw lastException
            End If
            If getData.Count <> 0 Then url &= $"?{GetGETDataString()}"

            Dim boundary As String = $"---------------------------{Now.Ticks:x}"
            Dim boundaryBytes As Byte() = Text.Encoding.ASCII.GetBytes($"{Convert.ToString($"{strCRLF}--")}{boundary}{strCRLF}")

            httpWebRequest = DirectCast(Net.WebRequest.Create(url), Net.HttpWebRequest)

            ConfigureProxy(httpWebRequest)
            AddParametersToWebRequest(httpWebRequest)

            httpWebRequest.KeepAlive = True
            httpWebRequest.ContentType = $"multipart/form-data; boundary={boundary}"
            httpWebRequest.Method = "POST"

            If postData.Count <> 0 Then
                Using httpRequestWriter As Stream = httpWebRequest.GetRequestStream()
                    Dim header As String, formFileObjectInstance As FormFile
                    Dim bytes As Byte(), data As String

                    For Each entry As KeyValuePair(Of String, Object) In postData
                        Dim fieldName As String = QuoteMultipartParameter(entry.Key)
                        httpRequestWriter.Write(boundaryBytes, 0, boundaryBytes.Length)

                        If TypeOf entry.Value Is FormFile Then
                            formFileObjectInstance = DirectCast(entry.Value, FormFile)

                            Dim fileName As String = QuoteMultipartParameter(formFileObjectInstance.RemoteFileName)
                            Dim contentType As String = New Net.Mime.ContentType(formFileObjectInstance.ContentType).ToString()

                            header = $"Content-Disposition: form-data; name={fieldName}; filename={fileName}{vbCrLf}"
                            header &= $"Content-Type: {contentType}{vbCrLf}{vbCrLf}"

                            bytes = Text.Encoding.UTF8.GetBytes(header)
                            httpRequestWriter.Write(bytes, 0, bytes.Length)

                            Using fileStream = New FileStream(formFileObjectInstance.LocalFilePath, FileMode.Open, FileAccess.Read, FileShare.Read)
                                fileStream.CopyTo(httpRequestWriter)
                            End Using
                        Else
                            data = $"Content-Disposition: form-data; name={fieldName}{vbCrLf}{vbCrLf}{entry.Value}"
                            bytes = Text.Encoding.UTF8.GetBytes(data)
                            httpRequestWriter.Write(bytes, 0, bytes.Length)
                        End If
                    Next

                    Dim trailer As Byte() = Text.Encoding.ASCII.GetBytes($"{vbCrLf}--{boundary}--{vbCrLf}")
                    httpRequestWriter.Write(trailer, 0, trailer.Length)
                End Using
            End If

            Using httpWebResponse As Net.WebResponse = httpWebRequest.GetResponse()
                CaptureSSLInfo(url, httpWebRequest)

                httpResponseText = ReadResponseText(DirectCast(httpWebResponse, Net.HttpWebResponse))
                httpResponseHeaders = httpWebResponse.Headers
                Return True
            End Using
        Catch ex As Exception
            Using errorResponse As Net.WebResponse = TryCast(ex, Net.WebException)?.Response
                If ex.GetType.Equals(GetType(Threading.ThreadAbortException)) Then
                    httpWebRequest?.Abort()
                End If

                lastException = ex
                If Not throwExceptionIfError Then Return False

                If customErrorHandler IsNot Nothing Then
                    customErrorHandler(ex, Me)
                    ' Since we handled the exception with an injected custom error handler, we can now exit the function with the return of a False value.
                    Return False
                End If

                If TypeOf ex Is Net.WebException Then
                    Dim ex2 As Net.WebException = DirectCast(ex, Net.WebException)

                    If ex2.Status = Net.WebExceptionStatus.ProtocolError Then
                        Throw HandleWebExceptionProtocolError(url, ex2)
                    ElseIf ex2.Status = Net.WebExceptionStatus.TrustFailure Then
                        lastException = New SslErrorException("There was an error establishing an SSL connection.", ex2)
                        Throw lastException
                    ElseIf ex2.Status = Net.WebExceptionStatus.NameResolutionFailure Then
                        Dim strDomainName As String = Text.RegularExpressions.Regex.Match(lastAccessedURL, "(?:http(?:s){0,1}://){0,1}(.*)/", Text.RegularExpressions.RegexOptions.Singleline).Groups(1).Value
                        lastException = New DnsLookupError($"There was an error while looking up the DNS records for the domain name ""{strDomainName}"".", ex2)
                        Throw lastException
                    End If

                    Throw
                End If

                Throw
            End Using
        End Try
    End Function

    Private Shared Function QuoteMultipartParameter(value As String) As String
        For Each character As Char In value
            If Char.IsControl(character) Then
                Throw New ArgumentException("Multipart parameter names and filenames cannot contain control characters.", NameOf(value))
            End If
        Next

        Return ChrW(34) & value.Replace(ChrW(92).ToString(), New String(ChrW(92), 2)).Replace(ChrW(34).ToString(), ChrW(92) & ChrW(34)) & ChrW(34)
    End Function

    Private Sub CaptureSSLInfo(url As String, ByRef httpWebRequest As Net.HttpWebRequest)
        If httpWebRequest.ServicePoint.Certificate Is Nothing Then
            sslCertificate = Nothing
        Else
            sslCertificate = If(url.StartsWith("https://", StringComparison.OrdinalIgnoreCase), New X509Certificates.X509Certificate2(httpWebRequest.ServicePoint.Certificate), Nothing)
        End If
    End Sub

    Private Sub AddPostDataToWebRequest(ByRef httpWebRequest As Net.HttpWebRequest)
        If postData.Count = 0 Then
            httpWebRequest.Method = "GET"
        Else
            httpWebRequest.Method = "POST"
            Dim payload As Byte() = Text.Encoding.UTF8.GetBytes(GetPOSTDataString())
            httpWebRequest.ContentType = "application/x-www-form-urlencoded"
            httpWebRequest.ContentLength = payload.Length

            Using requestStream As Stream = httpWebRequest.GetRequestStream()
                requestStream.Write(payload, 0, payload.Length)
            End Using
        End If
    End Sub

    Private Sub AddParametersToWebRequest(ByRef httpWebRequest As Net.HttpWebRequest)
        If Not String.IsNullOrWhiteSpace(strUserAgentString) Then httpWebRequest.UserAgent = strUserAgentString
        If httpCookies.Count <> 0 Then GetCookies(httpWebRequest)
        If additionalHTTPHeaders.Count <> 0 Then GetHeaders(httpWebRequest)

        If credentials IsNot Nothing Then
            Dim credentialBytes As Byte() = Text.Encoding.Default.GetBytes($"{credentials.StrUser}:{credentials.StrPasswordInput}")
            httpWebRequest.Headers(Net.HttpRequestHeader.Authorization) = $"Basic {Convert.ToBase64String(credentialBytes)}"
        End If

        If boolUseHTTPCompression Then
            httpWebRequest.AutomaticDecompression = Net.DecompressionMethods.GZip Or Net.DecompressionMethods.Deflate
        End If

        httpWebRequest.Timeout = httpTimeOut
        httpWebRequest.KeepAlive = True
    End Sub

    Private Sub GetCookies(ByRef httpWebRequest As Net.HttpWebRequest)
        Dim cookieContainer As New Net.CookieContainer
        For Each entry As KeyValuePair(Of String, CookieDetails) In httpCookies
            cookieContainer.Add(New Net.Cookie(entry.Key, entry.Value.CookieData, entry.Value.cookiePath, entry.Value.cookieDomain))
        Next
        httpWebRequest.CookieContainer = cookieContainer
    End Sub

    Private Sub GetHeaders(ByRef httpWebRequest As Net.HttpWebRequest)
        For Each entry As KeyValuePair(Of String, String) In additionalHTTPHeaders
            Select Case entry.Key.ToUpperInvariant()
                Case "ACCEPT"
                    httpWebRequest.Accept = entry.Value
                Case "CONTENT-TYPE"
                    httpWebRequest.ContentType = entry.Value
                Case "HOST"
                    httpWebRequest.Host = entry.Value
                Case "REFERER"
                    httpWebRequest.Referer = entry.Value
                Case "USER-AGENT"
                    httpWebRequest.UserAgent = entry.Value
                Case "IF-MODIFIED-SINCE"
                    httpWebRequest.IfModifiedSince = DateTime.Parse(entry.Value, Globalization.CultureInfo.InvariantCulture)
                Case "DATE"
                    httpWebRequest.Date = DateTime.Parse(entry.Value, Globalization.CultureInfo.InvariantCulture)
                Case Else
                    If Net.WebHeaderCollection.IsRestricted(entry.Key) Then
                        Throw New ArgumentException($"The header '{entry.Key}' is controlled by the request.")
                    End If

                    httpWebRequest.Headers(entry.Key) = entry.Value
            End Select
        Next
    End Sub

    Private Sub ConfigureProxy(ByRef httpWebRequest As Net.HttpWebRequest)
        If Not boolUseProxy Then
            httpWebRequest.Proxy = Nothing
        ElseIf boolUseSystemProxy Then
            httpWebRequest.Proxy = Net.WebRequest.GetSystemWebProxy()
        Else
            httpWebRequest.Proxy = customProxy
        End If
    End Sub

    Private Shared Function ReadResponseText(response As Net.HttpWebResponse) As String
        Dim encoding As Text.Encoding = Text.Encoding.UTF8
        Dim contentType As String = response.ContentType

        If Not String.IsNullOrWhiteSpace(contentType) Then
            Try
                Dim mediaType As New Net.Mime.ContentType(contentType)
                If Not String.IsNullOrWhiteSpace(mediaType.CharSet) Then
                    encoding = Text.Encoding.GetEncoding(mediaType.CharSet)
                End If
            Catch ex As FormatException
                ' Use UTF-8 when the server sends a malformed content type.
            Catch ex As ArgumentException
                ' Use UTF-8 when the server names an unsupported charset.
            End Try
        End If

        Using reader As New StreamReader(response.GetResponseStream(), encoding, True)
            Return reader.ReadToEnd()
        End Using
    End Function

    Private Function GetPOSTDataString() As String
        Dim postDataString As String = ""

        For Each entry As KeyValuePair(Of String, Object) In postData
            If TypeOf entry.Value IsNot FormFile Then
                postDataString &= $"{Web.HttpUtility.UrlEncode(entry.Key)}={Web.HttpUtility.UrlEncode(CStr(entry.Value))}&"
            End If
        Next

        If postDataString.EndsWith("&"c) Then postDataString = postDataString.Substring(0, postDataString.Length - 1)

        Return postDataString
    End Function

    Private Function GetGETDataString() As String
        Dim getDataString As String = ""

        For Each entry As KeyValuePair(Of String, String) In getData
            getDataString &= $"{Web.HttpUtility.UrlEncode(entry.Key)}={Web.HttpUtility.UrlEncode(entry.Value)}&"
        Next

        If getDataString.EndsWith("&"c) Then getDataString = getDataString.Substring(0, getDataString.Length - 1)

        Return getDataString
    End Function

    Private Function HandleWebExceptionProtocolError(url As String, ex As Net.WebException) As HttpProtocolException
        Dim httpErrorResponse As Net.HttpWebResponse = TryCast(ex.Response, Net.HttpWebResponse)

        If httpErrorResponse IsNot Nothing Then
            If httpErrorResponse.StatusCode = Net.HttpStatusCode.InternalServerError Then
                lastException = New HttpProtocolException($"HTTP Protocol Error (Server 500 Error) while accessing {url}", ex) With {.HttpStatusCode = httpErrorResponse.StatusCode}
            ElseIf httpErrorResponse.StatusCode = Net.HttpStatusCode.NotFound Then
                lastException = New HttpProtocolException($"HTTP Protocol Error (404 File Not Found) while accessing {url}", ex) With {.HttpStatusCode = httpErrorResponse.StatusCode}
            ElseIf httpErrorResponse.StatusCode = Net.HttpStatusCode.Unauthorized Then
                lastException = New HttpProtocolException($"HTTP Protocol Error (401 Unauthorized) while accessing {url}", ex) With {.HttpStatusCode = httpErrorResponse.StatusCode}
            ElseIf httpErrorResponse.StatusCode = Net.HttpStatusCode.ServiceUnavailable Then
                lastException = New HttpProtocolException($"HTTP Protocol Error (503 Service Unavailable) while accessing {url}", ex) With {.HttpStatusCode = httpErrorResponse.StatusCode}
            ElseIf httpErrorResponse.StatusCode = Net.HttpStatusCode.Forbidden Then
                lastException = New HttpProtocolException($"HTTP Protocol Error (403 Forbidden) while accessing {url}", ex) With {.HttpStatusCode = httpErrorResponse.StatusCode}
            Else
                lastException = New HttpProtocolException($"HTTP Protocol Error while accessing {url}", ex) With {.HttpStatusCode = httpErrorResponse.StatusCode}
            End If
        Else
            lastException = New HttpProtocolException($"HTTP Protocol Error while accessing {url}", ex)
        End If

        Return CType(lastException, HttpProtocolException)
    End Function

    Public Shared Function FileSizeToHumanReadableFormat(size As Long, Optional roundToNearestWholeNumber As Boolean = False) As String
        Dim result As String
        Dim shortRoundNumber As Short = CType(If(roundToNearestWholeNumber, 0, 2), Short)

        If size <= (2 ^ 10) Then
            result = $"{size} Bytes"
        ElseIf size > (2 ^ 10) And size <= (2 ^ 20) Then
            result = $"{Math.Round(size / (2 ^ 10), shortRoundNumber)} KBs"
        ElseIf size > (2 ^ 20) And size <= (2 ^ 30) Then
            result = $"{Math.Round(size / (2 ^ 20), shortRoundNumber)} MBs"
        ElseIf size > (2 ^ 30) And size <= (2 ^ 40) Then
            result = $"{Math.Round(size / (2 ^ 30), shortRoundNumber)} GBs"
        ElseIf size > (2 ^ 40) And size <= (2 ^ 50) Then
            result = $"{Math.Round(size / (2 ^ 40), shortRoundNumber)} TBs"
        ElseIf size > (2 ^ 50) And size <= (2 ^ 60) Then
            result = $"{Math.Round(size / (2 ^ 60), shortRoundNumber)} PBs"
        Else
            result = "(None)"
        End If

        Return result
    End Function
End Class