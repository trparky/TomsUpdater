Imports System.IO
Imports System.Security.Principal
Imports System.Text.RegularExpressions
Imports System.Web.Security

Module Module1
    Private Const strVersionString As String = "1.76.18"
    Private Const strMessageBoxTitleText As String = "Tom's Updater"
    Private Const strBaseURL As String = "https://www.toms-world.org/download/"
    Private Const byteRoundFileSizes As Short = 2
    Public strEXEPath As String = Process.GetCurrentProcess.MainModule.FileName
    Private Const strBackupFileExtension As String = ".tomsupdaterbak"
    Private newlyCreatedFiles As New List(Of String)
    Private backupFiles As New List(Of String)

    Private Sub DeleteDotNetBinariesSub(strCurrentLocation As String, strFileName As String)
        Dim strFileToDelete As String = IO.Path.Combine(strCurrentLocation, strFileName)
        If IO.File.Exists(strFileToDelete) Then IO.File.Delete(strFileToDelete)
    End Sub

    Private Sub DeleteDotNetBinaries(strCurrentLocation As String)
        ColoredConsoleLineWriter("INFO:")
        Console.Write(" Cleaning up .NET binaries...")

        DeleteDotNetBinariesSub(strCurrentLocation, "Accessibility.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "clretwrc.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "clrgc.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "clrgcexp.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "clrjit.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "coreclr.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "hostfxr.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "hostpolicy.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "Microsoft.CSharp.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "Microsoft.DiaSymReader.Native.amd64.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "Microsoft.VisualBasic.Core.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "Microsoft.VisualBasic.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "Microsoft.VisualBasic.Forms.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "Microsoft.Win32.Primitives.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "Microsoft.Win32.Registry.AccessControl.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "Microsoft.Win32.Registry.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "Microsoft.Win32.SystemEvents.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "mscordaccore_amd64_amd64_10.0.1626.57010.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "mscordaccore.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "mscordbi.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "mscorlib.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "mscorrc.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "msquic.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "netstandard.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.AppContext.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Buffers.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.CodeDom.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Collections.Concurrent.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Collections.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Collections.Immutable.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Collections.NonGeneric.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Collections.Specialized.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.ComponentModel.Annotations.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.ComponentModel.DataAnnotations.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.ComponentModel.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.ComponentModel.EventBasedAsync.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.ComponentModel.Primitives.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.ComponentModel.TypeConverter.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Configuration.ConfigurationManager.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Configuration.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Console.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Core.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Data.Common.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Data.DataSetExtensions.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Data.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Design.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Diagnostics.Contracts.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Diagnostics.Debug.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Diagnostics.DiagnosticSource.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Diagnostics.EventLog.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Diagnostics.EventLog.Messages.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Diagnostics.FileVersionInfo.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Diagnostics.PerformanceCounter.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Diagnostics.Process.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Diagnostics.StackTrace.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Diagnostics.TextWriterTraceListener.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Diagnostics.Tools.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Diagnostics.TraceSource.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Diagnostics.Tracing.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.DirectoryServices.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Drawing.Common.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Drawing.Design.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Drawing.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Drawing.Primitives.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Dynamic.Runtime.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Formats.Asn1.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Formats.Nrbf.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Formats.Tar.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Globalization.Calendars.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Globalization.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Globalization.Extensions.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.IO.Compression.Brotli.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.IO.Compression.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.IO.Compression.FileSystem.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.IO.Compression.Native.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.IO.Compression.ZipFile.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.IO.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.IO.FileSystem.AccessControl.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.IO.FileSystem.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.IO.FileSystem.DriveInfo.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.IO.FileSystem.Primitives.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.IO.FileSystem.Watcher.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.IO.IsolatedStorage.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.IO.MemoryMappedFiles.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.IO.Packaging.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.IO.Pipelines.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.IO.Pipes.AccessControl.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.IO.Pipes.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.IO.UnmanagedMemoryStream.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Linq.AsyncEnumerable.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Linq.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Linq.Expressions.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Linq.Parallel.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Linq.Queryable.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Memory.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Net.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Net.Http.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Net.Http.Json.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Net.HttpListener.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Net.Mail.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Net.NameResolution.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Net.NetworkInformation.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Net.Ping.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Net.Primitives.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Net.Quic.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Net.Requests.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Net.Security.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Net.ServerSentEvents.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Net.ServicePoint.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Net.Sockets.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Net.WebClient.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Net.WebHeaderCollection.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Net.WebProxy.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Net.WebSockets.Client.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Net.WebSockets.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Numerics.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Numerics.Vectors.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.ObjectModel.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Private.CoreLib.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Private.DataContractSerialization.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Private.Uri.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Private.Windows.Core.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Private.Windows.GdiPlus.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Private.Xml.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Private.Xml.Linq.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Reflection.DispatchProxy.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Reflection.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Reflection.Emit.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Reflection.Emit.ILGeneration.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Reflection.Emit.Lightweight.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Reflection.Extensions.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Reflection.Metadata.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Reflection.Primitives.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Reflection.TypeExtensions.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Resources.Extensions.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Resources.Reader.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Resources.ResourceManager.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Resources.Writer.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Runtime.CompilerServices.Unsafe.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Runtime.CompilerServices.VisualC.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Runtime.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Runtime.Extensions.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Runtime.Handles.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Runtime.InteropServices.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Runtime.InteropServices.JavaScript.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Runtime.InteropServices.RuntimeInformation.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Runtime.Intrinsics.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Runtime.Loader.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Runtime.Numerics.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Runtime.Serialization.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Runtime.Serialization.Formatters.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Runtime.Serialization.Json.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Runtime.Serialization.Primitives.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Runtime.Serialization.Xml.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Security.AccessControl.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Security.Claims.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Security.Cryptography.Algorithms.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Security.Cryptography.Cng.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Security.Cryptography.Csp.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Security.Cryptography.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Security.Cryptography.Encoding.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Security.Cryptography.OpenSsl.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Security.Cryptography.Pkcs.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Security.Cryptography.Primitives.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Security.Cryptography.ProtectedData.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Security.Cryptography.X509Certificates.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Security.Cryptography.Xml.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Security.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Security.Permissions.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Security.Principal.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Security.Principal.Windows.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Security.SecureString.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.ServiceModel.Web.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.ServiceProcess.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Text.Encoding.CodePages.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Text.Encoding.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Text.Encoding.Extensions.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Text.Encodings.Web.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Text.Json.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Text.RegularExpressions.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Threading.AccessControl.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Threading.Channels.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Threading.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Threading.Overlapped.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Threading.Tasks.Dataflow.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Threading.Tasks.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Threading.Tasks.Extensions.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Threading.Tasks.Parallel.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Threading.Thread.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Threading.ThreadPool.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Threading.Timer.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Transactions.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Transactions.Local.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.ValueTuple.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Web.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Web.HttpUtility.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Windows.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Windows.Extensions.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Windows.Forms.Design.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Windows.Forms.Design.Editors.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Windows.Forms.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Windows.Forms.Primitives.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Xml.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Xml.Linq.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Xml.ReaderWriter.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Xml.Serialization.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Xml.XDocument.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Xml.XmlDocument.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Xml.XmlSerializer.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Xml.XPath.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "System.Xml.XPath.XDocument.dll")
        DeleteDotNetBinariesSub(strCurrentLocation, "WindowsBase.dll")

        For Each strFile As String In IO.Directory.EnumerateFiles(strCurrentLocation, "mscordaccore_amd64_amd64_*.dll", IO.SearchOption.TopDirectoryOnly)
            IO.File.Delete(strFile)
        Next

        Console.WriteLine(" Done.")
    End Sub

    Private Sub RunNGEN(extractedFiles As Specialized.StringCollection)
        For Each strFileName As String In extractedFiles
            ColoredConsoleLineWriter("INFO:")
            Console.Write($" Installing new .NET Cached Compiled Assembly for {strFileName}...")

            Dim psi As New ProcessStartInfo With {
                .UseShellExecute = True,
                .FileName = Path.Combine(Runtime.InteropServices.RuntimeEnvironment.GetRuntimeDirectory(), "ngen.exe"),
                .Arguments = $"install ""{strFileName}""",
                .WindowStyle = ProcessWindowStyle.Hidden
            }

            Dim proc As Process = Process.Start(psi)
            proc.WaitForExit()

            Console.WriteLine(" Done.")
        Next
    End Sub

    ' This function writes a string to the console in a specified color. The default color is green.
    Private Sub ColoredConsoleLineWriter(strStringToWriteToTheConsole As String, Optional color As ConsoleColor = ConsoleColor.Green)
        Console.ForegroundColor = color
        Console.Write(strStringToWriteToTheConsole)
        Console.ResetColor()
    End Sub

    ' This function gets the SHA512 hash of a file at the specified path. If the file doesn't exist then we return an empty string.
    Private Function GetFileHash(strFilePath As String) As String
        If File.Exists(strFilePath) Then
            ' This opens the file at the specified path and gets the SHA512 hash of the file. We use a
            ' Using block to ensure that the file is closed after we're done with it.
            Using fileStream As FileStream = File.OpenRead(strFilePath)
                Return GetFileHash(fileStream) ' This calls the GetFileHash function that takes a Stream as a parameter to get the SHA512 hash of the file.
            End Using
        Else
            Return String.Empty ' Return an empty string if the file doesn't exist.
        End If
    End Function

    ' This function gets the SHA512 hash of a file from a stream. We use this function to get
    ' the hash of the file in the ZIP file and compare it to the hash of the local file.
    Private Function GetFileHash(fileStream As Stream) As String
        Using sha512Engine As New Security.Cryptography.SHA512CryptoServiceProvider()
            Dim hashBytes As Byte() = sha512Engine.ComputeHash(fileStream)
            Return BitConverter.ToString(hashBytes).ToLower().Replace("-", "")
        End Using
    End Function

    ' This function parses the command line arguments passed to the program and returns a dictionary of key-value pairs.
    ' The keys are the argument names and the values are the argument values. If an argument is a boolean flag
    ' (i.e., it doesn't have a value), then the value is set to True.
    Private Function ParseArguments(args As ObjectModel.ReadOnlyCollection(Of String)) As Dictionary(Of String, Object)
        ' This dictionary will hold the parsed arguments. We use StringComparer.OrdinalIgnoreCase to make the keys case-insensitive.
        Dim parsedArguments As New Dictionary(Of String, Object)(StringComparer.OrdinalIgnoreCase)
        Dim strValue As String

        ' This loops through each argument passed to the program and parses it into a key-value pair.
        ' If the argument is a boolean flag, then the value is set to True.
        For Each strArgument As String In args
            ' This checks to see if the argument starts with "--". If it does then we parse it into a key-value pair.
            If strArgument.StartsWith("--") Then
                ' This splits the argument into a key and a value. If the argument doesn't have a value, then the value is set to True.
                Dim splitArg As String() = strArgument.Substring(2).Split(New Char() {"="c}, 2)
                Dim key As String = splitArg(0)

                If splitArg.Length = 2 Then
                    ' Argument with a value
                    strValue = splitArg(1)
                    parsedArguments(key) = strValue
                Else
                    ' Boolean flag
                    parsedArguments(key) = True
                End If
            Else
                ' This tells the user that the argument format is unrecognized and we skip it.
                Console.WriteLine($"Unrecognized argument format: {strArgument}")
            End If
        Next

        Return parsedArguments
    End Function

    Sub Main()
        Dim strProgramTitleString As String = $"== {strMessageBoxTitleText} version {strVersionString} =="

        Console.ForegroundColor = ConsoleColor.Green
        Console.WriteLine(New String("=", strProgramTitleString.Length))
        Console.WriteLine(strProgramTitleString)
        Console.WriteLine(New String("=", strProgramTitleString.Length))
        Console.ResetColor()

        Dim ConsoleApplicationBase As New ApplicationServices.ConsoleApplicationBase
        Dim strProgramCode As String
        Dim strProgramEXE, strZIPFile As String
        Dim strCurrentLocation As String = AppDomain.CurrentDomain.BaseDirectory
        Dim extractedFiles As New Specialized.StringCollection
        Dim parsedArguments As Dictionary(Of String, Object) = ParseArguments(ConsoleApplicationBase.CommandLineArgs)
        Dim boolIsNGENCompatible As Boolean = True
        Dim boolRunDeleteDotNetBinaries As Boolean = False
        Dim boolDeleteCrashReporterDLL As Boolean = False
        Dim boolDeleteCreateDumpEXE As Boolean = False

        Dim strZIPFileURL, programZipFileSHA256URL As String

        If parsedArguments.Count > 0 AndAlso parsedArguments.ContainsKey("programcode") Then
            strProgramCode = parsedArguments("programcode")

            If Not String.IsNullOrWhiteSpace(strProgramCode) Then
                strProgramCode = strProgramCode.Trim

                If strProgramCode.Equals("hasher", StringComparison.OrdinalIgnoreCase) Then
                    boolRunDeleteDotNetBinaries = True
                    boolIsNGENCompatible = False
                    boolDeleteCrashReporterDLL = True
                    boolDeleteCreateDumpEXE = True

                    strZIPFile = "Hasher.zip"
                    strProgramEXE = "Hasher.exe"

                    strZIPFileURL = "https://github.com/trparky/Hasher/releases/latest/download/Hasher.zip"
                    programZipFileSHA256URL = $"{strZIPFileURL}.sha2"

                    ColoredConsoleLineWriter("INFO:")
                    Console.WriteLine(" Updating Hasher.")
                ElseIf strProgramCode.Equals("simpleqr", StringComparison.OrdinalIgnoreCase) Then
                    boolRunDeleteDotNetBinaries = True
                    boolIsNGENCompatible = False
                    boolDeleteCreateDumpEXE = True

                    strZIPFile = "SimpleQR.zip"
                    strProgramEXE = "SimpleQR.exe"

                    strZIPFileURL = "https://github.com/trparky/SimpleQR/releases/latest/download/SimpleQR.zip"
                    programZipFileSHA256URL = $"{strZIPFileURL}.sha2"

                    ColoredConsoleLineWriter("INFO:")
                    Console.WriteLine(" Updating SimpleQR.")
                ElseIf strProgramCode.Equals("startprogramewithnouac", StringComparison.OrdinalIgnoreCase) Then
                    boolRunDeleteDotNetBinaries = True
                    boolIsNGENCompatible = False
                    boolDeleteCreateDumpEXE = True

                    strZIPFile = "Start.Program.at.Startup.without.UAC.Prompt.zip"
                    strProgramEXE = "Start Program at Startup without UAC Prompt.exe"

                    strZIPFileURL = "https://github.com/trparky/Start-Program-at-Startup-without-UAC-Prompt/releases/latest/download/Start.Program.at.Startup.without.UAC.Prompt.zip"
                    programZipFileSHA256URL = $"{strZIPFileURL}.sha2"

                    ColoredConsoleLineWriter("INFO:")
                    Console.WriteLine(" Updating Start Program at Startup without UAC Prompt.")
                ElseIf strProgramCode.Equals("dnsoverhttps", StringComparison.OrdinalIgnoreCase) Then
                    strZIPFile = "DNS Over HTTPS Well Known Servers.zip"
                    strProgramEXE = "DNS Over HTTPS Well Known Servers.exe"

                    strZIPFileURL = $"{strBaseURL}{strZIPFile}"
                    programZipFileSHA256URL = $"{strZIPFileURL}.sha2"

                    ColoredConsoleLineWriter("INFO:")
                    Console.WriteLine(" Updating DNS Over HTTPS Well Known Servers.")
                ElseIf strProgramCode.Equals("freesyslog", StringComparison.OrdinalIgnoreCase) Then
                    boolRunDeleteDotNetBinaries = True
                    boolIsNGENCompatible = False
                    boolDeleteCrashReporterDLL = True
                    boolDeleteCreateDumpEXE = True

                    strZIPFile = "Free.SysLog.zip"
                    strProgramEXE = "Free SysLog.exe"

                    strZIPFileURL = "https://github.com/trparky/Free-SysLog/releases/latest/download/Free.SysLog.zip"
                    programZipFileSHA256URL = $"{strZIPFileURL}.sha2"

                    ColoredConsoleLineWriter("INFO:")
                    Console.WriteLine(" Updating Free SysLog.")
                ElseIf strProgramCode.Equals("scheduledtaskscanner", StringComparison.OrdinalIgnoreCase) Then
                    strZIPFile = "Scheduled Task Scanner.zip"
                    strProgramEXE = "Scheduled Task Scanner.exe"

                    strZIPFileURL = $"{strBaseURL}{strZIPFile}"
                    programZipFileSHA256URL = $"{strZIPFileURL}.sha2"

                    ColoredConsoleLineWriter("INFO:")
                    Console.WriteLine(" Scheduled Task Scanner.")
                Else
                    ColoredConsoleLineWriter("ERROR:", ConsoleColor.Red)
                    Console.WriteLine(" Invalid program code.")
                    Exit Sub
                End If
            Else
                ColoredConsoleLineWriter("ERROR:", ConsoleColor.Red)
                Console.WriteLine(" Invalid program code.")
                Exit Sub
            End If

            ColoredConsoleLineWriter("INFO:")
            Console.Write($" Checking to see if we can write to the current location ({strCurrentLocation.TrimEnd("\")})...")

            If Not CanIWriteThere(strCurrentLocation) Then
                Console.ForegroundColor = ConsoleColor.Red
                Console.WriteLine(" No. Restarting with admin privileges.")
                Console.ResetColor()

                Dim startInfo As New ProcessStartInfo With {
                    .FileName = "updater.exe",
                    .Arguments = $"--programcode={strProgramCode}",
                    .Verb = "runas"
                }

                Process.Start(startInfo)
                Process.GetCurrentProcess.Kill()
            Else
                Console.WriteLine(" Yes. Continuing update process.")
            End If

            Dim httpHelper As HttpHelper = CreateNewHTTPHelperObject()
            httpHelper.SetHTTPTimeout = 5

            Dim RemoteFileStats As HttpHelper.RemoteFileStats = Nothing
            Dim boolDidWeGetRemoteFileStats As Boolean = False
            Dim boolDidWeHaveAnyErrors As Boolean = False

            Try
                httpHelper.GetRemoteFileStats(strZIPFileURL, RemoteFileStats, True)
                boolDidWeGetRemoteFileStats = True
            Catch ex As Exception
                ' Do nothing
            End Try

            ' This is the MemoryStream that'll hold the contents of the ZIP file we download from the web.
            Using memoryStreamWithContentsFromTheWeb As New MemoryStream()
                ColoredConsoleLineWriter("INFO:")

                ' This checks to see if we were able to get the remote file stats for the ZIP file we are downloading from the web.
                ' If we were then we display the file size and last modified date of the ZIP file. If we weren't then we just
                ' display that we're downloading the ZIP file.
                If boolDidWeGetRemoteFileStats AndAlso RemoteFileStats.contentLength <> 0 Then
                    Console.Write($" Downloading ZIP package file ""{strZIPFile}"" from ""{strZIPFileURL}"" (File Size: {FileSizeToHumanSize(RemoteFileStats.contentLength)}, Last Modified: {Date.Parse(RemoteFileStats.headers("Last-Modified")).ToLocalTime})...")
                Else
                    Console.Write($" Downloading ZIP package file ""{strZIPFile}"" from ""{strZIPFileURL}""...")
                End If

                ' This calls the DownloadFile function to download the ZIP file from the web and store it in the
                ' memoryStreamWithContentsFromTheWeb object. If it fails then we abort the update process.
                If Not httpHelper.DownloadFile(strZIPFileURL, memoryStreamWithContentsFromTheWeb, False) Then
                    Console.ForegroundColor = ConsoleColor.Red
                    Console.WriteLine(" Something went wrong, update process aborted.")
                    Console.ResetColor()
                    Exit Sub
                End If

                Console.WriteLine(" Done.")

                ' Tells the user that we're verifying the checksum of the ZIP file we downloaded from the web.
                ColoredConsoleLineWriter("INFO:")
                Console.Write($" Verifying ZIP package file ""{strZIPFile}""...")

                ' This calls the VerifyChecksum function to verify the checksum of the ZIP file we downloaded from the web.
                ' We pass the programZipFileSHA256URL, memoryStreamWithContentsFromTheWeb, and httpHelper objects to this
                ' function so that it can verify the checksum of the ZIP file. If it fails then we abort the update process.
                If Not VerifyChecksum(programZipFileSHA256URL, memoryStreamWithContentsFromTheWeb, httpHelper) Then
                    Console.ForegroundColor = ConsoleColor.Red
                    Console.WriteLine(" Something went wrong, verification failed; update process aborted.")
                    Console.ResetColor()
                    Exit Sub
                End If

                Console.WriteLine(" Done.")

                memoryStreamWithContentsFromTheWeb.Position = 0 ' Reset the position of the MemoryStream to 0 so that we can read from it again.

                ' This is where we kill the process of the program we're updating. We do this so that we can overwrite the files of the program we're updating.
                ColoredConsoleLineWriter("INFO:")
                Console.Write($" Killing Process for {strProgramEXE}...")

                ' This calls the SearchForProcessAndKillIt function to search for the process of the program we're updating and kill it.
                ' We pass the strProgramEXE variable to this function so that it knows which process to search for and kill.
                SearchForProcessAndKillIt(strProgramEXE, False)

                Console.WriteLine(" Done.") ' This tells the user that we're done killing the process of the program we're updating.

                ColoredConsoleLineWriter("INFO:")
                Console.WriteLine(" Opening ZIP file for file extraction.")

                ' This sets up the variables that we use later in this code.
                Dim strLocalFileHash, strHashOfFileInZIP, strDestinationPath As String
                Dim strExtractionRoot As String = Path.GetFullPath(strCurrentLocation).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) & Path.DirectorySeparatorChar
                Dim fileModifiedDate As Date

                Try
                    ' This is the zipFileObject that's used to extract the contents of the ZIP file we downloaded from the web.
                    Using zipFileObject As New Compression.ZipArchive(memoryStreamWithContentsFromTheWeb, Compression.ZipArchiveMode.Read)
                        ' This checks to see if the ZIP file we downloaded from the web has any files in it. If it doesn't then we assume the ZIP file is corrupt and we abort the update process.
                        If zipFileObject.Entries.Count = 0 Then
                            ' Give the user an error message that the ZIP file is corrupt and we abort the update process.
                            ColoredConsoleLineWriter("ERROR:", ConsoleColor.Red)
                            Console.WriteLine(" No files found in ZIP file, possible corrupt ZIP file.")

                            boolDidWeHaveAnyErrors = True
                        Else
                            ' This is the loop that goes through each file in the ZIP file and extracts it to the current location.
                            For Each fileInZIP As Compression.ZipArchiveEntry In zipFileObject.Entries
                                ' This checks to see if the fileInZIP object is Nothing or if the fileInZIP.Name is Nothing or empty. If it is then we skip this file and continue to the next file in the ZIP file.
                                If fileInZIP Is Nothing Then Continue For
                                If String.IsNullOrEmpty(fileInZIP.Name) Then Continue For

                                fileModifiedDate = fileInZIP.LastWriteTime.UtcDateTime

                                ' This is the MemoryStream that'll hold the contents of the file we are extracting from the ZIP file.
                                Using workingMemoryStream As New MemoryStream
                                    ' This is the stream that holds the contents of the file we are extracting from the ZIP file. We use
                                    ' this stream to copy the contents of the fileInZIP object to the workingMemoryStream object.
                                    Using contentsOfFileFromZIPFileStream As Stream = fileInZIP.Open()
                                        ' This copies the contents of the fileInZIP object to the workingMemoryStream object.
                                        contentsOfFileFromZIPFileStream.CopyTo(workingMemoryStream)
                                    End Using

                                    ' This sets the position of the workingMemoryStream object to 0 so that we can read from it.
                                    workingMemoryStream.Position = 0

                                    ' This is the destination path of the file we're extracting from the ZIP file. We use Path.GetFullPath to get the
                                    ' full path of the file we are extracting and combine it with the current location of the updater.exe file.
                                    strDestinationPath = Path.GetFullPath(Path.Combine(strExtractionRoot, fileInZIP.FullName))

                                    ' Only extract relative entries whose resolved path is inside the installation directory.
                                    If Not Path.IsPathRooted(fileInZIP.FullName) AndAlso Not fileInZIP.FullName.Contains(":"c) AndAlso strDestinationPath.StartsWith(strExtractionRoot, StringComparison.OrdinalIgnoreCase) Then
                                        strLocalFileHash = String.Empty ' We reset the strLocalFileHash variable to an empty string so that we can use it to store the hash of the local file if it exists.

                                        ' This checks to see if the file we're extracting from the ZIP file already exists on disk. If it does then we get the hash of the local file and compare
                                        ' it to the hash of the file in the ZIP file. If they are the same then we skip extracting the file and continue to the next file in the ZIP file.
                                        If File.Exists(strDestinationPath) Then
                                            ' This gets the hash of the local file and stores it in the strLocalFileHash variable.
                                            strLocalFileHash = GetFileHash(strDestinationPath)
                                        End If

                                        ' This gets the hash of the file in the ZIP file and stores it in the strHashOfFileInZIP variable.
                                        strHashOfFileInZIP = GetFileHash(workingMemoryStream)

                                        ' This compares the hash of the local file to the hash of the file in the ZIP file. If they are
                                        ' the same then we skip extracting the file and continue to the next file in the ZIP file.
                                        If strLocalFileHash.Equals(strHashOfFileInZIP, StringComparison.OrdinalIgnoreCase) Then
                                            ' Tell the user that the local file is the same as the file in the ZIP file and there's no need to update it.
                                            ColoredConsoleLineWriter("INFO:")
                                            Console.WriteLine($" Local file ""{fileInZIP.FullName}"" is the same, there's no need to update it.")
                                        Else
                                            ' This sets the position of the workingMemoryStream object to 0 so that we can read from it again.
                                            workingMemoryStream.Position = 0

                                            ' This tells the user that we're extracting the file from the ZIP file and writing it to disk.
                                            ColoredConsoleLineWriter("INFO:")
                                            Console.Write($" Extracting and writing file ""{fileInZIP.FullName}"" to ""{strDestinationPath}""...")

                                            ' First we check to see if the value of boolIsNGENCompatible is True, if so then we check
                                            ' to see if the file we're extracting from the ZIP file is an .exe or .dll file. If
                                            ' it is then we add it to the extractedFiles collection so that we can run NGEN on it later.
                                            If boolIsNGENCompatible AndAlso (fileInZIP.Name.EndsWith(".exe", StringComparison.OrdinalIgnoreCase) OrElse fileInZIP.Name.EndsWith(".dll", StringComparison.OrdinalIgnoreCase)) Then
                                                extractedFiles.Add(strDestinationPath)
                                            End If

                                            ' This calls the WriteExtractedFileToDisk function to write the contents of the workingMemoryStream
                                            ' object to disk. If it fails then we abort the update process. The workingMemoryStream object
                                            ' contains the contents of the file we're extracting from the ZIP file.
                                            If Not WriteExtractedFileToDisk(strCurrentLocation, strDestinationPath, workingMemoryStream, fileModifiedDate) Then
                                                boolDidWeHaveAnyErrors = True
                                                Exit For
                                            End If
                                        End If
                                    Else
                                        ' This tells the user that the fileInZIP.FullName is trying to extract a
                                        ' file outside of the current location and we abort the update process.
                                        ColoredConsoleLineWriter("ERROR:")
                                        Console.WriteLine($" ZIP entry ""{fileInZIP.FullName}"" points outside the extraction directory.")
                                        boolDidWeHaveAnyErrors = True
                                        Exit For
                                    End If
                                End Using
                            Next
                        End If
                    End Using
                Catch ex As Exception
                    ColoredConsoleLineWriter("ERROR:", ConsoleColor.Red)
                    Console.WriteLine($" An {ex.GetType().Name} occurred while extracting files from ZIP file. Update process aborted.")

                    Threading.Thread.Sleep(TimeSpan.FromSeconds(5).TotalMilliseconds)
                    boolDidWeHaveAnyErrors = True
                End Try
            End Using

            ' This tells the user that we're closing the ZIP file and we're done extracting files from it.
            ColoredConsoleLineWriter("INFO:")
            Console.WriteLine(" Closing ZIP file.")

            If boolDidWeHaveAnyErrors Then
                ' This tells the user that something went wrong and we're walking the installation back to the previous state.
                ColoredConsoleLineWriter("INFO:")
                Console.WriteLine(" We experienced errors while extracting the updated programfiles from the ZIP file, we're now walking the update back to the previous state.")

                If backupFiles.Count > 0 Then
                    Dim backupFileInfo As FileInfo
                    Dim strOriginalFilePath As String

                    ColoredConsoleLineWriter("INFO:")
                    Console.WriteLine($" Restoring backup files. {backupFiles.Count} {If(backupFiles.Count = 1, "file", "files")} were found.")

                    For Each strFileNameInBackupFiles As String In backupFiles
                        backupFileInfo = New FileInfo(strFileNameInBackupFiles)

                        If backupFileInfo.Exists Then
                            Try
                                ' This replaces the existing file with the backup file we just found.
                                strOriginalFilePath = Path.ChangeExtension(backupFileInfo.FullName, Nothing)

                                ColoredConsoleLineWriter("INFO:")
                                Console.Write($" Walking back ""{strOriginalFilePath}""...")

                                If File.Exists(strOriginalFilePath) Then
                                    File.Replace(backupFileInfo.FullName, strOriginalFilePath, Nothing)
                                Else
                                    File.Move(backupFileInfo.FullName, strOriginalFilePath)
                                End If

                                Console.WriteLine(" Done.")
                            Catch ex As Exception
                                ' This tells the user that we failed to restore the backup file and we continue to the next file.
                                ColoredConsoleLineWriter("ERROR:", ConsoleColor.Red)
                                Console.WriteLine($" Failed to restore backup file ""{backupFileInfo.FullName}"".")
                            End Try
                        End If
                    Next
                End If

                If newlyCreatedFiles.Count > 0 Then
                    Dim newlyCreatedFileInfo As FileInfo

                    ColoredConsoleLineWriter("INFO:")
                    Console.WriteLine($" Cleaning up newly created files. {newlyCreatedFiles.Count} {If(newlyCreatedFiles.Count = 1, "file", "files")} were found.")

                    For Each strFileNameInNewlyCreatedFiles As String In newlyCreatedFiles
                        newlyCreatedFileInfo = New FileInfo(strFileNameInNewlyCreatedFiles)

                        Try
                            If newlyCreatedFileInfo.Exists() Then
                                File.Delete(newlyCreatedFileInfo.FullName)

                                ColoredConsoleLineWriter("INFO:")
                                Console.WriteLine($" Deleted newly created file ""{newlyCreatedFileInfo.FullName}"".")
                            End If
                        Catch ex As Exception
                            ColoredConsoleLineWriter("WARNING:", ConsoleColor.Yellow)
                            Console.WriteLine($" Failed to delete newly created file ""{newlyCreatedFileInfo.FullName}"".")
                        End Try
                    Next
                End If

                Exit Sub
            Else
                If backupFiles.Count > 0 Then
                    Dim backupFileInfo As FileInfo

                    ColoredConsoleLineWriter("INFO:")
                    Console.WriteLine($" Since the extraction of the files completed successfully, we can now clean up the backup files. {backupFiles.Count} {If(backupFiles.Count = 1, "file", "files")} were found.")

                    For Each strFileNameInBackupFiles As String In backupFiles
                        backupFileInfo = New FileInfo(strFileNameInBackupFiles)

                        Try
                            If backupFileInfo.Exists() Then
                                IO.File.Delete(backupFileInfo.FullName)

                                ColoredConsoleLineWriter("INFO:")
                                Console.WriteLine($" Deleted backup file ""{backupFileInfo.FullName}"".")
                            End If
                        Catch ex As Exception
                            ColoredConsoleLineWriter("WARNING:", ConsoleColor.Yellow)
                            Console.WriteLine($" Failed to delete backup file ""{backupFileInfo.FullName}"".")
                        End Try
                    Next
                Else
                    ColoredConsoleLineWriter("INFO:")
                    Console.WriteLine(" No backup files found, nothing to clean up.")
                End If
            End If

            If boolRunDeleteDotNetBinaries Then DeleteDotNetBinaries(strCurrentLocation)

            If boolDeleteCrashReporterDLL Then
                ColoredConsoleLineWriter("INFO:")
                Console.Write(" Checking for CrashReporter.NET.dll...")

                Dim strPathToCrashReporterDLL As String = IO.Path.Combine(strCurrentLocation, "CrashReporter.NET.dll")

                If IO.File.Exists(strPathToCrashReporterDLL) Then
                    Console.Write(" File found. Deleting...")
                    IO.File.Delete(strPathToCrashReporterDLL)
                    Console.WriteLine(" Done.")
                Else
                    Console.WriteLine(" File not found.")
                End If
            End If

            If boolDeleteCreateDumpEXE Then
                ColoredConsoleLineWriter("INFO:")
                Console.Write(" Checking for createdump.exe...")

                Dim strPathToCreateDumpEXE As String = IO.Path.Combine(strCurrentLocation, "createdump.exe")

                If IO.File.Exists(strPathToCreateDumpEXE) Then
                    Console.Write(" File found. Deleting...")
                    IO.File.Delete(strPathToCreateDumpEXE)
                    Console.WriteLine(" Done.")
                Else
                    Console.WriteLine(" File not found.")
                End If
            End If

            If Not boolIsNGENCompatible Then
                ColoredConsoleLineWriter("INFO:")
                Console.WriteLine(" Skipping NGEN, it's not compatible with this program.")
            ElseIf Not AreWeAnAdministrator() Then
                ColoredConsoleLineWriter("INFO:")
                Console.WriteLine(" Skipping NGEN process since we're not running as an administrator.")
            Else
                RunNGEN(extractedFiles)
            End If

            Console.ForegroundColor = ConsoleColor.Green
            Console.WriteLine("Update process complete.")

            Process.Start(Path.Combine(strCurrentLocation, strProgramEXE))

            Console.WriteLine("Starting new instance of updated program.")
            Console.WriteLine("You may now close this console window.")
            Console.ResetColor()

            Threading.Thread.Sleep(TimeSpan.FromSeconds(5).TotalMilliseconds)
        Else
            ColoredConsoleLineWriter("ERROR:", ConsoleColor.Red)
            Console.WriteLine(" Invalid command line arguments.")
            Console.WriteLine("Program must be ran with a command line argument of --programcode=.")
        End If
    End Sub

    ''' <summary>
    ''' This function is the meat and potatoes of the update process. It takes the contents of the workingMemoryStream object which
    ''' contains the contents of the file we're extracting from the ZIP file and writes it to disk at the specified path. If it
    ''' fails then we return False and the calling function walks the installation back to the previous state and exits the program.
    ''' If it succeeds then we return True and the calling function continues on with the update process.
    ''' </summary>
    ''' <param name="strCurrentLocation">The current location of the updater executable.</param>
    ''' <param name="strFileNamePath">The path of the file to be extracted.</param>
    ''' <param name="zipFileMemoryStream">The MemoryStream containing the file contents.</param>
    ''' <param name="modifiedDate">The date to set as the modification time for the extracted file.</param>
    ''' <returns>A Boolean value indicating whether the file was written successfully.</returns>
    Private Function WriteExtractedFileToDisk(strCurrentLocation As String, strFileNamePath As String, ByRef zipFileMemoryStream As MemoryStream, modifiedDate As Date) As Boolean
        Try
            ' Generate a random temporary file path in the application's installation
            ' directory to ensure that the temporary file resides on the same volume.
            Dim strTempFilePath As String = Path.Combine(strCurrentLocation, Path.GetRandomFileName())

            ' This is the destination path of the file we're extracting from the ZIP file. We use Path.GetDirectoryName to get the
            ' directory of the file we are extracting and combine it with the current location of the updater.exe file.
            Dim strDestinationPath As String = Path.GetDirectoryName(strFileNamePath)

            ' This checks to see if the strDestinationPath exists. If it doesn't then we create it.
            If Not Directory.Exists(strDestinationPath) Then
                Directory.CreateDirectory(strDestinationPath) ' Creates the directory and any subdirectories in the specified path.
            End If

            ' Create a new temporary file with exclusive write access. If the temporary filename already
            ' exists, an IOException will be thrown rather than overwriting an existing file.
            Using fileStream As New FileStream(strTempFilePath, FileMode.CreateNew, FileAccess.Write, FileShare.None)
                zipFileMemoryStream.CopyTo(fileStream) ' Copies the contents of the zipFileMemoryStream to the fileStream, which writes it to disk.
            End Using

            ' This checks to see if the file we're extracting from the ZIP file already exists on disk. If it does then
            ' we replace it with the new file we just wrote to disk. If it doesn't then we move the new file we just
            ' wrote to disk to the destination path.
            If File.Exists(strFileNamePath) Then
                ' This replaces the existing file with the new file we just wrote to disk.
                ' We use File.Replace() to replace the existing file with the new file.
                File.Replace(strTempFilePath, strFileNamePath, strFileNamePath & strBackupFileExtension)
                backupFiles.Add(strFileNamePath & strBackupFileExtension)
            Else
                ' This moves the new file we just wrote to disk to the destination path.
                File.Move(strTempFilePath, strFileNamePath)

                newlyCreatedFiles.Add(strFileNamePath)
            End If

            ' Set the modified date of the extracted file.
            If modifiedDate <> Date.MinValue Then
                File.SetLastWriteTimeUtc(strFileNamePath, modifiedDate)
            End If

            Console.WriteLine(" Done.") ' This tells the user that we're done writing the file to disk.

            Return True ' Return True to indicate that the file was successfully written to disk.
        Catch ex As IOException
            Console.ForegroundColor = ConsoleColor.Red
            Console.WriteLine(" Failed. An IOException occurred.")
            Console.ResetColor()

            ColoredConsoleLineWriter("ERROR:", ConsoleColor.Red)
            Console.Write(" An IOException occurred while extracting files from ZIP file. Update process aborted.")

            Threading.Thread.Sleep(TimeSpan.FromSeconds(5).TotalMilliseconds)

            Return False
        Catch ex As UnauthorizedAccessException
            Console.ForegroundColor = ConsoleColor.Red
            Console.WriteLine(" Failed. An Unauthorized AccessException occurred.")
            Console.ResetColor()

            ColoredConsoleLineWriter("ERROR:", ConsoleColor.Red)
            Console.Write(" An Unauthorized Access Exception occurred while extracting files from ZIP file. Update process aborted.")

            Threading.Thread.Sleep(TimeSpan.FromSeconds(5).TotalMilliseconds)

            Return False
        End Try
    End Function

    ' This function checks to see if a process with the specified PID exists. If it does then we return True and set the processObject
    ' to the process with the specified PID. If it doesn't then we return False and set the processObject to Nothing.
    Private Function DoesProcessIDExist(PID As Integer, ByRef processObject As Process) As Boolean
        Try
            processObject = Process.GetProcessById(PID)
            Return True
        Catch ex As Exception
            Return False
        End Try
    End Function

    ' This function kills a process with the specified PID. If the process doesn't exist then we do nothing. If the process does exist then we kill it.
    Private Sub KillProcess(processID As Integer)
        Dim processObject As Process = Nothing ' This is the process object that we'll use to kill the process with the specified PID.

        ' This checks to see if a process with the specified PID exists.
        If DoesProcessIDExist(processID, processObject) Then
            Try
                processObject.Kill() ' Kills the process with the specified PID.
                processObject.WaitForExit(5000) ' Blocks until actually exited, or 5s safety timeout
            Catch ex As Exception
                ' Wow, it seems that even with double-checking if a process exists by it's PID number things can still go wrong.
                ' So this Try-Catch block is here to trap any possible errors when trying to kill a process by it's PID number.
            End Try
        End If
    End Sub

    ' This function searches for a process with the specified file name and kills it. If the process doesn't exist then we do nothing. If the process does exist then we kill it.
    Private Sub SearchForProcessAndKillIt(strFileName As String, boolFullFilePathPassed As Boolean)
        Dim processExecutablePath As String ' This is the full path of the executable file for the process we're checking. We use this to compare to the strFileName passed to this function.

        ' This loops through all the processes running on the system and checks to see if any of them have the same executable file name as the strFileName passed to this function.
        For Each process As Process In Process.GetProcesses()
            ' This gets the full path of the executable file for the process we're checking. We use this to compare to the strFileName passed to this function.
            processExecutablePath = GetProcessExecutablePath(process.Id)

            ' This checks to see if the processExecutablePath is Nothing or empty. If it is then we skip this process and continue to the next process.
            If Not String.IsNullOrWhiteSpace(processExecutablePath) Then
                ' This checks to see if the strFileName passed to this function is the same as the processExecutablePath. If it is then we kill the process.
                Try
                    ' This checks to see if the boolFullFilePathPassed is True. If it is then we use the full path of the
                    ' processExecutablePath to compare to the strFileName passed to this function. If it's False then we
                    ' use just the file name of the processExecutablePath to compare to the strFileName passed to this function.
                    processExecutablePath = If(boolFullFilePathPassed, New IO.FileInfo(processExecutablePath).FullName, New IO.FileInfo(processExecutablePath).Name)
                    If strFileName.Equals(processExecutablePath, StringComparison.OrdinalIgnoreCase) Then KillProcess(process.Id)
                Catch ex As ArgumentException
                End Try
            End If
        Next
    End Sub

    ' This function gets the full path of the executable file for the process with the specified PID. If the process doesn't exist then we return Nothing.
    Private Function GetProcessExecutablePath(processID As Integer) As String
        Dim processHandle As IntPtr = IntPtr.Zero ' This is the handle to the process with the specified PID. We use this to get the full path of the executable file for the process.

        Try
            ' This opens a handle to the process with the specified PID. We use this handle to get the full path of the executable file for the process.
            processHandle = NativeMethod.NativeMethods.OpenProcess(NativeMethod.ProcessAccessFlags.PROCESS_QUERY_LIMITED_INFORMATION, False, processID)

            ' This checks to see if the processHandle is IntPtr.Zero. If it is then we return Nothing.
            If processHandle.Equals(IntPtr.Zero) Then Return Nothing

            ' This is the memory buffer that we'll use to store the full path of the executable file for the process.
            ' We use a StringBuilder because it's more efficient than using a string.
            Dim memoryBuffer As New Text.StringBuilder(1024)

            ' This calls the QueryFullProcessImageName function to get the full path of the executable file for the process. If it fails then we return Nothing.
            If NativeMethod.NativeMethods.QueryFullProcessImageName(processHandle, 0, memoryBuffer, memoryBuffer.Capacity) Then
                Return memoryBuffer.ToString() ' This returns the full path of the executable file for the process.
            End If

            ' This returns Nothing if we couldn't get the full path of the executable file for the process.
            Return Nothing
        Catch ex As Exception
            Return Nothing ' This returns Nothing if an exception occurred while trying to get the full path of the executable file for the process.
        Finally
            ' This closes the handle to the process with the specified PID. We do this in a Finally block to ensure that we always close the handle, even if an exception occurs.
            If Not processHandle.Equals(IntPtr.Zero) Then NativeMethod.NativeMethods.CloseHandle(processHandle)
        End Try
    End Function

    Private Function AreWeAnAdministrator() As Boolean
        Try
            Return New WindowsPrincipal(WindowsIdentity.GetCurrent()).IsInRole(WindowsBuiltInRole.Administrator)
        Catch ex As Exception
            Return False
        End Try
    End Function

    Public Function CreateNewHTTPHelperObject() As HttpHelper
        Dim httpHelper As New HttpHelper With {
            .SetUserAgent = CreateHTTPUserAgentHeaderString(),
            .UseHTTPCompression = True,
            .SetProxyMode = True
        }
        httpHelper.AddHTTPHeader("PROGRAM_NAME", "Tom's Updater")
        httpHelper.AddHTTPHeader("PROGRAM_VERSION", strVersionString)
        httpHelper.AddHTTPHeader("OPERATING_SYSTEM", GetFullOSVersionString())
        If File.Exists("dontcount") Then httpHelper.AddHTTPCookie("dontcount", "True", "www.toms-world.org", False)

        Return httpHelper
    End Function

    Private Function CreateHTTPUserAgentHeaderString() As String
        Dim versionInfo As String() = Windows.Forms.Application.ProductVersion.Split(".")
        Dim versionString As String = $"{versionInfo(0)}.{versionInfo(1)} Build {versionInfo(2)}"
        Return $"Tom's Updater version {versionString} on {GetFullOSVersionString()}"
    End Function

    Private Function GetFullOSVersionString() As String
        Try
            Dim osVersion As Version = Environment.OSVersion.Version
            Dim intOSMajorVersion As Integer = osVersion.Major
            Dim intOSMinorVersion As Integer = osVersion.Minor
            Dim strDotNetVersion As String = $"{Environment.Version.Major}.{Environment.Version.Minor}"
            Dim strOSName As String

            If intOSMajorVersion = 6 And intOSMinorVersion = 1 Then
                strOSName = "Windows 7"
            ElseIf intOSMajorVersion = 6 And intOSMinorVersion = 2 Then
                strOSName = "Windows 8"
            ElseIf intOSMajorVersion = 6 And intOSMinorVersion = 3 Then
                strOSName = "Windows 8.1"
            ElseIf intOSMajorVersion = 10 Then
                strOSName = $"Windows {If(osVersion.Build >= 22000, "11", "10")}"
            Else
                strOSName = $"Windows NT {intOSMajorVersion}.{intOSMinorVersion}"
            End If

            Return $"{strOSName} {If(Environment.Is64BitOperatingSystem, "64", "32")}-bit (Microsoft .NET {strDotNetVersion})"
        Catch ex As Exception
            Try
                Return $"Unknown Windows Operating System ({Environment.OSVersion.VersionString})"
            Catch ex2 As Exception
                Return "Unknown Windows Operating System"
            End Try
        End Try
    End Function

    Private Function VerifyChecksum(urlOfChecksumFile As String, ByRef memStream As MemoryStream, ByRef httpHelper As HttpHelper) As Boolean
        Dim checksumFromWeb As String = Nothing
        memStream.Position = 0

        Try
            If httpHelper.GetWebData(urlOfChecksumFile, checksumFromWeb) Then
                Dim regexObject As New Regex("([a-zA-Z0-9]{64})")

                ' Checks to see if we have a valid SHA256 file.
                If regexObject.IsMatch(checksumFromWeb) Then
                    ' Now that we have a valid SHA256 file we need to parse out what we want.
                    checksumFromWeb = regexObject.Match(checksumFromWeb).Groups(1).Value.Trim()

                    ' Now we do the actual checksum verification by passing the name of the file to the SHA256() function
                    ' which calculates the checksum of the file on disk. We then compare it to the checksum from the web.
                    If SHA256ChecksumStream(memStream).Equals(checksumFromWeb, StringComparison.OrdinalIgnoreCase) Then
                        Return True ' OK, things are good; the file passed checksum verification so we return True.
                    Else
                        ' The checksums don't match. Oops.
                        Return False
                    End If
                Else
                    ' Handles regex parsing errors.
                    Return False
                End If
            Else
                ' Handles any HTTP errors.
                Return False
            End If
        Catch ex As Exception
            ' Handles any exceptions.
            Return False
        End Try
    End Function

    Private Function SHA256ChecksumStream(ByRef stream As Stream) As String
        Using SHA256Engine As New Security.Cryptography.SHA256CryptoServiceProvider
            Return BitConverter.ToString(SHA256Engine.ComputeHash(stream)).ToLower().Replace("-", "").Trim
        End Using
    End Function

    Private Function CanIWriteThere(folderPath As String) As Boolean
        ' We make sure we get valid folder path by taking off the leading slash.
        If folderPath.EndsWith("\") Then folderPath = folderPath.Substring(0, folderPath.Length - 1)
        If String.IsNullOrEmpty(folderPath) OrElse Not Directory.Exists(folderPath) Then Return False

        Try
            File.Create(Path.Combine(folderPath, "test" & RandomStringGenerator(10) & ".txt"), 1, FileOptions.DeleteOnClose).Close()
            Return True
        Catch ex As Exception
            Return False
        End Try
    End Function

    Private Function RandomStringGenerator(length As Integer) As String
        Dim random As New Random()
        Dim builder As New Text.StringBuilder()
        Dim ch As Char
        Dim legalCharacters As String = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz1234567890"

        For cntr As Integer = 0 To length - 1
            ch = legalCharacters.Substring(random.Next(0, legalCharacters.Length), 1)
            builder.Append(ch)
        Next

        Return builder.ToString()
    End Function

    Private Function FileSizeToHumanSize(size As Long, Optional roundToNearestWholeNumber As Boolean = False) As String
        Dim result As String
        Dim shortRoundNumber As Short = If(roundToNearestWholeNumber, 0, byteRoundFileSizes)

        If size <= (2 ^ 10) Then
            result = $"{size} Bytes"
        ElseIf size > (2 ^ 10) And size <= (2 ^ 20) Then
            result = $"{MyRoundingFunction(size / (2 ^ 10), shortRoundNumber)} KBs"
        ElseIf size > (2 ^ 20) And size <= (2 ^ 30) Then
            result = $"{MyRoundingFunction(size / (2 ^ 20), shortRoundNumber)} MBs"
        ElseIf size > (2 ^ 30) And size <= (2 ^ 40) Then
            result = $"{MyRoundingFunction(size / (2 ^ 30), shortRoundNumber)} GBs"
        ElseIf size > (2 ^ 40) And size <= (2 ^ 50) Then
            result = $"{MyRoundingFunction(size / (2 ^ 40), shortRoundNumber)} TBs"
        ElseIf size > (2 ^ 50) And size <= (2 ^ 60) Then
            result = $"{MyRoundingFunction(size / (2 ^ 50), shortRoundNumber)} PBs"
        ElseIf size > (2 ^ 60) And size <= (2 ^ 70) Then
            result = $"{MyRoundingFunction(size / (2 ^ 60), shortRoundNumber)} EBs"
        Else
            result = "(None)"
        End If

        Return result
    End Function

    Private Function MyRoundingFunction(value As Double, digits As Integer) As String
        If digits = 0 Then
            Return Math.Round(value, digits).ToString
        Else
            Dim strFormatString As String = "{0:0." & New String("0", digits) & "}"
            Return String.Format(strFormatString, Math.Round(value, digits))
        End If
    End Function
End Module
