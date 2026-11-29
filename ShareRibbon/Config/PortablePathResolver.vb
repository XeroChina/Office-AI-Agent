' ShareRibbon\Config\PortablePathResolver.vb
' 便携化路径解析器。
'
' 检测逻辑：从当前程序集（ShareRibbon.dll）所在目录向上查找名为 "portable" 的标志文件（无扩展名）。
' - 找到 → 激活便携模式：所有用户数据（配置、数据库、日志、缓存）统一写入 <标志文件所在目录>\Data\
' - 未找到 → 保持原有行为（写入 MyDocuments\OfficeAiAppData 或 LocalApplicationData）
'
' 便携目录结构：
'   <Root>/portable              ← 空文件，存在即激活
'   <Root>/Program/              ← 运行时文件（编译后的 DLL / XLL / Manifest）
'   <Root>/Data/                 ← 所有用户数据
'   <Root>/register-office-addin.bat
'   <Root>/unregister-office-addin.bat

Imports System.IO
Imports System.Reflection

Public NotInheritable Class PortablePathResolver
    Private Sub New()
    End Sub

    Private Shared _initialized As Boolean = False
    Private Shared _isPortable As Boolean = False
    Private Shared _rootDir As String = Nothing
    Private Shared _dataDir As String = Nothing
    Private Shared ReadOnly _lock As New Object()

    Public Shared ReadOnly Property IsPortable As Boolean
        Get
            EnsureInitialized()
            Return _isPortable
        End Get
    End Property

    ''' <summary>便携根目录（portable 标志文件所在目录）。非便携模式返回 Nothing。</summary>
    Public Shared ReadOnly Property RootDirectory As String
        Get
            EnsureInitialized()
            Return _rootDir
        End Get
    End Property

    ''' <summary>用户数据根目录。便携模式下为 RootDirectory\Data；非便携模式退回到 MyDocuments\OfficeAiAppData。</summary>
    Public Shared ReadOnly Property DataDirectory As String
        Get
            EnsureInitialized()
            If _dataDir Is Nothing Then
                If _isPortable Then
                    _dataDir = Path.Combine(_rootDir, "Data")
                Else
                    _dataDir = Path.Combine(
                        Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
                        ConfigSettings.OfficeAiAppDataFolder)
                End If
            End If
            Return _dataDir
        End Get
    End Property

    ''' <summary>日志目录。便携模式下归入 Data\logs；非便携模式沿用 LocalApplicationData。</summary>
    Public Shared ReadOnly Property LogDirectory As String
        Get
            EnsureInitialized()
            If _isPortable Then
                Return Path.Combine(DataDirectory, "logs")
            End If
            Return Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                ConfigSettings.OfficeAiAppDataFolder,
                "logs")
        End Get
    End Property

    ''' <summary>安全配置目录。便携模式归入 Data；非便携模式沿用 ApplicationData\AiHelper。</summary>
    Public Shared ReadOnly Property SecureConfigDirectory As String
        Get
            EnsureInitialized()
            If _isPortable Then
                Return DataDirectory
            End If
            Return Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "AiHelper")
        End Get
    End Property

    ''' <summary>WebView2 缓存根目录。便携模式归入 Data\WebView2Cache；非便携模式沿用 LocalApplicationData。</summary>
    Public Shared ReadOnly Property WebView2CacheDirectory As String
        Get
            EnsureInitialized()
            If _isPortable Then
                Return Path.Combine(DataDirectory, "WebView2Cache")
            End If
            Return Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                ConfigSettings.OfficeAiAppDataFolder)
        End Get
    End Property

    ''' <summary>组装完整路径：DataDirectory 下的子路径。自动确保目录存在。</summary>
    Public Shared Function CombineDataPath(ParamArray subPaths() As String) As String
        Dim parts As New List(Of String)()
        parts.Add(DataDirectory)
        parts.AddRange(subPaths)
        Dim full = Path.Combine(parts.ToArray())
        Dim dir = Path.GetDirectoryName(full)
        If Not String.IsNullOrEmpty(dir) AndAlso Not Directory.Exists(dir) Then
            Directory.CreateDirectory(dir)
        End If
        Return full
    End Function

    Private Shared Sub EnsureInitialized()
        If _initialized Then Return
        SyncLock _lock
            If _initialized Then Return

            _isPortable = DetectPortableMarker(_rootDir)
            _initialized = True
        End SyncLock
    End Sub

    ''' <summary>
    ''' 从 ShareRibbon.dll 的位置向上查找 "portable" 标志文件。
    ''' 最多向上追溯 6 层，避免误入磁盘根。
    ''' </summary>
    Private Shared Function DetectPortableMarker(ByRef rootDir As String) As Boolean
        Try
            Dim asmLoc = GetType(PortablePathResolver).Assembly.Location
            If String.IsNullOrEmpty(asmLoc) Then Return False

            Dim dir = Path.GetDirectoryName(asmLoc)
            If String.IsNullOrEmpty(dir) Then Return False

            Dim current = New DirectoryInfo(dir)
            For depth = 0 To 6
                If current Is Nothing Then Exit For
                Dim marker = Path.Combine(current.FullName, "portable")
                If File.Exists(marker) Then
                    rootDir = current.FullName
                    Return True
                End If
                current = current.Parent
            Next
        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"[PortablePathResolver] 检测便携标志失败: {ex.Message}")
        End Try
        Return False
    End Function
End Class
