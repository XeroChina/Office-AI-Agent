' ShareRibbon\Ribbon\BaseOfficeRibbon.vb
Imports System.IO
Imports System.Net
Imports System.Threading.Tasks
Imports System.Net.Http
Imports System.Text
Imports System.Text.RegularExpressions
Imports System.Windows.Forms
Imports Microsoft.Office.Tools.Ribbon
Imports Newtonsoft.Json.Linq


Public MustInherit Class BaseOfficeRibbon
    Inherits Microsoft.Office.Tools.Ribbon.RibbonBase

    Private Async Sub Ribbon1_Load(ByVal sender As System.Object, ByVal e As RibbonUIEventArgs) Handles MyBase.Load
        ' GetApplication() 涉及 COM 对象访问，必须在 UI 线程（STA）调用，提前捕获
        Dim appInfo = GetApplication()

        ' 不在 Ribbon 加载时主动预加载程序集。
        ' AssemblyResolve 已在 ThisAddIn.Startup 注册，缺依赖时会按需解析。

        ' 将文件 I/O 密集的配置加载推迟到后台线程：
        '   ConfigManager.LoadConfig()          读取 API 配置 JSON
        '   ConfigPromptForm.LoadConfigStatic() 读取提示词模板 JSON（静态方法，不创建UI）
        ' 两者均为纯文件操作，不涉及 COM/UI，在后台线程执行安全，可避免阻塞 Ribbon 渲染
        Await Task.Run(Sub()
            ' 加载 API 配置
            Dim apiConfig As New ConfigManager()
            apiConfig.LoadConfig()
            ' 加载提示词配置（静态方法，不创建UI控件，避免阻塞启动）
            ConfigPromptForm.LoadConfigStatic(appInfo.Type.ToString())
        End Sub)

        ' Phase 2 不在 Office 启动期自动预热。
        ' WebView2/SQLite/ResourceExtractor 都比较重，即使放到后台也会和 Office 启动抢 CPU/磁盘。
        ' 保持 OnDemand：首次打开 AI 面板时由 EnsureCoreServicesLoaded/InitializeWebView2 触发。

        InitializeBaseRibbon()

        ' 宿主定制：隐藏当前宿主不适用的按钮，避免 Ribbon 上出现空实现或"仅适用 Excel"的占位。
        ' 子类重写 InitializeHostSpecificRibbon() 来设置 Visible。
        InitializeHostSpecificRibbon()

        ' 强制所有大图标按钮标签单行显示，避免 Office 在中文字符或空格处自动折成两行。
        ApplySingleLineLargeButtonLabels()
    End Sub

    ''' <summary>
    ''' 防止 Office Ribbon 对大图标按钮标签自动折成两行：
    ''' 用不换行空格 (U+00A0) 替换普通空格，并在相邻字符间插入零宽连接符 Word Joiner (U+2060)。
    ''' </summary>
    Private Shared Function PreventRibbonLabelWrap(label As String) As String
        If String.IsNullOrEmpty(label) OrElse label.Length <= 1 Then
            Return label
        End If
        Dim wj As Char = ChrW(&H2060)
        If label.IndexOf(wj) >= 0 Then
            Return label
        End If
        Dim normalized As String = label.Replace(" "c, ChrW(&HA0))
        Dim sb As New StringBuilder(normalized.Length * 2)
        For i As Integer = 0 To normalized.Length - 1
            If i > 0 Then
                sb.Append(wj)
            End If
            sb.Append(normalized(i))
        Next
        Return sb.ToString()
    End Function

    Private Sub ApplySingleLineLargeButtonLabels()
        If Me.TabAI Is Nothing Then Return
        For Each grp As RibbonGroup In Me.TabAI.Groups
            For Each item As RibbonControl In grp.Items
                Dim btn As RibbonButton = TryCast(item, RibbonButton)
                If btn IsNot Nothing AndAlso btn.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge Then
                    btn.Label = PreventRibbonLabelWrap(btn.Label)
                End If
            Next
        Next
    End Sub

    Protected Overridable Sub InitializeBaseRibbon()
        ' 基类初始化方法，子类可以重写
    End Sub

    ''' <summary>
    ''' 宿主定制入口。默认实现不做任何事；Word/Excel/PowerPoint 子类重写以隐藏不适用按钮。
    ''' 在 InitializeBaseRibbon() 之后调用。
    ''' </summary>
    Protected Overridable Sub InitializeHostSpecificRibbon()
        ' 默认不做任何事，让基类行为保持原样。
    End Sub

    ' 关于我按钮点击事件 - 显示带git链接的对话框
    Private Sub AboutButton_Click_1(sender As Object, e As RibbonControlEventArgs) Handles AboutButton.Click
        Using aboutForm As New AboutForm()
            aboutForm.ShowDialog()
        End Using
    End Sub

    ' 清理缓存配置按钮点击事件
    ' 使用递归删除子目录（包含 SQLite 数据库、日志、chat 历史等子目录），并对失败项做明细反馈
    Private Sub ClearCacheConfig_Click_1(sender As Object, e As RibbonControlEventArgs) Handles ClearCacheButton.Click
        ' 弹出确认框
        Dim result = MessageBox.Show("将彻底删除‘文档\" & ConfigSettings.OfficeAiAppDataFolder & "’目录下所有的配置，历史聊天记录信息，清理后不可恢复，您确定要清理吗？", "确认操作", MessageBoxButtons.OKCancel, MessageBoxIcon.Question)
        If result <> DialogResult.OK Then
            Return
        End If

        Dim appDataPath As String = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments) & "\" & ConfigSettings.OfficeAiAppDataFolder
        If Not System.IO.Directory.Exists(appDataPath) Then
            MsgBox("缓存目录不存在！")
            Return
        End If

        Dim failedItems As New List(Of String)()
        Try
            ' 1. 删除根目录下的文件
            For Each filePath As String In System.IO.Directory.GetFiles(appDataPath)
                Try
                    System.IO.File.SetAttributes(filePath, IO.FileAttributes.Normal)
                    System.IO.File.Delete(filePath)
                Catch ex As Exception
                    failedItems.Add(System.IO.Path.GetFileName(filePath) & " (" & ex.Message & ")")
                End Try
            Next
            ' 2. 递归删除子目录（覆盖 SQLite/日志/chatHistory 等）
            For Each dirPath As String In System.IO.Directory.GetDirectories(appDataPath)
                Try
                    System.IO.Directory.Delete(dirPath, recursive:=True)
                Catch ex As Exception
                    failedItems.Add(System.IO.Path.GetFileName(dirPath) & "\ (" & ex.Message & ")")
                End Try
            Next

            If failedItems.Count = 0 Then
                MsgBox("缓存配置已清理，请重启Office相关应用！")
            Else
                Dim msg As String = "缓存清理已完成，但以下项未能删除（可能被进程占用，建议关闭所有 Office 应用后重试）：" & Environment.NewLine & String.Join(Environment.NewLine, failedItems)
                MsgBox(msg, vbExclamation)
            End If
        Catch ex As Exception
            MsgBox("清理缓存配置时出错：" & ex.Message, vbCritical)
        End Try
    End Sub

    ' 点击Ribbon区的配置API按钮后触发
    Private Sub ConfigApiButton_Click(sender As Object, e As RibbonControlEventArgs) Handles ConfigApiButton.Click
        ' 创建并显示配置 API 的对话框（Using 确保 Form 资源释放）
        Using configForm As New ConfigApiForm()
            configForm.ShowDialog()
        End Using
    End Sub
    Private Sub PromptConfigButton_Click(sender As Object, e As RibbonControlEventArgs) Handles PromptConfigButton.Click
        ' 创建并显示配置 API 的对话框（Using 确保 Form 资源释放）
        Using configForm As New ConfigPromptForm(GetApplication())
            configForm.ShowDialog()
        End Using
    End Sub

    ' 教学文档按钮点击事件 - 根据应用类型跳转不同URL
    Private Sub StudyButton_Click(sender As Object, e As RibbonControlEventArgs) Handles StudyButton.Click
        Dim appInfo = GetApplication()
        Dim url As String = "https://www.officeso.cn/study/"

        Select Case appInfo.Type
            Case OfficeApplicationType.Word
                url &= "word"
            Case OfficeApplicationType.Excel
                url &= "excel"
            Case OfficeApplicationType.PowerPoint
                url &= "ppt"
            Case Else
                url &= "word"
        End Select

        Try
            System.Diagnostics.Process.Start(url)
        Catch ex As Exception
            MessageBox.Show("无法打开教学文档链接: " & ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub


    ' AI聊天实现
    Protected MustOverride Sub ChatButton_Click(sender As Object, e As RibbonControlEventArgs) Handles ChatButton.Click

    ' web爬虫实现
    Protected MustOverride Sub WebCaptureButton_Click(sender As Object, e As RibbonControlEventArgs) Handles WebCaptureButton.Click

    ' 聚光灯实现（跟随鼠标选中整行和整列并高亮）
    Protected MustOverride Sub SpotlightButton_Click(sender As Object, e As RibbonControlEventArgs) Handles SpotlightButton.Click

    ' 数据魔法分析实现
    Protected MustOverride Sub DataAnalysisButton_Click(sender As Object, e As RibbonControlEventArgs) Handles DataAnalysisButton.Click
    Protected MustOverride Function GetApplication() As ApplicationInfo


    ' 新增：校对与排版按钮的抽象事件（由子类实现具体流程）
    Protected MustOverride Sub ProofreadButton_Click(sender As Object, e As RibbonControlEventArgs) Handles ProofreadButton.Click
    Protected MustOverride Sub ReformatButton_Click(sender As Object, e As RibbonControlEventArgs) Handles ReformatButton.Click

    ' Deepseek按钮点击事件
    Protected MustOverride Sub DeepseekButton_Click(sender As Object, e As RibbonControlEventArgs) Handles DeepseekButton.Click

    ' Doubao按钮点击事件
    Protected MustOverride Sub DoubaoButton_Click(sender As Object, e As RibbonControlEventArgs) Handles DoubaoButton.Click

    ' 批量数据生成按钮点击事件
    Protected MustOverride Sub BatchDataGenButton_Click(sender As Object, e As RibbonControlEventArgs) Handles BatchDataGenButton.Click

    ' MCP按钮点击事件 - 三端共用同一对话框，提供基类默认实现，子类可按需重写
    Protected Overridable Sub MCPButton_Click(sender As Object, e As RibbonControlEventArgs) Handles MCPButton.Click
        Using mcpConfigForm As New MCPConfigForm()
            mcpConfigForm.ShowDialog()
        End Using
    End Sub

    ' 一键翻译按钮点击事件（抽象方法，由子类实现）
    Protected MustOverride Sub TranslateButton_Click(sender As Object, e As RibbonControlEventArgs) Handles TranslateButton.Click

    ' AI续写按钮点击事件（抽象方法，由子类实现）
    Protected MustOverride Sub ContinuationButton_Click(sender As Object, e As RibbonControlEventArgs) Handles ContinuationButton.Click

    ' 模板排版按钮点击事件（抽象方法，由子类实现）
    Protected MustOverride Sub TemplateFormatButton_Click(sender As Object, e As RibbonControlEventArgs) Handles TemplateFormatButton.Click
End Class
