Attribute VB_Name = "Save_XTv314"
Option Explicit

Dim swApp As SldWorks.SldWorks
Dim swModel As SldWorks.ModelDoc2
Dim swAssy As SldWorks.AssemblyDoc

Dim BaseExportFolder As String
Dim LogFilePath As String

Dim SavedCount As Long
Dim SkippedCount As Long
Dim ErrorCount As Long

Dim SuppressedCount As Long
Dim EnvelopeCount As Long
Dim ExcludedFromBOMCount As Long
Dim ProcessedPartCount As Long
Dim ProcessedSubassemblyCount As Long
Dim FoundComponentCount As Long

Dim ExportedParts As Object
Dim OverallSpecification As Object
Dim SubassemblyData As Object

Dim ProgressForm As Object
Dim ProgressTotal As Long
Dim ProgressCurrent As Long


' ============================================================================
' MAIN
' ============================================================================

Sub main()

    On Error GoTo MainError

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then
        MsgBox "Нет активного документа.", vbExclamation
        Exit Sub
    End If

    If swModel.GetType <> swDocumentTypes_e.swDocASSEMBLY Then
        MsgBox "Активный документ не является сборкой.", vbExclamation
        Exit Sub
    End If

    Set swAssy = swModel

    Dim assemblyPath As String
    Dim assemblyName As String

    assemblyPath = swModel.GetPathName

    If Len(assemblyPath) = 0 Then
        MsgBox "Сначала сохраните сборку.", vbExclamation
        Exit Sub
    End If

    assemblyName = GetFileNameWithoutExtension(assemblyPath)

    BaseExportFolder = _
        "C:\temp\" & _
        CleanFileName(assemblyName)

    CreateFolderIfNeeded BaseExportFolder

    LogFilePath = BaseExportFolder & "\AssemblyExport.log"
    InitLog
    DebugLog "============================================================"
    DebugLog "START EXPORT"
    DebugLog "Assembly: " & assemblyPath
    DebugLog "Export folder: " & BaseExportFolder

    Set ExportedParts = CreateObject("Scripting.Dictionary")
    Set OverallSpecification = CreateObject("Scripting.Dictionary")
    Set SubassemblyData = CreateObject("Scripting.Dictionary")

    SavedCount = 0
    SkippedCount = 0
    ErrorCount = 0

    SuppressedCount = 0
    EnvelopeCount = 0
    ExcludedFromBOMCount = 0
    ProcessedPartCount = 0
    ProcessedSubassemblyCount = 0
    FoundComponentCount = 0

    ProgressCurrent = 0
    ProgressTotal = GetTotalComponentCount(swAssy)
    If ProgressTotal < 1 Then ProgressTotal = 1

    Set ProgressForm = New frmProgress
    ProgressForm.StartProgress ProgressTotal
    ProgressForm.UpdateStatus "Подготовка сборки..."

    ' ------------------------------------------------------------------------
    ' Решаем все Lightweight-компоненты.
    ' Важно: лог уже инициализирован, поэтому ошибка этого вызова
    ' гарантированно попадет в AssemblyExport.log.
    ' ------------------------------------------------------------------------
    DebugLog "STEP: ResolveAllLightWeightComponents"

    On Error Resume Next
    Err.Clear
    swAssy.ResolveAllLightWeightComponents True

    If Err.number <> 0 Then
        DebugLog "ResolveAllLightWeightComponents ERROR: " & _
                 Err.number & " - " & Err.Description
        Err.Clear
    Else
        DebugLog "ResolveAllLightWeightComponents OK"
    End If

    Err.Clear
    swModel.ForceRebuild3 False

    If Err.number <> 0 Then
        DebugLog "ForceRebuild3 ERROR: " & _
                 Err.number & " - " & Err.Description
        Err.Clear
    Else
        DebugLog "ForceRebuild3 OK"
    End If

    On Error GoTo MainError

    DebugLog "STEP: Resolve finished"

    ProgressForm.UpdateStatus "Обработка компонентов..."

    DebugLog "STEP: Before ProcessAssembly"

    Dim testComponents As Variant

    On Error Resume Next
    Err.Clear
    testComponents = swAssy.GetComponents(False)

    If Err.number <> 0 Then

        DebugLog "GetComponents ERROR: " & _
                 Err.number & " - " & Err.Description
        Err.Clear

    ElseIf IsEmpty(testComponents) Then

        DebugLog "GetComponents returned EMPTY"

    Else

        DebugLog "GetComponents count: " & _
                 (UBound(testComponents) - LBound(testComponents) + 1)

    End If

    On Error GoTo MainError

    ProcessAssembly _
        swAssy, _
        "", _
        BaseExportFolder

    ProgressForm.UpdateStatus "Создание общей спецификации Excel..."
    CreateOverallExcelSpecification

    ProgressForm.UpdateStatus "Создание спецификаций подсборок..."
    CreateAllSubassemblySpecifications

    DebugLog "SUMMARY: Found=" & FoundComponentCount & _
             " | Parts=" & ProcessedPartCount & _
             " | Subassemblies=" & ProcessedSubassemblyCount & _
             " | Saved=" & SavedCount & _
             " | Skipped=" & SkippedCount & _
             " | Errors=" & ErrorCount

    DebugLog "END EXPORT"

    ProgressForm.FinishProgress
    Set ProgressForm = Nothing

    Dim msg As String

    msg = "Обработка завершена." & vbCrLf & vbCrLf
    msg = msg & "Экспортировано X_T: " & SavedCount & vbCrLf
    msg = msg & "Пропущено компонентов: " & SkippedCount & vbCrLf
    msg = msg & "Ошибок: " & ErrorCount & vbCrLf & vbCrLf
    msg = msg & "Найдено компонентов: " & FoundComponentCount & vbCrLf
    msg = msg & "Обработано деталей: " & ProcessedPartCount & vbCrLf
    msg = msg & "Обработано подсборок: " & ProcessedSubassemblyCount & vbCrLf & vbCrLf
    msg = msg & "Причины пропуска:" & vbCrLf
    msg = msg & "  Подавлено: " & SuppressedCount & vbCrLf
    msg = msg & "  Конверт: " & EnvelopeCount & vbCrLf
    msg = msg & "  Исключено из спецификации: " & ExcludedFromBOMCount & vbCrLf & vbCrLf
    msg = msg & "Папка:" & vbCrLf & BaseExportFolder

    MsgBox msg, vbInformation, "Экспорт завершён"
    Exit Sub

MainError:

    ErrorCount = ErrorCount + 1
    DebugLog "!!! MAIN ERROR: " & Err.number & " - " & Err.Description

    On Error Resume Next
    If Not ProgressForm Is Nothing Then
        ProgressForm.FinishProgress
        Set ProgressForm = Nothing
    End If
    On Error GoTo 0

    MsgBox _
        "Ошибка выполнения:" & vbCrLf & _
        Err.number & " - " & Err.Description, _
        vbCritical, _
        "Ошибка"

End Sub


Private Sub InitLog()

    On Error Resume Next

    If Len(LogFilePath) = 0 Then Exit Sub

    Dim f As Integer
    f = FreeFile
    Open LogFilePath For Output As #f
    Print #f, "AssemblyExport log"
    Print #f, "Started: " & Format(Now, "yyyy-mm-dd hh:nn:ss")
    Print #f, ""
    Close #f

    On Error GoTo 0

End Sub


Private Sub DebugLog(ByVal messageText As String)

    On Error Resume Next

    If Len(LogFilePath) = 0 Then Exit Sub

    Dim f As Integer
    f = FreeFile
    Open LogFilePath For Append As #f
    Print #f, Format(Now, "yyyy-mm-dd hh:nn:ss") & " | " & messageText
    Close #f

    On Error GoTo 0

End Sub


Private Function ComponentLogName(ByVal swComp As SldWorks.Component2) As String

    On Error Resume Next

    If swComp Is Nothing Then
        ComponentLogName = "<Nothing>"
        Exit Function
    End If

    ComponentLogName = swComp.Name2 & _
        " | Config=" & swComp.ReferencedConfiguration & _
        " | Path=" & swComp.GetPathName

    On Error GoTo 0

End Function


Private Function GetTotalComponentCount( _
    ByVal assembly As SldWorks.AssemblyDoc) As Long

    On Error GoTo CountError

    Dim components As Variant
    components = assembly.GetComponents(False)

    If IsEmpty(components) Then
        GetTotalComponentCount = 0
        Exit Function
    End If

    GetTotalComponentCount = UBound(components) - LBound(components) + 1
    Exit Function

CountError:
    GetTotalComponentCount = 0

End Function


Private Sub UpdateExportProgress(ByVal swComp As SldWorks.Component2)

    On Error Resume Next

    Dim nameText As String

    nameText = swComp.Name2

    If Len(Trim(nameText)) = 0 Then
        nameText = GetFileNameWithoutExtension(swComp.GetPathName)
    End If

    If ProgressForm Is Nothing Then Exit Sub

    ProgressForm.UpdateProgress _
        ProgressCurrent, _
        "Обработка: " & nameText

    On Error GoTo 0

End Sub


' ============================================================================
' РЕКУРСИВНАЯ ОБРАБОТКА СБОРКИ
' ============================================================================

Private Sub ProcessAssembly( _
    ByVal currentAssembly As SldWorks.AssemblyDoc, _
    ByVal currentSubassemblyKey As String, _
    ByVal assemblyFolder As String)

    On Error GoTo ProcessAssemblyError

    DebugLog "PROCESS ASSEMBLY: START"

    Dim currentModel As SldWorks.ModelDoc2
    Dim swConfigMgr As SldWorks.ConfigurationManager
    Dim swConfig As SldWorks.Configuration
    Dim rootComp As SldWorks.Component2
    Dim components As Variant

    ' GetRootComponent3 вызывается через ActiveConfiguration.
    ' Это корректный API-путь для получения корневого Component2.
    Set currentModel = currentAssembly

    If currentModel Is Nothing Then
        DebugLog "ERROR: currentModel is Nothing"
        Exit Sub
    End If

    Set swConfigMgr = currentModel.ConfigurationManager

    If swConfigMgr Is Nothing Then
        DebugLog "ERROR: ConfigurationManager is Nothing"
        Exit Sub
    End If

    Set swConfig = swConfigMgr.ActiveConfiguration

    If swConfig Is Nothing Then
        DebugLog "ERROR: ActiveConfiguration is Nothing"
        Exit Sub
    End If

    DebugLog "Active configuration: " & swConfig.Name
    DebugLog "Getting RootComponent3 from ActiveConfiguration..."

    Set rootComp = swConfig.GetRootComponent3(True)

    If rootComp Is Nothing Then
        DebugLog "ERROR: ActiveConfiguration.GetRootComponent3 returned Nothing"
        Exit Sub
    End If

    DebugLog "RootComponent3 OK: " & rootComp.Name2
    DebugLog "Getting root children..."

    components = rootComp.GetChildren

    If IsEmpty(components) Then
        DebugLog "ERROR: rootComp.GetChildren returned EMPTY"
        Exit Sub
    End If

    DebugLog "Children count: " & _
             (UBound(components) - LBound(components) + 1)

    Dim i As Long
    Dim swComp As SldWorks.Component2

    For i = LBound(components) To UBound(components)
    
        Set swComp = components(i)
    
        If Not swComp Is Nothing Then
    
            FoundComponentCount = FoundComponentCount + 1
    
            ' Каждый найденный компонент считается обработанным
            ProgressCurrent = ProgressCurrent + 1
    
            UpdateExportProgress swComp
    
            ProcessComponentRecursive _
                swComp, _
                currentSubassemblyKey, _
                assemblyFolder
    
        Else

            DebugLog "WARNING: component index " & i & " is Nothing"

        End If

    Next i

    DebugLog "PROCESS ASSEMBLY: END"
    Exit Sub

ProcessAssemblyError:

    ErrorCount = ErrorCount + 1
    DebugLog "!!! PROCESS ASSEMBLY ERROR !!!"
    DebugLog "Err.Number = " & CStr(Err.number)
    DebugLog "Err.Description = [" & Err.Description & "]"
    DebugLog "Err.Source = [" & Err.Source & "]"

End Sub


' ============================================================================
' ОБРАБОТКА КОМПОНЕНТА
' ============================================================================

Private Sub ProcessComponentRecursive( _
    ByVal swComp As SldWorks.Component2, _
    ByVal parentSubassemblyKey As String, _
    ByVal parentFolder As String)

    On Error GoTo ComponentError

    If swComp Is Nothing Then
        DebugLog "SKIP: component is Nothing"
        Exit Sub
    End If

    DebugLog "COMPONENT: " & ComponentLogName(swComp)

    If Not ShouldProcessComponent(swComp) Then
        DebugLog "SKIP BY FILTER: " & ComponentLogName(swComp)
        Exit Sub
    End If

    Dim modelPath As String

    modelPath = swComp.GetPathName

    If Len(modelPath) = 0 Then
        DebugLog "SKIP: empty path | " & ComponentLogName(swComp)
        Exit Sub
    End If

    Dim swModelType As Long

    swModelType = _
        GetComponentDocumentType(swComp)

    If swModelType = swDocumentTypes_e.swDocPART Then

        DebugLog "TYPE PART: " & modelPath
        ProcessPartComponent _
            swComp, _
            parentSubassemblyKey, _
            parentFolder

        Exit Sub

    End If

    If swModelType = swDocumentTypes_e.swDocASSEMBLY Then

        DebugLog "TYPE ASSEMBLY: " & modelPath
        ProcessSubassemblyComponent _
            swComp, _
            parentSubassemblyKey, _
            parentFolder

        Exit Sub

    End If

    Exit Sub


ComponentError:

    ErrorCount = ErrorCount + 1
    DebugLog "!!! COMPONENT ERROR: " & ComponentLogName(swComp) & " | " & Err.number & " - " & Err.Description

End Sub


' ============================================================================
' ФИЛЬТР КОМПОНЕНТОВ
' ============================================================================

Private Function ShouldProcessComponent( _
    ByVal swComp As SldWorks.Component2) As Boolean

    ShouldProcessComponent = False

    If swComp Is Nothing Then Exit Function

    On Error GoTo FilterError

    DebugLog "CHECK: " & ComponentLogName(swComp)

    ' Погашенные компоненты пропускаем
    If swComp.IsSuppressed Then

        SkippedCount = SkippedCount + 1
        SuppressedCount = SuppressedCount + 1

        DebugLog "SKIP SUPPRESSED: " & ComponentLogName(swComp)

        Exit Function

    End If

    ' Envelope-компоненты пропускаем
    If swComp.IsEnvelope Then

        SkippedCount = SkippedCount + 1
        EnvelopeCount = EnvelopeCount + 1

        DebugLog "SKIP ENVELOPE: " & ComponentLogName(swComp)

        Exit Function

    End If

    ' Исключенные из спецификации пропускаем
    If swComp.ExcludeFromBOM Then

        SkippedCount = SkippedCount + 1
        ExcludedFromBOMCount = ExcludedFromBOMCount + 1

        DebugLog "SKIP EXCLUDE FROM BOM: " & ComponentLogName(swComp)

        Exit Function

    End If
    
    
    ' ------------------------------------------------------------------------
    ' ПРОВЕРКА ПУТИ ФАЙЛА
    ' ------------------------------------------------------------------------

    Dim mainAssemblyPath As String
    Dim mainAssemblyFolder As String

    Dim componentPath As String
    Dim componentFolder As String


    mainAssemblyPath = _
        swModel.GetPathName

    mainAssemblyFolder = _
        Left( _
            mainAssemblyPath, _
            InStrRev(mainAssemblyPath, "\"))


    componentPath = _
        swComp.GetPathName

    componentFolder = _
        Left( _
            componentPath, _
            InStrRev(componentPath, "\"))


    mainAssemblyFolder = _
        LCase(mainAssemblyFolder)

    componentFolder = _
        LCase(componentFolder)


    If InStr( _
        componentFolder, _
        mainAssemblyFolder) <> 1 Then

        SkippedCount = _
            SkippedCount + 1
        
        DebugLog "SKIP NOT FROM ROOT FOLDER: " & ComponentLogName(swComp)
        
        Exit Function

    End If

    ShouldProcessComponent = True

    Exit Function

FilterError:

    ErrorCount = ErrorCount + 1

    DebugLog _
        "!!! FILTER ERROR: " & _
        ComponentLogName(swComp) & _
        " | " & _
        Err.number & _
        " - " & _
        Err.Description

End Function


' ============================================================================
' ОБРАБОТКА ДЕТАЛИ
' ============================================================================

Private Sub ProcessPartComponent( _
    ByVal swComp As SldWorks.Component2, _
    ByVal parentSubassemblyKey As String, _
    ByVal partFolder As String)

    On Error GoTo PartError

    Dim partPath As String

    partPath = swComp.GetPathName

    If Len(partPath) = 0 Then Exit Sub

    ProcessedPartCount = ProcessedPartCount + 1
    DebugLog "PART START: " & partPath & " | Config=" & swComp.ReferencedConfiguration


    Dim partModel As SldWorks.ModelDoc2
    Dim openedByMacro As Boolean

    Set partModel = _
        swApp.GetOpenDocumentByName(partPath)

    openedByMacro = False


    If partModel Is Nothing Then

        Set partModel = swApp.OpenDoc6( _
            partPath, _
            swDocumentTypes_e.swDocPART, _
            swOpenDocOptions_e.swOpenDocOptions_Silent, _
            "", _
            0, _
            0)

        If Not partModel Is Nothing Then
            openedByMacro = True
        End If

    End If


    If partModel Is Nothing Then

        ErrorCount = ErrorCount + 1
        DebugLog "!!! PART OPEN FAILED: " & partPath
        Exit Sub

    End If


    ' ------------------------------------------------------------------------
    ' КОНФИГУРАЦИЯ
    ' ------------------------------------------------------------------------

    Dim configurationName As String

    configurationName = _
        swComp.ReferencedConfiguration

    If Len(configurationName) = 0 Then

        configurationName = _
            partModel.ConfigurationManager.ActiveConfiguration.Name

    End If

    partModel.ShowConfiguration2 configurationName


    ' ------------------------------------------------------------------------
    ' НОВОЕ ИМЯ
    '
    ' Обозначение Наименование (Конфигурация)
    ' ------------------------------------------------------------------------

    Dim designation As String
    Dim partDescription As String

    designation = _
        GetPropertyValue( _
            partModel, _
            configurationName, _
            "Обозначение")

    partDescription = _
        GetPropertyValue( _
            partModel, _
            configurationName, _
            "Наименование")


    Dim formattedPartName As String

    formattedPartName = _
        BuildFormattedName( _
            designation, _
            partDescription, _
            configurationName)


    ' ------------------------------------------------------------------------
    ' ЗАПАСНОЙ ВАРИАНТ
    ' ------------------------------------------------------------------------

    If Len(Trim(formattedPartName)) = 0 Then

        formattedPartName = _
            GetFileNameWithoutExtension(partPath) & _
            "_" & _
            configurationName

    End If


    ' ------------------------------------------------------------------------
    ' РАЗМЕРЫ
    ' ------------------------------------------------------------------------

    Dim lengthMM As Double
    Dim widthMM As Double
    Dim thicknessMM As Double

    GetPartDimensions _
        partModel, _
        lengthMM, _
        widthMM, _
        thicknessMM


    ' ------------------------------------------------------------------------
    ' МАТЕРИАЛ
    ' ------------------------------------------------------------------------

    Dim materialName As String

    materialName = _
        GetMaterialName( _
            partModel, _
            configurationName)


    ' ------------------------------------------------------------------------
    ' ПУТЬ ПОДСБОРКИ
    ' ------------------------------------------------------------------------

    Dim subassemblyDisplayPath As String

    subassemblyDisplayPath = ""

    If Len(parentSubassemblyKey) > 0 Then

        subassemblyDisplayPath = _
            GetSubassemblyDisplayName( _
                parentSubassemblyKey)

    End If


    ' ------------------------------------------------------------------------
    ' КЛЮЧ УНИКАЛЬНОСТИ
    '
    ' ИМЯ НЕ ИСПОЛЬЗУЕМ.
    ' Уникальность по-прежнему:
    '
    ' файл + конфигурация + подсборка
    ' ------------------------------------------------------------------------

    Dim overallKey As String

    overallKey = _
        LCase( _
            partPath & "|" & _
            configurationName & "|" & _
            subassemblyDisplayPath)


    AddPartToSpecification _
        OverallSpecification, _
        overallKey, _
        formattedPartName, _
        configurationName, _
        lengthMM, _
        widthMM, _
        thicknessMM, _
        materialName, _
        subassemblyDisplayPath


    ' ------------------------------------------------------------------------
    ' СПЕЦИФИКАЦИЯ ПОДСБОРКИ
    ' ------------------------------------------------------------------------

    If Len(parentSubassemblyKey) > 0 Then

        If SubassemblyData.Exists(parentSubassemblyKey) Then

            Dim subData As Object

            Set subData = _
                SubassemblyData(parentSubassemblyKey)


            Dim localSpecification As Object

            Set localSpecification = _
                subData("Specification")

            ' Локальная спецификация строится только один раз —
            ' на один экземпляр уникальной подсборки.
            If Not CBool(subData("SpecificationBuilt")) Then

            Dim localKey As String

            localKey = _
                LCase( _
                    partPath & "|" & _
                    configurationName)


            AddPartToSpecification _
                localSpecification, _
                localKey, _
                formattedPartName, _
                configurationName, _
                lengthMM, _
                widthMM, _
                thicknessMM, _
                materialName, _
                ""

            End If

        End If

    End If


    ' ------------------------------------------------------------------------
    ' ЭКСПОРТ X_T
    ' ------------------------------------------------------------------------

    ExportPart _
        partModel, _
        partPath, _
        configurationName, _
        formattedPartName, _
        partFolder


    If openedByMacro Then

        swApp.CloseDoc partModel.GetTitle

    End If

    Exit Sub


PartError:

    ErrorCount = ErrorCount + 1
    DebugLog "!!! PART ERROR: " & partPath & " | " & Err.number & " - " & Err.Description

    On Error Resume Next

    If openedByMacro Then

        If Not partModel Is Nothing Then
            swApp.CloseDoc partModel.GetTitle
        End If

    End If

    On Error GoTo 0

End Sub


' ============================================================================
' ОБРАБОТКА ПОДСБОРКИ
' ============================================================================

Private Sub ProcessSubassemblyComponent( _
    ByVal swComp As SldWorks.Component2, _
    ByVal parentSubassemblyKey As String, _
    ByVal parentFolder As String)

    On Error GoTo SubassemblyError

    Dim assemblyPath As String

    assemblyPath = swComp.GetPathName

    If Len(assemblyPath) = 0 Then Exit Sub

    ProcessedSubassemblyCount = ProcessedSubassemblyCount + 1
    DebugLog "SUBASSEMBLY START: " & assemblyPath & " | Config=" & swComp.ReferencedConfiguration


    Dim configurationName As String

    configurationName = _
        swComp.ReferencedConfiguration


    ' ------------------------------------------------------------------------
    ' УНИКАЛЬНЫЙ КЛЮЧ ПОДСБОРКИ
    '
    ' Полный путь файла + конфигурация
    ' ------------------------------------------------------------------------

    Dim subassemblyKey As String

    subassemblyKey = _
        LCase( _
            assemblyPath & "|" & _
            configurationName)


    ' ------------------------------------------------------------------------
    ' ОТКРЫВАЕМ ПОДСБОРКУ
    ' ------------------------------------------------------------------------

    Dim swSubAssyModel As SldWorks.ModelDoc2
    Dim swSubAssy As SldWorks.AssemblyDoc

    Dim openedByMacro As Boolean

    Set swSubAssyModel = _
        swApp.GetOpenDocumentByName(assemblyPath)

    openedByMacro = False


    If swSubAssyModel Is Nothing Then

        Set swSubAssyModel = swApp.OpenDoc6( _
            assemblyPath, _
            swDocumentTypes_e.swDocASSEMBLY, _
            swOpenDocOptions_e.swOpenDocOptions_Silent, _
            configurationName, _
            0, _
            0)

        If Not swSubAssyModel Is Nothing Then
            openedByMacro = True
        End If

    End If


    If swSubAssyModel Is Nothing Then

        ErrorCount = ErrorCount + 1
        Exit Sub

    End If


    Set swSubAssy = swSubAssyModel


    If Len(configurationName) > 0 Then

        swSubAssyModel.ShowConfiguration2 _
            configurationName

    End If

    ' Принудительно перестраиваем открытую конфигурацию.
    ' Это важно для подсборок, которые были открыты в lightweight-состоянии.
    DebugLog "SUBASSEMBLY: ResolveAllLightWeightComponents | " & assemblyPath & " | Config=" & configurationName

    On Error Resume Next
    Err.Clear
    swSubAssy.ResolveAllLightWeightComponents True

    If Err.number <> 0 Then
        DebugLog "SUBASSEMBLY Resolve ERROR: " & Err.number & " - " & Err.Description
        Err.Clear
    Else
        DebugLog "SUBASSEMBLY Resolve OK"
    End If

    Err.Clear
    swSubAssyModel.ForceRebuild3 False

    If Err.number <> 0 Then
        DebugLog "SUBASSEMBLY ForceRebuild ERROR: " & Err.number & " - " & Err.Description
        Err.Clear
    Else
        DebugLog "SUBASSEMBLY ForceRebuild OK"
    End If

    On Error GoTo SubassemblyError


    ' ------------------------------------------------------------------------
    ' ПОЛУЧАЕМ ОБОЗНАЧЕНИЕ И НАИМЕНОВАНИЕ
    ' ------------------------------------------------------------------------

    Dim designation As String
    Dim assemblyDescription As String

    designation = _
        GetPropertyValue( _
            swSubAssyModel, _
            configurationName, _
            "Обозначение")

    assemblyDescription = _
        GetPropertyValue( _
            swSubAssyModel, _
            configurationName, _
            "Наименование")


    ' ------------------------------------------------------------------------
    ' НОВОЕ ИМЯ ПОДСБОРКИ
    '
    ' Обозначение Наименование (Конфигурация)
    ' ------------------------------------------------------------------------

    Dim subassemblyDisplayName As String

    subassemblyDisplayName = _
        BuildFormattedName( _
            designation, _
            assemblyDescription, _
            configurationName)


    ' ------------------------------------------------------------------------
    ' ЗАПАСНОЙ ВАРИАНТ
    ' ------------------------------------------------------------------------

    If Len(Trim(subassemblyDisplayName)) = 0 Then

        subassemblyDisplayName = _
            GetFileNameWithoutExtension(assemblyPath) & _
            " (" & _
            configurationName & _
            ")"

    End If


    ' ------------------------------------------------------------------------
    ' ПОЛНЫЙ ПУТЬ ПОДСБОРКИ
    ' ------------------------------------------------------------------------

    Dim subassemblyDisplayPath As String

    If Len(parentSubassemblyKey) = 0 Then

        subassemblyDisplayPath = _
            subassemblyDisplayName

    Else

        subassemblyDisplayPath = _
            GetSubassemblyDisplayName( _
                parentSubassemblyKey) & _
            " > " & _
            subassemblyDisplayName

    End If


    ' ------------------------------------------------------------------------
    ' ПАПКА ПОДСБОРКИ
    ' ------------------------------------------------------------------------

    Dim subassemblyFolder As String

    subassemblyFolder = _
        parentFolder & "\" & _
        CleanFileName(subassemblyDisplayName)

    CreateFolderIfNeeded subassemblyFolder


    ' ------------------------------------------------------------------------
    ' СОХРАНЯЕМ ДАННЫЕ ПОДСБОРКИ
    ' ------------------------------------------------------------------------

    If Not SubassemblyData.Exists(subassemblyKey) Then

        Dim data As Object

        Set data = _
            CreateObject("Scripting.Dictionary")


        Dim specification As Object

        Set specification = _
            CreateObject("Scripting.Dictionary")


        data.Add "Name", _
            GetFileNameWithoutExtension(assemblyPath)

        data.Add "Configuration", _
            configurationName

        data.Add "DisplayName", _
            subassemblyDisplayName

        data.Add "Path", _
            subassemblyDisplayPath

        data.Add "Folder", _
            subassemblyFolder

        data.Add "Specification", _
            specification

        ' False = локальная спецификация еще не построена.
        ' После первой полной обработки подсборки станет True.
        data.Add "SpecificationBuilt", _
            False


        SubassemblyData.Add _
            subassemblyKey, _
            data

    End If


    ' ------------------------------------------------------------------------
    ' РЕКУРСИЯ
    ' ------------------------------------------------------------------------

    ProcessAssembly _
        swSubAssy, _
        subassemblyKey, _
        subassemblyFolder

    ' Вторая и последующие вставки этой же подсборки
    ' не должны повторно накапливать ее локальную спецификацию.
    If SubassemblyData.Exists(subassemblyKey) Then
        SubassemblyData(subassemblyKey)("SpecificationBuilt") = True
    End If


    If openedByMacro Then

        swApp.CloseDoc _
            swSubAssyModel.GetTitle

    End If

    Exit Sub


SubassemblyError:

    ErrorCount = ErrorCount + 1
    DebugLog "!!! SUBASSEMBLY ERROR: " & assemblyPath & " | " & Err.number & " - " & Err.Description

    On Error Resume Next

    If openedByMacro Then

        If Not swSubAssyModel Is Nothing Then

            swApp.CloseDoc _
                swSubAssyModel.GetTitle

        End If

    End If

    On Error GoTo 0

End Sub


' ============================================================================
' ДОБАВЛЕНИЕ ДЕТАЛИ В СПЕЦИФИКАЦИЮ
' ============================================================================

Private Sub AddPartToSpecification( _
    ByVal specification As Object, _
    ByVal itemKey As String, _
    ByVal partName As String, _
    ByVal configurationName As String, _
    ByVal lengthMM As Double, _
    ByVal widthMM As Double, _
    ByVal thicknessMM As Double, _
    ByVal materialName As String, _
    ByVal subassemblyName As String)

    If specification.Exists(itemKey) Then

        Dim item As Object

        Set item = _
            specification(itemKey)

        item("Quantity") = _
            item("Quantity") + 1

    Else

        Dim newItem As Object

        Set newItem = _
            CreateObject("Scripting.Dictionary")


        newItem.Add "PartName", _
            partName

        newItem.Add "Configuration", _
            configurationName

        newItem.Add "Quantity", _
            1

        newItem.Add "Length", _
            lengthMM

        newItem.Add "Width", _
            widthMM

        newItem.Add "Rotate", _
            0

        newItem.Add "Thickness", _
            thicknessMM

        newItem.Add "Material", _
            materialName

        newItem.Add "Subassembly", _
            subassemblyName


        specification.Add _
            itemKey, _
            newItem

    End If

End Sub


' ============================================================================
' ЭКСПОРТ X_T
'
' Теперь имя X_T:
'
' Обозначение Наименование (Конфигурация).X_T
' ============================================================================

Private Sub ExportPart( _
    ByVal partModel As SldWorks.ModelDoc2, _
    ByVal partPath As String, _
    ByVal configurationName As String, _
    ByVal formattedPartName As String, _
    ByVal exportFolder As String)

    On Error GoTo ExportError


    Dim baseFileName As String
    Dim exportFileName As String
    Dim exportPath As String


    baseFileName = _
        CleanFileName(formattedPartName)


    Const MAX_FULL_LENGTH As Long = 50
    Const EXTENSION_LEN As Long = 4


    If Len(baseFileName) + EXTENSION_LEN > _
        MAX_FULL_LENGTH Then

        baseFileName = _
            TruncateString( _
                baseFileName, _
                MAX_FULL_LENGTH - EXTENSION_LEN)

    End If


    exportFileName = _
        baseFileName & ".X_T"


    exportPath = _
        exportFolder & "\" & _
        exportFileName


    ' ------------------------------------------------------------------------
    ' УЖЕ ЭКСПОРТИРОВАН
    ' ------------------------------------------------------------------------

    If ExportedParts.Exists( _
        LCase(exportPath)) Then Exit Sub


    If Dir(exportPath) <> "" Then

        ExportedParts.Add _
            LCase(exportPath), _
            True

        Exit Sub

    End If


    partModel.ShowConfiguration2 _
        configurationName


    Dim errors As Long
    Dim warnings As Long
    Dim result As Boolean


    result = _
        partModel.extension.SaveAs( _
            exportPath, _
            swSaveAsVersion_e.swSaveAsCurrentVersion, _
            swSaveAsOptions_e.swSaveAsOptions_Silent, _
            Nothing, _
            errors, _
            warnings)


    If result Then

        SavedCount = _
            SavedCount + 1


        ExportedParts.Add _
            LCase(exportPath), _
            True

    Else

        ErrorCount = _
            ErrorCount + 1

    End If


    Exit Sub


ExportError:

    ErrorCount = _
        ErrorCount + 1

End Sub


Private Sub oldExportPart( _
    ByVal partModel As SldWorks.ModelDoc2, _
    ByVal partPath As String, _
    ByVal configurationName As String, _
    ByVal formattedPartName As String, _
    ByVal exportFolder As String)

    On Error GoTo ExportError


    Dim exportFileName As String

    exportFileName = _
        CleanFileName(formattedPartName) & _
        ".X_T"


    Dim exportPath As String

    exportPath = _
        exportFolder & "\" & _
        exportFileName


    If ExportedParts.Exists( _
        LCase(exportPath)) Then

        DebugLog "EXPORT SKIP already exported: " & exportPath
        Exit Sub

    End If


    If Dir(exportPath) <> "" Then

        ExportedParts.Add _
            LCase(exportPath), _
            True

        DebugLog "EXPORT SKIP file exists: " & exportPath
        Exit Sub

    End If


    partModel.ShowConfiguration2 _
        configurationName


    Dim errors As Long
    Dim warnings As Long
    Dim result As Boolean


    result = partModel.extension.SaveAs( _
        exportPath, _
        swSaveAsVersion_e.swSaveAsCurrentVersion, _
        swSaveAsOptions_e.swSaveAsOptions_Silent, _
        Nothing, _
        errors, _
        warnings)


    If result Then

        SavedCount = SavedCount + 1
        DebugLog "EXPORT OK: " & exportPath & " | errors=" & errors & " | warnings=" & warnings

        ExportedParts.Add _
            LCase(exportPath), _
            True

    Else

        ErrorCount = ErrorCount + 1
        DebugLog "EXPORT FAILED: " & exportPath & " | errors=" & errors & " | warnings=" & warnings

    End If

    Exit Sub


ExportError:

    ErrorCount = ErrorCount + 1
    DebugLog "!!! EXPORT ERROR: " & exportPath & " | " & Err.number & " - " & Err.Description

End Sub


' ============================================================================
' РАЗМЕРЫ ДЕТАЛИ
' ============================================================================

Private Sub GetPartDimensions( _
    ByVal partModel As SldWorks.ModelDoc2, _
    ByRef lengthMM As Double, _
    ByRef widthMM As Double, _
    ByRef thicknessMM As Double)

    On Error GoTo DimensionError

    lengthMM = 0
    widthMM = 0
    thicknessMM = 0


    Dim bodies As Variant

    bodies = _
        partModel.GetBodies2( _
            swBodyType_e.swSolidBody, _
            False)


    If IsEmpty(bodies) Then Exit Sub

    If UBound(bodies) < LBound(bodies) Then Exit Sub


    Dim swBody As SldWorks.Body2

    Set swBody = _
        bodies(LBound(bodies))


    If swBody Is Nothing Then Exit Sub


    Dim box As Variant

    box = swBody.GetBodyBox


    If IsEmpty(box) Then Exit Sub


    Dim xSize As Double
    Dim ySize As Double
    Dim zSize As Double


    xSize = _
        Abs(box(3) - box(0)) * 1000#

    ySize = _
        Abs(box(4) - box(1)) * 1000#

    zSize = _
        Abs(box(5) - box(2)) * 1000#


    Dim sizes(0 To 2) As Double

    sizes(0) = xSize
    sizes(1) = ySize
    sizes(2) = zSize


    Dim i As Long
    Dim j As Long
    Dim tmp As Double


    For i = 0 To 1

        For j = i + 1 To 2

            If sizes(j) > sizes(i) Then

                tmp = sizes(i)

                sizes(i) = sizes(j)
                sizes(j) = tmp

            End If

        Next j

    Next i


    lengthMM = Round(sizes(0), 2)
    widthMM = Round(sizes(1), 2)
    thicknessMM = Round(sizes(2), 2)

    Exit Sub


DimensionError:

    lengthMM = 0
    widthMM = 0
    thicknessMM = 0

End Sub


' ============================================================================
' МАТЕРИАЛ
' ============================================================================

Private Function GetMaterialName( _
    ByVal partModel As SldWorks.ModelDoc2, _
    ByVal configurationName As String) As String

    On Error GoTo MaterialError


    Dim value As String
    Dim resolvedValue As String
    Dim wasResolved As Boolean

    Dim propMgr As CustomPropertyManager


    ' ------------------------------------------------------------------------
    ' СВОЙСТВО КОНФИГУРАЦИИ
    ' ------------------------------------------------------------------------

    Set propMgr = _
        partModel.extension.CustomPropertyManager( _
            configurationName)


    If Not propMgr Is Nothing Then

        value = ""
        resolvedValue = ""
        wasResolved = False


        propMgr.Get4 _
            "МАТЕРИАЛ", _
            False, _
            value, _
            resolvedValue


        If Len(Trim(resolvedValue)) > 0 Then

            GetMaterialName = _
                Trim(resolvedValue)

            Exit Function

        End If


        If Len(Trim(value)) > 0 Then

            GetMaterialName = _
                Trim(value)

            Exit Function

        End If

    End If


    ' ------------------------------------------------------------------------
    ' ОБЩЕЕ СВОЙСТВО
    ' ------------------------------------------------------------------------

    Set propMgr = _
        partModel.extension.CustomPropertyManager("")


    If Not propMgr Is Nothing Then

        value = ""
        resolvedValue = ""
        wasResolved = False


        propMgr.Get4 _
            "МАТЕРИАЛ", _
            False, _
            value, _
            resolvedValue


        If Len(Trim(resolvedValue)) > 0 Then

            GetMaterialName = _
                Trim(resolvedValue)

            Exit Function

        End If


        If Len(Trim(value)) > 0 Then

            GetMaterialName = _
                Trim(value)

            Exit Function

        End If

    End If


    ' ------------------------------------------------------------------------
    ' МАТЕРИАЛ SOLIDWORKS
    ' ------------------------------------------------------------------------

    Dim materialId As String

    materialId = _
        partModel.GetMaterialIdName2( _
            configurationName)


    If Len(Trim(materialId)) > 0 Then

        GetMaterialName = _
            Trim(materialId)

        Exit Function

    End If


    GetMaterialName = ""

    Exit Function


MaterialError:

    GetMaterialName = ""

End Function


' ============================================================================
' ПОЛУЧЕНИЕ СВОЙСТВА
'
' Сначала конфигурация, затем общее свойство.
' ============================================================================

Private Function GetPropertyValue( _
    ByVal model As SldWorks.ModelDoc2, _
    ByVal configurationName As String, _
    ByVal propertyName As String) As String

    On Error GoTo PropertyError


    Dim propMgr As CustomPropertyManager

    Dim value As String
    Dim resolvedValue As String
    Dim wasResolved As Boolean


    ' ------------------------------------------------------------------------
    ' СВОЙСТВО КОНФИГУРАЦИИ
    ' ------------------------------------------------------------------------

    Set propMgr = _
        model.extension.CustomPropertyManager( _
            configurationName)


    If Not propMgr Is Nothing Then

        value = ""
        resolvedValue = ""


        wasResolved = _
            propMgr.Get4( _
                propertyName, _
                False, _
                value, _
                resolvedValue)


        If Len(Trim(resolvedValue)) > 0 Then

            GetPropertyValue = _
                Trim(resolvedValue)

            Exit Function

        End If


        If Len(Trim(value)) > 0 Then

            GetPropertyValue = _
                Trim(value)

            Exit Function

        End If

    End If


    ' ------------------------------------------------------------------------
    ' ОБЩЕЕ СВОЙСТВО
    ' ------------------------------------------------------------------------

    Set propMgr = _
        model.extension.CustomPropertyManager("")


    If Not propMgr Is Nothing Then

        value = ""
        resolvedValue = ""


        wasResolved = _
            propMgr.Get4( _
                propertyName, _
                False, _
                value, _
                resolvedValue)


        If Len(Trim(resolvedValue)) > 0 Then

            GetPropertyValue = _
                Trim(resolvedValue)

            Exit Function

        End If


        If Len(Trim(value)) > 0 Then

            GetPropertyValue = _
                Trim(value)

            Exit Function

        End If

    End If


    GetPropertyValue = ""

    Exit Function


PropertyError:

    GetPropertyValue = ""

End Function


' ============================================================================
' ФОРМИРОВАНИЕ ИМЕНИ
'
' Формат:
'
' Обозначение Наименование (Конфигурация)
'
' Например:
'
' 26019.325117.005 Антресоль (00)
' ============================================================================

Private Function BuildFormattedName( _
    ByVal designation As String, _
    ByVal itemName As String, _
    ByVal configurationName As String) As String

    Dim result As String

    result = ""


    If Len(Trim(designation)) > 0 Then

        result = Trim(designation)

    End If


    If Len(Trim(itemName)) > 0 Then

        If Len(result) > 0 Then
            result = result & " "
        End If

        result = _
            result & _
            Trim(itemName)

    End If


    If Len(Trim(configurationName)) > 0 Then

        If Len(result) > 0 Then
            result = result & " "
        End If

        result = _
            result & _
            "(" & _
            Trim(configurationName) & _
            ")"

    End If


    BuildFormattedName = result

End Function


' ============================================================================
' ОПРЕДЕЛЕНИЕ ТИПА КОМПОНЕНТА
' ============================================================================

Private Function GetComponentDocumentType( _
    ByVal swComp As SldWorks.Component2) As Long

    On Error GoTo TypeError


    Dim path As String

    path = swComp.GetPathName


    If Len(path) = 0 Then

        GetComponentDocumentType = 0
        Exit Function

    End If


    Dim extension As String

    extension = _
        LCase$( _
            Mid$( _
                path, _
                InStrRev(path, ".") + 1))


    Select Case extension

        Case "sldprt"

            GetComponentDocumentType = _
                swDocumentTypes_e.swDocPART


        Case "sldasm"

            GetComponentDocumentType = _
                swDocumentTypes_e.swDocASSEMBLY


        Case Else

            GetComponentDocumentType = 0

    End Select


    Exit Function


TypeError:

    GetComponentDocumentType = 0

End Function


' ============================================================================
' ПОЛУЧЕНИЕ ИМЕНИ ПОДСБОРКИ ПО КЛЮЧУ
' ============================================================================

Private Function GetSubassemblyDisplayName( _
    ByVal subassemblyKey As String) As String

    On Error GoTo DisplayError


    If SubassemblyData.Exists(subassemblyKey) Then

        Dim data As Object

        Set data = _
            SubassemblyData(subassemblyKey)


        GetSubassemblyDisplayName = _
            data("Path")

    Else

        GetSubassemblyDisplayName = ""

    End If


    Exit Function


DisplayError:

    GetSubassemblyDisplayName = ""

End Function


' ============================================================================
' ОСНОВНАЯ EXCEL-СПЕЦИФИКАЦИЯ
' ============================================================================

Private Sub CreateOverallExcelSpecification()

    On Error GoTo ExcelError


    Dim excelApp As Object
    Dim wb As Object
    Dim ws As Object


    Set excelApp = _
        CreateObject("Excel.Application")


    excelApp.Visible = False
    excelApp.DisplayAlerts = False


    Set wb = _
        excelApp.Workbooks.Add


    Set ws = _
        wb.Worksheets(1)


    ws.Name = "Спецификация"


    ws.Cells(1, 1).value = "№"
    ws.Cells(1, 2).value = "Наименование"
    ws.Cells(1, 3).value = "Длина"
    ws.Cells(1, 4).value = "Ширина"
    ws.Cells(1, 5).value = "Кол-во"
    ws.Cells(1, 6).value = "Повернуть"
    ws.Cells(1, 7).value = "Толщина"
    ws.Cells(1, 8).value = "Материал"
    ws.Cells(1, 9).value = "Подсборка"


    WriteSpecificationToSheet _
        ws, _
        OverallSpecification, _
        True


    Dim assemblyName As String

    assemblyName = _
        GetFileNameWithoutExtension( _
            swModel.GetPathName)


    Dim excelPath As String

    excelPath = _
        BaseExportFolder & "\" & _
        CleanFileName(assemblyName) & _
        ".xlsx"


    wb.SaveAs excelPath, 51


    wb.Close False
    excelApp.Quit


    Set ws = Nothing
    Set wb = Nothing
    Set excelApp = Nothing


    Exit Sub


ExcelError:

    ErrorCount = ErrorCount + 1

    On Error Resume Next

    If Not wb Is Nothing Then
        wb.Close False
    End If

    If Not excelApp Is Nothing Then
        excelApp.Quit
    End If

    On Error GoTo 0

End Sub


' ============================================================================
' ВСЕ СПЕЦИФИКАЦИИ ПОДСБОРОК
' ============================================================================

Private Sub CreateAllSubassemblySpecifications()

    On Error GoTo SubExcelError


    Dim key As Variant


    For Each key In SubassemblyData.Keys

        CreateSubassemblyExcelSpecification _
            CStr(key), _
            SubassemblyData(key)

    Next key


    Exit Sub


SubExcelError:

    ErrorCount = ErrorCount + 1

End Sub


' ============================================================================
' СПЕЦИФИКАЦИЯ ПОДСБОРКИ
' ============================================================================

Private Sub CreateSubassemblyExcelSpecification( _
    ByVal subassemblyKey As String, _
    ByVal data As Object)

    On Error GoTo ExcelError


    Dim excelApp As Object
    Dim wb As Object
    Dim ws As Object


    Set excelApp = _
        CreateObject("Excel.Application")


    excelApp.Visible = False
    excelApp.DisplayAlerts = False


    Set wb = _
        excelApp.Workbooks.Add


    Set ws = _
        wb.Worksheets(1)


    ws.Name = _
        CleanExcelSheetName( _
            data("DisplayName"))


    ws.Cells(1, 1).value = "№"
    ws.Cells(1, 2).value = "Наименование"
    ws.Cells(1, 3).value = "Длина"
    ws.Cells(1, 4).value = "Ширина"
    ws.Cells(1, 5).value = "Кол-во"
    ws.Cells(1, 6).value = "Повернуть"
    ws.Cells(1, 7).value = "Толщина"
    ws.Cells(1, 8).value = "Материал"


    WriteSpecificationToSheet _
        ws, _
        data("Specification"), _
        False


    Dim excelPath As String

    excelPath = _
        data("Folder") & "\" & _
        CleanFileName( _
            data("DisplayName")) & _
        ".xlsx"


    wb.SaveAs excelPath, 51


    wb.Close False
    excelApp.Quit


    Set ws = Nothing
    Set wb = Nothing
    Set excelApp = Nothing


    Exit Sub


ExcelError:

    ErrorCount = ErrorCount + 1

    On Error Resume Next

    If Not wb Is Nothing Then
        wb.Close False
    End If

    If Not excelApp Is Nothing Then
        excelApp.Quit
    End If

    On Error GoTo 0

End Sub


' ============================================================================
' ЗАПИСЬ СПЕЦИФИКАЦИИ В EXCEL
' ============================================================================

Private Sub WriteSpecificationToSheet( _
    ByVal ws As Object, _
    ByVal specification As Object, _
    ByVal includeSubassembly As Boolean)

    On Error GoTo WriteError


    Dim row As Long

    row = 2


    Dim number As Long

    number = 1


    Dim key As Variant
    Dim item As Object


    For Each key In specification.Keys

        Set item = _
            specification(key)


        ws.Cells(row, 1).value = number

        ws.Cells(row, 2).value = _
            item("PartName")

        ws.Cells(row, 3).value = _
            item("Length")

        ws.Cells(row, 4).value = _
            item("Width")

        ws.Cells(row, 5).value = _
            item("Quantity")

        ws.Cells(row, 6).value = _
            item("Rotate")

        ws.Cells(row, 7).value = _
            item("Thickness")

        ws.Cells(row, 8).value = _
            item("Material")


        If includeSubassembly Then

            ws.Cells(row, 9).value = _
                item("Subassembly")

        End If


        row = row + 1
        number = number + 1

    Next key


    ' ------------------------------------------------------------------------
    ' ЗАГОЛОВОК
    ' ------------------------------------------------------------------------

    ws.Rows(1).Font.Bold = True


    ' ------------------------------------------------------------------------
    ' ШИРИНА КОЛОНОК
    ' ------------------------------------------------------------------------

    ws.Columns("A").ColumnWidth = 6
    ws.Columns("B").ColumnWidth = 45
    ws.Columns("C").ColumnWidth = 12
    ws.Columns("D").ColumnWidth = 12
    ws.Columns("E").ColumnWidth = 10
    ws.Columns("F").ColumnWidth = 12
    ws.Columns("G").ColumnWidth = 12
    ws.Columns("H").ColumnWidth = 20


    If includeSubassembly Then

        ws.Columns("I").ColumnWidth = 50

    End If


    ' ------------------------------------------------------------------------
    ' ЧИСЛОВОЙ ФОРМАТ
    ' ------------------------------------------------------------------------

    If row > 2 Then

        ws.Range( _
            ws.Cells(2, 3), _
            ws.Cells(row - 1, 4)).NumberFormat = "0.00"


        ws.Range( _
            ws.Cells(2, 7), _
            ws.Cells(row - 1, 7)).NumberFormat = "0.00"

    End If


    ' ------------------------------------------------------------------------
    ' ГРАНИЦЫ
    ' ------------------------------------------------------------------------

    Dim lastColumn As Long


    If includeSubassembly Then
        lastColumn = 9
    Else
        lastColumn = 8
    End If


    If row > 2 Then

        With ws.Range( _
            ws.Cells(1, 1), _
            ws.Cells(row - 1, lastColumn)).Borders

            .LineStyle = 1
            .Weight = 2

        End With

    End If


    ' ------------------------------------------------------------------------
    ' AUTO FILTER
    ' ------------------------------------------------------------------------

    On Error Resume Next

    If ws.AutoFilterMode Then
        ws.AutoFilterMode = False
    End If

    On Error GoTo WriteError


    Dim filterLastRow As Long

    filterLastRow = row - 1

    If filterLastRow < 2 Then
        filterLastRow = 2
    End If


    ws.Range( _
        ws.Cells(1, 1), _
        ws.Cells(filterLastRow, lastColumn)).AutoFilter


    ' ------------------------------------------------------------------------
    ' ЗАКРЕПЛЕНИЕ ПЕРВОЙ СТРОКИ
    ' ------------------------------------------------------------------------

    ws.Activate

    ws.Application.ActiveWindow.SplitRow = 1
    ws.Application.ActiveWindow.FreezePanes = True


    Exit Sub


WriteError:

    ErrorCount = ErrorCount + 1

End Sub


' ============================================================================
' СОЗДАНИЕ ПАПКИ
' ============================================================================

Private Sub CreateFolderIfNeeded( _
    ByVal folderPath As String)

    On Error Resume Next


    If Dir(folderPath, vbDirectory) = "" Then

        MkDir folderPath

    End If


    On Error GoTo 0

End Sub


' ============================================================================
' ОЧИСТКА ИМЕНИ ФАЙЛА / ПАПКИ
' ============================================================================

Private Function CleanFileName( _
    ByVal fileName As String) As String

    Dim badChars As Variant
    Dim ch As Variant


    badChars = Array( _
        "\", _
        "/", _
        ":", _
        "*", _
        "?", _
        """", _
        "<", _
        ">", _
        "|", _
        "[", _
        "]", _
        "{", _
        "}", _
        "(", _
        ")", _
        "%", _
        "#")


    CleanFileName = Trim(fileName)


    For Each ch In badChars

        CleanFileName = _
            Replace( _
                CleanFileName, _
                CStr(ch), _
                "_")

    Next ch


    Do While InStr( _
        CleanFileName, _
        "  ") > 0

        CleanFileName = _
            Replace( _
                CleanFileName, _
                "  ", _
                " ")

    Loop


    Do While Len(CleanFileName) > 0 And _
        (Right(CleanFileName, 1) = "." Or _
         Right(CleanFileName, 1) = " ")

        CleanFileName = _
            Left( _
                CleanFileName, _
                Len(CleanFileName) - 1)

    Loop


    If Len(CleanFileName) = 0 Then

        CleanFileName = "_"

    End If

End Function


' ============================================================================
' ОЧИСТКА ИМЕНИ ЛИСТА EXCEL
' ============================================================================

Private Function CleanExcelSheetName( _
    ByVal sheetName As String) As String

    Dim badChars As Variant
    Dim ch As Variant


    badChars = Array( _
        ":", _
        "\", _
        "/", _
        "?", _
        "*", _
        "[", _
        "]")


    CleanExcelSheetName = _
        Trim(sheetName)


    For Each ch In badChars

        CleanExcelSheetName = _
            Replace( _
                CleanExcelSheetName, _
                CStr(ch), _
                "_")

    Next ch


    If Len(CleanExcelSheetName) > 31 Then

        CleanExcelSheetName = _
            Left( _
                CleanExcelSheetName, _
                31)

    End If


    If Len(CleanExcelSheetName) = 0 Then

        CleanExcelSheetName = _
            "Specification"

    End If

End Function


' ============================================================================
' ИМЯ ФАЙЛА БЕЗ РАСШИРЕНИЯ
' ============================================================================

Private Function GetFileNameWithoutExtension( _
    ByVal filePath As String) As String

    Dim fileName As String


    fileName = _
        Mid$( _
            filePath, _
            InStrRev(filePath, "\") + 1)


    If InStrRev(fileName, ".") > 0 Then

        fileName = _
            Left$( _
                fileName, _
                InStrRev(fileName, ".") - 1)

    End If


    GetFileNameWithoutExtension = _
        fileName

End Function

' ============================================================================
' ОБРЕЗКА СТРОКИ
' ============================================================================

Private Function TruncateString( _
    ByVal s As String, _
    ByVal maxLen As Long) As String

    If Len(s) <= maxLen Then

        TruncateString = s

    Else

        TruncateString = _
            Left$(s, maxLen)

    End If

End Function



