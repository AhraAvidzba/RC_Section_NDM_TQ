VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "CCoupledFlatAssemblyKernel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ============================================================================
' Необязательное ускорение кинематики, касательной, сборки и проекции уравнений ASD
' ============================================================================
' Загружает только проверенную библиотеку своей разрядности из папки книги.
' Геометрия, тензоры и накопитель принадлежат расчётному ядру. При отсутствии
' библиотеки или отказе вызова они обрабатываются штатной процедурой VBA.

Private Declare PtrSafe Function LoadLibraryExW Lib "kernel32" (ByVal name As LongPtr, ByVal reserved As LongPtr, ByVal flags As Long) As LongPtr
Private Declare PtrSafe Function GetProcAddress Lib "kernel32" (ByVal library As LongPtr, ByVal name As String) As LongPtr
Private Declare PtrSafe Function FreeLibrary Lib "kernel32" (ByVal library As LongPtr) As Long
Private Declare PtrSafe Function CryptHashCertificate2 Lib "crypt32" (ByVal algorithm As LongPtr, ByVal flags As Long, _
        ByVal reserved As LongPtr, ByRef data As Byte, ByVal length As Long, ByRef hash As Byte, ByRef size As Long) As Long
Private Declare PtrSafe Function DispCallFunc Lib "oleaut32" (ByVal instance As LongPtr, ByVal entrypoint As LongPtr, _
        ByVal convention As Long, ByVal returnType As Integer, ByVal argumentCount As Long, ByRef firstType As Integer, _
        ByRef firstPointer As LongPtr, ByRef result As Variant) As Long

Private Const PACK_SHA256_32 As String = "F48B2F00F46EFE64B2FCD295F50D583D75ADD7637CA84C530E05D9C1292C3884"
Private Const PACK_SHA256_64 As String = "968AD853EF69BF2837E37CEC50534E7271B122286978EED25A0B25B5EC4D4A05"
Private Const KERNEL_SHA256_32 As String = "B3143CFB48996E53055B437A8AA60E622252F10322920C403E785B65BAEFEA6C"
Private Const KERNEL_V2_SHA256_32 As String = "D04ACC89FF5B9645C0B69A6292653F9927C7AB0190529E185B02588A609600F9"
Private Const KERNEL_V3_SHA256_32 As String = "48EE3C954A87673C03B219AF19755987C0D7F8BBCA259D1468594CF008D835B1"
Private Const KERNEL_V4_SHA256_32 As String = "80930E580671128095CC95692D3DCFAD53B5B9203104D673381087F9F54B2CE4"
Private Const LOAD_PACK_DEPENDENCIES As Long = &H900 ' Зависимости ищутся в папке проверенного файла и System32.
Private Const STDCALL As Long = 4
Private Const ARGUMENT_COUNT As Long = 17

Private mLibrary As LongPtr, mEntry As LongPtr, mProjectionEntry As LongPtr, mSpectralEntry As LongPtr
Private mPointStrainEntry As LongPtr, mProjectorEntry As LongPtr
Private mBatches As Long, mProjections As Long, mSpectralTangents As Long, mPointStrainBatches As Long
Private mProjectorSets As Long

' Проверяет файл перед загрузкой. Блокировка записи сохраняется до открытия модуля системой.
Friend Sub TryLoad(ByVal folder As String)
    If mLibrary <> 0 Then Exit Sub
    If Len(folder) < 3 Then Exit Sub
    If Mid$(folder, 2, 2) <> ":\" Then Exit Sub
    #If Win64 Then
        LoadVerified folder & "\NdmAsdAssembly64.dll", "NdmAssemblePointsV1", PACK_SHA256_64, 8704
    #Else
        If LoadSpatialPackage(folder & "\NdmAsdKernel32V4.dll", KERNEL_V4_SHA256_32, 17920, True) Then Exit Sub
        If LoadSpatialPackage(folder & "\NdmAsdKernel32V3.dll", KERNEL_V3_SHA256_32, 15360, False) Then Exit Sub
        LoadVerified folder & "\NdmAsdKernel32V2.dll", "_NdmAssemblePointsV1@68", KERNEL_V2_SHA256_32, 12800
        If mLibrary <> 0 Then
            mProjectionEntry = GetProcAddress(mLibrary, "_NdmProjectEquationsV1@76")
            mSpectralEntry = GetProcAddress(mLibrary, "_NdmSpectralTangentV1@24")
            If mProjectionEntry <> 0 And mSpectralEntry <> 0 Then Exit Sub
            ReleaseLibrary
        End If
        LoadVerified folder & "\NdmAsdKernel32.dll", "_NdmAssemblePointsV1@68", KERNEL_SHA256_32, 9216
        If mLibrary <> 0 Then
            mProjectionEntry = GetProcAddress(mLibrary, "_NdmProjectEquationsV1@76")
            If mProjectionEntry <> 0 Then Exit Sub
            ReleaseLibrary
        End If
        LoadVerified folder & "\NdmAsdAssembly32.dll", "_NdmAssemblePointsV1@68", PACK_SHA256_32, 7168
    #End If
End Sub

' Проверяет полный набор операций выбранного пакета x86 перед передачей его расчётному ядру.
Private Function LoadSpatialPackage(ByVal path As String, ByVal expected As String, ByVal fileSize As Long, _
        ByVal withProjectors As Boolean) As Boolean
    LoadVerified path, "_NdmAssemblePointsV1@68", expected, fileSize
    If mLibrary = 0 Then Exit Function
    mProjectionEntry = GetProcAddress(mLibrary, "_NdmProjectEquationsV1@76")
    mSpectralEntry = GetProcAddress(mLibrary, "_NdmSpectralTangentV1@24")
    mPointStrainEntry = GetProcAddress(mLibrary, "_NdmPointStrainV1@52")
    If withProjectors Then mProjectorEntry = GetProcAddress(mLibrary, "_NdmPrepareProjectorsV1@36")
    LoadSpatialPackage = (mProjectionEntry <> 0 And mSpectralEntry <> 0 And mPointStrainEntry <> 0 And _
        (Not withProjectors Or mProjectorEntry <> 0))
    If Not LoadSpatialPackage Then ReleaseLibrary
End Function

' Проверяет конкретный выпуск и разрешает его вычислительную точку входа.
Private Sub LoadVerified(ByVal path As String, ByVal symbol As String, ByVal expected As String, ByVal fileSize As Long)
    Dim channel As Long, opened As Boolean, data() As Byte
    On Error GoTo Finished
    channel = FreeFile
    Open path For Binary Access Read Lock Write As #channel
    opened = True
    If LOF(channel) <> fileSize Then GoTo Finished
    ReDim data(0 To fileSize - 1)
    Get #channel, , data
    If StrComp(FileDigest(data), expected, vbBinaryCompare) <> 0 Then GoTo Finished
    mLibrary = LoadLibraryExW(StrPtr(path), 0, LOAD_PACK_DEPENDENCIES)
    If mLibrary <> 0 Then
        mEntry = GetProcAddress(mLibrary, symbol)
        If mEntry = 0 Then ReleaseLibrary
    End If
    If opened Then Close #channel
    Exit Sub
Finished:
    Dim number As Long, source As String, description As String
    number = Err.Number: source = Err.Source: description = Err.Description
    On Error Resume Next
    If opened Then Close #channel
    ReleaseLibrary
    On Error GoTo 0
    If number = 18 Then Err.Raise number, source, description
End Sub

' Возвращает SHA-256 файла по системному алгоритму, без сторонних компонентов.
Private Function FileDigest(ByRef data() As Byte) As String
    Dim name As String: name = "SHA256"
    Dim digest(0 To 31) As Byte, size As Long: size = 32
    If CryptHashCertificate2(StrPtr(name), 0, 0, data(0), UBound(data) + 1, digest(0), size) = 0 Then Exit Function
    If size <> 32 Then Exit Function
    Dim i As Long
    For i = 0 To 31: FileDigest = FileDigest & Right$("0" & Hex$(digest(i)), 2): Next i
End Function

' Признак доступности проверенного адреса процедуры.
Friend Property Get Available() As Boolean
    Available = (mEntry <> 0)
End Property

' Считает успешно собранные пакеты, в том числе когда дальше потребовался резервный расчёт.
Friend Property Get Batches() As Long
    Batches = mBatches
End Property

' Проекция использует проверенный режим округления VBA x86.
Friend Property Get ProjectionAvailable() As Boolean
    ProjectionAvailable = (mProjectionEntry <> 0)
End Property

' Возвращает число успешно вычисленных проекций.
Friend Property Get Projections() As Long
    Projections = mProjections
End Property

' Сообщает о наличии спектральной операции в проверенном пакете.
Friend Property Get SpectralTangentAvailable() As Boolean
    SpectralTangentAvailable = (mSpectralEntry <> 0)
End Property

' Считает матрицы алгоритмической касательной, собранные библиотекой.
Friend Property Get SpectralTangents() As Long
    SpectralTangents = mSpectralTangents
End Property

' Возвращает число наборов полиномиальных проекторов, подготовленных библиотекой.
Friend Property Get ProjectorSets() As Long
    ProjectorSets = mProjectorSets
End Property

' Получает три проектора из готового тензора и его главных значений. Отказ передаёт пробу VBA.
Friend Function TryPrepareProjectors(ByVal stress As LongPtr, ByVal values As LongPtr, ByVal projectors As LongPtr, _
        ByVal signGapRatio As Double, ByVal principalGapRatio As Double, ByVal tolerance As Double) As Boolean
    If mProjectorEntry = 0 Then Exit Function
    Dim arguments(0 To 5) As Variant
    arguments(0) = stress: arguments(1) = values: arguments(2) = projectors
    arguments(3) = signGapRatio: arguments(4) = principalGapRatio: arguments(5) = tolerance
    TryPrepareProjectors = TryInvoke(mProjectorEntry, arguments)
    If TryPrepareProjectors Then mProjectorSets = mProjectorSets + 1
End Function

' Сообщает о наличии пакетной кинематики сечения в проверенной библиотеке.
Friend Property Get PointStrainAvailable() As Boolean
    PointStrainAvailable = (mPointStrainEntry <> 0)
End Property

' Считает успешные вызовы пакетной кинематики, включая читающие пробы.
Friend Property Get PointStrainBatches() As Long
    PointStrainBatches = mPointStrainBatches
End Property

' Передаёт неизменяемые операторы и тензорный буфер текущей пробы. Буфер читается только после успеха.
Friend Function TryPointStrains(ByVal count As Long, ByVal fieldCount As Long, ByVal gradientBase As Long, _
        ByVal onlyWeighted As Boolean, ByVal field As LongPtr, ByVal x As LongPtr, ByVal y As LongPtr, _
        ByVal weights As LongPtr, ByVal operators As LongPtr, ByVal activity As LongPtr, _
        ByVal localDegrees As LongPtr, ByVal globalDegrees As LongPtr, ByVal strains As LongPtr) As Boolean
    If mPointStrainEntry = 0 Then Exit Function
    Dim arguments(0 To 12) As Variant
    arguments(0) = count: arguments(1) = fieldCount: arguments(2) = gradientBase: arguments(3) = Abs(CLng(onlyWeighted))
    arguments(4) = field: arguments(5) = x: arguments(6) = y: arguments(7) = weights: arguments(8) = operators
    arguments(9) = activity: arguments(10) = localDegrees: arguments(11) = globalDegrees: arguments(12) = strains
    TryPointStrains = TryInvoke(mPointStrainEntry, arguments)
    If TryPointStrains Then
        mPointStrainBatches = mPointStrainBatches + 1
    Else
        mPointStrainEntry = 0 ' Остальные операции библиотеки сохраняют собственные точки входа.
    End If
End Function

' Собирает матрицу из готовых спектральных величин. Напряжения и история материала остаются в VBA.
Friend Function TryAssembleSpectral(ByVal elastic As LongPtr, ByVal initial As LongPtr, ByVal nominal As LongPtr, _
        ByVal jacobian As LongPtr, ByVal projectors As LongPtr, ByVal tangent As LongPtr) As Boolean
    If mSpectralEntry = 0 Then Exit Function
    Dim arguments(0 To 5) As Variant
    arguments(0) = elastic: arguments(1) = initial: arguments(2) = nominal
    arguments(3) = jacobian: arguments(4) = projectors: arguments(5) = tangent
    TryAssembleSpectral = TryInvoke(mSpectralEntry, arguments)
    If TryAssembleSpectral Then
        mSpectralTangents = mSpectralTangents + 1
    Else
        mSpectralEntry = 0
    End If
End Function

' Передаёт адреса непрерывных чисел Windows ABI. Пакетный вызов не меняет входы.
Friend Function TryAssemble(ByVal count As Long, ByVal pointCount As Long, ByVal stride As Long, ByVal gradientBase As Long, _
        ByVal points As LongPtr, ByVal activity As LongPtr, ByVal localDegrees As LongPtr, ByVal globalDegrees As LongPtr, _
        ByVal firstComponents As LongPtr, ByVal secondComponents As LongPtr, ByVal weights As LongPtr, ByVal operators As LongPtr, _
        ByVal shapes As LongPtr, ByVal central As LongPtr, ByVal derivative As LongPtr, ByVal slope As LongPtr, _
        ByVal accumulator As LongPtr) As Boolean
    If mEntry = 0 Then Exit Function
    Dim arguments(0 To ARGUMENT_COUNT - 1) As Variant
    arguments(0) = count: arguments(1) = pointCount: arguments(2) = stride: arguments(3) = gradientBase
    arguments(4) = points: arguments(5) = activity: arguments(6) = localDegrees: arguments(7) = globalDegrees
    arguments(8) = firstComponents: arguments(9) = secondComponents: arguments(10) = weights: arguments(11) = operators
    arguments(12) = shapes: arguments(13) = central: arguments(14) = derivative: arguments(15) = slope: arguments(16) = accumulator
    TryAssemble = TryInvoke(mEntry, arguments)
    If TryAssemble Then
        mBatches = mBatches + 1
    Else
        ReleaseLibrary
    End If
End Function

' Передаёт существующие массивы и рабочий буфер проекции без выделения памяти в библиотеке.
Friend Function TryProject(ByVal physical As Long, ByVal size As Long, ByVal columns As Long, ByVal withMatrix As Boolean, _
        ByVal forceTolerance As Double, ByVal controlTolerance As Double, ByVal raw As LongPtr, ByVal tangent As LongPtr, _
        ByVal right As LongPtr, ByVal first As LongPtr, ByVal last As LongPtr, ByVal projector As LongPtr, ByVal forces As LongPtr, _
        ByVal residual As LongPtr, ByVal matrix As LongPtr, ByVal reduced As LongPtr, ByVal reducedLength As Long) As Boolean
    If mProjectionEntry = 0 Then Exit Function
    Dim arguments(0 To ARGUMENT_COUNT - 1) As Variant
    arguments(0) = physical: arguments(1) = size: arguments(2) = columns: arguments(3) = Abs(CLng(withMatrix))
    arguments(4) = forceTolerance: arguments(5) = controlTolerance: arguments(6) = raw: arguments(7) = tangent
    arguments(8) = right: arguments(9) = first: arguments(10) = last: arguments(11) = projector: arguments(12) = forces
    arguments(13) = residual: arguments(14) = matrix: arguments(15) = reduced: arguments(16) = reducedLength
    TryProject = TryInvoke(mProjectionEntry, arguments)
    If TryProject Then
        mProjections = mProjections + 1
    Else
        mProjectionEntry = 0
    End If
End Function

' Вызывает функцию Windows с проверенной сигнатурой и целочисленным признаком результата.
Private Function TryInvoke(ByVal entry As LongPtr, ByRef arguments() As Variant) As Boolean
    Dim kinds(0 To ARGUMENT_COUNT - 1) As Integer, pointers(0 To ARGUMENT_COUNT - 1) As LongPtr, result As Variant, i As Long
    Dim lastArgument As Long: lastArgument = UBound(arguments)
    For i = 0 To lastArgument
        kinds(i) = VarType(arguments(i)): pointers(i) = VarPtr(arguments(i))
    Next i
    On Error GoTo FailedDispatch
    If DispCallFunc(0, entry, STDCALL, vbLong, lastArgument + 1, kinds(0), pointers(0), result) = 0 Then
        If VarType(result) = vbLong Then TryInvoke = (result = 1)
    End If
    Exit Function
FailedDispatch:
    If Err.Number = 18 Then Err.Raise Err.Number, Err.Source, Err.Description
End Function

' Освобождает системный модуль после завершения расчёта или при отказе вызова.
Private Sub ReleaseLibrary()
    mEntry = 0: mProjectionEntry = 0: mSpectralEntry = 0: mPointStrainEntry = 0: mProjectorEntry = 0
    If mLibrary <> 0 Then FreeLibrary mLibrary
    mLibrary = 0
End Sub

' Закрывает библиотеку, когда последний владелец расчётного контекста освобождает ядро.
Private Sub Class_Terminate()
    ReleaseLibrary
End Sub
