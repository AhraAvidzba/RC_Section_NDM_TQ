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
' Необязательное ускорение сборки пространственной касательной ASD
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
Private Const LOAD_PACK_DEPENDENCIES As Long = &H900 ' Зависимости ищутся в папке проверенного файла и System32.
Private Const STDCALL As Long = 4
Private Const ARGUMENT_COUNT As Long = 17

Private mLibrary As LongPtr, mEntry As LongPtr, mBatches As Long

' Проверяет файл перед загрузкой. Блокировка записи сохраняется до открытия модуля системой.
Friend Sub TryLoad(ByVal folder As String)
    If mLibrary <> 0 Then Exit Sub
    If Len(folder) < 3 Then Exit Sub
    If Mid$(folder, 2, 2) <> ":\" Then Exit Sub
    Dim path As String, symbol As String, expected As String, fileSize As Long
    #If Win64 Then
        path = folder & "\NdmAsdAssembly64.dll": symbol = "NdmAssemblePointsV1"
        expected = PACK_SHA256_64: fileSize = 8704
    #Else
        path = folder & "\NdmAsdAssembly32.dll": symbol = "_NdmAssemblePointsV1@68"
        expected = PACK_SHA256_32: fileSize = 7168
    #End If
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
    Dim kinds(0 To ARGUMENT_COUNT - 1) As Integer, pointers(0 To ARGUMENT_COUNT - 1) As LongPtr, result As Variant, i As Long
    For i = 0 To ARGUMENT_COUNT - 1
        kinds(i) = VarType(arguments(i)): pointers(i) = VarPtr(arguments(i))
    Next i
    On Error GoTo FailedDispatch
    If DispCallFunc(0, mEntry, STDCALL, vbLong, ARGUMENT_COUNT, kinds(0), pointers(0), result) = 0 Then
        If VarType(result) = vbLong Then TryAssemble = (result = 1)
    End If
    If TryAssemble Then
        mBatches = mBatches + 1
    Else
        ReleaseLibrary
    End If
    Exit Function
FailedDispatch:
    If Err.Number = 18 Then Err.Raise Err.Number, Err.Source, Err.Description
    ReleaseLibrary
End Function

' Освобождает системный модуль после завершения расчёта или при отказе вызова.
Private Sub ReleaseLibrary()
    mEntry = 0
    If mLibrary <> 0 Then FreeLibrary mLibrary
    mLibrary = 0
End Sub

' Закрывает библиотеку, когда последний владелец расчётного контекста освобождает ядро.
Private Sub Class_Terminate()
    ReleaseLibrary
End Sub
