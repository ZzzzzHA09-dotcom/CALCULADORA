# CALCULADORA
you're welcome b*tch
Dim contadorAC As Integer

Option Explicit

' Guarda la última operación ejecutada
Public UltimaOperacion As String

' ====== CONFIGURACIÓN DE RANGOS ======
Private Function RngA() As Range: Set RngA = Range("B12:D16"): End Function
Private Function RngB() As Range: Set RngB = Range("G12:I16"): End Function
Private Function RngEscalar() As Range: Set RngEscalar = Range("E16"): End Function
Private Function RngSalida() As Range: Set RngSalida = Range("D5:F9"): End Function

' ====== UTILIDADES ======
Private Function LeerMatriz(rng As Range) As Variant
    Dim v, i As Long, j As Long
    Dim filas As Long, cols As Long
    filas = rng.Rows.Count: cols = rng.Columns.Count
    v = rng.Value ' 1-based 2D
    
    Dim M() As Double
    ReDim M(1 To filas, 1 To cols)
    
    For i = 1 To filas
        For j = 1 To cols
            If IsEmpty(v(i, j)) Or v(i, j) = "" Then
                M(i, j) = 0        ' vacío ? 0
            ElseIf IsNumeric(v(i, j)) Then
                M(i, j) = CDbl(v(i, j))
            Else
                Err.Raise vbObjectError + 1000, , "Valor no numérico en " & rng.Cells(i, j).Address(False, False)
            End If
        Next j
    Next i
    LeerMatriz = M
End Function

Private Function MismoTamano(A As Variant, B As Variant) As Boolean
    MismoTamano = (UBound(A, 1) = UBound(B, 1)) And (UBound(A, 2) = UBound(B, 2))
End Function

' ====== OPERACIONES MATRICES ======
Private Function SumarM(A As Variant, B As Variant) As Variant
    Dim i As Long, j As Long, R As Variant
    ReDim R(1 To UBound(A, 1), 1 To UBound(A, 2))
    For i = 1 To UBound(A, 1)
        For j = 1 To UBound(A, 2)
            R(i, j) = A(i, j) + B(i, j)
        Next j
    Next i
    SumarM = R
End Function

Private Function RestarM(A As Variant, B As Variant) As Variant
    Dim i As Long, j As Long, R As Variant
    ReDim R(1 To UBound(A, 1), 1 To UBound(A, 2))
    For i = 1 To UBound(A, 1)
        For j = 1 To UBound(A, 2)
            R(i, j) = A(i, j) - B(i, j)
        Next j
    Next i
    RestarM = R
End Function

Private Function EscalarM(A As Variant, k As Double) As Variant
    Dim i As Long, j As Long, R As Variant
    ReDim R(1 To UBound(A, 1), 1 To UBound(A, 2))
    For i = 1 To UBound(A, 1)
        For j = 1 To UBound(A, 2)
            R(i, j) = A(i, j) * k
        Next j
    Next i
    EscalarM = R
End Function

Private Function TranspuestaM(A As Variant) As Variant
    Dim i As Long, j As Long, R As Variant
    ReDim R(1 To UBound(A, 2), 1 To UBound(A, 1))
    For i = 1 To UBound(A, 1)
        For j = 1 To UBound(A, 2)
            R(j, i) = A(i, j)
        Next j
    Next i
    TranspuestaM = R
End Function

' ====== MOSTRAR RESULTADO EN PANTALLA DINÁMICA ======
Private Sub PintarEnPantallaMatriz(M As Variant)
    Dim filas As Long, cols As Long
    filas = UBound(M, 1)
    cols = UBound(M, 2)
    
    Dim ws As Worksheet
    Set ws = ThisWorkbook.ActiveSheet
    
    ' limpiar un área grande para que no queden residuos (ej. D5:H11)
    ' pintar resultado empezando en D5
    Dim i As Long, j As Long
    For i = 1 To filas
        For j = 1 To cols
            If M(i, j) = 0 Then
                ws.Cells(5 + i - 1, 4 + j - 1).Value = ""   ' fila 5 = D, col 4 = columna D
            Else
                ws.Cells(5 + i - 1, 4 + j - 1).Value = M(i, j)
            End If
        Next j
    Next i
End Sub

' ====== MACROS DE BOTONES ======
Public Sub SumarMatrices()
    On Error GoTo ErrHandler
    Dim A As Variant, B As Variant, R As Variant
    A = LeerMatriz(RngA)
    B = LeerMatriz(RngB)
    
    If Not MismoTamano(A, B) Then
        MsgBox "? Error: Las matrices deben tener el mismo tamaño para sumarse.", vbCritical
        Exit Sub
    End If
    
    R = SumarM(A, B)
    PintarEnPantallaMatriz R
    
    UltimaOperacion = "SUMA"
    Exit Sub
ErrHandler:
    MsgBox "? " & Err.Description, vbCritical
End Sub

Public Sub RestarMatrices()
    On Error GoTo ErrHandler
    Dim A As Variant, B As Variant, R As Variant
    A = LeerMatriz(RngA)
    B = LeerMatriz(RngB)
    
    If Not MismoTamano(A, B) Then
        MsgBox "? Error: Las matrices deben tener el mismo tamaño para restarse.", vbCritical
        Exit Sub
    End If
    
    R = RestarM(A, B)
    PintarEnPantallaMatriz R
    
    UltimaOperacion = "RESTA"
    Exit Sub
ErrHandler:
    MsgBox "? " & Err.Description, vbCritical
End Sub

Public Sub EscalarMatriz()
    On Error GoTo ErrHandler
    Dim A As Variant, R As Variant
    Dim k As Double
    
    A = LeerMatriz(RngA)
    
    If Not IsNumeric(RngEscalar.Value) Or RngEscalar.Value = "" Then
        MsgBox "? Error: Debes ingresar un número escalar en " & RngEscalar.Address(False, False) & ".", vbCritical
        Exit Sub
    End If
    k = CDbl(RngEscalar.Value)
    
    R = EscalarM(A, k)
    PintarEnPantallaMatriz R
    
    UltimaOperacion = "ESCALAR"
    Exit Sub
ErrHandler:
    MsgBox "? " & Err.Description, vbCritical
End Sub

' ====== TRANSPOSTA ======
Public Sub Transpuesta()
    Dim A As Variant
    Dim i As Long, j As Long
    Dim result() As Double
    
    ' Tomar matriz A
    A = RngA.Value
    
    ' Definir resultado invertido
    ReDim result(1 To UBound(A, 2), 1 To UBound(A, 1))
    
    ' Calcular transpuesta
    For i = 1 To UBound(A, 1)
        For j = 1 To UBound(A, 2)
            result(j, i) = A(i, j)
        Next j
    Next i
    
    ' Mostrar resultado
    PintarEnPantallaMatriz result
    
    UltimaOperacion = "T"
    
    ' --- Easter Egg ---
    If contadorAC >= 3 Then
        MsgBox "?? Calculadora creada por Zahir ??", vbInformation, "Easter Egg"
        contadorAC = 0
    End If
End Sub
Public Sub AC()
    On Error Resume Next
    RngA.Value = ""
    RngB.Value = ""
    RngSalida.Value = ""
    RngEscalar.Value = ""
    On Error GoTo 0
    
    UltimaOperacion = ""
    
    ' --- Easter Egg ---
    contadorAC = contadorAC + 1
End Sub

' ====== BOTÓN "=" ======
Public Sub Igual()
    Select Case UltimaOperacion
        Case "SUMA": Call SumarMatrices
        Case "RESTA": Call RestarMatrices
        Case "ESCALAR": Call EscalarMatriz
        Case "TRANSPUESTA": Call Transpuesta
        Case Else
            MsgBox "? No hay ninguna operación previa para repetir.", vbExclamation
    End Select
End Sub
