Option Compare Database
Option Explicit

' ===========================================================================
'  Lottery Combination Generator
'
'  This module contains a comprehensive set of routines for generating
'  lottery combinations based on historical draw statistics, various
'  probability models and configurable lottery rules.  It supports simple
'  (sencilla), multiple and reduced (reducida) bet types for a variety of
'  Spanish lottery games (Primitiva, Euromillones, Bonoloto, Gordo,
'  Eurodreams, etc.).
'
'  **Key Features**
'    •  Parameterised configuration per lottery type including number range,
'       number of picks, parity and high/low bounds, bonus weightings and
'       optional flags for discarding certain patterns (e.g. long runs).
'    •  Calculation of historical statistics such as frequency of each
'       number, last appearance interval, winning streak lengths and
'       co‑occurrence counts for pairs and trios.  These are used to
'       compute individual “scores” and probabilities for each number.
'    •  Probabilistic selection of base numbers and generation of random
'       combinations weighted by the computed probabilities and user
'       controllable temperature.  This allows for more or less diversity
'       depending on the desired risk profile.
'    •  Stratified simple bet generator that enforces parity and high/low
'       quotas according to the configured bonus weights.  A helper
'       function automatically resolves feasible allocations for even‑low
'       (EL), even‑high (EH), odd‑low (OL) and odd‑high (OH) buckets.
'    •  Reduced combination generator with t‑coverage guarantee.  Given a
'       base set of numbers and a minimum number of guaranteed hits, it
'       generates all necessary combinations to ensure that every t‑tuple
'       of the base appears in at least one generated combination.
'    •  Advanced bonus and sum suggestion engine that analyses full
'       historical distributions versus a sliding window and blends them
'       according to a specified weight.  It can output suggested bonus
'       values for parity and low/high distributions as well as suggested
'       sum ranges.
'
'  To use this module in Access, set the global parameters (e.g.
'  `TipoCombinacion`, `UseProbabilisticoMultiple`, `GarantiaAciertos`) and
'  call `GenerarCombinacionesProbables`.  The results are written to the
'  text file specified by `SALIDA_TXT` along with detailed diagnostic
'  information.  See `EjecutarTodo` for an example entry point.
'
'  NOTE: The core algorithm has been left largely intact from the
'  original implementation.  Additional comments and a descriptive header
'  have been added to improve readability and maintainability.  Further
'  refactoring (e.g. breaking up very long procedures or converting
'  duplicated patterns into reusable helpers) could be undertaken if more
'  extensive maintenance is required.
'

Option Compare Database
Option Explicit

' =========================================================
' ===============   CONSTANTES / PARÁMETROS   =============
' =========================================================

Const CANT_COMBINACIONES As Long = 10
Public SALIDA_TXT As String

' Parámetros globales (ajustables por el usuario)
Public TipoCombinacion As String            ' "Sencilla" / "Multiple" / "Reducida"
Public Numeros_para_apuesta_multiple As Long
Public NumListReducidas As Variant          ' base reducida (Variant array de Long)
Public GarantiaAciertos As Long             ' t para la garantía (Reducida)
Public numLimiteApuestas As Long            ' recorte final

' Pesos para normalización del score individual clásico
Const W_FREQ As Double = 0.4
Const W_RECENCY As Double = 0.3
Const W_STREAK As Double = 0.3
Const SCALE_PUNT_INDIV As Double = 100#

' ====== PROBABILIDAD en MODO MULTIPLE ======
Const HALF_LIFE_SORT As Double = 20#        ' vida media de recencia (en sorteos)
Const W_PROB_FREQ As Double = 0.4
Const W_PROB_REC As Double = 0.3
Const W_PROB_STREAK As Double = 0.2
Const W_PROB_PAIR As Double = 0.1
Public UseProbabilisticoMultiple As Boolean  ' activar modo probabilístico

' ===== Ventana reciente =====
Public UseVentanaReciente As Boolean        ' True = usar sólo últimos N sorteos
Public VentanaSorteos As Long               ' tamaño de ventana
Public CompararConVentana As Boolean        ' escribir comparativa en TXT

' ===== Sencilla Inteligente / Ruleta Estratificada =====
Public UseProbabilisticoSencilla As Boolean     ' usa ProbabilidadNumero/score en la selección
Public SencillaEvitarDescartes As Boolean       ' reintenta si puntaje=-1
Public SencillaMaxReintentos As Long            ' p.ej. 300
Public SencillaTemperatura As Double            ' 1=neutro; <1 concentra; >1 diversifica
Public SencillaEstratificada As Boolean         ' True = paridad + bajos/altos por ruleta

' ===== Top de Probabilidades (para Multiple) =====
Public MostrarTopProb As Boolean                ' True = imprime TOP-N por probabilidad en TXT

' ===== Trazas de aciertos históricos por combinación =====
Public TrazarAciertos As Boolean            ' True = añadir traza de aciertos históricos por combinación
Public TrazarSoloMostradas As Boolean       ' True = trazar solo las combinaciones mostradas (top); False = todas las generadas

' =========================================================
' ===================   CONFIG LOTERÍA   ==================
' =========================================================
Type LotteryConfig
    Name As String
    campos() As String
    Tabla As String
    NumMax As Long
    CantNumeros As Long
    Bonificaciones(1 To 20) As Variant
    Flags(1 To 10) As Boolean
    SumaMin As Long
    SumaMax As Long
    SumaDescartar As Long
    BajosMin As Long
    BajosMax As Long
    AltosMin As Long
    AltosMax As Long
    FicheroBonificaciones As String  ' NUEVO: ruta para leer bonificaciones/ sumas
End Type

Dim config As LotteryConfig

' Estadísticas
Dim frecuencia() As Long
Dim intervalo() As Long
Dim ultimos() As Long
Dim rachas() As Long

' Parejas / trios
Dim parejasGlobal As Object     ' Scripting.Dictionary
Dim triosGlobal As Object       ' Scripting.Dictionary

' Máximos para normalizar
Dim maxFrecuencia As Long
Dim maxIntervalo As Long
Dim maxRacha As Long

' Sinergias por número (derivadas de parejas)
Dim pairCount() As Long
Dim maxPairCount As Long

' =========================================================
' =====================   UTILIDADES   ====================
' =========================================================

Private Sub EnsureOutputPath(ByVal fullPath As String)
    Dim fso As Object, folderPath As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    folderPath = fso.GetParentFolderName(fullPath)
    If Len(folderPath) > 0 Then
        If Not fso.FolderExists(folderPath) Then
            fso.CreateFolder folderPath
        End If
    End If
End Sub

Sub AppendToFile(texto As String)
    Dim f As Integer
    If Len(SALIDA_TXT) = 0 Then Exit Sub
    EnsureOutputPath SALIDA_TXT
    f = FreeFile
    Open SALIDA_TXT For Append As #f
    Print #f, texto
    Close #f
End Sub

Private Sub AppendToFileOut2(ByVal outPath As String, ByVal texto As String)
    Dim f As Integer
    If Len(outPath) = 0 Then Exit Sub
    EnsureOutputPath outPath
    f = FreeFile
    Open outPath For Append As #f
    Print #f, texto
    Close #f
End Sub

Function Min(a As Variant, b As Variant) As Variant
    If a < b Then Min = a Else Min = b
End Function

Function Max(a As Variant, b As Variant) As Variant
    If a > b Then Max = a Else Max = b
End Function

Sub Swap(a As Variant, b As Variant)
    Dim tmp As Variant
    tmp = a: a = b: b = tmp
End Sub

Function ArrayToString(arr As Variant) As String
    Dim s As String, i As Long
    If IsEmpty(arr) Then ArrayToString = "": Exit Function
    For i = LBound(arr) To UBound(arr)
        s = s & Format(arr(i), "00") & " "
    Next i
    ArrayToString = Trim$(s)
End Function

Function ArrayValido(arr As Variant) As Boolean
    On Error Resume Next
    Dim t As Long
    t = UBound(arr)
    ArrayValido = (Err.Number = 0)
    On Error GoTo 0
End Function

Sub OrdenarArreglo(arr As Variant)
    Dim i As Long, j As Long, low As Long, high As Long
    low = LBound(arr): high = UBound(arr)
    For i = low To high - 1
        For j = i + 1 To high
            If arr(i) > arr(j) Then Swap arr(i), arr(j)
        Next j
    Next i
End Sub

Function OrdenarTres(a As Variant, b As Variant, c As Variant) As String
    Dim nums(0 To 2) As Long
    Dim i As Long, j As Long, tmp As Long
    nums(0) = a: nums(1) = b: nums(2) = c
    For i = 0 To 1
        For j = i + 1 To 2
            If nums(i) > nums(j) Then tmp = nums(i): nums(i) = nums(j): nums(j) = tmp
        Next j
    Next i
    OrdenarTres = Format(nums(0), "00") & "-" & Format(nums(1), "00") & "-" & Format(nums(2), "00")
End Function

Private Function SafeNum(v As Variant, ByRef ok As Boolean) As Long
    ok = False
    If IsNull(v) Then Exit Function
    If Len(Trim$(v & "")) = 0 Then Exit Function
    If Not IsNumeric(v) Then Exit Function
    SafeNum = CLng(v)
    ok = True
End Function

Private Sub ResetConfigFixedArrays()
    Dim i As Long
    For i = LBound(config.Bonificaciones) To UBound(config.Bonificaciones)
        config.Bonificaciones(i) = 0
    Next i
    For i = LBound(config.Flags) To UBound(config.Flags)
        config.Flags(i) = False
    Next i
    config.FicheroBonificaciones = ""
End Sub

Private Function SafeDiv(ByVal a As Double, ByVal b As Double) As Double
    If b <= 0 Then SafeDiv = 0# Else SafeDiv = a / b
End Function

Private Function ExpClamp(ByVal x As Double) As Double
    On Error Resume Next
    ExpClamp = Exp(x)
    If ExpClamp < 0# Then ExpClamp = 0#
    If ExpClamp > 1E+308 Then ExpClamp = 1E+308
    On Error GoTo 0
End Function

Private Function ArrayToSet(ByVal v As Variant) As Object
    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")
    Dim i As Long
    For i = LBound(v) To UBound(v)
        If v(i) <> 0 Then d(CLng(v(i))) = True
    Next i
    Set ArrayToSet = d
End Function

' =========================================================
' ==================   CONFIGURACIONES   ==================
' =========================================================

Public Sub InicializarParam(lotteryType As Long)
    Erase config.campos
    ResetConfigFixedArrays

    Select Case lotteryType
        Case 1: SetConfigPrimitiva
        Case 2: SetConfigEurodreams
        Case 3: SetConfigEuromillones
        Case 4: SetConfigBonoloto
        Case 5: SetConfigGordo
        Case 6: SetConfigEuromillonesEstrellas
        Case 7: SetConfigEurodreamsSuenos
        Case 8: SetConfigGordoClave
        Case Else: SetConfigBonoloto
    End Select

    ReDim frecuencia(1 To config.NumMax)
    ReDim intervalo(1 To config.NumMax)
    ReDim ultimos(1 To config.NumMax)
    ReDim rachas(1 To config.NumMax)

    Set parejasGlobal = CreateObject("Scripting.Dictionary")
    Set triosGlobal = CreateObject("Scripting.Dictionary")

    maxFrecuencia = 0
    maxIntervalo = 0
    maxRacha = 0
    ReDim pairCount(1 To config.NumMax)
    maxPairCount = 0
End Sub

Private Sub SetConfigPrimitiva()
    config.Name = "Primitiva"
    config.campos = Split("N1,N2,N3,N4,N5,N6", ",")
    config.Tabla = "Primitiva1"
    config.NumMax = 49
    config.CantNumeros = 6
    config.Bonificaciones(1) = 100
    config.Flags(1) = True
    config.SumaMin = 161
    config.SumaMax = 179
    config.SumaDescartar = 250
    config.BajosMin = 1: config.BajosMax = 25
    config.AltosMin = 26: config.AltosMax = 49
    config.FicheroBonificaciones = "C:\Lote\Bonos-Primitiva.txt"
End Sub

Private Sub SetConfigEurodreams()
    config.Name = "Eurodreams"
    config.campos = Split("N1,N2,N3,N4,N5,N6", ",")
    config.Tabla = "Eurodreams"
    config.NumMax = 40
    config.CantNumeros = 6
    config.SumaMin = 121: config.SumaMax = 150: config.SumaDescartar = 181
    config.BajosMin = 1: config.BajosMax = 20
    config.AltosMin = 21: config.AltosMax = 40
    config.Bonificaciones(1) = 25330
    config.Bonificaciones(2) = 36000
    config.Bonificaciones(3) = 20000
    config.Bonificaciones(4) = 8000
    config.Bonificaciones(5) = 10670
    config.Bonificaciones(6) = 41330
    config.Bonificaciones(7) = 29330
    config.Bonificaciones(8) = 8000
    config.Flags(1) = True
    config.Flags(2) = True
    config.Flags(3) = True
    config.Flags(4) = True
    config.FicheroBonificaciones = "C:\Lote\Bonos-Eurodreams.txt"
End Sub

Private Sub SetConfigEuromillones()
    config.Name = "Euromillones"
    config.campos = Split("N1,N2,N3,N4,N5", ",")
    config.Tabla = "Euromillones"
    config.NumMax = 50
    config.CantNumeros = 5
    config.SumaMin = 141: config.SumaMax = 150: config.SumaDescartar = 181
    config.BajosMin = 1: config.BajosMax = 25
    config.AltosMin = 26: config.AltosMax = 50
    config.FicheroBonificaciones = "C:\Lote\Bonos-Euromillones.txt"
End Sub

Private Sub SetConfigBonoloto()
    config.Name = "Bonoloto"
    config.campos = Split("N1,N2,N3,N4,N5,N6", ",")
    config.Tabla = "Primitiva1"
    config.NumMax = 49
    config.CantNumeros = 6
    config.SumaMin = 120: config.SumaMax = 179: config.SumaDescartar = 200
    config.BajosMin = 1: config.BajosMax = 25
    config.AltosMin = 26: config.AltosMax = 49
    config.Bonificaciones(1) = 26000
    config.Bonificaciones(2) = 34000
    config.Bonificaciones(3) = 6500
    config.Bonificaciones(4) = 10000
    config.Bonificaciones(5) = 23127
    config.Bonificaciones(6) = 33282
    config.Bonificaciones(7) = 22500
    config.Bonificaciones(8) = 10000
    config.Flags(1) = True
    config.Flags(2) = True
    config.Flags(3) = True
    config.Flags(4) = True
    config.FicheroBonificaciones = "C:\Lote\Bonos-Bonoloto.txt"
End Sub

Private Sub SetConfigGordo()
    config.Name = "Gordo"
    config.campos = Split("N1,N2,N3,N4,N5", ",")
    config.Tabla = "Gordo"
    config.NumMax = 54
    config.CantNumeros = 5
    config.Bonificaciones(1) = 20000
    config.Bonificaciones(2) = 28000
    config.Bonificaciones(3) = 31000
    config.Bonificaciones(4) = 14500
    config.Bonificaciones(5) = 13500
    config.Bonificaciones(6) = 39500
    config.Bonificaciones(7) = 30000
    config.Bonificaciones(8) = 10000
    config.Flags(2) = True
    config.Flags(3) = True
    config.Flags(4) = True
    config.SumaMin = 89
    config.SumaMax = 218
    config.SumaDescartar = 220
    config.BajosMin = 1
    config.BajosMax = 27
    config.AltosMin = 28
    config.AltosMax = 54
    config.FicheroBonificaciones = "C:\Lote\Bonos-Gordo.txt"
End Sub

Private Sub SetConfigEuromillonesEstrellas()
    config.Name = "Euromillones Estrellas"
    config.campos = Split("E1,E2", ",")
    config.Tabla = "Euromillones"
    config.NumMax = 12
    config.CantNumeros = 2
    config.FicheroBonificaciones = "C:\Lote\Bonos-Euromillones-Estrellas.txt"
End Sub

Private Sub SetConfigEurodreamsSuenos()
    config.Name = "Eurodreams Sueños"
    config.campos = Split("S", ",")
    config.Tabla = "Eurodreams"
    config.NumMax = 5
    config.CantNumeros = 1
    config.FicheroBonificaciones = "C:\Lote\Bonos-Eurodreams-Suenos.txt"
End Sub

Private Sub SetConfigGordoClave()
    config.Name = "Gordo Clave"
    config.campos = Split("Clave", ",")
    config.Tabla = "Gordo"
    config.NumMax = 10
    config.CantNumeros = 1
    config.FicheroBonificaciones = "C:\Lote\Bonos-Gordo-Clave.txt"
End Sub

' =========================================================
' =====================   SQL VENTANA   ===================
' =========================================================

Private Function SQL_Selec(ByVal includeFecha As Boolean, _
                           ByVal orderAsc As Boolean, _
                           ByVal useVentana As Boolean) As String
    Dim camposCsv As String: camposCsv = Join(config.campos, ",")
    Dim sel As String

    If useVentana And VentanaSorteos > 0 Then
        If includeFecha Then
            sel = "SELECT FECHA, " & camposCsv & " FROM (" & _
                  "SELECT TOP " & VentanaSorteos & " FECHA, " & camposCsv & _
                  " FROM " & config.Tabla & " ORDER BY FECHA DESC) AS T"
        Else
            sel = "SELECT " & camposCsv & " FROM (" & _
                  "SELECT TOP " & VentanaSorteos & " FECHA, " & camposCsv & _
                  " FROM " & config.Tabla & " ORDER BY FECHA DESC) AS T"
        End If
        If orderAsc Then sel = sel & " ORDER BY FECHA ASC"
    Else
        If includeFecha Then
            sel = "SELECT FECHA, " & camposCsv & " FROM " & config.Tabla
            If orderAsc Then sel = sel & " ORDER BY FECHA ASC"
        Else
            sel = "SELECT " & camposCsv & " FROM " & config.Tabla
        End If
    End If

    SQL_Selec = sel
End Function

' =========================================================
' =============   CÁLCULOS ESTADÍSTICOS (OPT)   ===========
' =========================================================

Private Sub CalcularFrecuenciasOpt(ByVal useVentana As Boolean)
    Dim dB As DAO.Database, rs As DAO.Recordset
    Dim i As Long, num As Long, ok As Boolean
    maxFrecuencia = 0

    Set dB = CurrentDb
    Set rs = dB.OpenRecordset(SQL_Selec(False, False, useVentana))

    Do While Not rs.EOF
        For i = 0 To UBound(config.campos)
            num = SafeNum(rs.Fields(config.campos(i)).Value, ok)
            If ok Then
                If num >= 1 And num <= config.NumMax Then
                    frecuencia(num) = frecuencia(num) + 1
                    If frecuencia(num) > maxFrecuencia Then maxFrecuencia = frecuencia(num)
                End If
            End If
        Next i
        rs.MoveNext
    Loop
    rs.Close
End Sub

Private Sub CalcularIntervalosOpt(ByVal useVentana As Boolean)
    Dim dB As DAO.Database, rs As DAO.Recordset
    Dim sorteo As Long: sorteo = 0
    Dim i As Long, n As Long, ok As Boolean
    maxIntervalo = 0

    Set dB = CurrentDb
    Set rs = dB.OpenRecordset(SQL_Selec(True, True, useVentana))

    Do While Not rs.EOF
        sorteo = sorteo + 1
        For i = 0 To UBound(config.campos)
            n = SafeNum(rs.Fields(config.campos(i)).Value, ok)
            If ok Then
                If n >= 1 And n <= config.NumMax Then ultimos(n) = sorteo
            End If
        Next i
        rs.MoveNext
    Loop
    rs.Close

    For n = 1 To config.NumMax
        If ultimos(n) > 0 Then intervalo(n) = sorteo - ultimos(n) Else intervalo(n) = sorteo
        If intervalo(n) > maxIntervalo Then maxIntervalo = intervalo(n)
    Next n
End Sub

Private Sub CalcularRachasOpt(ByVal useVentana As Boolean)
    Dim dB As DAO.Database, rs As DAO.Recordset
    Dim present() As Boolean
    Dim current() As Long
    Dim i As Long, n As Long, ok As Boolean
    Dim valN As Long

    ReDim present(1 To config.NumMax)
    ReDim current(1 To config.NumMax)
    For i = 1 To config.NumMax
        rachas(i) = 0
        current(i) = 0
    Next i
    maxRacha = 0

    Set dB = CurrentDb
    Set rs = dB.OpenRecordset(SQL_Selec(True, True, useVentana))

    Do While Not rs.EOF
        For i = 1 To config.NumMax: present(i) = False: Next i
        For i = 0 To UBound(config.campos)
            valN = SafeNum(rs.Fields(config.campos(i)).Value, ok)
            If ok Then
                If valN >= 1 And valN <= config.NumMax Then present(valN) = True
            End If
        Next i

        For n = 1 To config.NumMax
            If present(n) Then
                current(n) = current(n) + 1
                If current(n) > rachas(n) Then
                    rachas(n) = current(n)
                    If rachas(n) > maxRacha Then maxRacha = rachas(n)
                End If
            Else
                current(n) = 0
            End If
        Next n

        rs.MoveNext
    Loop
    rs.Close
End Sub

Private Sub CalcularParejasOpt(ByVal useVentana As Boolean)
    Dim dB As DAO.Database, rs As DAO.Recordset
    Dim tempNums() As Long
    Dim i As Long, j As Long, ok As Boolean, n As Long
    Dim clave As String

    Set dB = CurrentDb
    Set rs = dB.OpenRecordset(SQL_Selec(False, False, useVentana))

    Do While Not rs.EOF
        ReDim tempNums(0 To UBound(config.campos))
        For i = 0 To UBound(config.campos)
            n = SafeNum(rs.Fields(config.campos(i)).Value, ok)
            If ok Then tempNums(i) = n Else tempNums(i) = 0
        Next i

        For i = 0 To UBound(tempNums) - 1
            If tempNums(i) >= 1 Then
                For j = i + 1 To UBound(tempNums)
                    If tempNums(j) >= 1 Then
                        clave = Format(Min(tempNums(i), tempNums(j)), "00") & "-" & _
                                Format(Max(tempNums(i), tempNums(j)), "00")
                        If parejasGlobal.exists(clave) Then
                            parejasGlobal(clave) = parejasGlobal(clave) + 1
                        Else
                            parejasGlobal.Add clave, 1
                        End If
                    End If
                Next j
            End If
        Next i

        rs.MoveNext
    Loop
    rs.Close
End Sub

Private Sub CalcularTriosOpt(ByVal useVentana As Boolean)
    Dim dB As DAO.Database, rs As DAO.Recordset
    Dim tempNums() As Long
    Dim i As Long, j As Long, k2 As Long, ok As Boolean, n As Long
    Dim clave As String

    Set dB = CurrentDb
    Set rs = dB.OpenRecordset(SQL_Selec(False, False, useVentana))

    Do While Not rs.EOF
        ReDim tempNums(0 To UBound(config.campos))
        For i = 0 To UBound(config.campos)
            n = SafeNum(rs.Fields(config.campos(i)).Value, ok)
            If ok Then tempNums(i) = n Else tempNums(i) = 0
        Next i

        For i = 0 To UBound(tempNums) - 2
            If tempNums(i) >= 1 Then
                For j = i + 1 To UBound(tempNums) - 1
                    If tempNums(j) >= 1 Then
                        For k2 = j + 1 To UBound(tempNums)
                            If tempNums(k2) >= 1 Then
                                clave = OrdenarTres(tempNums(i), tempNums(j), tempNums(k2))
                                If triosGlobal.exists(clave) Then
                                    triosGlobal(clave) = triosGlobal(clave) + 1
                                Else
                                    triosGlobal.Add clave, 1
                                End If
                            End If
                        Next k2
                    End If
                Next j
            End If
        Next i

        rs.MoveNext
    Loop
    rs.Close
End Sub

Private Sub RecalcularEstadisticas(ByVal useVentana As Boolean)
    Dim i As Long
    For i = 1 To config.NumMax
        frecuencia(i) = 0
        intervalo(i) = 0
        ultimos(i) = 0
        rachas(i) = 0
    Next i
    Set parejasGlobal = CreateObject("Scripting.Dictionary")
    Set triosGlobal = CreateObject("Scripting.Dictionary")
    maxFrecuencia = 0: maxIntervalo = 0: maxRacha = 0
    ReDim pairCount(1 To config.NumMax): maxPairCount = 0

    CalcularFrecuenciasOpt useVentana
    CalcularIntervalosOpt useVentana
    CalcularRachasOpt useVentana
    CalcularParejasOpt useVentana
    CalcularTriosOpt useVentana

    BuildPairSynergyStats
End Sub

' =========================================================
' ===============   ESCRITURA DE RESÚMENES   ==============
' =========================================================

Private Sub EscribirResumenEstadisticas()
    Dim i As Long, k As Variant, t As Variant

    Dim textoF As String: textoF = "FRECUENCIAS (" & config.Name & "):" & vbCrLf
    For i = 1 To config.NumMax
        textoF = textoF & "Nº " & Format(i, "00") & ": " & frecuencia(i) & vbCrLf
    Next i
    AppendToFile textoF

    Dim textoI As String: textoI = "INTERVALOS (" & config.Name & "):" & vbCrLf
    For i = 1 To config.NumMax
        textoI = textoI & "Nº " & Format(i, "00") & ": " & intervalo(i) & vbCrLf
    Next i
    AppendToFile textoI

    Dim textoR As String: textoR = "RACHAS (" & config.Name & "):" & vbCrLf
    For i = 1 To config.NumMax
        textoR = textoR & "Nº " & Format(i, "00") & ": " & rachas(i) & vbCrLf
    Next i
    AppendToFile textoR

    Dim textoP As String: textoP = "PAREJAS (" & config.Name & "):" & vbCrLf
    For Each k In parejasGlobal.keys
        If parejasGlobal(k) > 1 Then textoP = textoP & k & ": " & parejasGlobal(k) & vbCrLf
    Next k
    AppendToFile textoP

    Dim textoT As String: textoT = "TRIOS (" & config.Name & "):" & vbCrLf
    For Each t In triosGlobal.keys
        If triosGlobal(t) > 1 Then textoT = textoT & t & ": " & triosGlobal(t) & vbCrLf
    Next t
    AppendToFile textoT
End Sub

Private Sub EscribirComparativaBases(ByVal baseFull As Variant, ByVal baseVentana As Variant, _
                                     ByVal nVentana As Long)
    Dim dFull As Object: Set dFull = ArrayToSet(baseFull)
    Dim dVent As Object: Set dVent = ArrayToSet(baseVentana)
    Dim inter As Long: inter = 0
    Dim k As Variant
    For Each k In dFull.keys
        If dVent.exists(k) Then inter = inter + 1
    Next k

    Dim unionSz As Long: unionSz = dFull.count
    For Each k In dVent.keys
        If Not dFull.exists(k) Then unionSz = unionSz + 1
    Next k

    AppendToFile vbCrLf & "=== COMPARATIVA BASES (Ventana ultimos " & nVentana & " sorteos) ==="
    AppendToFile "Base (modo actual): " & ArrayToString(baseFull)
    AppendToFile "Base (ventana)    : " & ArrayToString(baseVentana)
    AppendToFile "Coincidencias     : " & inter & " de " & dFull.count & " (" & _
                 Format(inter * 100# / dFull.count, "0.00") & "%)"
    If unionSz > 0 Then
        AppendToFile "Índice Jaccard   : " & Format(inter * 100# / unionSz, "0.00") & "% (intersección/union)"
    End If
    AppendToFile String(60, "-")
End Sub

' =========================================================
' ===========   PROBABILIDAD / SINERGIAS #MÚLTIPLE   ======
' =========================================================

Public Sub BuildPairSynergyStats()
    Dim n As Long
    If config.NumMax <= 0 Then Exit Sub
    ReDim pairCount(1 To config.NumMax)
    maxPairCount = 0
    If parejasGlobal Is Nothing Then Exit Sub

    Dim k As Variant, a As Long, b As Long, cnt As Long
    For Each k In parejasGlobal.keys
        a = CLng(Left$(k, 2))
        b = CLng(Right$(k, 2))
        cnt = CLng(parejasGlobal(k))
        If a >= 1 And a <= config.NumMax Then pairCount(a) = pairCount(a) + cnt
        If b >= 1 And b <= config.NumMax Then pairCount(b) = pairCount(b) + cnt
    Next k
    For n = 1 To config.NumMax
        If pairCount(n) > maxPairCount Then maxPairCount = pairCount(n)
    Next n
End Sub

Public Function ProbabilidadNumero(ByVal n As Long) As Double
    Dim fNorm As Double, rExp As Double, sNorm As Double, pNorm As Double, z As Double
    fNorm = SafeDiv(frecuencia(n), maxFrecuencia)
    sNorm = SafeDiv(rachas(n), maxRacha)
    pNorm = SafeDiv(pairCount(n), maxPairCount)
    If HALF_LIFE_SORT > 0# And maxIntervalo > 0 Then
        rExp = ExpClamp(-Log(2#) * (intervalo(n) / HALF_LIFE_SORT))
    Else
        rExp = 0#
    End If
    z = (W_PROB_FREQ * fNorm) + (W_PROB_REC * rExp) + (W_PROB_STREAK * sNorm) + (W_PROB_PAIR * pNorm)
    If z < 0# Then z = 0#
    If z > 1# Then z = 1#
    ProbabilidadNumero = z
End Function

' =========================================================
' ==============   SCORES Y SELECCIÓN BASE   ==============
' =========================================================

Function CalcularPuntuacionIndividual(num As Variant) As Variant
    Dim fNorm As Double, rNorm As Double, sNorm As Double
    If maxFrecuencia > 0 Then fNorm = frecuencia(num) / maxFrecuencia Else fNorm = 0
    If maxIntervalo > 0 Then
        rNorm = 1 - (intervalo(num) / maxIntervalo)
        If rNorm < 0 Then rNorm = 0
    Else
        rNorm = 0
    End If
    If maxRacha > 0 Then sNorm = rachas(num) / maxRacha Else sNorm = 0
    CalcularPuntuacionIndividual = (W_FREQ * fNorm) + (W_RECENCY * rNorm) + (W_STREAK * sNorm)
End Function

Function ObtenerNumerosBase() As Variant
    Dim i As Long, n As Long
    Dim cand() As Long
    Dim score() As Double

    If Numeros_para_apuesta_multiple < config.CantNumeros Then Numeros_para_apuesta_multiple = config.CantNumeros
    If Numeros_para_apuesta_multiple > config.NumMax Then Numeros_para_apuesta_multiple = config.NumMax

    ReDim cand(1 To config.NumMax)
    ReDim score(1 To config.NumMax)

    For n = 1 To config.NumMax
        cand(n) = n
        If UseProbabilisticoMultiple Then
            score(n) = ProbabilidadNumero(n)
        Else
            score(n) = CalcularPuntuacionIndividual(n)
        End If
    Next n

    Dim j As Long
    For i = 1 To config.NumMax - 1
        For j = i + 1 To config.NumMax
            If score(j) > score(i) Then
                Swap score(i), score(j)
                Swap cand(i), cand(j)
            End If
        Next j
    Next i

    Dim seleccionados() As Long
    ReDim seleccionados(1 To Numeros_para_apuesta_multiple)
    For i = 1 To Numeros_para_apuesta_multiple
        seleccionados(i) = cand(i)
    Next i

    ObtenerNumerosBase = seleccionados
End Function

' =========================================================
' ================   GENERACIÓN DE JUEGOS   ===============
' =========================================================

Function WeightedSelectFromPool(pool As Variant, ByRef used() As Boolean) As Long
    Dim i As Long, total As Double
    Dim w() As Double
    Dim lb As Long, ub As Long
    lb = LBound(pool): ub = UBound(pool)
    ReDim w(lb To ub)

    total = 0
    For i = lb To ub
        If Not used(i) Then
            If UseProbabilisticoMultiple Then
                w(i) = ProbabilidadNumero(pool(i))
            Else
                w(i) = CalcularPuntuacionIndividual(pool(i))
            End If
            total = total + w(i)
        Else
            w(i) = 0
        End If
    Next i

    If total <= 0 Then
        For i = lb To ub
            If Not used(i) Then WeightedSelectFromPool = i: Exit Function
        Next i
        WeightedSelectFromPool = 0
        Exit Function
    End If

    Dim r As Double: r = Rnd * total
    Dim acum As Double: acum = 0
    For i = lb To ub
        acum = acum + w(i)
        If acum >= r Then WeightedSelectFromPool = i: Exit Function
    Next i

    For i = lb To ub
        If Not used(i) Then WeightedSelectFromPool = i: Exit Function
    Next i

    WeightedSelectFromPool = 0
End Function

Function GenerarCombinacionMultiple(pool As Variant, tam As Long) As Variant
    Dim resultado() As Long
    Dim usado() As Boolean
    Dim punt() As Double
    Dim i As Long, k As Long, idx As Long
    Dim lb As Long, ub As Long

    lb = LBound(pool): ub = UBound(pool)
    ReDim resultado(1 To tam)
    ReDim usado(lb To ub)
    ReDim punt(lb To ub)

    For i = lb To ub
        If UseProbabilisticoMultiple Then
            punt(i) = ProbabilidadNumero(pool(i))
        Else
            punt(i) = CalcularPuntuacionIndividual(pool(i))
        End If
    Next i

    Randomize
    k = 1
    Do While k <= tam
        idx = WeightedSelectFromPool(pool, usado)
        If idx = 0 Then Exit Do
        resultado(k) = pool(idx)
        usado(idx) = True
        k = k + 1
    Loop

    If k <= tam Then
        For i = lb To ub
            If Not usado(i) Then
                resultado(k) = pool(i)
                usado(i) = True
                k = k + 1
                If k > tam Then Exit For
            End If
        Next i
    End If

    GenerarCombinacionMultiple = resultado
End Function

' ---------- SENCILLA INTELIGENTE (ruleta estratificada) ----------

Private Function RoulettePick(weights() As Double) As Long
    Dim i As Long, total As Double, r As Double, acc As Double
    For i = LBound(weights) To UBound(weights)
        If weights(i) > 0# Then total = total + weights(i)
    Next i
    If total <= 0# Then RoulettePick = LBound(weights): Exit Function
    r = Rnd * total: acc = 0#
    For i = LBound(weights) To UBound(weights)
        acc = acc + weights(i)
        If acc >= r Then RoulettePick = i: Exit Function
    Next i
    RoulettePick = UBound(weights)
End Function

Private Function ElegirObjetivoParidad(ByVal k As Long) As Variant
    Dim w(1 To 4) As Double
    w(1) = Val(config.Bonificaciones(1))   ' 4P-2I
    w(2) = Val(config.Bonificaciones(2))   ' 3P-3I
    w(3) = Val(config.Bonificaciones(3))   ' 2P-4I
    w(4) = Val(config.Bonificaciones(4))   ' 1P-5I
    Dim opciones(1 To 4) As Variant
    opciones(1) = Array(4, k - 4)
    opciones(2) = Array(3, k - 3)
    opciones(3) = Array(2, k - 2)
    opciones(4) = Array(1, k - 1)
    ElegirObjetivoParidad = opciones(RoulettePick(w))
End Function

Private Function ElegirObjetivoBajosAltos(ByVal k As Long) As Variant
    Dim w(1 To 4) As Double
    w(1) = Val(config.Bonificaciones(5))   ' 4B-2A
    w(2) = Val(config.Bonificaciones(6))   ' 3B-3A
    w(3) = Val(config.Bonificaciones(7))   ' 2B-4A
    w(4) = Val(config.Bonificaciones(8))   ' 1B-5A
    Dim opciones(1 To 4) As Variant
    opciones(1) = Array(4, k - 4)
    opciones(2) = Array(3, k - 3)
    opciones(3) = Array(2, k - 2)
    opciones(4) = Array(1, k - 1)
    ElegirObjetivoBajosAltos = opciones(RoulettePick(w))
End Function

Private Function PickFromBucket(bucket As Collection, ByRef usados() As Boolean) As Long
    Dim i As Long, n As Long
    Dim w() As Double, tot As Double, r As Double, acc As Double, p As Double

    If bucket.count = 0 Then PickFromBucket = 0: Exit Function
    ReDim w(1 To bucket.count)
    tot = 0#
    For i = 1 To bucket.count
        n = bucket(i)
        If Not usados(n) Then
            If UseProbabilisticoSencilla Then
                If UseProbabilisticoMultiple Then
                    p = ProbabilidadNumero(n)
                Else
                    p = CDbl(CalcularPuntuacionIndividual(n))
                    If p < 0# Then p = 0#
                    If p > 1# Then p = 1#
                End If
                If SencillaTemperatura <> 1# Then
                    If p > 0# Then p = p ^ (1# / SencillaTemperatura) Else p = 0#
                End If
            Else
                p = 1#
            End If
            w(i) = p
            tot = tot + p
        Else
            w(i) = 0#
        End If
    Next i

    If tot <= 0# Then
        For i = 1 To bucket.count
            n = bucket(i)
            If Not usados(n) Then PickFromBucket = n: Exit Function
        Next i
        PickFromBucket = 0: Exit Function
    End If

    r = Rnd * tot: acc = 0#
    For i = 1 To bucket.count
        acc = acc + w(i)
        If acc >= r Then PickFromBucket = bucket(i): Exit Function
    Next i
    PickFromBucket = bucket(bucket.count)
End Function

Private Function WeightedPickSencilla(ByRef usados() As Boolean) As Long
    Dim n As Long
    Dim wTotal As Double, r As Double, acum As Double, p As Double

    wTotal = 0#
    For n = 1 To config.NumMax
        If Not usados(n) Then
            If UseProbabilisticoSencilla Then
                If UseProbabilisticoMultiple Then
                    p = ProbabilidadNumero(n)
                Else
                    p = CDbl(CalcularPuntuacionIndividual(n))
                    If p < 0# Then p = 0#
                    If p > 1# Then p = 1#
                End If
                If SencillaTemperatura <> 1# Then
                    If p > 0# Then p = p ^ (1# / SencillaTemperatura) Else p = 0#
                End If
            Else
                p = 1#
            End If
            wTotal = wTotal + p
        End If
    Next n

    If wTotal <= 0# Then
        For n = 1 To config.NumMax
            If Not usados(n) Then WeightedPickSencilla = n: Exit Function
        Next n
        WeightedPickSencilla = 1: Exit Function
    End If

    r = Rnd * wTotal: acum = 0#
    For n = 1 To config.NumMax
        If Not usados(n) Then
            If UseProbabilisticoSencilla Then
                If UseProbabilisticoMultiple Then
                    p = ProbabilidadNumero(n)
                Else
                    p = CDbl(CalcularPuntuacionIndividual(n))
                    If p < 0# Then p = 0#
                    If p > 1# Then p = 1#
                End If
                If SencillaTemperatura <> 1# Then
                    If p > 0# Then p = p ^ (1# / SencillaTemperatura) Else p = 0#
                End If
            Else
                p = 1#
            End If
            acum = acum + p
            If acum >= r Then WeightedPickSencilla = n: Exit Function
        End If
    Next n

    For n = 1 To config.NumMax
        If Not usados(n) Then WeightedPickSencilla = n: Exit Function
    Next n
    WeightedPickSencilla = 1
End Function

Private Function RandBetween&(ByVal a As Long, ByVal b As Long)
    If b < a Then RandBetween = a Else RandBetween = a + Int(Rnd * (b - a + 1))
End Function

' Calcula xEL,xEH,xOL,xOH factibles aleatorizando dentro de límites por capacidad
Private Sub ResolverCuposBuckets( _
        ByVal k As Long, _
        ByVal needP As Long, ByVal needB As Long, _
        ByVal availEL As Long, ByVal availEH As Long, _
        ByVal availOL As Long, ByVal availOH As Long, _
        ByRef xEL As Long, ByRef xEH As Long, ByRef xOL As Long, ByRef xOH As Long)

    Dim needA As Long
    Dim lb As Long, ub As Long
    Dim ubXoh As Long
    Dim remNeeded As Long
    Dim sumv As Long

    needA = k - needB        ' altos requeridos

    ' --- Cotas para xEL ---
    ' xEL + xEH = needP  => xEL >= needP - availEH
    ' xEL + xOL = needB  => xEL >= needB - availOL
    ' xOH = needA - xEH = needA - (needP - xEL) = needA - needP + xEL >= 0 => xEL >= needP - needA
    lb = 0
    lb = Max(lb, needP - availEH)
    lb = Max(lb, needB - availOL)
    lb = Max(lb, needP - needA)

    ' xEL = min(availEL, needP, needB) y además xOH = availOH => xEL = availOH + needP - needA
    ub = availEL
    ub = Min(ub, needP)
    ub = Min(ub, needB)
    ubXoh = availOH + needP - needA
    ub = Min(ub, ubXoh)

    If ub < lb Then
        ' --- Fallback factible, acotando por capacidades ---
        xEL = Min(availEL, Min(needP, needB))
        xEL = Max(0, xEL)

        xEH = Min(availEH, Max(0, needP - xEL))
        xOL = Min(availOL, Max(0, needB - xEL))

        remNeeded = k - (xEL + xEH + xOL)
        xOH = Min(availOH, Max(0, remNeeded))
    Else
        ' --- Elección aleatoria dentro del intervalo factible ---
        xEL = RandBetween(lb, ub)
        xEH = needP - xEL
        xOL = needB - xEL
        xOH = (k - needB) - xEH    ' = needA - xEH

        ' Clamp por seguridad a capacidades y no-negatividad
        xEL = Min(availEL, Max(0, xEL))
        xEH = Min(availEH, Max(0, xEH))
        xOL = Min(availOL, Max(0, xOL))
        xOH = Min(availOH, Max(0, xOH))

        ' Si faltan unidades por redondeos/clamps, intenta repartirlas
        sumv = xEL + xEH + xOL + xOH
        If sumv < k Then
            remNeeded = k - sumv
            Do While remNeeded > 0
                If xEL < availEL Then xEL = xEL + 1: remNeeded = remNeeded - 1: If remNeeded = 0 Then Exit Do
                If xEH < availEH Then xEH = xEH + 1: remNeeded = remNeeded - 1: If remNeeded = 0 Then Exit Do
                If xOL < availOL Then xOL = xOL + 1: remNeeded = remNeeded - 1: If remNeeded = 0 Then Exit Do
                If xOH < availOH Then xOH = xOH + 1: remNeeded = remNeeded - 1: If remNeeded = 0 Then Exit Do
                Exit Do  ' no hay más capacidad: salimos
            Loop
        End If
    End If
End Sub

Private Sub ShufflePlan(ByRef plan() As String)
    Dim i As Long, j As Long
    For i = LBound(plan) To UBound(plan)
        j = RandBetween(LBound(plan), UBound(plan))
        Dim t As String: t = plan(i): plan(i) = plan(j): plan(j) = t
    Next i
End Sub

Function GenerarCombinacionSencilla() As Variant
    Dim intento As Long, k As Long, i As Long
    Dim usados() As Boolean
    Dim resultado() As Long
    Dim punt As Variant

    If SencillaMaxReintentos <= 0 Then SencillaMaxReintentos = 200
    If SencillaTemperatura <= 0# Then SencillaTemperatura = 1#
    k = config.CantNumeros
    Randomize

    For intento = 1 To SencillaMaxReintentos
        ReDim usados(1 To config.NumMax)
        ReDim resultado(1 To k)

        If SencillaEstratificada Then
            Dim objPar As Variant, objBA As Variant
            objPar = ElegirObjetivoParidad(k)      ' Array(pares, impares)
            objBA = ElegirObjetivoBajosAltos(k)    ' Array(bajos, altos)

        ' --- (1) Construye cubos ---
        Dim EL As New Collection, EH As New Collection, OL As New Collection, OH As New Collection
        For i = 1 To config.NumMax
            If i >= config.BajosMin And i <= config.BajosMax Then
                If (i Mod 2) = 0 Then EL.Add i Else OL.Add i
            ElseIf i >= config.AltosMin And i <= config.AltosMax Then
                If (i Mod 2) = 0 Then EH.Add i Else OH.Add i
            End If
        Next i

        ' --- (2) Cupos deseados (pares/impares y bajos/altos) ---
       ' Dim needP As Long, needI As Long, needB As Long, needA As Long
        Dim needP As Long, needI As Long, needB As Long, needA As Long
        needP = objPar(0): needI = objPar(1)
        needB = objBA(0):  needA = objBA(1)

        ' --- (3) Reparto aleatorizado y factible entre cubos ---
        Dim xEL As Long, xEH As Long, xOL As Long, xOH As Long
        Call ResolverCuposBuckets(k, needP, needB, EL.count, EH.count, OL.count, OH.count, xEL, xEH, xOL, xOH)

        ' --- (4) Plan de extracción y barajado ---
        Dim plan() As String, posPlan As Long
        ReDim plan(1 To (xEL + xEH + xOL + xOH))
        posPlan = 1
        For i = 1 To xEL: plan(posPlan) = "EL": posPlan = posPlan + 1: Next i
        For i = 1 To xEH: plan(posPlan) = "EH": posPlan = posPlan + 1: Next i
        For i = 1 To xOL: plan(posPlan) = "OL": posPlan = posPlan + 1: Next i
        For i = 1 To xOH: plan(posPlan) = "OH": posPlan = posPlan + 1: Next i
        Call ShufflePlan(plan)

        ' --- (5) Selección respetando el plan ---
        Dim pos As Long
        Dim pick As Long
        ReDim usados(1 To config.NumMax)
        ReDim resultado(1 To k): pos = 1
        For i = LBound(plan) To UBound(plan)
            Select Case plan(i)
                Case "EL": pick = PickFromBucket(EL, usados)
                Case "EH": pick = PickFromBucket(EH, usados)
                Case "OL": pick = PickFromBucket(OL, usados)
                Case "OH": pick = PickFromBucket(OH, usados)
            End Select
            If pick > 0 Then usados(pick) = True: resultado(pos) = pick: pos = pos + 1
        Next i

        ' Relleno de seguridad si faltara alguno (por agotamiento de cubos)
        If pos <= k Then
            Dim resto As New Collection
            For i = 1 To config.NumMax
                If Not usados(i) Then resto.Add i
            Next i
            Do While pos <= k And resto.count > 0
                pick = PickFromBucket(resto, usados)
                If pick > 0 Then usados(pick) = True: resultado(pos) = pick: pos = pos + 1
            Loop
        End If

        Else
            Dim usados2() As Boolean
            ReDim usados2(1 To config.NumMax)
            ReDim resultado(1 To k)
            Dim sel As Long, kk As Long: kk = 1
            Do While kk <= k
                If UseProbabilisticoSencilla Then
                    sel = WeightedPickSencilla(usados2)
                Else
                    sel = Int(Rnd * config.NumMax) + 1
                    Do While usados2(sel)
                        sel = Int(Rnd * config.NumMax) + 1
                    Loop
                End If
                usados2(sel) = True
                resultado(kk) = sel
                kk = kk + 1
            Loop
        End If

        OrdenarArreglo resultado
        punt = EvaluarCombinacion(resultado)

        If Not SencillaEvitarDescartes Then
            GenerarCombinacionSencilla = resultado
            Exit Function
        Else
            If VarType(punt) = vbDouble Or VarType(punt) = vbSingle Or VarType(punt) = vbLong Then
                If punt <> -1 Then
                    GenerarCombinacionSencilla = resultado
                    Exit Function
                End If
            Else
                GenerarCombinacionSencilla = resultado
                Exit Function
            End If
        End If
    Next intento

    ReDim usados(1 To config.NumMax)
    ReDim resultado(1 To k)
    Dim j As Long: j = 1
    Do While j <= k
        i = Int(Rnd * config.NumMax) + 1
        If Not usados(i) Then usados(i) = True: resultado(j) = i: j = j + 1
    Loop
    OrdenarArreglo resultado
    GenerarCombinacionSencilla = resultado

End Function

' --------- Helpers garantía Reducida ---------
Private Function KeyTupla(sortedArr As Variant) As String
    Dim i As Long, s As String
    For i = LBound(sortedArr) To UBound(sortedArr)
        s = s & Format(sortedArr(i), "00")
        If i < UBound(sortedArr) Then s = s & "-"
    Next i
    KeyTupla = s
End Function

Private Sub TodasTuplas(arr As Variant, t As Long, ByRef out As Object)
    Dim n As Long, idx() As Long, i As Long, j As Long
    n = UBound(arr) - LBound(arr) + 1
    If t <= 0 Or t > n Then Exit Sub
    ReDim idx(1 To t)
    For i = 1 To t: idx(i) = i: Next i
    Dim more As Boolean: more = True
    Do While more
        Dim tupla() As Long
        ReDim tupla(1 To t)
        For i = 1 To t
            tupla(i) = arr(LBound(arr) + idx(i) - 1)
        Next i
        If Not out.exists(KeyTupla(tupla)) Then out.Add KeyTupla(tupla), False
        i = t: more = False
        Do While i >= 1
            Dim maxI As Long: maxI = n - t + i
            If idx(i) < maxI Then
                idx(i) = idx(i) + 1
                For j = i + 1 To t
                    idx(j) = idx(j - 1) + 1
                Next j
                more = True: Exit Do
            End If
            i = i - 1
        Loop
    Loop
End Sub

Private Sub MarcarTuplasCubiertas(combK As Variant, t As Long, ByRef universo As Object)
    Dim n As Long, idx() As Long, i As Long, j As Long
    n = UBound(combK) - LBound(combK) + 1
    If t <= 0 Or t > n Then Exit Sub
    ReDim idx(1 To t)
    For i = 1 To t: idx(i) = i: Next i
    Dim more As Boolean: more = True
    Do While more
        Dim tupla() As Long
        ReDim tupla(1 To t)
        For i = 1 To t
            tupla(i) = combK(LBound(combK) + idx(i) - 1)
        Next i
        Dim kTupla As String: kTupla = KeyTupla(tupla)
        If universo.exists(kTupla) Then universo(kTupla) = True
        i = t: more = False
        Do While i >= 1
            Dim maxI As Long: maxI = n - t + i
            If idx(i) < maxI Then
                idx(i) = idx(i) + 1
                For j = i + 1 To t
                    idx(j) = idx(j - 1) + 1
                Next j
                more = True: Exit Do
            End If
            i = i - 1
        Loop
    Loop
End Sub

Private Function ExtenderTuplaATamanoK(tupla As Variant, base As Variant, k As Long) As Variant
    Dim usados As Object: Set usados = CreateObject("Scripting.Dictionary")
    Dim i As Long
    For i = LBound(tupla) To UBound(tupla)
        usados(tupla(i)) = True
    Next i

    Dim lb As Long, ub As Long: lb = LBound(base): ub = UBound(base)
    Dim sc() As Double, b() As Long
    ReDim sc(lb To ub): ReDim b(lb To ub)
    For i = lb To ub
        b(i) = base(i)
        sc(i) = CalcularPuntuacionIndividual(base(i))
    Next i

    Dim j As Long
    For i = lb To ub - 1
        For j = i + 1 To ub
            If sc(j) > sc(i) Then
                Swap sc(i), sc(j)
                Swap b(i), b(j)
            End If
        Next j
    Next i

    Dim comb() As Long, cnt As Long
    ReDim comb(1 To k): cnt = 0
    For i = LBound(tupla) To UBound(tupla)
        cnt = cnt + 1
        comb(cnt) = tupla(i)
    Next i
    For i = lb To ub
        If Not usados.exists(b(i)) Then
            cnt = cnt + 1
            comb(cnt) = b(i)
            If cnt = k Then Exit For
        End If
    Next i

    OrdenarArreglo comb
    ExtenderTuplaATamanoK = comb
End Function

' =========================================================
' =================   EVALUACIÓN DE JUEGOS   ==============
' =========================================================

Function EvaluarCombinacion(comb As Variant) As Variant
    Dim puntaje As Double: puntaje = 0
    Dim temp As Variant
    Dim low As Long, high As Long, i As Long, j As Long, k As Long

    temp = comb
    low = LBound(temp): high = UBound(temp)
    If low = 0 Then
        Dim conv() As Long
        ReDim conv(1 To high - low + 1)
        For i = low To high: conv(i - low + 1) = temp(i): Next i
        temp = conv
        low = LBound(temp): high = UBound(temp)
    End If
    Call OrdenarArreglo(temp)

    Dim suma As Long: suma = 0
    Dim pares As Long: pares = 0
    Dim bajos As Long: bajos = 0
    Dim altos As Long: altos = 0
    Dim consecutivos As Long: consecutivos = 1
    Dim tiene3Seguidos As Boolean: tiene3Seguidos = False
    Dim tiene2Seguidos As Boolean: tiene2Seguidos = False

    For i = low To high
        suma = suma + temp(i)
        If temp(i) Mod 2 = 0 Then pares = pares + 1
        If temp(i) >= config.BajosMin And temp(i) <= config.BajosMax Then bajos = bajos + 1
        If temp(i) >= config.AltosMin And temp(i) <= config.AltosMax Then altos = altos + 1

        If i > low Then
            If temp(i) = temp(i - 1) + 1 Then
                consecutivos = consecutivos + 1
            Else
                If consecutivos >= 3 Then tiene3Seguidos = True
                If consecutivos = 2 Then tiene2Seguidos = True
                consecutivos = 1
            End If
            If config.Flags(1) And consecutivos >= 6 Then EvaluarCombinacion = -1: Exit Function
            If config.Flags(2) And consecutivos >= 5 Then EvaluarCombinacion = -1: Exit Function
            If config.Flags(3) And consecutivos >= 4 Then EvaluarCombinacion = -1: Exit Function
        End If
    Next i
    If consecutivos >= 3 Then tiene3Seguidos = True
    If consecutivos = 2 Then tiene2Seguidos = True
    If config.Flags(4) And tiene3Seguidos And tiene2Seguidos Then EvaluarCombinacion = -1: Exit Function

    If suma > config.SumaDescartar Then EvaluarCombinacion = -1: Exit Function
    If suma >= config.SumaMin And suma <= config.SumaMax Then puntaje = puntaje + 100

    If config.CantNumeros >= 6 Then
        Select Case pares
            Case 4: puntaje = puntaje + config.Bonificaciones(1)
            Case 3: puntaje = puntaje + config.Bonificaciones(2)
            Case 2: puntaje = puntaje + config.Bonificaciones(3)
            Case 1: puntaje = puntaje + config.Bonificaciones(4)
            Case 5: If Not IsEmpty(config.Bonificaciones(19)) Then puntaje = puntaje + config.Bonificaciones(19)
        End Select
    ElseIf config.CantNumeros = 5 Then
        Select Case pares
            Case 4: puntaje = puntaje + config.Bonificaciones(1)
            Case 3: puntaje = puntaje + config.Bonificaciones(2)
            Case 2: puntaje = puntaje + config.Bonificaciones(3)
            Case 1: puntaje = puntaje + config.Bonificaciones(4)
        End Select
    End If

    If config.CantNumeros = 6 Or config.CantNumeros = 5 Then
        Select Case bajos
            Case 4: puntaje = puntaje + config.Bonificaciones(5)
            Case 3: puntaje = puntaje + config.Bonificaciones(6)
            Case 2: puntaje = puntaje + config.Bonificaciones(7)
            Case 1: puntaje = puntaje + config.Bonificaciones(8)
        End Select
    End If

    For i = low To high
        puntaje = puntaje + (CalcularPuntuacionIndividual(temp(i)) * SCALE_PUNT_INDIV)
    Next i

    For i = low To high - 1
        For j = i + 1 To high
            Dim clave As String
            clave = Format(Min(temp(i), temp(j)), "00") & "-" & Format(Max(temp(i), temp(j)), "00")
            If Not parejasGlobal Is Nothing Then
                If parejasGlobal.exists(clave) Then puntaje = puntaje + 50
            End If
        Next j
    Next i

    If (high - low + 1) >= 3 Then
        For i = low To high - 2
            For j = i + 1 To high - 1
                For k = j + 1 To high
                    clave = OrdenarTres(temp(i), temp(j), temp(k))
                    If Not triosGlobal Is Nothing Then
                        If triosGlobal.exists(clave) Then puntaje = puntaje + 100
                    End If
                Next k
            Next j
        Next i
    End If

    EvaluarCombinacion = puntaje
End Function

' =========================================================
' ========   REDUCIDA GARANTIZADA (t-cobertura)   =========
' =========================================================

Function GenerarCombinacionReducida(ByRef combinaciones() As String, ByRef puntuaciones() As Double) As Long
    If Not ArrayValido(NumListReducidas) Then
        MsgBox "Lista reducida no definida", vbExclamation
        GenerarCombinacionReducida = 0
        Exit Function
    End If
    If GarantiaAciertos <= 0 Or GarantiaAciertos > config.CantNumeros Then
        MsgBox "GarantiaAciertos inválida. Debe estar en 1.." & config.CantNumeros, vbExclamation
        GenerarCombinacionReducida = 0
        Exit Function
    End If

    Dim base As Variant
    base = NumListReducidas
    OrdenarArreglo base

    Dim universo As Object: Set universo = CreateObject("Scripting.Dictionary")
    Call TodasTuplas(base, GarantiaAciertos, universo)
    Dim totalTuplas As Long: totalTuplas = universo.count

    Dim soluciones As Object: Set soluciones = CreateObject("Scripting.Dictionary")
    Dim keys As Variant: keys = universo.keys
    Dim i As Long, k As Long: k = config.CantNumeros
    Dim iter As Long: iter = 0

    Do
        Dim clave As String, encontrada As Boolean: encontrada = False
        For i = LBound(keys) To UBound(keys)
            If universo(keys(i)) = False Then clave = keys(i): encontrada = True: Exit For
        Next i
        If Not encontrada Then Exit Do

        Dim partes() As String, t As Long, tupla() As Long, j As Long
        partes = Split(clave, "-")
        t = UBound(partes) - LBound(partes) + 1
        ReDim tupla(1 To t)
        For j = 1 To t
            tupla(j) = CLng(partes(j - 1))
        Next j

        Dim combK As Variant
        combK = ExtenderTuplaATamanoK(tupla, base, k)
        Dim claveComb As String: claveComb = ArrayToString(combK)
        If Not soluciones.exists(claveComb) Then soluciones.Add claveComb, combK
        Call MarcarTuplasCubiertas(combK, GarantiaAciertos, universo)

        iter = iter + 1
        If soluciones.count > 5000 Then Exit Do
    Loop

    Dim nRes As Long: nRes = soluciones.count
    If nRes = 0 Then
        AppendToFile "AVISO Garantía: t=" & GarantiaAciertos & " -> No se generaron combinaciones."
        GenerarCombinacionReducida = 0
        Exit Function
    End If

    ReDim combinaciones(1 To nRes)
    ReDim puntuaciones(1 To nRes)

    Dim key As Variant, idx As Long: idx = 1
    For Each key In soluciones.keys
        combinaciones(idx) = CStr(key)
        puntuaciones(idx) = EvaluarCombinacion(soluciones(key))
        idx = idx + 1
    Next key

    Dim a As Long, b As Long
    For a = 1 To nRes - 1
        For b = a + 1 To nRes
            If puntuaciones(b) > puntuaciones(a) Then
                Swap puntuaciones(a), puntuaciones(b)
                Swap combinaciones(a), combinaciones(b)
            End If
        Next b
    Next a

    Dim cubiertasAhora As Long: cubiertasAhora = 0
    Dim i2 As Long
    For i2 = LBound(keys) To UBound(keys)
        If universo(keys(i2)) = True Then cubiertasAhora = cubiertasAhora + 1
    Next i2

    AppendToFile "GARANTÍA (pre-recorte): t=" & GarantiaAciertos & _
                 " -> Generadas " & nRes & " combinaciones para cubrir " & totalTuplas & " t-tuplas."
    AppendToFile "Cobertura pre-recorte: " & cubiertasAhora & "/" & totalTuplas & _
                 " (" & Format(cubiertasAhora * 100# / totalTuplas, "0.00") & "%)."

    If numLimiteApuestas > 0 And nRes > numLimiteApuestas Then
        AppendToFile "AVISO Garantía: se recorta a " & numLimiteApuestas & " por límite de apuestas."
        ReDim Preserve combinaciones(1 To numLimiteApuestas)
        ReDim Preserve puntuaciones(1 To numLimiteApuestas)
        GenerarCombinacionReducida = numLimiteApuestas
    Else
        If cubiertasAhora = totalTuplas Then
            AppendToFile "COBERTURA COMPLETA tras generación (sin recorte por límite)."
        Else
            AppendToFile "AVISO: la cobertura no alcanzó el 100% aun sin recorte por límite."
        End If
        GenerarCombinacionReducida = nRes
    End If
End Function

' =========================================================
' =============   GANADORAS / UTILIDADES VARIAS   =========
' =========================================================

Sub CargarCombinacionesGanadoras(ByRef ganadoras As Collection)
    Dim dB As DAO.Database, rs As DAO.Recordset
    Dim i As Long, ok As Boolean, v As Long

    Set ganadoras = New Collection
    Set dB = CurrentDb
    Set rs = dB.OpenRecordset("SELECT " & Join(config.campos, ",") & " FROM " & config.Tabla)

    Do While Not rs.EOF
        Dim comb() As Long
        ReDim comb(1 To config.CantNumeros)

        For i = 0 To config.CantNumeros - 1
            'If i < 6 Then
            v = SafeNum(rs.Fields(config.campos(i)).Value, ok)
            If ok Then
                comb(i + 1) = v
            Else
                GoTo NextRow
            End If
            'End If
        Next i

        OrdenarArreglo comb
        ganadoras.Add comb
NextRow:
        rs.MoveNext
    Loop
    rs.Close
End Sub

Function ContarAciertos(Combinacion() As Long, ganadora() As Long) As Long
    Dim c As Long: c = 0
    Dim i As Long, j As Long
    For i = LBound(Combinacion) To UBound(Combinacion)
        For j = LBound(ganadora) To UBound(ganadora)
            If Combinacion(i) = ganadora(j) Then c = c + 1: Exit For
        Next j
    Next i
    ContarAciertos = c
End Function

Function SplitToArray(combinacionStr As String) As Variant
    Dim elems() As String
    elems = Split(combinacionStr, " ")
    Dim res() As Long
    Dim i As Long
    ReDim res(1 To UBound(elems) + 1)
    For i = 0 To UBound(elems)
        res(i + 1) = Val(elems(i))
    Next i
    SplitToArray = res
End Function

' ====== Traza de aciertos por combinación ======

Private Function TrazaAciertosParaCombinacionStr(ByVal combStr As String, ByVal ganadoras As Collection) As String
    Dim comb() As Long
    Dim counts() As Long
    Dim i As Long, ac As Long
    Dim g() As Long
    Dim sb As String

    If ganadoras Is Nothing Then
        TrazaAciertosParaCombinacionStr = ""
        Exit Function
    End If

    comb = SplitToArray(combStr)
    ReDim counts(0 To config.CantNumeros)

    For i = 1 To ganadoras.count
        g = ganadoras(i)
        ac = ContarAciertos(comb, g)
        If ac >= 0 And ac <= config.CantNumeros Then
            counts(ac) = counts(ac) + 1
        End If
    Next i

    For ac = config.CantNumeros To 1 Step -1
        sb = sb & "; " & ac & " aciertos = " & counts(ac)
    Next ac

    TrazaAciertosParaCombinacionStr = sb
End Function

' =========================================================
' ===============   TOP PROBABILIDADES (op)   =============
' =========================================================

Private Function BuildTopProbActual(ByVal nTop As Long, _
                                    ByRef numsTop() As Long, _
                                    ByRef probsTop() As Double) As Long
    Dim n As Long, i As Long, j As Long
    Dim arrNum() As Long, arrProb() As Double
    Dim total As Long: total = config.NumMax

    If nTop < 1 Then nTop = 10
    ReDim arrNum(1 To total)
    ReDim arrProb(1 To total)

    For n = 1 To total
        arrNum(n) = n
        arrProb(n) = ProbabilidadNumero(n)
    Next n

    For i = 1 To total - 1
        For j = i + 1 To total
            If arrProb(j) > arrProb(i) Then
                Swap arrProb(i), arrProb(j)
                Swap arrNum(i), arrNum(j)
            End If
        Next j
    Next i

    Dim k As Long: k = IIf(nTop > total, total, nTop)
    ReDim numsTop(1 To k)
    ReDim probsTop(1 To k)
    For i = 1 To k
        numsTop(i) = arrNum(i)
        probsTop(i) = arrProb(i)
    Next i

    BuildTopProbActual = k
End Function

Public Sub EscribirTopProbabilidades(ByVal nTop As Long, Optional ByVal incluirComparativa As Boolean = True)
    Dim numsA() As Long, probsA() As Double
    Dim cntA As Long

    cntA = BuildTopProbActual(nTop, numsA, probsA)
    AppendToFile vbCrLf & "=== TOP " & cntA & " PROBABILIDAD (modo actual: " & _
                 IIf(UseVentanaReciente, "VENTANA", "HISTORICO") & ") ==="
    Dim i As Long
    For i = 1 To cntA
        AppendToFile Format(numsA(i), "00") & " -> " & Format(probsA(i) * 100#, "0.00") & "% prob."
    Next i

    If incluirComparativa And VentanaSorteos > 0 Then
        Dim prevUseVent As Boolean: prevUseVent = UseVentanaReciente

        UseVentanaReciente = True
        RecalcularEstadisticas True

        Dim numsB() As Long, probsB() As Double
        Dim cntB As Long: cntB = BuildTopProbActual(nTop, numsB, probsB)
        AppendToFile vbCrLf & "=== TOP " & cntB & " PROBABILIDAD (VENTANA ultimos " & VentanaSorteos & " sorteos) ==="
        For i = 1 To cntB
            AppendToFile Format(numsB(i), "00") & " -> " & Format(probsB(i) * 100#, "0.00") & "% prob."
        Next i

        Dim dA As Object: Set dA = CreateObject("Scripting.Dictionary")
        Dim dB As Object: Set dB = CreateObject("Scripting.Dictionary")
        For i = 1 To cntA: dA(numsA(i)) = True: Next i
        For i = 1 To cntB: dB(numsB(i)) = True: Next i
        Dim inter As Long: inter = 0
        Dim k As Variant
        For Each k In dA.keys
            If dB.exists(k) Then inter = inter + 1
        Next k
        AppendToFile "Coincidencias en TOP: " & inter & " de " & cntA & " (" & _
                     Format(inter * 100# / cntA, "0.00") & "%)"
        AppendToFile String(60, "-")

        UseVentanaReciente = prevUseVent
        RecalcularEstadisticas prevUseVent
    End If
End Sub

' =========================================================
' ===============   SUGERIDOR AVANZADO (NEW)   ============
' =========================================================

' --- Percentil (sobre Long()) ---
Private Function PercentilLong(ByRef vals() As Long, ByVal p As Double) As Double
    Dim n As Long, i As Long, pos As Double, idx As Long, frac As Double
    Dim tmp() As Long, j As Long, t As Long
    On Error GoTo emptyArr
    n = UBound(vals) - LBound(vals) + 1
    ReDim tmp(LBound(vals) To UBound(vals))
    For i = LBound(vals) To UBound(vals): tmp(i) = vals(i): Next i
    For i = LBound(tmp) To UBound(tmp) - 1
        For j = i + 1 To UBound(tmp)
            If tmp(j) < tmp(i) Then t = tmp(i): tmp(i) = tmp(j): tmp(j) = t
        Next j
    Next i
    If p <= 0# Then PercentilLong = tmp(LBound(tmp)): Exit Function
    If p >= 1# Then PercentilLong = tmp(UBound(tmp)): Exit Function
    pos = LBound(tmp) + p * (n - 1)
    idx = Fix(pos)
    frac = pos - idx
    If idx >= UBound(tmp) Then
        PercentilLong = tmp(UBound(tmp))
    Else
        PercentilLong = tmp(idx) + frac * (tmp(idx + 1) - tmp(idx))
    End If
    Exit Function
emptyArr:
    PercentilLong = 0#
End Function

Private Sub AnalizarHistDistribs(ByVal useVentana As Boolean, _
                                 ByRef evensCount() As Long, _
                                 ByRef lowCount() As Long, _
                                 ByRef sumas() As Long, _
                                 ByRef totalFilasValidas As Long)
    Dim dB As DAO.Database, rs As DAO.Recordset
    Dim k As Long: k = config.CantNumeros
    Dim i As Long, n As Long, ok As Boolean
    Dim e As Long, b As Long, s As Long
    Dim rowVals() As Long, haveAll As Boolean

    ReDim evensCount(0 To k)
    ReDim lowCount(0 To k)
    ReDim sumas(1 To 1)
    totalFilasValidas = 0

    Set dB = CurrentDb
    Set rs = dB.OpenRecordset(SQL_Selec(False, True, useVentana))

    Do While Not rs.EOF
        ReDim rowVals(1 To k)
        haveAll = True: e = 0: b = 0: s = 0

        For i = 0 To k - 1
            n = SafeNum(rs.Fields(config.campos(i)).Value, ok)
            If Not ok Or n < 1 Or n > config.NumMax Then
                haveAll = False
                Exit For
            End If
            rowVals(i + 1) = n
        Next i

        If haveAll Then
            For i = 1 To k
                If (rowVals(i) Mod 2) = 0 Then e = e + 1
                If rowVals(i) >= config.BajosMin And rowVals(i) <= config.BajosMax Then b = b + 1
                s = s + rowVals(i)
            Next i

            If e >= 0 And e <= k Then evensCount(e) = evensCount(e) + 1
            If b >= 0 And b <= k Then lowCount(b) = lowCount(b) + 1

            totalFilasValidas = totalFilasValidas + 1
            If totalFilasValidas = 1 Then
                ReDim sumas(1 To 1)
            Else
                ReDim Preserve sumas(1 To totalFilasValidas)
            End If
            sumas(totalFilasValidas) = s
        End If

        rs.MoveNext
    Loop
    rs.Close
End Sub

Private Sub NormalizarConteos(ByRef counts() As Long, ByRef props() As Double)
    Dim i As Long, k As Long, tot As Long
    k = UBound(counts)
    For i = 0 To k: tot = tot + counts(i): Next i
    ReDim props(0 To k)
    If tot <= 0 Then Exit Sub
    For i = 0 To k: props(i) = counts(i) / tot: Next i
End Sub

Private Sub MezclarProps(ByRef pFull() As Double, ByRef pWin() As Double, ByVal a As Double, ByRef pOut() As Double)
    Dim i As Long, k As Long, tot As Double
    k = UBound(pFull)
    ReDim pOut(0 To k)
    For i = 0 To k
        pOut(i) = (1# - a) * pFull(i) + a * pWin(i)
        If pOut(i) < 0# Then pOut(i) = 0#
    Next i
    For i = 0 To k: tot = tot + pOut(i): Next i
    If tot > 0# Then For i = 0 To k: pOut(i) = pOut(i) / tot: Next i
End Sub

Private Function ConstruirBonosSugeridosAvanzado(ByRef pFullE() As Double, ByRef pWinE() As Double, _
                                                 ByRef pFullB() As Double, ByRef pWinB() As Double, _
                                                 ByVal haveWindow As Boolean, ByVal a As Double, _
                                                 ByVal modo As String) As Object
    Dim k As Long: k = config.CantNumeros
    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")

    Const BONO_BASE As Double = 1900#
    Const EPS As Double = 0.000000001

    Dim pE() As Double, pB() As Double
    Dim mPar As Double, mBA As Double

    modo = UCase$(modo)

    If modo = "PROPORCIONAL" Then
        If haveWindow Then
            Call MezclarProps(pFullE, pWinE, a, pE)
            Call MezclarProps(pFullB, pWinB, a, pB)
        Else
            pE = pFullE
            pB = pFullB
        End If

        If k = 6 Then
            mPar = (pE(4) + pE(3) + pE(2) + pE(1)) / 4#: If mPar <= 0# Then mPar = 1#
            d(1) = Round(BONO_BASE * (pE(4) / mPar))
            d(2) = Round(BONO_BASE * (pE(3) / mPar))
            d(3) = Round(BONO_BASE * (pE(2) / mPar))
            d(4) = Round(BONO_BASE * (pE(1) / mPar))

            mBA = (pB(4) + pB(3) + pB(2) + pB(1)) / 4#: If mBA <= 0# Then mBA = 1#
            d(5) = Round(BONO_BASE * (pB(4) / mBA))
            d(6) = Round(BONO_BASE * (pB(3) / mBA))
            d(7) = Round(BONO_BASE * (pB(2) / mBA))
            d(8) = Round(BONO_BASE * (pB(1) / mBA))

        ElseIf k = 5 Then
            mPar = (pE(4) + pE(3) + pE(2) + pE(1)) / 4#: If mPar <= 0# Then mPar = 1#
            d(11) = Round(BONO_BASE * (pE(4) / mPar))
            d(12) = Round(BONO_BASE * (pE(3) / mPar))
            d(13) = Round(BONO_BASE * (pE(2) / mPar))
            d(14) = Round(BONO_BASE * (pE(1) / mPar))

            mBA = (pB(4) + pB(3) + pB(2) + pB(1)) / 4#: If mBA <= 0# Then mBA = 1#
            d(15) = Round(BONO_BASE * (pB(4) / mBA))
            d(16) = Round(BONO_BASE * (pB(3) / mBA))
            d(17) = Round(BONO_BASE * (pB(2) / mBA))
            d(18) = Round(BONO_BASE * (pB(1) / mBA))
        End If

    Else
        Dim rE() As Double, rB() As Double
        Dim i As Long
        If haveWindow Then
            ReDim rE(0 To UBound(pFullE))
            ReDim rB(0 To UBound(pFullB))
            For i = 0 To UBound(pFullE)
                rE(i) = pWinE(i) / IIf(pFullE(i) > 0.000000001, pFullE(i), 0.000000001)
            Next i
            For i = 0 To UBound(pFullB)
                rB(i) = pWinB(i) / IIf(pFullB(i) > 0.000000001, pFullB(i), 0.000000001)
            Next i
        Else
            ReDim rE(0 To UBound(pFullE))
            ReDim rB(0 To UBound(pFullB))
            For i = 0 To UBound(pFullE)
                rE(i) = 1# / IIf(pFullE(i) > 0.000000001, pFullE(i), 0.000000001)
            Next i
            For i = 0 To UBound(pFullB)
                rB(i) = 1# / IIf(pFullB(i) > 0.000000001, pFullB(i), 0.000000001)
            Next i
        End If

        If k = 6 Then
            mPar = (rE(4) + rE(3) + rE(2) + rE(1)) / 4#: If mPar <= 0# Then mPar = 1#
            d(1) = Round(BONO_BASE * (rE(4) / mPar))
            d(2) = Round(BONO_BASE * (rE(3) / mPar))
            d(3) = Round(BONO_BASE * (rE(2) / mPar))
            d(4) = Round(BONO_BASE * (rE(1) / mPar))

            mBA = (rB(4) + rB(3) + rB(2) + rB(1)) / 4#: If mBA <= 0# Then mBA = 1#
            d(5) = Round(BONO_BASE * (rB(4) / mBA))
            d(6) = Round(BONO_BASE * (rB(3) / mBA))
            d(7) = Round(BONO_BASE * (rB(2) / mBA))
            d(8) = Round(BONO_BASE * (rB(1) / mBA))

        ElseIf k = 5 Then
            mPar = (rE(4) + rE(3) + rE(2) + rE(1)) / 4#: If mPar <= 0# Then mPar = 1#
            d(11) = Round(BONO_BASE * (rE(4) / mPar))
            d(12) = Round(BONO_BASE * (rE(3) / mPar))
            d(13) = Round(BONO_BASE * (rE(2) / mPar))
            d(14) = Round(BONO_BASE * (rE(1) / mPar))

            mBA = (rB(4) + rB(3) + rB(2) + rB(1)) / 4#: If mBA <= 0# Then mBA = 1#
            d(15) = Round(BONO_BASE * (rB(4) / mBA))
            d(16) = Round(BONO_BASE * (rB(3) / mBA))
            d(17) = Round(BONO_BASE * (rB(2) / mBA))
            d(18) = Round(BONO_BASE * (rB(1) / mBA))
        End If
    End If

    Set ConstruirBonosSugeridosAvanzado = d
End Function

Private Sub SugerirRangosSumaBlend(ByRef sumFull() As Long, ByRef sumWin() As Long, _
                                   ByVal haveWindow As Boolean, ByVal a As Double, _
                                   ByRef SumaMin As Long, ByRef SumaMax As Long, _
                                   ByRef sumaDesc As Long)
    Dim p20F As Double, p80F As Double, p95F As Double
    Dim p20W As Double, p80W As Double, p95W As Double

    On Error Resume Next
    If (Not (Not sumFull) = 0) Then
        p20F = PercentilLong(sumFull, 0.2)
        p80F = PercentilLong(sumFull, 0.8)
        p95F = PercentilLong(sumFull, 0.95)
    End If

    If haveWindow And (Not (Not sumWin) = 0) Then
        p20W = PercentilLong(sumWin, 0.2)
        p80W = PercentilLong(sumWin, 0.8)
        p95W = PercentilLong(sumWin, 0.95)
    Else
        p20W = p20F: p80W = p80F: p95W = p95F
    End If
    On Error GoTo 0

    Dim blend20 As Double, blend80 As Double, blend95 As Double
    blend20 = (1# - a) * p20F + a * p20W
    blend80 = (1# - a) * p80F + a * p80W
    blend95 = (1# - a) * p95F + a * p95W

    SumaMin = CLng(Fix(blend20 + 0.5))
    SumaMax = CLng(Fix(blend80 + 0.5))
    sumaDesc = CLng(Fix(blend95 + 0.5))
End Sub

' --- Núcleo de cálculo (sin escribir) para poder aplicar en memoria ---
Private Sub SugerirBonosYSumas_Calcular(ByVal lotteryType As Long, _
                                        ByVal useVentana As Boolean, _
                                        ByVal nVentana As Long, _
                                        ByVal modo As String, _
                                        ByVal recentWeight As Double, _
                                        ByRef bonos As Object, _
                                        ByRef outSMin As Long, _
                                        ByRef outSMax As Long, _
                                        ByRef outSDesc As Long, _
                                        ByRef infoFuente As String, _
                                        ByRef totFull As Long, _
                                        ByRef totWin As Long)
    Dim k As Long
    Dim evF() As Long, loF() As Long, sumF() As Long, totF As Long
    Dim evW() As Long, low() As Long, sumW() As Long, totW As Long
    Dim pEvF() As Double, pEvW() As Double
    Dim pLoF() As Double, pLoW() As Double
    Dim haveWindow As Boolean

    InicializarParam lotteryType
    k = config.CantNumeros

    If Not (k = 5 Or k = 6) Then
        Set bonos = CreateObject("Scripting.Dictionary")
        outSMin = config.SumaMin: outSMax = config.SumaMax: outSDesc = config.SumaDescartar
        infoFuente = "No soportado para k<>5/6"
        Exit Sub
    End If

    If recentWeight < 0# Then recentWeight = 0#
    If recentWeight > 1# Then recentWeight = 1#

    AnalizarHistDistribs False, evF, loF, sumF, totF
    NormalizarConteos evF, pEvF
    NormalizarConteos loF, pLoF

    haveWindow = False
    If useVentana And nVentana > 0 Then
        VentanaSorteos = nVentana
        AnalizarHistDistribs True, evW, low, sumW, totW
        NormalizarConteos evW, pEvW
        NormalizarConteos low, pLoW
        haveWindow = (totW > 0)
    End If

    Set bonos = ConstruirBonosSugeridosAvanzado(pEvF, pEvW, pLoF, pLoW, haveWindow, recentWeight, modo)
    SugerirRangosSumaBlend sumF, sumW, haveWindow, recentWeight, outSMin, outSMax, outSDesc

    infoFuente = IIf(haveWindow, "Histórico + Ventana(" & nVentana & ") peso=" & Format(recentWeight, "0.00"), "Histórico completo")
    totFull = totF: totWin = totW
End Sub

' --- Genera fichero (solo sugerencias, no modifica config) ---
Public Sub SugerirBonificacionesYSumasAvanzado(ByVal lotteryType As Long, _
                                               ByVal useVentana As Boolean, _
                                               ByVal nVentana As Long, _
                                               ByVal outPath As String, _
                                               ByVal modo As String, _
                                               ByVal recentWeight As Double)
    Dim bonos As Object, sMin As Long, sMax As Long, sDesc As Long
    Dim fuente As String, tF As Long, tW As Long
    SugerirBonosYSumas_Calcular lotteryType, useVentana, nVentana, modo, recentWeight, _
                                 bonos, sMin, sMax, sDesc, fuente, tF, tW

    AppendToFileOut2 outPath, String(70, "=")
    AppendToFileOut2 outPath, "SUGERENCIAS AVANZADAS - " & config.Name & " (k=" & config.CantNumeros & ")"
    AppendToFileOut2 outPath, "Modo: " & IIf(UCase$(modo) = "PROPORCIONAL", "Proporcional", "MaxContrast")
    AppendToFileOut2 outPath, "Fuente: " & fuente
    AppendToFileOut2 outPath, "Sorteos analizados: FULL=" & tF & IIf(tW > 0, " | VENTANA=" & tW, "")
    AppendToFileOut2 outPath, String(70, "-")
    AppendToFileOut2 outPath, "Bonificaciones sugeridas:"

    If config.CantNumeros = 6 Then
        AppendToFileOut2 outPath, "  Bon(1)  4P-2I = " & Nz(bonos(1), 0)
        AppendToFileOut2 outPath, "  Bon(2)  3P-3I = " & Nz(bonos(2), 0)
        AppendToFileOut2 outPath, "  Bon(3)  2P-4I = " & Nz(bonos(3), 0)
        AppendToFileOut2 outPath, "  Bon(4)  1P-5I = " & Nz(bonos(4), 0)
        AppendToFileOut2 outPath, "  Bon(5)  4B-2A = " & Nz(bonos(5), 0)
        AppendToFileOut2 outPath, "  Bon(6)  3B-3A = " & Nz(bonos(6), 0)
        AppendToFileOut2 outPath, "  Bon(7)  2B-4A = " & Nz(bonos(7), 0)
        AppendToFileOut2 outPath, "  Bon(8)  1B-5A = " & Nz(bonos(8), 0)
    ElseIf config.CantNumeros = 5 Then
        AppendToFileOut2 outPath, "  Bon(11) 4P-1I = " & Nz(bonos(11), 0)
        AppendToFileOut2 outPath, "  Bon(12) 3P-2I = " & Nz(bonos(12), 0)
        AppendToFileOut2 outPath, "  Bon(13) 2P-3I = " & Nz(bonos(13), 0)
        AppendToFileOut2 outPath, "  Bon(14) 1P-4I = " & Nz(bonos(14), 0)
        AppendToFileOut2 outPath, "  Bon(15) 4B-1A = " & Nz(bonos(15), 0)
        AppendToFileOut2 outPath, "  Bon(16) 3B-2A = " & Nz(bonos(16), 0)
        AppendToFileOut2 outPath, "  Bon(17) 2B-3A = " & Nz(bonos(17), 0)
        AppendToFileOut2 outPath, "  Bon(18) 1B-4A = " & Nz(bonos(18), 0)
    End If

    AppendToFileOut2 outPath, String(70, "-")
    AppendToFileOut2 outPath, "Rango de suma sugerido:"
    AppendToFileOut2 outPath, "  SumaMin = " & sMin & " ; SumaMax = " & sMax
    AppendToFileOut2 outPath, "  SumaDescartar (>=) = " & sDesc
    AppendToFileOut2 outPath, String(70, "=")
End Sub

' --- APLICAR sugerencias en memoria (o cargar de fichero) con pregunta ---
Public Sub PreguntarYAplicarBonificaciones(ByVal lotteryType As Long, _
                                           ByVal useVentana As Boolean, _
                                           ByVal nVentana As Long, _
                                           ByVal modo As String, _
                                           ByVal recentWeight As Double)
    Dim resp As VbMsgBoxResult
    Dim bonos As Object, sMin As Long, sMax As Long, sDesc As Long
    Dim fuente As String, tF As Long, tW As Long

    resp = MsgBox("¿Quieres aplicar las sugerencias de bonificaciones/sumas en TIEMPO REAL?" & vbCrLf & _
                  "Sí = calcular ahora (histórico/ventana) y usar en memoria." & vbCrLf & _
                  "No = leer desde fichero: " & config.FicheroBonificaciones, _
                  vbQuestion + vbYesNo, "Aplicar sugerencias")

    If resp = vbYes Then
        SugerirBonosYSumas_Calcular lotteryType, useVentana, nVentana, modo, recentWeight, _
                                     bonos, sMin, sMax, sDesc, fuente, tF, tW
        Call AplicarBonosYSumasEnConfig(bonos, sMin, sMax, sDesc, "APLICACION EN MEMORIA (" & fuente & ")")
    Else
        If Len(Trim$(config.FicheroBonificaciones)) = 0 Then
            MsgBox "config.FicheroBonificaciones no está definido.", vbExclamation
            Exit Sub
        End If
        If Not ArchivoExiste(config.FicheroBonificaciones) Then
            MsgBox "No existe el fichero: " & config.FicheroBonificaciones, vbExclamation
            Exit Sub
        End If
        Call CargarBonosDesdeFichero(config.FicheroBonificaciones, bonos, sMin, sMax, sDesc)
        Call AplicarBonosYSumasEnConfig(bonos, sMin, sMax, sDesc, "APLICACION DESDE FICHERO: " & config.FicheroBonificaciones)
    End If
End Sub

Private Function ArchivoExiste(ByVal p As String) As Boolean
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    On Error Resume Next
    ArchivoExiste = fso.FileExists(p)
    On Error GoTo 0
End Function

Private Sub AplicarBonosYSumasEnConfig(ByVal bonos As Object, _
                                       ByVal sMin As Long, ByVal sMax As Long, ByVal sDesc As Long, _
                                       ByVal tituloTraza As String)
    Dim i As Long

    If Not bonos Is Nothing Then
        For i = 1 To 20
            If bonos.exists(i) Then config.Bonificaciones(i) = CLng(bonos(i))
        Next i
    End If
    If sMin > 0 Then config.SumaMin = sMin
    If sMax > 0 Then config.SumaMax = sMax
    If sDesc > 0 Then config.SumaDescartar = sDesc

    AppendToFile vbCrLf & "=== " & tituloTraza & " ==="
    AppendToFile "Lotería: " & config.Name & " (k=" & config.CantNumeros & ")"
    AppendToFile "Bonificaciones aplicadas:"
    If config.CantNumeros = 6 Then
        AppendToFile "  Bon(1)  4P-2I = " & Val(config.Bonificaciones(1))
        AppendToFile "  Bon(2)  3P-3I = " & Val(config.Bonificaciones(2))
        AppendToFile "  Bon(3)  2P-4I = " & Val(config.Bonificaciones(3))
        AppendToFile "  Bon(4)  1P-5I = " & Val(config.Bonificaciones(4))
        AppendToFile "  Bon(5)  4B-2A = " & Val(config.Bonificaciones(5))
        AppendToFile "  Bon(6)  3B-3A = " & Val(config.Bonificaciones(6))
        AppendToFile "  Bon(7)  2B-4A = " & Val(config.Bonificaciones(7))
        AppendToFile "  Bon(8)  1B-5A = " & Val(config.Bonificaciones(8))
    ElseIf config.CantNumeros = 5 Then
        AppendToFile "  Bon(11) 4P-1I = " & Val(config.Bonificaciones(11))
        AppendToFile "  Bon(12) 3P-2I = " & Val(config.Bonificaciones(12))
        AppendToFile "  Bon(13) 2P-3I = " & Val(config.Bonificaciones(13))
        AppendToFile "  Bon(14) 1P-4I = " & Val(config.Bonificaciones(14))
        AppendToFile "  Bon(15) 4B-1A = " & Val(config.Bonificaciones(15))
        AppendToFile "  Bon(16) 3B-2A = " & Val(config.Bonificaciones(16))
        AppendToFile "  Bon(17) 2B-3A = " & Val(config.Bonificaciones(17))
        AppendToFile "  Bon(18) 1B-4A = " & Val(config.Bonificaciones(18))
    End If
    AppendToFile "Rango de suma aplicado:"
    AppendToFile "  SumaMin=" & config.SumaMin & " ; SumaMax=" & config.SumaMax
    AppendToFile "  SumaDescartar (>=) = " & config.SumaDescartar
    AppendToFile String(60, "-")
End Sub

Private Sub CargarBonosDesdeFichero(ByVal path As String, _
                                    ByRef bonos As Object, _
                                    ByRef sMin As Long, ByRef sMax As Long, ByRef sDesc As Long)
    Dim f As Integer, line As String
    Dim i As Long, valN As Long
    Set bonos = CreateObject("Scripting.Dictionary")
    sMin = 0: sMax = 0: sDesc = 0

    On Error GoTo fin
    f = FreeFile
    Open path For Input As #f
    Do While Not EOF(f)
        Line Input #f, line
        line = Trim$(line)
        If Len(line) = 0 Then GoTo cont
        If Left$(line, 3) = "Bon" Or InStr(line, "Bon(") > 0 Then
            ' ejemplo: "Bon(1)  4P-2I = 1900"
            Dim p1 As Long, p2 As Long, p3 As Long, idx As Long, valStr As String
            p1 = InStr(line, "(")
            p2 = InStr(line, ")")
            p3 = InStr(line, "=")
            If p1 > 0 And p2 > p1 And p3 > p2 Then
                idx = CLng(Mid$(line, p1 + 1, p2 - p1 - 1))
                valStr = Trim$(Mid$(line, p3 + 1))
                If IsNumeric(valStr) Then bonos(idx) = CLng(valStr)
            End If
        ElseIf InStr(1, line, "SumaMin", vbTextCompare) > 0 Then
            valN = CLng(Val(Mid$(line, InStr(line, "=") + 1))): sMin = valN
        ElseIf InStr(1, line, "SumaMax", vbTextCompare) > 0 Then
            valN = CLng(Val(Mid$(line, InStr(line, "=") + 1))): sMax = valN
        ElseIf InStr(1, line, "SumaDescartar", vbTextCompare) > 0 Then
            valN = CLng(Val(Mid$(line, InStr(line, "=") + 1))): sDesc = valN
        End If
cont:
    Loop
fin:
    On Error Resume Next
    Close #f
    On Error GoTo 0
End Sub

' =========================================================
' ===============   GENERACIÓN PRINCIPAL   ================
' =========================================================

Function GenerarCombinacionMultiple_Lista(ByRef combinaciones() As String, ByRef puntuaciones() As Double) As Long
    Dim numerosBase As Variant
    numerosBase = ObtenerNumerosBase()

    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    Dim intentos As Long: intentos = 0
    Dim maxIntentos As Long: maxIntentos = CANT_COMBINACIONES * 200
    Dim combArr As Variant
    Dim clave As String

    Randomize
    Do While dict.count < CANT_COMBINACIONES And intentos < maxIntentos
        combArr = GenerarCombinacionMultiple(numerosBase, config.CantNumeros)
        Call OrdenarArreglo(combArr)
        clave = ArrayToString(combArr)
        If Not dict.exists(clave) Then dict.Add clave, combArr
        intentos = intentos + 1
    Loop

    Dim nResult As Long
    nResult = dict.count
    If nResult = 0 Then GenerarCombinacionMultiple_Lista = 0: Exit Function

    ReDim combinaciones(1 To nResult)
    ReDim puntuaciones(1 To nResult)

    Dim key As Variant
    Dim idx As Long: idx = 1
    For Each key In dict.keys
        combinaciones(idx) = key
        puntuaciones(idx) = EvaluarCombinacion(dict(key))
        idx = idx + 1
    Next key

    GenerarCombinacionMultiple_Lista = nResult
End Function

Sub GenerarCombinacionesProbables()
    Dim combinaciones() As String
    Dim puntuaciones() As Double
    Dim numCombs As Long
    Dim i As Long

    ' === Recalcular estadísticas según switches ===
    If UseVentanaReciente Then
        RecalcularEstadisticas True
    Else
        RecalcularEstadisticas False
    End If

    ' === Preguntar y aplicar bonificaciones/sumas (nuevo flujo) ===
    '    Puedes comentar esta línea si prefieres manejarlo antes/afuera:
    Call PreguntarYAplicarBonificaciones( _
        IIf(config.Name = "Bonoloto", 4, _
        IIf(config.Name = "Primitiva", 1, _
        IIf(config.Name = "Gordo", 5, _
        IIf(config.Name = "Euromillones", 3, _
        IIf(config.Name = "Eurodreams", 2, _
        IIf(config.Name = "Euromillones Estrellas", 6, _
        IIf(config.Name = "Eurodreams Sueños", 7, 8))))))), _
        UseVentanaReciente, VentanaSorteos, _
        "MaxContrast", 0.65)

    ' === Escribir resúmenes al archivo ===
    EscribirResumenEstadisticas

    Select Case TipoCombinacion
'Case "Sencilla"
'            ReDim combinaciones(1 To CANT_COMBINACIONES)
'            ReDim puntuaciones(1 To CANT_COMBINACIONES)
'            numCombs = CANT_COMBINACIONES
'            For i = 1 To CANT_COMBINACIONES
'                Dim combArr As Variant
'                combArr = GenerarCombinacionSencilla()
'                combinaciones(i) = ArrayToString(combArr)
'                puntuaciones(i) = EvaluarCombinacion(combArr)
'            Next i

    Case "Sencilla"
        Dim dictS As Object, intentosS As Long, maxIntentosS As Long
        Set dictS = CreateObject("Scripting.Dictionary")
        intentosS = 0
        maxIntentosS = CANT_COMBINACIONES * 300

        Do While dictS.count < CANT_COMBINACIONES And intentosS < maxIntentosS
            Dim combArrS As Variant, claveS As String
            combArrS = GenerarCombinacionSencilla()
            claveS = ArrayToString(combArrS)
            If Not dictS.exists(claveS) Then dictS.Add claveS, EvaluarCombinacion(combArrS)
            intentosS = intentosS + 1
        Loop

        numCombs = dictS.count
        If numCombs = 0 Then
            ReDim combinaciones(1 To 0)
            ReDim puntuaciones(1 To 0)
        Else
            ReDim combinaciones(1 To numCombs)
            ReDim puntuaciones(1 To numCombs)
            Dim kk As Long, kKey As Variant, posS As Long: posS = 1
            For Each kKey In dictS.keys
                combinaciones(posS) = CStr(kKey)
                puntuaciones(posS) = CDbl(dictS(kKey))
                posS = posS + 1
            Next kKey
        End If

        Case "Multiple"
            Dim numerosBase As Variant
            numerosBase = ObtenerNumerosBase()

            AppendToFile vbCrLf & "COMBINACIONES SUGERIDAS (" & config.Name & " - Multiple):"
            AppendToFile "Números base (" & Numeros_para_apuesta_multiple & "): " & ArrayToString(numerosBase) & vbCrLf

            If CompararConVentana And VentanaSorteos > 0 Then
                Dim prevUseVent As Boolean: prevUseVent = UseVentanaReciente
                Dim baseActual As Variant: baseActual = numerosBase
                UseVentanaReciente = True
                RecalcularEstadisticas True
                Dim baseVentana As Variant: baseVentana = ObtenerNumerosBase()
                EscribirComparativaBases baseActual, baseVentana, VentanaSorteos
                UseVentanaReciente = prevUseVent
                RecalcularEstadisticas prevUseVent
            End If

            If MostrarTopProb Then
                EscribirTopProbabilidades 10, CompararConVentana
            End If

            numCombs = GenerarCombinacionMultiple_Lista(combinaciones, puntuaciones)

        Case "Reducida"
            AppendToFile vbCrLf & "COMBINACIONES SUGERIDAS (" & config.Name & " - Reducida):"
            numCombs = GenerarCombinacionReducida(combinaciones, puntuaciones)

        Case Else
            MsgBox "Tipo de combinación no válido", vbExclamation
            Exit Sub
    End Select

    ' Ordenación por puntuación desc
    If numCombs > 1 Then
        Dim j As Long
        For i = 1 To numCombs - 1
            For j = i + 1 To numCombs
                If puntuaciones(j) > puntuaciones(i) Then
                    Swap puntuaciones(i), puntuaciones(j)
                    Swap combinaciones(i), combinaciones(j)
                End If
            Next j
        Next i
    End If

    ' ======= ESCRITURA CON TRAZA DE ACIERTOS (opcional) =======
    Dim mostrar As Long
    mostrar = IIf(numCombs > CANT_COMBINACIONES, CANT_COMBINACIONES, numCombs)

    Dim hasta As Long
    If TrazarAciertos Then
        If TrazarSoloMostradas Then
            hasta = mostrar
        Else
            hasta = numCombs
        End If
    Else
        hasta = mostrar
    End If

    Dim combTrace As String
    Dim ganadoras As Collection

    If TrazarAciertos Then
        Call CargarCombinacionesGanadoras(ganadoras)
    End If

Dim yaEscritas As Object: Set yaEscritas = CreateObject("Scripting.Dictionary")

For i = 1 To hasta
    If Not yaEscritas.exists(combinaciones(i)) Then
        combTrace = ""
        If TrazarAciertos Then
            combTrace = TrazaAciertosParaCombinacionStr(combinaciones(i), ganadoras)
        End If
        AppendToFile "Combinación " & i & ": " & combinaciones(i) & _
                     " (Puntuación: " & Format(puntuaciones(i), "0.00") & ")" & combTrace
        yaEscritas.Add combinaciones(i), True
    End If
Next i

    If TipoCombinacion = "Reducida" Then
        If mostrar < numCombs Then
            AppendToFile "AVISO: Solo se muestran " & mostrar & " de " & numCombs & _
                         " combinaciones por CANT_COMBINACIONES=" & CANT_COMBINACIONES & "."
            AppendToFile "Si vas a jugar únicamente las mostradas, la garantía completa podría no mantenerse."
        End If
    End If
End Sub

' =========================================================
' =====================   EJEMPLOS RUN   ==================
' =========================================================

Public Sub EjecutarTodo()
    ' --- Configurable por el usuario ---
    TipoCombinacion = "Sencilla"            ' "Sencilla" / "Multiple" / "Reducida"
    Numeros_para_apuesta_multiple = 7
    numLimiteApuestas = 500

    ' Lotería (4 = Bonoloto, 1 = Primitiva, etc.)
    Call InicializarParam(2)

    ' Switches extra
    UseProbabilisticoMultiple = True        ' activar modelo probabilístico en Multiple
    UseVentanaReciente = False              ' generar con histórico completo
    VentanaSorteos = 200                    ' para comparativa / o generar si UseVentanaReciente=True
    CompararConVentana = True               ' añade comparativa de base al TXT

    ' Top de probabilidades solo en Multiple
    MostrarTopProb = (TipoCombinacion = "Multiple")

    ' Sencilla inteligente (activar solo si se usa Sencilla)
    If TipoCombinacion = "Sencilla" Then
        UseProbabilisticoSencilla = True
        SencillaEvitarDescartes = False
        SencillaMaxReintentos = 300
        SencillaTemperatura = 1.2             ' 0.8 más conservador; 1.2 más diversidad
        SencillaEstratificada = True        ' estructura por bonificaciones (paridad + bajos/altos)
    End If

    ' Reducida con garantía (si procede)
    GarantiaAciertos = 4
    NumListReducidas = Array(31, 6, 1, 16, 14, 10, 39, 15, 35, 2, 18, 23, 7, 26, 8, 21, 4, 30, 33, 13)

    ' --- Trazas de aciertos históricos ---
    TrazarAciertos = True
    TrazarSoloMostradas = False

    ' Archivo de salida
    SALIDA_TXT = "C:\Lote\" & config.Tabla & "--" & Format(Now, "yyyy-mm-dd-hh-nn-ss") & ".txt"

    ' Ejecutar
    Call GenerarCombinacionesProbables
    MsgBox "Proceso finalizado. Revisa: " & SALIDA_TXT, vbInformation
End Sub

' ---------------------------------------------------------
' Runner independiente para generar SOLO sugerencias a fichero
' ---------------------------------------------------------
Public Sub EjecutarSugeridorBonosAvanzado()
    Dim outFile As String
    Dim lotteryType As Long: lotteryType = 2
    Dim useVentana As Boolean: useVentana = True
    Dim nVentana As Long: nVentana = 200
    Dim modo As String: modo = "MaxContrast"
    Dim recentW As Double: recentW = 0.65

    outFile = "C:\Lote\Sugerencias-Avanzadas-" & Format(Now, "yyyy-mm-dd-hh-nn-ss") & ".txt"
    Call SugerirBonificacionesYSumasAvanzado(lotteryType, useVentana, nVentana, outFile, modo, recentW)
    MsgBox "Sugerencias avanzadas generadas en: " & outFile, vbInformation
End Sub