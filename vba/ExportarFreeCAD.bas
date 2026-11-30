Attribute VB_Name = "ExportarFreeCAD"
Option Explicit

' Macro: copia el libro, lanza FreeCADCmd con tools\export_params.py y avisa del resultado.
' Rutas: se calculan respecto a la carpeta del libro (Parametros.xlsm debe estar en la raiz del proyecto).
' Ajusta FREECAD_CMD si FreeCAD esta instalado en otro sitio.

Private Const FREECAD_CMD As String = "D:\Portable\FreeCAD\bin\FreeCADCmd.exe"
Private Const CELDA_MODELO As String = "G1"   ' ruta del .FCStd elegido (F1 lleva la etiqueta)
Private Const CELDA_BASE As String = "G2"     ' nombre base de los .3mf (F2 lleva la etiqueta)

' Boton opcional "Elegir modelo": abre un selector de archivo y guarda la ruta en la hoja.
Public Sub SeleccionarModelo()
    Dim ws As Worksheet, ini As String, fd As FileDialog
    Set ws = ThisWorkbook.Worksheets("Params")
    ws.Range("F1").Value = "Modelo FreeCAD:"
    ws.Range("F1").Font.Bold = True
    ws.Range("F2").Value = "Nombre base .3mf:"   ' G2: escribe aqui el nombre base (vacio = nombre del modelo)
    ws.Range("F2").Font.Bold = True
    ini = ws.Range(CELDA_MODELO).Value
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "Elige el modelo de FreeCAD"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Modelos FreeCAD", "*.FCStd"
        If ini <> "" Then .InitialFileName = ini Else .InitialFileName = ThisWorkbook.Path & "\"
        If .Show = -1 Then ws.Range(CELDA_MODELO).Value = .SelectedItems(1)
    End With
End Sub

' Devuelve la ruta del modelo; si no hay una valida, pide elegirla. Cadena vacia = cancelado.
Private Function RutaModelo() As String
    Dim ruta As String
    ruta = CStr(ThisWorkbook.Worksheets("Params").Range(CELDA_MODELO).Value)
    If ruta = "" Or Dir(ruta) = "" Then
        SeleccionarModelo
        ruta = CStr(ThisWorkbook.Worksheets("Params").Range(CELDA_MODELO).Value)
    End If
    If ruta <> "" And Dir(ruta) <> "" Then RutaModelo = ruta
End Function

Public Sub ExportarA3MF()
    Dim raiz As String, outDir As String, tmpXlsx As String, logFile As String
    Dim sh As Object, env As Object, rc As Long, modelo As String

    raiz = ThisWorkbook.Path
    outDir = raiz & "\output"
    tmpXlsx = Environ$("TEMP") & "\fcx_params.xlsx"
    logFile = outDir & "\export.log"

    If Dir(FREECAD_CMD) = "" Then MsgBox "No encuentro FreeCADCmd.exe en:" & vbCrLf & FREECAD_CMD, vbCritical: Exit Sub
    modelo = RutaModelo()
    If modelo = "" Then Exit Sub
    ' Los limites pueden depender de otros valores: se recalculan con FreeCAD antes de validar
    If Not RefrescarLimites(modelo) Then Exit Sub
    Dim problemas As String
    problemas = ComprobarRangos(ThisWorkbook.Worksheets("Params"))
    If problemas <> "" Then
        MsgBox "No se exporta: hay valores fuera de rango." & vbCrLf & vbCrLf & problemas, vbExclamation, "Parametros fuera de rango"
        Exit Sub
    End If
    If Dir(outDir, vbDirectory) = "" Then MkDir outDir
    If Dir(logFile) <> "" Then Kill logFile

    CopiarParametros tmpXlsx

    Set sh = CreateObject("WScript.Shell")
    Set env = sh.Environment("Process")
    env("FCX_XLSX") = tmpXlsx
    env("FCX_FCSTD") = modelo
    env("FCX_OUTDIR") = outDir
    env("FCX_BASE") = Trim$(CStr(ThisWorkbook.Worksheets("Params").Range(CELDA_BASE).Value))

    Application.StatusBar = "Ejecutando FreeCAD..."
    Application.Cursor = xlWait
    rc = sh.Run("""" & FREECAD_CMD & """ """ & raiz & "\tools\export_params.py""", 0, True)
    Application.Cursor = xlDefault
    Application.StatusBar = False

    Dim txt As String
    txt = LeerTexto(logFile)
    If InStr(txt, "ERROR") > 0 Or txt = "" Then
        MsgBox "La exportacion fallo:" & vbCrLf & vbCrLf & IIf(txt = "", "(sin log, codigo " & rc & ")", txt), vbCritical
    Else
        MsgBox "Exportacion completada en:" & vbCrLf & outDir, vbInformation
        sh.Run "explorer """ & outDir & """"
    End If
End Sub

' Copia la hoja Params a un xlsx temporal (evita el bloqueo del libro abierto y usa los valores actuales sin guardar)
Private Sub CopiarParametros(destino As String)
    If Dir(destino) <> "" Then Kill destino
    ThisWorkbook.Worksheets("Params").Copy
    ActiveWorkbook.SaveAs destino, xlOpenXMLWorkbook
    ActiveWorkbook.Close SaveChanges:=False
End Sub

' Envia los valores actuales a FreeCAD y actualiza Min/Max con los limites recalculados (pueden ser formulas
' que dependen de otros parametros). Devuelve False si falla (ya ha avisado al usuario).
Private Function RefrescarLimites(modelo As String) As Boolean
    Dim tmpXlsx As String, tsv As String, sh As Object, env As Object, txt As String
    Dim filas() As String, cols() As String, i As Long, r As Long, ultima As Long, ws As Worksheet

    tmpXlsx = Environ$("TEMP") & "\fcx_params.xlsx"
    tsv = Environ$("TEMP") & "\fcx_limites.tsv"
    If Dir(tsv) <> "" Then Kill tsv
    CopiarParametros tmpXlsx

    Set sh = CreateObject("WScript.Shell")
    Set env = sh.Environment("Process")
    env("FCX_XLSX") = tmpXlsx
    env("FCX_FCSTD") = modelo
    env("FCX_TSV") = tsv
    Application.StatusBar = "Calculando limites en FreeCAD..."
    sh.Run """" & FREECAD_CMD & """ """ & ThisWorkbook.Path & "\tools\check_params.py""", 0, True
    Application.StatusBar = False

    txt = LeerUtf8(tsv)
    If Right$(txt, 2) <> "OK" Then
        MsgBox "No se pudieron calcular los limites:" & vbCrLf & vbCrLf & IIf(txt = "", "(sin salida)", txt), vbCritical
        Exit Function
    End If

    Set ws = ThisWorkbook.Worksheets("Params")
    ultima = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    filas = Split(Left$(txt, Len(txt) - 2), vbLf)
    For i = 0 To UBound(filas)
        cols = Split(filas(i), vbTab)
        If UBound(cols) >= 2 Then
            For r = 2 To ultima
                If CStr(ws.Cells(r, 2).Value) = cols(0) Then
                    If cols(1) <> "" Then ws.Cells(r, 4).Value = Val(cols(1)) Else ws.Cells(r, 4).ClearContents
                    If cols(2) <> "" Then ws.Cells(r, 5).Value = Val(cols(2)) Else ws.Cells(r, 5).ClearContents
                    Exit For
                End If
            Next r
        End If
    Next i
    FormatearTabla ws, ultima - 1
    RefrescarLimites = True
End Function

' Macro (cuarto boton): comprueba los valores actuales contra los limites recalculados por FreeCAD.
Public Sub ComprobarValores()
    Dim modelo As String, problemas As String
    If Dir(FREECAD_CMD) = "" Then MsgBox "No encuentro FreeCADCmd.exe en:" & vbCrLf & FREECAD_CMD, vbCritical: Exit Sub
    modelo = RutaModelo()
    If modelo = "" Then Exit Sub
    If Not RefrescarLimites(modelo) Then Exit Sub
    problemas = ComprobarRangos(ThisWorkbook.Worksheets("Params"))
    If problemas = "" Then
        MsgBox "Todos los valores estan dentro de sus limites (Min/Max actualizados).", vbInformation
    Else
        MsgBox "Hay valores fuera de rango:" & vbCrLf & vbCrLf & problemas, vbExclamation, "Parametros fuera de rango"
    End If
End Sub

' Macro: lee la tabla de parametros del modelo FreeCAD y la vuelca en la hoja Params (A:Descripcion, B:Alias, C:Valor, D:Min, E:Max)
Public Sub ImportarDeFreeCAD()
    Dim raiz As String, tsv As String, sh As Object, env As Object
    Dim txt As String, filas() As String, cols() As String, i As Long, n As Long
    Dim ws As Worksheet, modelo As String

    raiz = ThisWorkbook.Path
    tsv = Environ$("TEMP") & "\fcx_params.tsv"
    If Dir(FREECAD_CMD) = "" Then MsgBox "No encuentro FreeCADCmd.exe en:" & vbCrLf & FREECAD_CMD, vbCritical: Exit Sub
    modelo = RutaModelo()
    If modelo = "" Then Exit Sub
    If Dir(tsv) <> "" Then Kill tsv

    Set sh = CreateObject("WScript.Shell")
    Set env = sh.Environment("Process")
    env("FCX_FCSTD") = modelo
    env("FCX_TSV") = tsv

    Application.StatusBar = "Leyendo parametros de FreeCAD..."
    sh.Run """" & FREECAD_CMD & """ """ & raiz & "\tools\import_params.py""", 0, True
    Application.StatusBar = False

    txt = LeerUtf8(tsv)
    If Right$(txt, 2) <> "OK" Then
        MsgBox "La importacion fallo:" & vbCrLf & vbCrLf & IIf(txt = "", "(sin salida)", txt), vbCritical
        Exit Sub
    End If

    filas = Split(Left$(txt, Len(txt) - 2), vbLf)
    Set ws = ThisWorkbook.Worksheets("Params")
    ws.Range("A1:E1").Value = Array("Descripcion", "Alias", "Valor", "Min", "Max")
    With ws.Range("A2:E200")
        .ClearContents
        .Validation.Delete
        .FormatConditions.Delete
        .Interior.Pattern = xlNone
        .Borders.LineStyle = xlNone
    End With
    For i = 0 To UBound(filas)
        cols = Split(filas(i), vbTab)
        If UBound(cols) >= 4 Then
            n = n + 1
            ws.Cells(n + 1, 1).Value = cols(0)
            ws.Cells(n + 1, 2).Value = cols(1)
            ws.Cells(n + 1, 3).Value = Val(cols(2))   ' Val usa siempre el punto decimal
            If cols(3) <> "" Then ws.Cells(n + 1, 4).Value = Val(cols(3))   ' Min (vacio = sin limite)
            If cols(4) <> "" Then ws.Cells(n + 1, 5).Value = Val(cols(4))   ' Max (vacio = sin limite)
        End If
    Next i
    FormatearTabla ws, n
    MsgBox n & " parametros importados desde " & modelo, vbInformation
End Sub

' Da formato a la tabla: Valor editable (amarillo) con validacion Min/Max; el resto, solo lectura visual (gris).
Private Sub FormatearTabla(ws As Worksheet, n As Long)
    Dim r As Long, tieneMin As Boolean, tieneMax As Boolean, c As Range, fc As Object
    With ws.Range("A1:E1")
        .Font.Bold = True: .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(48, 84, 150): .HorizontalAlignment = xlCenter
    End With
    ws.Range("C1").Interior.Color = RGB(191, 143, 0)   ' columna editable destacada
    If n < 1 Then Exit Sub

    With ws.Range("A2:E" & n + 1)
        .Borders.LineStyle = xlContinuous: .Borders.Color = RGB(191, 191, 191)
    End With
    With ws.Range("A2:B" & n + 1): .Interior.Color = RGB(242, 242, 242): .Font.Color = RGB(89, 89, 89): End With
    With ws.Range("D2:E" & n + 1): .Interior.Color = RGB(242, 242, 242): .Font.Color = RGB(89, 89, 89): .HorizontalAlignment = xlCenter: End With
    With ws.Range("C2:C" & n + 1): .Interior.Color = RGB(255, 242, 204): .Font.Bold = True: End With
    ws.Columns("A").ColumnWidth = 28: ws.Columns("B").ColumnWidth = 24
    ws.Columns("C").ColumnWidth = 12: ws.Columns("D:E").ColumnWidth = 9

    For r = 2 To n + 1
        Set c = ws.Cells(r, 3)
        tieneMin = IsNumeric(ws.Cells(r, 4).Value) And Not IsEmpty(ws.Cells(r, 4).Value)
        tieneMax = IsNumeric(ws.Cells(r, 5).Value) And Not IsEmpty(ws.Cells(r, 5).Value)
        c.Validation.Delete
        With c.Validation
            If tieneMin And tieneMax Then
                .Add Type:=xlValidateDecimal, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:="=$D" & r, Formula2:="=$E" & r
                .InputMessage = "Valor entre " & ws.Cells(r, 4).Value & " y " & ws.Cells(r, 5).Value
            ElseIf tieneMin Then
                .Add Type:=xlValidateDecimal, AlertStyle:=xlValidAlertStop, Operator:=xlGreaterEqual, Formula1:="=$D" & r
                .InputMessage = "Valor minimo: " & ws.Cells(r, 4).Value
            ElseIf tieneMax Then
                .Add Type:=xlValidateDecimal, AlertStyle:=xlValidAlertStop, Operator:=xlLessEqual, Formula1:="=$E" & r
                .InputMessage = "Valor maximo: " & ws.Cells(r, 5).Value
            Else
                .Add Type:=xlValidateDecimal, AlertStyle:=xlValidAlertStop, Operator:=xlLess, Formula1:="1E+300"   ' cualquier numero
                .InputMessage = "Cualquier numero"
            End If
            .InputTitle = ws.Cells(r, 2).Value
            .ErrorTitle = "Fuera de rango"
            .ErrorMessage = "El valor de " & ws.Cells(r, 2).Value & " debe ser un numero dentro del rango permitido (columnas Min y Max)."
            .ShowInput = True: .ShowError = True
        End With
        ' Rojo si el valor (p. ej. pegado) incumple el rango o no es numero
        ' (condicion de tipo "valor de la celda": solo usa operadores, asi no depende del idioma de Excel)
        c.FormatConditions.Delete
        Set fc = Nothing
        If tieneMin And tieneMax Then
            Set fc = c.FormatConditions.Add(Type:=xlCellValue, Operator:=xlNotBetween, Formula1:="=$D" & r, Formula2:="=$E" & r)
        ElseIf tieneMin Then
            Set fc = c.FormatConditions.Add(Type:=xlCellValue, Operator:=xlLess, Formula1:="=$D" & r)
        ElseIf tieneMax Then
            Set fc = c.FormatConditions.Add(Type:=xlCellValue, Operator:=xlGreater, Formula1:="=$E" & r)
        End If
        If Not fc Is Nothing Then fc.Interior.Color = RGB(255, 150, 150): fc.Font.Color = RGB(156, 0, 6)
    Next r
End Sub

' Devuelve "" si todos los valores estan dentro de su rango; si no, la lista de problemas (y selecciona el primero).
Private Function ComprobarRangos(ws As Worksheet) As String
    Dim r As Long, ultima As Long, v, lo, hi, msg As String, nombre As String, primera As Long
    ultima = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    For r = 2 To ultima
        nombre = CStr(ws.Cells(r, 2).Value)
        If nombre <> "" Then
            v = ws.Cells(r, 3).Value: lo = ws.Cells(r, 4).Value: hi = ws.Cells(r, 5).Value
            Dim fallo As String: fallo = ""
            If IsEmpty(v) Or Not IsNumeric(v) Then
                fallo = "- " & nombre & ": no es un numero"
            ElseIf Not IsEmpty(lo) And IsNumeric(lo) And v < lo Then
                fallo = "- " & nombre & " = " & v & " (minimo " & lo & ")"
            ElseIf Not IsEmpty(hi) And IsNumeric(hi) And v > hi Then
                fallo = "- " & nombre & " = " & v & " (maximo " & hi & ")"
            End If
            If fallo <> "" Then
                msg = msg & fallo & vbCrLf
                If primera = 0 Then primera = r
            End If
        End If
    Next r
    If primera > 0 Then ws.Activate: ws.Cells(primera, 3).Select
    ComprobarRangos = msg
End Function

Private Function LeerUtf8(ruta As String) As String
    Dim st As Object
    If Dir(ruta) = "" Then Exit Function
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.LoadFromFile ruta
    LeerUtf8 = Replace(st.ReadText, vbCr, "")
    st.Close
End Function

Private Function LeerTexto(ruta As String) As String
    Dim f As Integer
    If Dir(ruta) = "" Then Exit Function
    f = FreeFile
    Open ruta For Binary Access Read As #f
    LeerTexto = Space$(LOF(f))
    Get #f, , LeerTexto
    Close #f
End Function
