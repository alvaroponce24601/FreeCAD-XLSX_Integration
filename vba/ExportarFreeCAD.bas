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
    If Dir(outDir, vbDirectory) = "" Then MkDir outDir
    If Dir(logFile) <> "" Then Kill logFile

    ' Copia del libro (evita el bloqueo del fichero abierto y usa los valores actuales sin guardar)
    If Dir(tmpXlsx) <> "" Then Kill tmpXlsx
    ThisWorkbook.Worksheets("Params").Copy
    ActiveWorkbook.SaveAs tmpXlsx, xlOpenXMLWorkbook
    ActiveWorkbook.Close SaveChanges:=False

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

' Macro: lee la tabla de parametros del modelo FreeCAD y la vuelca en la hoja Params (A:Descripcion, B:Alias, C:Valor)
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
    ws.Range("A1:D1").Value = Array("Descripcion", "Alias", "Valor", "Unidad")
    ws.Range("A2:D200").ClearContents
    For i = 0 To UBound(filas)
        cols = Split(filas(i), vbTab)
        If UBound(cols) >= 2 Then
            n = n + 1
            ws.Cells(n + 1, 1).Value = cols(0)
            ws.Cells(n + 1, 2).Value = cols(1)
            ws.Cells(n + 1, 3).Value = Val(cols(2))   ' Val usa siempre el punto decimal
        End If
    Next i
    MsgBox n & " parametros importados desde " & modelo, vbInformation
End Sub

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
