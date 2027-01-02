Imports System
Imports System.Collections.Generic
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Runtime.InteropServices
Imports System.Runtime.InteropServices.ComTypes
Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.EditorInput
Imports Autodesk.AutoCAD.Geometry
Imports Autodesk.AutoCAD.Runtime
Imports Microsoft.Office.Interop

Public Class Кабелен_Журнал
    Private Const СЛОЙ_ЕЛЕКТРО As String = "ELEKTRO"
    Dim cu As CommonUtil = New CommonUtil()
    Public Structure КлючВъзел2D
        Public Property Вид As String           ' "ТАБЛО", "БЛОК", "РК"
        Public Property Идентификатор As String  ' ObjectId.ToString() или квантуван "X_Y"

        Public Shared Function ОтТочка2D(pt As Point3d, tol As Double) As КлючВъзел2D
            Dim stepSize As Double = If(tol <= 0.0001, 0.001, tol)
            Dim qx As Long = CLng(Math.Round(pt.X / stepSize))
            Dim qy As Long = CLng(Math.Round(pt.Y / stepSize))
            Return New КлючВъзел2D With {
            .Вид = "РК",
            .Идентификатор = $"{qx}_{qy}"
        }
        End Function
    End Structure
    <CommandMethod("ТК_ЕКСПОРТ")>
    Public Sub ТК_ЕКСПОРТ()
        Dim doc As Document = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then Return
        Dim ed As Editor = doc.Editor
        If БуферТК.Count = 0 Then
            ed.WriteMessage(vbLf & "Буферът е празен — няма ТК за експорт.")
            Return
        End If
        Dim fullName As String = doc.Name
        Dim filePath As String = Path.GetDirectoryName(fullName)
        Dim fileName As String = Path.GetFileNameWithoutExtension(fullName)
        If String.IsNullOrWhiteSpace(filePath) OrElse Not Directory.Exists(filePath) Then
            filePath = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments)
        End If
        Dim nameExcel As String = Path.Combine(filePath, "Кабелен_Журнал.xlsx")
        If Not File.Exists(nameExcel) Then СъздайExcelФайл(nameExcel)
        РаботиВExcelФайл(nameExcel)
    End Sub
    Private Shared Sub СъздайExcelФайл(nameExcel As String)
        Dim xlType As Type = Type.GetTypeFromProgID("Excel.Application")

        Dim xlApp As Object = Activator.CreateInstance(xlType)
        xlApp.Visible = False
        xlApp.DisplayAlerts = False

        Dim xlWorkbooks As Object = xlApp.Workbooks
        Dim xlWorkbook As Object = xlWorkbooks.Add()
        Dim xlSheets As Object = xlWorkbook.Worksheets
        Dim wsЖурнал As Object = xlSheets.Item(1)

        Try
            wsЖурнал.Name = "Журнал"
            ОправиЛистЖурнал(wsЖурнал)
            xlWorkbook.SaveAs(nameExcel)
        Finally
            ОсвободиCOM(wsЖурнал)
            ОсвободиCOM(xlSheets)
            If xlWorkbook IsNot Nothing Then
                Try : xlWorkbook.Close(False) : Catch : End Try
                ОсвободиCOM(xlWorkbook)
            End If
            ОсвободиCOM(xlWorkbooks)
            If xlApp IsNot Nothing Then
                Try : xlApp.Quit() : Catch : End Try
                ОсвободиCOM(xlApp)
            End If
            GC.Collect()
            GC.WaitForPendingFinalizers()
        End Try
    End Sub
    Private Shared Sub ОсвободиCOM(ByRef obj As Object)
        If obj Is Nothing Then Return
        Try
            If System.Runtime.InteropServices.Marshal.IsComObject(obj) Then
                System.Runtime.InteropServices.Marshal.FinalReleaseComObject(obj)
            End If
        Catch
        Finally
            obj = Nothing
        End Try
    End Sub
    Private Shared Sub ОправиЛистЖурнал(wsЖурнал As Object)
        Dim заглавия As String() = {"Означение на кабела",
                                    "Начало",
                                    "Край",
                                    "тип и сечение на кабела [mm²]",
                                    "дължина [m]",
                                    "полага се"}
        Dim шириниКолони As Double() = {17, 30, 30, 17, 15, 25}

        For i As Integer = 0 To шириниКолони.Length - 1
            Dim колонаОбласт As Object = wsЖурнал.Columns(i + 1)
            With колонаОбласт
                .ColumnWidth = шириниКолони(i)
            End With
            ОсвободиCOM(колонаОбласт)
        Next

        Dim pageSetup As Object = wsЖурнал.PageSetup
        With pageSetup
            .PaperSize = 9 ' xlPaperA4
            .Orientation = 2 ' xlLandscape
            .CenterHorizontally = True
            .TopMargin = 2.5 * 28.3464567
            .BottomMargin = 1.5 * 28.3464567
            .LeftMargin = 0.5 * 28.3464567
            .RightMargin = 0.5 * 28.3464567
            .CenterFooter = "стр. &P от &N"
        End With
        ОсвободиCOM(pageSetup)
        Dim диапазон As Object = wsЖурнал.Range("A:Z")
        With диапазон
            .Font.Name = "Cambria"
            .Font.Size = 12
            .WrapText = True
        End With
        ОсвободиCOM(диапазон)
        Dim заглавиеОбласт As Object = wsЖурнал.Range("A1:F1")
        With заглавиеОбласт
            .Merge()
            .RowHeight = 14
            .HorizontalAlignment = -4108 ' xlCenter
            .VerticalAlignment = -4108   ' xlCenter
            With .Font
                .Name = "Cambria"
                .Size = 16
                .Bold = True
            End With
        End With
        ОсвободиCOM(заглавиеОбласт)

        Dim клеткаЗаглавие As Object = wsЖурнал.Range("A1")
        клеткаЗаглавие.Value = "КАБЕЛЕН ЖУРНАЛ"
        ОсвободиCOM(клеткаЗаглавие)

        Dim текстОбект As String = ""
        Using frm As New Form_ExcelUtilForm()
            текстОбект = frm.InsertObekt()
        End Using

        Dim обектОбласт As Object = wsЖурнал.Range("A2:F2")
        With обектОбласт
            .Merge()
            .RowHeight = 42
            .VerticalAlignment = -4160   ' xlVAlignTop
            .HorizontalAlignment = -4131 ' xlHAlignLeft
            With .Font
                .Name = "Cambria"
                .Size = 12
                .Bold = True
            End With
        End With
        ОсвободиCOM(обектОбласт)
        Dim клеткаОбект As Object = wsЖурнал.Range("A2")
        клеткаОбект.Value = "ОБЕКТ: " & текстОбект
        ОсвободиCOM(клеткаОбект)

        Dim обектАнтетка As Object = wsЖурнал.Range("A3:F3")
        With обектАнтетка
            .RowHeight = 31
            .VerticalAlignment = Excel.XlVAlign.xlVAlignCenter
            .HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter
            With .Interior
                .Pattern = Excel.XlPattern.xlPatternSolid
                .PatternColorIndex = 24
                .ThemeColor = Excel.XlThemeColor.xlThemeColorDark1
                .TintAndShade = -0.2
                .PatternTintAndShade = 0
            End With
            .Font.Bold = vbTrue
            .Font.Size = 12
            .WrapText = vbTrue
            .Font.ColorIndex = Excel.XlColorIndex.xlColorIndexAutomatic
            .Borders(Excel.XlBordersIndex.xlDiagonalDown).LineStyle = Excel.XlLineStyle.xlLineStyleNone
            .Borders(Excel.XlBordersIndex.xlDiagonalUp).LineStyle = Excel.XlLineStyle.xlLineStyleNone
            .Borders(Excel.XlBordersIndex.xlInsideHorizontal).LineStyle = Excel.XlLineStyle.xlLineStyleNone
            With .Borders(Excel.XlBordersIndex.xlEdgeLeft)
                .LineStyle = Excel.XlLineStyle.xlContinuous
                .ColorIndex = Excel.XlColorIndex.xlColorIndexAutomatic
                .TintAndShade = 0
                .Weight = Excel.XlBorderWeight.xlMedium
            End With
            With .Borders(Excel.XlBordersIndex.xlEdgeTop)
                .LineStyle = Excel.XlLineStyle.xlContinuous
                .ColorIndex = Excel.XlColorIndex.xlColorIndexAutomatic
                .TintAndShade = 0
                .Weight = Excel.XlBorderWeight.xlMedium
            End With
            With .Borders(Excel.XlBordersIndex.xlEdgeBottom)
                .LineStyle = Excel.XlLineStyle.xlContinuous
                .ColorIndex = Excel.XlColorIndex.xlColorIndexAutomatic
                .TintAndShade = 0
                .Weight = Excel.XlBorderWeight.xlMedium
            End With
            With .Borders(Excel.XlBordersIndex.xlEdgeRight)
                .LineStyle = Excel.XlLineStyle.xlContinuous
                .ColorIndex = Excel.XlColorIndex.xlColorIndexAutomatic
                .TintAndShade = 0
                .Weight = Excel.XlBorderWeight.xlMedium
            End With
            With .Borders(Excel.XlBordersIndex.xlInsideVertical)
                .LineStyle = Excel.XlLineStyle.xlContinuous
                .ColorIndex = Excel.XlColorIndex.xlColorIndexAutomatic
                .TintAndShade = 0
                .Weight = Excel.XlBorderWeight.xlThin
            End With
        End With
        ОсвободиCOM(обектАнтетка)
        For i As Integer = 0 To заглавия.Length - 1
            wsЖурнал.Cells(3, i + 1).Value = заглавия(i)
        Next
    End Sub
    Private Sub РаботиВExcelФайл(ByVal nameExcel As String)
        Dim xlApp As Object = Nothing
        Dim wb As Object = Nothing
        Dim wsЖурнал As Object = Nothing
        Try
            xlApp = CreateObject("Excel.Application")
            xlApp.Visible = False
            xlApp.DisplayAlerts = False
            wb = xlApp.Workbooks.Open(nameExcel)
            wsЖурнал = wb.Sheets("Журнал")
            ' Константа за Excel: xlUp = -4162
            Const xlUp As Integer = -4162
            Dim ключоваКолона As Object = wsЖурнал.Range("A" & wsЖурнал.Rows.Count.ToString())
            Dim последенКлетка As Object = ключоваКолона.End(xlUp)
            Dim последенРед As Integer = CInt(последенКлетка.Row)
            ОсвободиCOM(последенКлетка)
            ОсвободиCOM(ключоваКолона)
            Dim първиСвободенРед As Integer = If(последенРед < 4, 4, последенРед + 1)
            Dim текущРед As Integer = първиСвободенРед
            Dim nomSeg As Integer = 1
            For Each групаТК In БуферТК
                ВмъкниРедТоковКръг(wsЖурнал, текущРед, групаТК.НомерТК)
                nomSeg = 1
                For Each кабел In групаТК.Участъци
                    ' ТК_ДОБАВИ     
                    ' ТК_ЕКСПОРТ
                    текущРед += 1
                    Dim НомерТК As String = "Каб. № " & кабел.НомерТК + " / " & nomSeg.ToString()
                    Dim типКабел As String = cu.line_Layer(кабел.Слой)
                    Dim Полагане As String = cu.GET_line_Type(кабел.ТипЛиния, vbFalse)

                    ЗапишиСегментТК(wsЖурнал,
                                    текущРед,
                                    НомерТК,
                                    кабел.ОтВъзел,
                                    кабел.ДоВъзел,
                                    кабел.Дължина,
                                    типКабел,
                                    Полагане)
                    nomSeg += 1
                Next
                текущРед += 1
            Next
            wb.Save()
        Catch ex As System.Exception
            Dim acDoc As Document = Application.DocumentManager.MdiActiveDocument
            If acDoc IsNot Nothing Then
                acDoc.Editor.WriteMessage(vbLf & "Грешка при отваряне на Excel файла: " & ex.Message)
            End If
        Finally
            If wsЖурнал IsNot Nothing Then
                ОсвободиCOM(wsЖурнал)
            End If
            If wb IsNot Nothing Then
                Try
                    wb.Close(False)
                Catch
                End Try
                ОсвободиCOM(wb)
            End If
            If xlApp IsNot Nothing Then
                Try
                    xlApp.Quit()
                Catch
                End Try
                ОсвободиCOM(xlApp)
            End If
        End Try
    End Sub
    Private Sub ВмъкниРедТоковКръг(ByVal wsЖурнал As Object,
                                    ByVal ред As Integer,
                                    ByVal номерТоковКръг As String)
        Dim област As Object = wsЖурнал.Range("A" & ред & ":F" & ред)
        With област
            .Merge()
            .RowHeight = 24
            .HorizontalAlignment = -4131 ' xlHAlignLeft
            .VerticalAlignment = -4108   ' xlCenter
            With .Font
                .Name = "Cambria"
                .Size = 14
                .Bold = True
            End With
            With .Interior
                ' Мек пастелнозелен фон (BGR формат за Excel COM)
                .Color = RGB(211, 232, 198)
            End With
        End With
        ОсвободиCOM(област)
        Dim клетка As Object = wsЖурнал.Range("A" & ред)
        клетка.Value = "ТОКОВ КРЪГ """ & номерТоковКръг & """"
        ОсвободиCOM(клетка)
    End Sub
    Private Sub ЗапишиСегментТК(ByVal wsЖурнал As Object,
                                ByVal ред As Integer,
                                ByVal Означение As String,
                                ByVal Начало As String,
                                ByVal Край As String,
                                ByVal Дължина As Double,
                                ByVal типКабел As String,
                                ByVal Полагане As String
                                )

        Dim ДължинаФорматирана As String = (Дължина / 100).ToString("0.00", System.Globalization.CultureInfo.InvariantCulture)
        Dim област As Object = wsЖурнал.Range("A" & ред & ":F" & ред)
        With област
            .Value2 = New Object() {
                Означение,
                Начало,
                Край,
                типКабел,
                ДължинаФорматирана,
                Полагане
            }
            With .Font
                .Name = "Cambria"
                .Size = 12
                .Bold = False
            End With
            .VerticalAlignment = -4108 ' xlCenter
            Const xlContinuous As Integer = 1
            Const xlDot As Integer = -4118
            Const xlThin As Integer = 2

            Const xlEdgeLeft As Integer = 7
            Const xlEdgeTop As Integer = 8
            Const xlEdgeBottom As Integer = 9
            Const xlEdgeRight As Integer = 10
            Const xlInsideVertical As Integer = 11
            Const xlInsideHorizontal As Integer = 12

            Dim рамки As Object = .Borders
            With рамки
                .LineStyle = xlContinuous
                With .Item(xlEdgeLeft)
                    .LineStyle = xlContinuous
                    .Weight = xlThin
                    .ColorIndex = 1
                End With
                With .Item(xlEdgeRight)
                    .LineStyle = xlContinuous
                    .Weight = xlThin
                    .ColorIndex = 1
                End With
                With .Item(xlInsideVertical)
                    .LineStyle = xlContinuous
                    .Weight = xlThin
                    .ColorIndex = 1
                End With
                With .Item(xlEdgeTop)
                    .LineStyle = xlDot
                    .Weight = xlThin
                    .ColorIndex = 1
                End With
                With .Item(xlEdgeBottom)
                    .LineStyle = xlDot
                    .Weight = xlThin
                    .ColorIndex = 1
                End With
                With .Item(xlInsideHorizontal)
                    .LineStyle = xlDot
                    .Weight = xlThin
                    .ColorIndex = 1
                End With
            End With
            ОсвободиCOM(рамки)
        End With
        ОсвободиCOM(област)
    End Sub
End Class