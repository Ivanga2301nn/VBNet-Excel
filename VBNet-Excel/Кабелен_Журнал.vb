Imports System
Imports System.Collections.Generic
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

    ''' <summary>
    ''' Един участък от веригата на токовия кръг (ред в журнала).
    ''' </summary>
    Public Class ЗаписУчастък
        Public Property НомерТК As String           ' Означение на токовия кръг (напр. О 12, 15, ТК1).
        Public Property ОтВъзел As String           ' Начален възел на участъка (напр. РТ, РК-114, Лампа 1).
        Public Property ДоВъзел As String           ' Краен възел на участъка (напр. РК-114, Ключ-114, Лампа 2).
        Public Property Дължина As Double           ' Геометрична дължина на участъка от чертежа (в единиците на DWG).
        Public Property ТипЛиния As String          ' Тип на линията / Linetype от AutoCAD (напр. Continuous, HIDDEN, DASHED).
        Public Property Слой As String              ' Слой на контура в AutoCAD (напр. EL_*).
    End Class

    ''' <summary>
    ''' Събран токов кръг в буфера за текущата сесия.
    ''' </summary>
    Public Class ЗаписТоковКръг
        Public Property НомерТК As String                           ' Уникален код/номер на токовия кръг в буфера.
        Public Property Участъци As New List(Of ЗаписУчастък)()     ' Подреден списък от кабелни участъци на ТК.
    End Class

    Private Enum ВидВъзел
        Неизвестен                                  ' Неопределен вид обект.
        РазклонениеDonut                            ' Разклонителна кутия / възел, обозначен с Donut.
        БлокЕлектро                                 ' Електротехнически блок в слой ELEKTRO.
        СвободенКрай                                ' Край без намерен блок или Donut в радиуса.
    End Enum

    Private Class ОбектЕлектро
        Public Property Вид As ВидВъзел              ' Вид на обекта от слой ELEKTRO.
        Public Property Кръг As String               ' Стойност на атрибут КРЪГ.
        Public Property Табло As String              ' Стойност на атрибут ТАБЛО.
        Public Property Visibility As String         ' Активно Visibility състояние на динамичния блок.
        Public Property Позиция As Point3d           ' Точка на вмъкване (или център на Donut).
        Public Property Handle As String             ' AutoCAD Handle на обекта.
    End Class

    ' Временен буфер за събраните ТК в текущата сесия (без запис в DWG и без отваряне на Excel за всеки ТК).
    Private Shared ReadOnly _буферТК As New List(Of ЗаписТоковКръг)()

    <CommandMethod("ТК_ДОБАВИ")>
    Public Sub ТК_ДОБАВИ()
        Dim doc As Document = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then Return
        Dim ed As Editor = doc.Editor

        ' 1. Извличане на геометрията от съществуващия код (без ръчно питане за ТК)
        Dim fireCmd As New FireLoopCommands()
        Dim сегменти As List(Of СегментТрасе) = fireCmd.NUMBER_FIRE_LOOP()

        If сегменти Is Nothing OrElse сегменти.Count = 0 Then
            ed.WriteMessage(vbLf & "Не са разпознати сегменти за ТК.")
            Return
        End If

        ' 2. Еднократно индексиране на блоковете и Donut-ите в ELEKTRO
        Dim индексЕлектро As List(Of ОбектЕлектро) = ИндексирайЕлектро(doc.Database)
        Dim броячРК As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)
        Dim радиусТърсене As Double = 25.0 ' Нагоди спрямо единиците на чертежа

        ' 3. Определяме номера на ТК от атрибут КРЪГ на блоковете около сегментите
        Dim номерТК As String = ОпределиНомерТК(doc.Database, сегменти, индексЕлектро, радиусТърсене)
        Dim запис As New ЗаписТоковКръг With {
            .НомерТК = номерТК
        }

        Using tr As Transaction = doc.Database.TransactionManager.StartTransaction()
            For Each seg In сегменти
                If seg Is Nothing Then Continue For

                Dim дължина As Double = 0.0
                Dim типЛиния As String = String.Empty
                Dim началоТочка As Point3d = Point3d.Origin
                Dim крайТочка As Point3d = Point3d.Origin
                Dim имаГеометрия As Boolean = False

                If Not seg.ObjectId.IsNull Then
                    Dim ent As Entity = TryCast(tr.GetObject(seg.ObjectId, OpenMode.ForRead), Entity)
                    If ent IsNot Nothing Then
                        типЛиния = ПрочетиТипЛиния(ent, tr)

                        Dim curve As Curve = TryCast(ent, Curve)
                        If curve IsNot Nothing Then
                            началоТочка = curve.StartPoint
                            крайТочка = curve.EndPoint
                            имаГеометрия = True

                            Try
                                дължина = curve.GetDistanceAtParameter(curve.EndParam)
                            Catch
                                дължина = 0.0
                            End Try
                        End If
                    End If
                End If

                Dim отВъзел As String = "Начало"
                Dim доВъзел As String = "Край"

                If имаГеометрия Then
                    отВъзел = ФорматирайВъзел(началоТочка, индексЕлектро, запис.НомерТК, броячРК, радиусТърсене, "Начало")
                    доВъзел = ФорматирайВъзел(крайТочка, индексЕлектро, запис.НомерТК, броячРК, радиусТърсене, "Край")
                End If

                запис.Участъци.Add(New ЗаписУчастък With {
                    .НомерТК = запис.НомерТК,
                    .ОтВъзел = отВъзел,
                    .ДоВъзел = доВъзел,
                    .Дължина = дължина,
                    .ТипЛиния = типЛиния,
                    .Слой = seg.LayerName
                })
            Next

            tr.Commit()
        End Using

        _буферТК.Add(запис)
        ed.WriteMessage(vbLf & "Добавен ТК '" & запис.НомерТК & "' (" & запис.Участъци.Count.ToString() & " участъка). Общо в буфера: " & _буферТК.Count.ToString() & ".")
    End Sub

    <CommandMethod("ТК_СПИСЪК")>
    Public Sub ТК_СПИСЪК()
        Dim doc As Document = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then Return

        doc.Editor.WriteMessage(vbLf & "Събрани ТК в буфера: " & _буферТК.Count.ToString())
        For Each елементТК As ЗаписТоковКръг In _буферТК
            doc.Editor.WriteMessage(vbLf & " - " & елементТК.НомерТК & ": " & елементТК.Участъци.Count.ToString() & " участъка")
        Next
    End Sub
    Private Shared Function ОпределиНомерТК(db As Database,
                                          сегменти As List(Of СегментТрасе),
                                          индексЕлектро As List(Of ОбектЕлектро),
                                          радиус As Double) As String
        If db Is Nothing OrElse сегменти Is Nothing OrElse индексЕлектро Is Nothing OrElse индексЕлектро.Count = 0 Then
            Return "НЕИЗВЕСТЕН"
        End If

        Dim срещания As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)

        Using tr As Transaction = db.TransactionManager.StartTransaction()
            For Each seg In сегменти
                If seg Is Nothing OrElse seg.ObjectId.IsNull Then Continue For
                Dim curve As Curve = TryCast(tr.GetObject(seg.ObjectId, OpenMode.ForRead), Curve)
                If curve Is Nothing Then Continue For

                For Each pt In New Point3d() {curve.StartPoint, curve.EndPoint}
                    Dim найБлизъкБлок As ОбектЕлектро = НамериНайБлизъкЕлектро(pt, индексЕлектро, радиус, толькоБлок:=True)
                    If найБлизъкБлок IsNot Nothing AndAlso Not String.IsNullOrWhiteSpace(найБлизъкБлок.Кръг) Then
                        Dim ключ As String = найБлизъкБлок.Кръг.Trim()
                        If срещания.ContainsKey(ключ) Then
                            срещания(ключ) = срещания(ключ) + 1
                        Else
                            срещания(ключ) = 1
                        End If
                    End If
                Next
            Next
            tr.Commit()
        End Using

        If срещания.Count = 0 Then Return "НЕИЗВЕСТЕН"

        Return срещания.OrderByDescending(Function(kv) kv.Value).First().Key
    End Function
    ''' <summary>
    ''' Индексира еднократно блоковете (с КРЪГ, ТАБЛО, Visibility) и Donut-ите в слой ELEKTRO.
    ''' </summary>
    Private Shared Function ИндексирайЕлектро(db As Database) As List(Of ОбектЕлектро)
        Dim резултат As New List(Of ОбектЕлектро)()
        If db Is Nothing Then Return резултат

        Using tr As Transaction = db.TransactionManager.StartTransaction()
            Dim bt As BlockTable = TryCast(tr.GetObject(db.BlockTableId, OpenMode.ForRead), BlockTable)
            Dim ms As BlockTableRecord = TryCast(tr.GetObject(bt(BlockTableRecord.ModelSpace), OpenMode.ForRead), BlockTableRecord)

            For Each id As ObjectId In ms
                Dim ent As Entity = TryCast(tr.GetObject(id, OpenMode.ForRead), Entity)
                If ent Is Nothing Then Continue For
                If Not String.Equals(ent.Layer, СЛОЙ_ЕЛЕКТРО, StringComparison.OrdinalIgnoreCase) Then Continue For

                If TypeOf ent Is BlockReference Then
                    Dim br As BlockReference = DirectCast(ent, BlockReference)
                    Dim кръг As String = String.Empty
                    Dim табло As String = String.Empty
                    ПрочетиАтрибутиКръгТабло(br, tr, кръг, табло)

                    Dim обектБлок As New ОбектЕлектро()
                    обектБлок.Вид = ВидВъзел.БлокЕлектро
                    обектБлок.Кръг = кръг
                    обектБлок.Табло = табло
                    обектБлок.Visibility = ПрочетиVisibility(br)
                    обектБлок.Позиция = br.Position
                    обектБлок.Handle = br.Handle.ToString()
                    резултат.Add(обектБлок)

                ElseIf TypeOf ent Is Polyline Then
                    Dim pl As Polyline = DirectCast(ent, Polyline)
                    If ЕDonut(pl) Then
                        Dim ext As Extents3d = pl.GeometricExtents
                        Dim център As New Point3d(
                            0.5 * (ext.MinPoint.X + ext.MaxPoint.X),
                            0.5 * (ext.MinPoint.Y + ext.MaxPoint.Y),
                            0.5 * (ext.MinPoint.Z + ext.MaxPoint.Z))

                        Dim обектDonut As New ОбектЕлектро()
                        обектDonut.Вид = ВидВъзел.РазклонениеDonut
                        обектDonut.Позиция = център
                        обектDonut.Handle = pl.Handle.ToString()
                        резултат.Add(обектDonut)
                    End If
                End If
            Next

            tr.Commit()
        End Using

        Return резултат
    End Function
    Private Shared Sub ПрочетиАтрибутиКръгТабло(br As BlockReference,
                                                 tr As Transaction,
                                                 ByRef кръг As String,
                                                 ByRef табло As String)
        кръг = String.Empty
        табло = String.Empty
        If br Is Nothing OrElse tr Is Nothing OrElse br.AttributeCollection Is Nothing Then Return

        For Each attId As ObjectId In br.AttributeCollection
            If attId.IsNull Then Continue For
            Dim attRef As AttributeReference = TryCast(tr.GetObject(attId, OpenMode.ForRead), AttributeReference)
            If attRef Is Nothing Then Continue For

            Dim tag As String = If(attRef.Tag, String.Empty).Trim()
            Dim val As String = If(attRef.TextString, String.Empty).Trim()

            If String.Equals(tag, "КРЪГ", StringComparison.OrdinalIgnoreCase) Then
                кръг = val
            ElseIf String.Equals(tag, "ТАБЛО", StringComparison.OrdinalIgnoreCase) Then
                табло = val
            End If
        Next
    End Sub
    Private Shared Function ПрочетиVisibility(br As BlockReference) As String
        If br Is Nothing OrElse Not br.IsDynamicBlock Then Return String.Empty

        Dim props As DynamicBlockReferencePropertyCollection = br.DynamicBlockReferencePropertyCollection
        If props Is Nothing Then Return String.Empty

        For Each prop As DynamicBlockReferenceProperty In props
            If prop Is Nothing Then Continue For
            If String.Equals(prop.PropertyName, "Visibility", StringComparison.OrdinalIgnoreCase) Then
                Return If(prop.Value Is Nothing, String.Empty, prop.Value.ToString().Trim())
            End If
        Next

        Return String.Empty
    End Function
    Private Shared Function ЕDonut(pl As Polyline) As Boolean
        If pl Is Nothing OrElse Not pl.Closed OrElse pl.NumberOfVertices < 2 Then Return False

        For i As Integer = 0 To pl.NumberOfVertices - 1
            If Math.Abs(pl.GetBulgeAt(i)) > 0.2 Then Return True
        Next

        Return False
    End Function
    Private Shared Function ПрочетиТипЛиния(ent As Entity, tr As Transaction) As String
        If ent Is Nothing OrElse tr Is Nothing Then Return String.Empty

        Dim ltId As ObjectId = ent.LinetypeId
        If String.Equals(ent.Linetype, "ByLayer", StringComparison.OrdinalIgnoreCase) Then
            Dim ltr As LayerTableRecord = TryCast(tr.GetObject(ent.LayerId, OpenMode.ForRead), LayerTableRecord)
            If ltr IsNot Nothing Then ltId = ltr.LinetypeObjectId
        End If

        Dim ltRec As LinetypeTableRecord = TryCast(tr.GetObject(ltId, OpenMode.ForRead), LinetypeTableRecord)
        Return If(ltRec Is Nothing, ent.Linetype, ltRec.Name)
    End Function
    Private Shared Function НамериНайБлизъкЕлектро(точка As Point3d,
                                                  индексЕлектро As List(Of ОбектЕлектро),
                                                  радиус As Double,
                                                  толькоБлок As Boolean) As ОбектЕлектро
        If индексЕлектро Is Nothing OrElse индексЕлектро.Count = 0 Then Return Nothing

        Dim найДобър As ОбектЕлектро = Nothing
        Dim найМалкоРазстояние As Double = радиус

        For Each обект As ОбектЕлектро In индексЕлектро
            If толькоБлок AndAlso обект.Вид <> ВидВъзел.БлокЕлектро Then Continue For
            Dim dist As Double = обект.Позиция.DistanceTo(точка)
            If dist <= найМалкоРазстояние Then
                найМалкоРазстояние = dist
                найДобър = обект
            End If
        Next

        Return найДобър
    End Function
    Private Shared Function ФорматирайВъзел(точка As Point3d,
                                            индексЕлектро As List(Of ОбектЕлектро),
                                            номерТК As String,
                                            броячРК As Dictionary(Of String, Integer),
                                            радиус As Double,
                                            поПодразбиране As String) As String
        Dim найБлизък As ОбектЕлектро = НамериНайБлизъкЕлектро(точка, индексЕлектро, радиус, толькоБлок:=False)
        If найБлизък Is Nothing Then Return поПодразбиране

        If найБлизък.Вид = ВидВъзел.РазклонениеDonut Then
            Dim пореден As Integer = 0
            If Not броячРК.TryGetValue(найБлизък.Handle, пореден) Then
                пореден = броячРК.Count + 1
                броячРК(найБлизък.Handle) = пореден
            End If
            Return "РК-" & номерТК & "-" & пореден.ToString()
        End If

        Dim части As New List(Of String)()
        If Not String.IsNullOrWhiteSpace(найБлизък.Табло) Then части.Add(найБлизък.Табло)
        If Not String.IsNullOrWhiteSpace(найБлизък.Кръг) Then части.Add(найБлизък.Кръг)
        If Not String.IsNullOrWhiteSpace(найБлизък.Visibility) Then части.Add(найБлизък.Visibility)

        If части.Count > 0 Then
            Return String.Join(" / ", части)
        End If

        Return поПодразбиране
    End Function

    <CommandMethod("ТК_ЕКСПОРТ")>
    Public Sub ТК_ЕКСПОРТ()
        Dim doc As Document = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then Return
        Dim ed As Editor = doc.Editor

        If _буферТК.Count = 0 Then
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
                .Size = 14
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
            ' Ред 1: КАБЕЛЕН ЖУРНАЛ
            ' Ред 2: ОБЕКТ: ...
            ' Ред 3: (предстои да уточним заглавията на колоните)
            Dim първиСвободенРед As Integer = If(последенРед < 4, 4, последенРед + 1)
            Dim текущРед As Integer = първиСвободенРед
            For Each групаТК In _буферТК
                ВмъкниРедТоковКръг(wsЖурнал, текущРед, групаТК.НомерТК)
                текущРед += 1
                For Each кабел In групаТК.Участъци
                    ' ТК_ДОБАВИ     
                    ' ТК_ЕКСПОРТ
                    Dim НомерТК As String = "Каб. № " & кабел.НомерТК + " / " & текущРед.ToString()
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

                    'Private Sub ЗапишиСегментТК(ByVal wsЖурнал As Object,
                    '        ByVal ред As Integer,
                    '        ByVal Означение As String,
                    '        ByVal Начало As String,
                    '        ByVal Край As String,
                    '        ByVal Дължина As Double,
                    '        ByVal типКабел As String,
                    '        ByVal Полагане As String
                    '        )




                    текущРед += 1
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
                .Size = 11
                .Bold = True
            End With
            With .Interior
                ' Мек пастелнозелен фон (BGR формат за Excel COM)
                .Color = RGB(211, 232, 198)
            End With
        End With
        ОсвободиCOM(област)

        Dim клетка As Object = wsЖурнал.Range("A" & ред)
        клетка.Value = "Токов кръг """ & номерТоковКръг & """"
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