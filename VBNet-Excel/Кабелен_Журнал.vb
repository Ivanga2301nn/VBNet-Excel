Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Linq
Imports System.Runtime.InteropServices
Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.EditorInput
Imports Autodesk.AutoCAD.Geometry
Imports Autodesk.AutoCAD.Runtime

Public Class Кабелен_Журнал

    Private Const СЛОЙ_ЕЛЕКТРО As String = "ELEKTRO"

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

    <CommandMethod("ТК_ЕКСПОРТ")>
    Public Sub ТК_ЕКСПОРТ()
        Dim doc As Document = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then Return
        Dim ed As Editor = doc.Editor

        If _буферТК.Count = 0 Then
            ed.WriteMessage(vbLf & "Буферът е празен — няма ТК за експорт.")
            Return
        End If

        Dim pso As New PromptSaveFileOptions(vbLf & "Запиши кабелния журнал като Excel файл: ")
        pso.Filter = "Excel Workbook (*.xlsx)|*.xlsx|Excel 97-2003 (*.xls)|*.xls"
        Dim psr As PromptFileNameResult = ed.GetFileNameForSave(pso)
        If psr.Status <> PromptStatus.OK OrElse String.IsNullOrWhiteSpace(psr.StringResult) Then
            ed.WriteMessage(vbLf & "Експортът е отменен.")
            Return
        End If

        Dim пътФайл As String = psr.StringResult.Trim()
        Dim грешка As String = String.Empty

        If ЕкспортирайВExcel(пътФайл, грешка) Then
            Dim бройТК As Integer = _буферТК.Count
            _буферТК.Clear()
            ed.WriteMessage(vbLf & "Експортирани са " & бройТК.ToString() & " ТК в '" & пътФайл & "'. Буферът е изчистен.")
        Else
            ed.WriteMessage(vbLf & "Грешка при експорт в Excel: " & грешка & " Буферът е запазен.")
        End If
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

    Private Shared Function ЕкспортирайВExcel(пътФайл As String, ByRef грешка As String) As Boolean
        грешка = String.Empty
        Dim xlApp As Object = Nothing
        Dim xlWorkbooks As Object = Nothing
        Dim xlWorkbook As Object = Nothing
        Dim xlSheets As Object = Nothing
        Dim wsЖурнал As Object = Nothing
        Dim wsЛегенда As Object = Nothing

        Try
            Dim xlType As Type = Type.GetTypeFromProgID("Excel.Application")
            If xlType Is Nothing Then
                грешка = "Не е открит инсталиран Microsoft Excel."
                Return False
            End If

            Dim грешкаПодготовка As String = String.Empty
            If Not ОсигуриИПоправиBlockXlsx(пътФайл, грешкаПодготовка) Then
                грешка = "Подготовка на файла: " & грешкаПодготовка
                Return False
            End If

            xlApp = Activator.CreateInstance(xlType)
            xlApp.Visible = False
            xlApp.DisplayAlerts = False

            xlWorkbooks = xlApp.Workbooks
            If File.Exists(пътФайл) Then
                xlWorkbook = xlWorkbooks.Open(пътФайл)
            Else
                xlWorkbook = xlWorkbooks.Add()
            End If

            xlSheets = xlWorkbook.Worksheets
            wsЖурнал = ВземиИлиСъздайЛист(xlSheets, "Журнал")
            wsЛегенда = ВземиИлиСъздайЛист(xlSheets, "Легенда_РК")

            If String.IsNullOrWhiteSpace(CStr(wsЖурнал.Cells(1, 1).Value)) Then
                wsЖурнал.Cells(1, 1).Value = "Номер ТК"
                wsЖурнал.Cells(1, 2).Value = "От възел"
                wsЖурнал.Cells(1, 3).Value = "До възел"
                wsЖурнал.Cells(1, 4).Value = "Дължина"
                wsЖурнал.Cells(1, 5).Value = "Тип линия"
                wsЖурнал.Cells(1, 6).Value = "Слой"
                wsЖурнал.Cells(1, 7).Value = "Забележка"
            End If

            Dim редЖурнал As Integer = НамериСледващСвободенРед(wsЖурнал, 1)
            Dim редЛегенда As Integer = НамериСледващСвободенРед(wsЛегенда, 1)
            If редЛегенда = 1 Then
                wsЛегенда.Cells(1, 1).Value = "Номер ТК"
                wsЛегенда.Cells(1, 2).Value = "Условен възел"
                wsЛегенда.Cells(1, 3).Value = "Бележка"
                редЛегенда = 2
            End If

            Dim записаниРК As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)

            For Each tk As ЗаписТоковКръг In _буферТК
                If tk Is Nothing Then Continue For
                For Each уч As ЗаписУчастък In tk.Участъци
                    If уч Is Nothing Then Continue For

                    Dim еУсловноРК As Boolean = (уч.ОтВъзел.StartsWith("РК-", StringComparison.OrdinalIgnoreCase) OrElse
                                                  уч.ДоВъзел.StartsWith("РК-", StringComparison.OrdinalIgnoreCase))
                    Dim забележка As String = If(еУсловноРК, "Условно РК (от Donut в ELEKTRO — провери номера)", String.Empty)

                    wsЖурнал.Cells(редЖурнал, 1).Value = уч.НомерТК
                    wsЖурнал.Cells(редЖурнал, 2).Value = уч.ОтВъзел
                    wsЖурнал.Cells(редЖурнал, 3).Value = уч.ДоВъзел
                    wsЖурнал.Cells(редЖурнал, 4).Value = уч.Дължина
                    wsЖурнал.Cells(редЖурнал, 5).Value = уч.ТипЛиния
                    wsЖурнал.Cells(редЖурнал, 6).Value = уч.Слой
                    wsЖурнал.Cells(редЖурнал, 7).Value = забележка
                    редЖурнал += 1

                    If еУсловноРК Then
                        For Each възел In New String() {уч.ОтВъзел, уч.ДоВъзел}
                            If възел.StartsWith("РК-", StringComparison.OrdinalIgnoreCase) Then
                                Dim ключ As String = уч.НомерТК & "|" & възел
                                If записаниРК.Add(ключ) Then
                                    wsЛегенда.Cells(редЛегенда, 1).Value = уч.НомерТК
                                    wsЛегенда.Cells(редЛегенда, 2).Value = възел
                                    wsЛегенда.Cells(редЛегенда, 3).Value = "Автоматично разпознато разклонение (Donut) в слой ELEKTRO"
                                    редЛегенда += 1
                                End If
                            End If
                        Next
                    End If
                Next
            Next

            If File.Exists(пътФайл) Then
                xlWorkbook.Save()
            Else
                xlWorkbook.SaveAs(пътФайл)
            End If

            Return True
        Catch ex As System.Exception
            грешка = ex.Message
            грешка = ex.Message
            Return False
        Finally
            ОсвободиCOM(wsЛегенда)
            ОсвободиCOM(wsЖурнал)
            ОсвободиCOM(xlSheets)
            If xlWorkbook IsNot Nothing Then
                Try : xlWorkbook.Close(SaveChanges:=False) : Catch : End Try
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
    End Function
    Private Shared Function ВземиИлиСъздайЛист(xlSheets As Object, имеЛист As String) As Object
        For Each ws As Object In xlSheets
            If String.Equals(CStr(ws.Name), имеЛист, StringComparison.OrdinalIgnoreCase) Then
                Return ws
            End If
            ОсвободиCOM(ws)
        Next

        Dim новЛист As Object = xlSheets.Add(After:=xlSheets(xlSheets.Count))
        новЛист.Name = имеЛист
        Return новЛист
    End Function

    Private Shared Function НамериСледващСвободенРед(ws As Object, колона As Integer) As Integer
        Dim последниРед As Integer = ws.Cells(ws.Rows.Count, колона).End(-4162).Row ' xlUp = -4162
        If последниРед = 1 AndAlso String.IsNullOrWhiteSpace(CStr(ws.Cells(1, колона).Value)) Then
            Return 1
        End If
        Return последниРед + 1
    End Function
    Private Shared Sub ОсвободиCOM(ByRef obj As Object)
        If obj IsNot Nothing Then
            Try
                Marshal.FinalReleaseComObject(obj)
            Catch
            Finally
                obj = Nothing
            End Try
        End If
    End Sub

    ''' <summary>
    ''' Създава Block.xlsx ако липсва, или проверява и поправя листовете и заглавията му.
    ''' </summary>
    Private Shared Function ОсигуриИПоправиBlockXlsx(пътФайл As String, ByRef грешка As String) As Boolean
        грешка = String.Empty

        If String.IsNullOrWhiteSpace(пътФайл) Then
            грешка = "Невалиден път до Block.xlsx."
            Return False
        End If

        Dim xlApp As Object = Nothing
        Dim xlWorkbooks As Object = Nothing
        Dim xlWorkbook As Object = Nothing
        Dim xlSheets As Object = Nothing
        Dim wsЖурнал As Object = Nothing
        Dim wsЛегенда As Object = Nothing

        Try
            Dim папка As String = Path.GetDirectoryName(пътФайл)
            If Not String.IsNullOrWhiteSpace(папка) AndAlso Not Directory.Exists(папка) Then
                Directory.CreateDirectory(папка)
            End If

            Dim xlType As Type = Type.GetTypeFromProgID("Excel.Application")
            If xlType Is Nothing Then
                грешка = "Не е открит инсталиран Microsoft Excel."
                Return False
            End If

            xlApp = Activator.CreateInstance(xlType)
            xlApp.Visible = False
            xlApp.DisplayAlerts = False

            xlWorkbooks = xlApp.Workbooks
            Dim съществуваФайл As Boolean = File.Exists(пътФайл)
            Dim новФайл As Boolean = Not съществуваФайл

            If съществуваФайл Then
                Try
                    xlWorkbook = xlWorkbooks.Open(пътФайл, UpdateLinks:=0, ReadOnly:=False)
                Catch
                    ' Резервно копие на повреден файл и пресъздаване на чисто
                    Dim архивПът As String = Path.Combine(
                        папка,
                        Path.GetFileNameWithoutExtension(пътФайл) & "_broken_" & DateTime.Now.ToString("yyyyMMdd_HHmmss") & Path.GetExtension(пътФайл))
                    Try
                        File.Copy(пътФайл, архивПът, overwrite:=True)
                    Catch
                    End Try

                    ОсвободиCOM(xlWorkbook)
                    xlWorkbook = xlWorkbooks.Add()
                    новФайл = True
                End Try
            Else
                xlWorkbook = xlWorkbooks.Add()
            End If

            xlSheets = xlWorkbook.Worksheets
            wsЖурнал = ВземиИлиСъздайЛист(xlSheets, "Журнал")
            wsЛегенда = ВземиИлиСъздайЛист(xlSheets, "Легенда_РК")

            wsЖурнал.Visible = -1   ' xlSheetVisible
            wsЛегенда.Visible = -1  ' xlSheetVisible

            ПоправиЗаглавияЖурнал(wsЖурнал)
            ПоправиЗаглавияЛегенда(wsЛегенда)

            ' Премахваме празния Sheet1 по подразбиране, ако има поне 2 листа
            ИзтрийПразенSheetПоПодразбиране(xlSheets)

            If новФайл Then
                ' 51 = xlOpenXMLWorkbook (.xlsx)
                xlWorkbook.SaveAs(пътФайл, FileFormat:=51)
            Else
                xlWorkbook.Save()
            End If

            Return True
        Catch ex As System.Exception
            грешка = ex.Message
            Return False
        Finally
            ОсвободиCOM(wsЛегенда)
            ОсвободиCOM(wsЖурнал)
            ОсвободиCOM(xlSheets)
            If xlWorkbook IsNot Nothing Then
                Try : xlWorkbook.Close(SaveChanges:=False) : Catch : End Try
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
    End Function

    Private Shared Sub ПоправиЗаглавияЖурнал(ws As Object)
        Dim заглавия As String() = {"Номер ТК", "От възел", "До възел", "Дължина", "Тип линия", "Слой", "Забележка"}
        For i As Integer = 0 To заглавия.Length - 1
            Dim текущо As String = If(ws.Cells(1, i + 1).Value Is Nothing, String.Empty, CStr(ws.Cells(1, i + 1).Value).Trim())
            If String.IsNullOrWhiteSpace(текущо) Then
                ws.Cells(1, i + 1).Value = заглавия(i)
            End If
        Next
    End Sub

    Private Shared Sub ПоправиЗаглавияЛегенда(ws As Object)
        Dim заглавия As String() = {"Номер ТК", "Условен възел", "Бележка"}
        For i As Integer = 0 To заглавия.Length - 1
            Dim текущо As String = If(ws.Cells(1, i + 1).Value Is Nothing, String.Empty, CStr(ws.Cells(1, i + 1).Value).Trim())
            If String.IsNullOrWhiteSpace(текущо) Then
                ws.Cells(1, i + 1).Value = заглавия(i)
            End If
        Next
    End Sub

    Private Shared Sub ИзтрийПразенSheetПоПодразбиране(xlSheets As Object)
        If xlSheets Is Nothing OrElse CInt(xlSheets.Count) <= 2 Then Return

        For i As Integer = CInt(xlSheets.Count) To 1 Step -1
            Dim ws As Object = xlSheets(i)
            Dim име As String = CStr(ws.Name)
            If име.StartsWith("Sheet", StringComparison.OrdinalIgnoreCase) OrElse име.StartsWith("Лист", StringComparison.OrdinalIgnoreCase) Then
                Dim usedRange As Object = ws.UsedRange
                Dim имаДанни As Boolean = False
                If usedRange IsNot Nothing Then
                    Dim rCount As Integer = CInt(usedRange.Rows.Count)
                    Dim cCount As Integer = CInt(usedRange.Columns.Count)
                    If rCount > 1 OrElse cCount > 1 OrElse Not String.IsNullOrWhiteSpace(CStr(ws.Cells(1, 1).Value)) Then
                        имаДанни = True
                    End If
                    ОсвободиCOM(usedRange)
                End If
                If Not имаДанни Then
                    Try : ws.Delete() : Catch : End Try
                End If
            End If
            ОсвободиCOM(ws)
        Next
    End Sub
End Class