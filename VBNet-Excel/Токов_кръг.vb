Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.EditorInput
Imports Autodesk.AutoCAD.Geometry
Imports Autodesk.AutoCAD.Runtime
Imports System.Collections.Generic
Imports System.Linq

' ==============================================================================
' 1. СТРУКТУРИ ЗА ГЕОМЕТРИЯТА, БЛОКОВЕТЕ И ТОКОВИЯ КРЪГ
' ==============================================================================

Public Class СегментТрасе
    Public Property ObjectId As ObjectId
    Public Property SegmentIndex As Integer
    Public Property StartPoint As Point3d
    Public Property EndPoint As Point3d
    Public Property LayerName As String
    Public Property IsVisited As Boolean = False

    Public ReadOnly Property Key As String
        Get
            Return $"{ObjectId.Handle}_{SegmentIndex}"
        End Get
    End Property

    Public Function DistanceToPoint(pt As Point3d) As Double
        Dim p1 As New Point2d(StartPoint.X, StartPoint.Y)
        Dim p2 As New Point2d(EndPoint.X, EndPoint.Y)
        Dim p As New Point2d(pt.X, pt.Y)

        Dim v As Vector2d = p2 - p1
        Dim w As Vector2d = p - p1

        Dim c1 As Double = w.DotProduct(v)
        If c1 <= 0 Then Return p.GetDistanceTo(p1)

        Dim c2 As Double = v.DotProduct(v)
        If c2 <= c1 Then Return p.GetDistanceTo(p2)

        Dim b As Double = c1 / c2
        Dim pb As Point2d = p1 + (v * b)
        Return p.GetDistanceTo(pb)
    End Function
End Class

Public Class ВъзелРазклонение
    Public Property ObjectId As ObjectId
    Public Property Center As Point3d
    Public Property OuterRadius As Double
    Public Property IsVisited As Boolean = False
End Class

Public Class РазпознатБлок
    Public Property ObjectId As ObjectId
    Public Property EffectiveName As String
    Public Property Position As Point3d
    Public Property Rotation As Double
    Public Property DistanceParam As Double?
    Public Property VisibilityState As String
    Public Property КръгАтрибут As String
    Public Property ТаблоАтрибут As String
    Public Property ДистанцияДоТрасе As Double = Double.MaxValue
End Class

Public Class Токов_кръг
    Public Property Табло As String = ""
    Public Property НомерКръг As String = ""
    Public Property ТипКабел As String = ""

    Public Property Сегменти As New List(Of СегментТрасе)
    Public Property Разклонения As New List(Of ВъзелРазклонение)
    Public Property Блокове As New List(Of РазпознатБлок)
End Class

' ==============================================================================
' 2. КОМАНДИ (TEST_TREE ЗАПАЗЕНА + SET_CIRCLE_ATTR С ПРИНАДЛЕЖНОСТ КЪМ НАЙ-БЛИЗЪК СЕГМЕНТ)
' ==============================================================================

Public Class КръговеКоманди

    Private Const TOLERANCE_LINE_END As Double = 2.0
    Private Const TOLERANCE_DONUT_EXTRA As Double = 3.0
    Private Const EXTRA_DISTANCE_BUFFER As Double = 4.0
    Private Const DEFAULT_BLOCK_SEARCH_DIST As Double = 20.0
    Private Const OTHER_CIRCLE_MARGIN As Double = 3.0

    Private Shared ReadOnly KnownBlockNames As String() = {
        "Табло_Ново", "Табло_Главно", "бойлерно табло", "Качване",
        "Контакт", "Бойлер", "Плафони", "LED_луна", "Луминисцентна лампа",
        "Контактор", "Металхаогенна лампа", "Полилей", "Прожектор",
        "LED_lenta", "Линия МХЛ - 220V", "LED_DENIMA",
        "Авария_100", "Авария", "Вентилации",
        "LED_ULTRALUX_100", "LED_ULTRALUX_нов", "LED_ULTRALUX",
        "Заземление"
    }

    ' --------------------------------------------------------------------------
    ' ОРИГИНАЛНА КОМАНДА TEST_TREE — запазена непроменена като поведение
    ' --------------------------------------------------------------------------
    <CommandMethod("TEST_TREE")>
    Public Sub TestTraceTree()
        Dim doc As Document = Application.DocumentManager.MdiActiveDocument
        Dim db As Database = doc.Database
        Dim ed As Editor = doc.Editor

        Dim peo As New PromptEntityOptions(vbLf & "Избери начална линия от токов кръг (EL_*): ")
        peo.SetRejectMessage(vbLf & "Моля, избери линия или полилиния.")
        peo.AddAllowedClass(GetType(Line), True)
        peo.AddAllowedClass(GetType(Polyline), True)

        Dim per As PromptEntityResult = ed.GetEntity(peo)
        If per.Status <> PromptStatus.OK Then Return

        Dim кръг As New Токов_кръг()

        Using tr As Transaction = db.TransactionManager.StartTransaction()
            Dim allSegments As New List(Of СегментТрасе)
            Dim allDonuts As New List(Of ВъзелРазклонение)

            ExtractGeometryFromModelSpace(db, tr, allSegments, allDonuts)

            Dim pickedPt As Point3d = per.PickedPoint
            Dim startSeg As СегментТрасе = allSegments _
                .Where(Function(s) s.ObjectId = per.ObjectId) _
                .OrderBy(Function(s) s.DistanceToPoint(pickedPt)) _
                .FirstOrDefault()

            If startSeg Is Nothing Then
                ed.WriteMessage(vbLf & "Избраният обект не е в слой EL_*.")
                Return
            End If

            кръг.ТипКабел = startSeg.LayerName

            TraverseTree(startSeg, allSegments, allDonuts, кръг)

            tr.Commit()
        End Using

        Dim idsToSelect As New HashSet(Of ObjectId)
        For Each seg In кръг.Сегменти
            idsToSelect.Add(seg.ObjectId)
        Next
        For Each d In кръг.Разклонения
            idsToSelect.Add(d.ObjectId)
        Next

        ed.SetImpliedSelection(idsToSelect.ToArray())
        ed.WriteMessage(vbLf & $"Намерени: {кръг.Сегменти.Count} сегмента, {кръг.Разклонения.Count} разклонения (Donut). Слой/Кабел: {кръг.ТипКабел}")
    End Sub

    ' --------------------------------------------------------------------------
    ' КОМАНДА SET_CIRCLE_ATTR: геометрия -> свързани блокове -> номер -> атрибут "КРЪГ"
    ' --------------------------------------------------------------------------
    <CommandMethod("SET_CIRCLE_ATTR")>
    Public Sub SetCircleAttributeOnConnectedBlocks()
        Dim doc As Document = Application.DocumentManager.MdiActiveDocument
        Dim db As Database = doc.Database
        Dim ed As Editor = doc.Editor

        Dim peo As New PromptEntityOptions(vbLf & "Избери линия от токов кръг (EL_*): ")
        peo.SetRejectMessage(vbLf & "Моля, избери линия или полилиния.")
        peo.AddAllowedClass(GetType(Line), True)
        peo.AddAllowedClass(GetType(Polyline), True)

        Dim per As PromptEntityResult = ed.GetEntity(peo)
        If per.Status <> PromptStatus.OK Then Return

        Dim кръг As Токов_кръг = Nothing
        Dim allBlocks As New List(Of РазпознатБлок)

        Using tr As Transaction = db.TransactionManager.StartTransaction()
            Dim allSegments As New List(Of СегментТрасе)
            Dim allDonuts As New List(Of ВъзелРазклонение)

            ExtractGeometryFromModelSpace(db, tr, allSegments, allDonuts)
            кръг = BuildCircleGeometryFromExisting(allSegments, allDonuts, per.ObjectId, per.PickedPoint, ed)
            If кръг Is Nothing Then Return

            ExtractBlocksFromModelSpace(db, tr, allBlocks)
            AttachBlocksToTree(allBlocks, allSegments, кръг)

            tr.Commit()
        End Using

        If кръг.Блокове.Count = 0 Then
            ed.WriteMessage(vbLf & "Не са открити свързани блокове към избраната геометрия.")
            Return
        End If

        ed.WriteMessage(vbLf & $"Намерени {кръг.Блокове.Count} свързани блока (сегменти: {кръг.Сегменти.Count}, Donut-и: {кръг.Разклонения.Count}).")

        Dim pso As New PromptStringOptions(vbLf & "Въведи нов номер на токов кръг (атрибут КРЪГ): ")
        pso.AllowSpaces = False
        Dim psr As PromptResult = ed.GetString(pso)
        If psr.Status <> PromptStatus.OK OrElse String.IsNullOrWhiteSpace(psr.StringResult) Then
            ed.WriteMessage(vbLf & "Операцията е отказана — не е въведен номер на кръг.")
            Return
        End If

        Dim новКръг As String = psr.StringResult.Trim()
        кръг.НомерКръг = новКръг

        Dim updatedCount As Integer = 0
        Using tr As Transaction = db.TransactionManager.StartTransaction()
            For Each blk In кръг.Блокове
                If SetBlockAttributeValue(tr, blk.ObjectId, "КРЪГ", новКръг) Then
                    blk.КръгАтрибут = новКръг
                    updatedCount += 1
                End If
            Next
            tr.Commit()
        End Using

        ed.SetImpliedSelection(кръг.Блокове.Select(Function(b) b.ObjectId).ToArray())
        ed.WriteMessage(vbLf & $"Готово! Обновен атрибут 'КРЪГ' = '{новКръг}' на {updatedCount} от {кръг.Блокове.Count} блока.")
    End Sub

    ' --------------------------------------------------------------------------
    ' Помощни методи за геометрия, блокове и атрибути
    ' --------------------------------------------------------------------------
    Private Function BuildCircleGeometryFromExisting(allSegments As List(Of СегментТрасе),
                                                     allDonuts As List(Of ВъзелРазклонение),
                                                     pickedObjId As ObjectId, pickedPt As Point3d,
                                                     ed As Editor) As Токов_кръг
        Dim startSeg As СегментТрасе = allSegments _
            .Where(Function(s) s.ObjectId = pickedObjId) _
            .OrderBy(Function(s) s.DistanceToPoint(pickedPt)) _
            .FirstOrDefault()

        If startSeg Is Nothing Then
            ed.WriteMessage(vbLf & "Избраният обект не е в слой EL_*.")
            Return Nothing
        End If

        Dim кръг As New Токов_кръг()
        кръг.ТипКабел = startSeg.LayerName
        TraverseTree(startSeg, allSegments, allDonuts, кръг)
        Return кръг
    End Function

    Private Sub ExtractGeometryFromModelSpace(db As Database, tr As Transaction,
                                              ByRef segments As List(Of СегментТрасе),
                                              ByRef donuts As List(Of ВъзелРазклонение))
        Dim bt As BlockTable = DirectCast(tr.GetObject(db.BlockTableId, OpenMode.ForRead), BlockTable)
        Dim ms As BlockTableRecord = DirectCast(tr.GetObject(bt(BlockTableRecord.ModelSpace), OpenMode.ForRead), BlockTableRecord)

        For Each id As ObjectId In ms
            Dim ent As Entity = TryCast(tr.GetObject(id, OpenMode.ForRead), Entity)
            If ent Is Nothing Then Continue For

            If TypeOf ent Is Polyline Then
                Dim pl As Polyline = DirectCast(ent, Polyline)
                If IsDonut(pl) Then
                    Dim ext As Extents3d = pl.GeometricExtents
                    Dim center As New Point3d((ext.MinPoint.X + ext.MaxPoint.X) / 2.0,
                                              (ext.MinPoint.Y + ext.MaxPoint.Y) / 2.0, 0)
                    Dim radius As Double = (ext.MaxPoint.X - ext.MinPoint.X) / 2.0

                    donuts.Add(New ВъзелРазклонение With {
                        .ObjectId = pl.ObjectId,
                        .Center = center,
                        .OuterRadius = radius
                    })
                    Continue For
                End If
            End If

            If ent.Layer.StartsWith("EL_", StringComparison.OrdinalIgnoreCase) Then
                If TypeOf ent Is Line Then
                    Dim ln As Line = DirectCast(ent, Line)
                    segments.Add(New СегментТрасе With {
                        .ObjectId = ln.ObjectId,
                        .SegmentIndex = 0,
                        .StartPoint = ln.StartPoint,
                        .EndPoint = ln.EndPoint,
                        .LayerName = ln.Layer
                    })
                ElseIf TypeOf ent Is Polyline Then
                    Dim pl As Polyline = DirectCast(ent, Polyline)
                    Dim numSegs As Integer = If(pl.Closed, pl.NumberOfVertices, pl.NumberOfVertices - 1)
                    For i As Integer = 0 To numSegs - 1
                        If pl.GetSegmentType(i) = SegmentType.Line Then
                            Dim seg2d As LineSegment2d = pl.GetLineSegment2dAt(i)
                            segments.Add(New СегментТрасе With {
                                .ObjectId = pl.ObjectId,
                                .SegmentIndex = i,
                                .StartPoint = New Point3d(seg2d.StartPoint.X, seg2d.StartPoint.Y, 0),
                                .EndPoint = New Point3d(seg2d.EndPoint.X, seg2d.EndPoint.Y, 0),
                                .LayerName = pl.Layer
                            })
                        End If
                    Next
                End If
            End If
        Next
    End Sub

    Private Sub ExtractBlocksFromModelSpace(db As Database, tr As Transaction,
                                            ByRef blocks As List(Of РазпознатБлок))
        Dim bt As BlockTable = DirectCast(tr.GetObject(db.BlockTableId, OpenMode.ForRead), BlockTable)
        Dim ms As BlockTableRecord = DirectCast(tr.GetObject(bt(BlockTableRecord.ModelSpace), OpenMode.ForRead), BlockTableRecord)

        For Each id As ObjectId In ms
            Dim br As BlockReference = TryCast(tr.GetObject(id, OpenMode.ForRead), BlockReference)
            If br Is Nothing Then Continue For

            Dim effName As String = GetEffectiveBlockName(br, tr)
            Dim кругатр As String = GetAttributeValue(br, tr, "КРЪГ")
            Dim таблоАтр As String = GetAttributeValue(br, tr, "ТАБЛО")
            Dim distVal As Double? = GetDynamicPropertyDouble(br, "Distance")
            Dim visVal As String = GetDynamicPropertyString(br, "Visibility")

            If IsTargetBlock(effName, кругатр, таблоАтр) Then
                blocks.Add(New РазпознатБлок With {
                    .ObjectId = br.ObjectId,
                    .EffectiveName = effName,
                    .Position = br.Position,
                    .Rotation = br.Rotation,
                    .DistanceParam = distVal,
                    .VisibilityState = visVal,
                    .КръгАтрибут = кругатр,
                    .ТаблоАтрибут = таблоАтр
                })
            End If
        Next
    End Sub

    Private Sub AttachBlocksToTree(allBlocks As List(Of РазпознатБлок),
                                   allSegments As List(Of СегментТрасе),
                                   ByRef кръг As Токов_кръг)
        If кръг.Сегменти.Count = 0 Then Return

        Dim visitedKeys As New HashSet(Of String)(кръг.Сегменти.Select(Function(s) s.Key))

        For Each blk In allBlocks
            Dim distToTree As Double = Double.MaxValue
            For Each seg In кръг.Сегменти
                Dim dSeg As Double = seg.DistanceToPoint(blk.Position)
                If dSeg < distToTree Then distToTree = dSeg
            Next

            For Each don In кръг.Разклонения
                Dim pBlk2d As New Point2d(blk.Position.X, blk.Position.Y)
                Dim pDon2d As New Point2d(don.Center.X, don.Center.Y)
                Dim dDon As Double = Math.Max(0.0, pBlk2d.GetDistanceTo(pDon2d) - don.OuterRadius)
                If dDon < distToTree Then distToTree = dDon
            Next

            Dim allowedDist As Double = DEFAULT_BLOCK_SEARCH_DIST
            If blk.DistanceParam.HasValue Then
                allowedDist = Math.Max(DEFAULT_BLOCK_SEARCH_DIST, blk.DistanceParam.Value + EXTRA_DISTANCE_BUFFER)
            End If

            If distToTree > allowedDist Then Continue For

            ' Проверяваме дали има сегмент от друг кръг значително по-близо до блока
            Dim distToOtherCircle As Double = Double.MaxValue
            For Each otherSeg In allSegments
                If visitedKeys.Contains(otherSeg.Key) Then Continue For
                Dim dOther As Double = otherSeg.DistanceToPoint(blk.Position)
                If dOther < distToOtherCircle Then distToOtherCircle = dOther
            Next

            If distToOtherCircle + OTHER_CIRCLE_MARGIN < distToTree Then
                Continue For
            End If

            blk.ДистанцияДоТрасе = distToTree
            кръг.Блокове.Add(blk)
        Next
    End Sub

    Private Function SetBlockAttributeValue(tr As Transaction, blockId As ObjectId,
                                            tagName As String, newValue As String) As Boolean
        Dim br As BlockReference = TryCast(tr.GetObject(blockId, OpenMode.ForRead), BlockReference)
        If br Is Nothing OrElse br.AttributeCollection Is Nothing Then Return False

        For Each attId As ObjectId In br.AttributeCollection
            Dim attRef As AttributeReference = TryCast(tr.GetObject(attId, OpenMode.ForRead), AttributeReference)
            If attRef Is Nothing Then Continue For

            If String.Equals(attRef.Tag.Trim(), tagName, StringComparison.OrdinalIgnoreCase) Then
                attRef.UpgradeOpen()
                attRef.TextString = newValue
                Return True
            End If
        Next

        Return False
    End Function

    Private Function IsDonut(pl As Polyline) As Boolean
        If Not pl.Closed OrElse pl.NumberOfVertices <> 2 Then Return False
        Dim b0 As Double = Math.Abs(pl.GetBulgeAt(0))
        Dim b1 As Double = Math.Abs(pl.GetBulgeAt(1))
        Return (Math.Abs(b0 - 1.0) < 0.01 AndAlso Math.Abs(b1 - 1.0) < 0.01)
    End Function

    Private Function GetEffectiveBlockName(br As BlockReference, tr As Transaction) As String
        If br.IsDynamicBlock Then
            Dim btr As BlockTableRecord = DirectCast(tr.GetObject(br.DynamicBlockTableRecord, OpenMode.ForRead), BlockTableRecord)
            Return btr.Name
        End If
        Return br.Name
    End Function

    Private Function GetAttributeValue(br As BlockReference, tr As Transaction, tagName As String) As String
        If br.AttributeCollection Is Nothing Then Return Nothing

        For Each attId As ObjectId In br.AttributeCollection
            Dim attRef As AttributeReference = TryCast(tr.GetObject(attId, OpenMode.ForRead), AttributeReference)
            If attRef Is Nothing Then Continue For

            If String.Equals(attRef.Tag.Trim(), tagName, StringComparison.OrdinalIgnoreCase) Then
                Return attRef.TextString.Trim()
            End If
        Next

        Return Nothing
    End Function

    Private Function GetDynamicPropertyDouble(br As BlockReference, propName As String) As Double?
        If Not br.IsDynamicBlock Then Return Nothing

        For Each prop As DynamicBlockReferenceProperty In br.DynamicBlockReferencePropertyCollection
            If String.Equals(prop.PropertyName.Trim(), propName, StringComparison.OrdinalIgnoreCase) AndAlso prop.Value IsNot Nothing Then
                Dim val As Double
                If Double.TryParse(prop.Value.ToString(), Globalization.NumberStyles.Any,
                                   Globalization.CultureInfo.InvariantCulture, val) OrElse
                   Double.TryParse(prop.Value.ToString(), val) Then
                    Return val
                End If
            End If
        Next

        Return Nothing
    End Function

    Private Function GetDynamicPropertyString(br As BlockReference, propName As String) As String
        If Not br.IsDynamicBlock Then Return Nothing

        For Each prop As DynamicBlockReferenceProperty In br.DynamicBlockReferencePropertyCollection
            If String.Equals(prop.PropertyName.Trim(), propName, StringComparison.OrdinalIgnoreCase) AndAlso prop.Value IsNot Nothing Then
                Return prop.Value.ToString()
            End If
        Next

        Return Nothing
    End Function

    Private Function IsTargetBlock(effName As String, кругатр As String, таблоАтр As String) As Boolean
        If Not String.IsNullOrEmpty(кругатр) OrElse Not String.IsNullOrEmpty(таблоАтр) Then
            Return True
        End If
        If String.IsNullOrEmpty(effName) Then Return False

        Return KnownBlockNames.Any(Function(n) effName.IndexOf(n, StringComparison.OrdinalIgnoreCase) >= 0)
    End Function

    Private Sub TraverseTree(startSeg As СегментТрасе,
                             allSegments As List(Of СегментТрасе),
                             allDonuts As List(Of ВъзелРазклонение),
                             ByRef кръг As Токов_кръг)

        Dim queue As New Queue(Of СегментТрасе)()
        startSeg.IsVisited = True
        queue.Enqueue(startSeg)
        кръг.Сегменти.Add(startSeg)

        While queue.Count > 0
            Dim curr As СегментТрасе = queue.Dequeue()

            For Each d In allDonuts
                Dim maxDist As Double = d.OuterRadius + TOLERANCE_DONUT_EXTRA
                If curr.DistanceToPoint(d.Center) <= maxDist Then
                    If Not d.IsVisited Then
                        d.IsVisited = True
                        кръг.Разклонения.Add(d)
                    End If

                    For Each nextSeg In allSegments
                        If Not nextSeg.IsVisited AndAlso nextSeg.DistanceToPoint(d.Center) <= maxDist Then
                            nextSeg.IsVisited = True
                            queue.Enqueue(nextSeg)
                            кръг.Сегменти.Add(nextSeg)
                        End If
                    Next
                End If
            Next

            For Each nextSeg In allSegments
                If nextSeg.IsVisited Then Continue For
                If Not nextSeg.LayerName.Equals(curr.LayerName, StringComparison.OrdinalIgnoreCase) Then Continue For

                If AreEndpointsClose(curr, nextSeg, TOLERANCE_LINE_END) Then
                    nextSeg.IsVisited = True
                    queue.Enqueue(nextSeg)
                    кръг.Сегменти.Add(nextSeg)
                End If
            Next
        End While
    End Sub

    Private Function AreEndpointsClose(s1 As СегментТрасе, s2 As СегментТрасе, tol As Double) As Boolean
        Dim p1A As New Point2d(s1.StartPoint.X, s1.StartPoint.Y)
        Dim p1B As New Point2d(s1.EndPoint.X, s1.EndPoint.Y)
        Dim p2A As New Point2d(s2.StartPoint.X, s2.StartPoint.Y)
        Dim p2B As New Point2d(s2.EndPoint.X, s2.EndPoint.Y)

        Return p1A.GetDistanceTo(p2A) <= tol OrElse
               p1A.GetDistanceTo(p2B) <= tol OrElse
               p1B.GetDistanceTo(p2A) <= tol OrElse
               p1B.GetDistanceTo(p2B) <= tol
    End Function

End Class