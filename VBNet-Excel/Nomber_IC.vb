Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.EditorInput
Imports Autodesk.AutoCAD.Geometry
Imports Autodesk.AutoCAD.Runtime
Imports System.Collections.Generic
Imports System.Linq

Public Class FireLoopSegment
    Public Property ObjectId As ObjectId
    Public Property SegmentIndex As Integer
    Public Property StartPoint As Point3d
    Public Property EndPoint As Point3d
    Public Property LayerName As String
    Public Property CurveEnt As Curve = Nothing
    Public Property IsVisited As Boolean = False

    Public ReadOnly Property Key As String
        Get
            Return $"{ObjectId.Handle}_{SegmentIndex}"
        End Get
    End Property

    Public Function DistanceToPoint(pt As Point3d) As Double
        If CurveEnt IsNot Nothing Then
            Dim ptOnPlane As New Point3d(pt.X, pt.Y, StartPoint.Z)
            Dim closestPt As Point3d = CurveEnt.GetClosestPointTo(ptOnPlane, False)
            Return New Point2d(pt.X, pt.Y).GetDistanceTo(New Point2d(closestPt.X, closestPt.Y))
        End If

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

Public Class FireDeviceBlock
    Public Property ObjectId As ObjectId
    Public Property EffectiveName As String
    Public Property Position As Point3d
    Public Property VisibilityState As String
    Public Property ZnValue As String
    Public Property NomValue As String
    Public Property AdValue As String
    Public Property DistanceToTrace As Double = Double.MaxValue
    Public Property OrderIndex As Integer = 0
End Class

Public Class FireLoopCommands

    ' Характерен размер на блока Датчик_ПАБ: 78.5 при междуосие 12 (1:100) и 39.25 при междуосие 6 (1:50)
    Private Const BLOCK_SIZE_SCALE_100 As Double = 78.5
    Private Const BLOCK_SIZE_SCALE_50 As Double = 39.25

    ' Адресируеми датчици, за които ZN приема номера на контура (01..08)
    Private Shared ReadOnly AddressableDetectors As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase) From {
        "ПАБ - Димооптичен адресируем",
        "ПАБ - Термичен адресируем - 7101",
        "ПАБ - Термичен адресируем с адаптер-7120",
        "ПАБ - Термичен адресируем диференциален",
        "ПАБ - Термичен адресируем комбиниран"
    }

    ' Адресируеми съоръжения с фиксиран код за ZN
    Private Shared ReadOnly AddressableFixedZn As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase) From {
        {"ПАБ - Сирена адресируема", "ЗС"},
        {"Ръчен пожароизвестител адресируем", "РП"},
        {"Изпълнително устройство", "ИУ"}
    }

    <CommandMethod("NUMBER_FIRE_LOOP")>
    Public Sub NumberFireLoop()
        Dim doc As Document = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then Return
        Dim db As Database = doc.Database
        Dim ed As Editor = doc.Editor

        ' 1. Избор на начален елемент от контур в слой EL_*
        Dim peo As New PromptEntityOptions(vbLf & "Избери начален елемент от контура (EL_*): ")
        peo.SetRejectMessage(vbLf & "Моля, избери линия, полилиния, дъга или сплайн.")
        peo.AddAllowedClass(GetType(Line), True)
        peo.AddAllowedClass(GetType(Polyline), True)
        peo.AddAllowedClass(GetType(Arc), True)
        peo.AddAllowedClass(GetType(Spline), True)

        Dim per As PromptEntityResult = ed.GetEntity(peo)
        If per.Status <> PromptStatus.OK Then Return

        ' 2. Въвеждане и проверка на номер на контур (1..8)
        Dim loopNumber As Integer
        If Not PromptLoopNumber(ed, loopNumber) Then Return
        Dim loopFormatted As String = loopNumber.ToString("00")

        Dim targetLayer As String = ""
        Dim gapTolerance As Double = BLOCK_SIZE_SCALE_50
        Dim foundSegments As New List(Of FireLoopSegment)
        Dim numberedDevices As New List(Of FireDeviceBlock)

        Using tr As Transaction = db.TransactionManager.StartTransaction()
            Dim allSegments As New List(Of FireLoopSegment)
            Dim allPabBlocks As New List(Of FireDeviceBlock)

            ExtractFireLoopSegments(db, tr, allSegments)

            Dim startSeg As FireLoopSegment = allSegments _
                .Where(Function(s) s.ObjectId = per.ObjectId) _
                .OrderBy(Function(s) s.DistanceToPoint(per.PickedPoint)) _
                .FirstOrDefault()

            If startSeg Is Nothing OrElse Not startSeg.LayerName.StartsWith("EL_", StringComparison.OrdinalIgnoreCase) Then
                ed.WriteMessage(vbLf & "Избраният обект не е в слой EL_*.")
                tr.Abort()
                Return
            End If

            targetLayer = startSeg.LayerName
            Dim layerSegments As List(Of FireLoopSegment) = allSegments _
                .Where(Function(s) s.LayerName.Equals(targetLayer, StringComparison.OrdinalIgnoreCase)) _
                .ToList()

            ExtractPabBlocks(db, tr, allPabBlocks)

            gapTolerance = DetectFireGapTolerance(layerSegments, allPabBlocks, startSeg.StartPoint)
            TraverseFireLoop(startSeg, layerSegments, gapTolerance, foundSegments)

            Dim candidateDevices As New List(Of FireDeviceBlock)
            CollectDevicesAlongLoop(foundSegments, allPabBlocks, gapTolerance, candidateDevices)

            ' Филтрираме само адресируемите състояния (конвенционалните остават за друг път)
            numberedDevices = candidateDevices _
                .Where(Function(d) IsAddressableVisibility(d.VisibilityState)) _
                .OrderBy(Function(d) New Point2d(startSeg.StartPoint.X, startSeg.StartPoint.Y).GetDistanceTo(New Point2d(d.Position.X, d.Position.Y))) _
                .ToList()

            Dim adCounter As Integer = 0
            Dim nomByVisibility As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)

            For Each dev In numberedDevices
                adCounter += 1
                dev.OrderIndex = adCounter

                ' AD: общ последователен адрес независимо от Visibility
                dev.AdValue = adCounter.ToString("000")

                ' NOM: отделен пореден номер за всеки вид Visibility
                Dim currentNom As Integer = 0
                nomByVisibility.TryGetValue(dev.VisibilityState, currentNom)
                currentNom += 1
                nomByVisibility(dev.VisibilityState) = currentNom
                dev.NomValue = currentNom.ToString("000")

                ' ZN: контур (01..08) за датчиците или фиксиран код (ЗС, РП, ИУ)
                dev.ZnValue = ResolveZnValue(dev.VisibilityState, loopFormatted)

                ' Записваме ZN, NOM и AD върху реалния блок в чертежа
                Dim br As BlockReference = TryCast(tr.GetObject(dev.ObjectId, OpenMode.ForWrite), BlockReference)
                If br IsNot Nothing Then
                    SetFireAttributeValue(br, tr, "ZN", dev.ZnValue)
                    SetFireAttributeValue(br, tr, "NOM", dev.NomValue)
                    SetFireAttributeValue(br, tr, "AD", dev.AdValue)
                End If
            Next

            tr.Commit()
        End Using

        ed.WriteMessage(vbLf & $"Контур: {loopFormatted} | Слой: {targetLayer} | Толеранс: {gapTolerance:0.##} | Номерирани адресируеми: {numberedDevices.Count}")

        For Each dev In numberedDevices
            ed.WriteMessage(vbLf & $"  #{dev.OrderIndex}: [{dev.VisibilityState}] -> {dev.ZnValue}.{dev.NomValue}.{dev.AdValue}")
        Next
    End Sub

    Private Function PromptLoopNumber(ed As Editor, ByRef loopNumber As Integer) As Boolean
        While True
            Dim pio As New PromptIntegerOptions(vbLf & "Въведи номер на контур (1 - 8): ")
            pio.AllowNone = False
            pio.AllowZero = False
            pio.AllowNegative = False

            Dim pir As PromptIntegerResult = ed.GetInteger(pio)
            If pir.Status = PromptStatus.Cancel OrElse pir.Status = PromptStatus.Error Then
                Return False
            End If

            If pir.Status = PromptStatus.OK AndAlso pir.Value >= 1 AndAlso pir.Value <= 8 Then
                loopNumber = pir.Value
                Return True
            End If

            ed.WriteMessage(vbLf & "Невалиден номер на контур! Въведи цяло число между 1 и 8.")
        End While
    End Function

    Private Function IsAddressableVisibility(visibility As String) As Boolean
        If String.IsNullOrWhiteSpace(visibility) Then Return False
        Return AddressableDetectors.Contains(visibility.Trim()) OrElse AddressableFixedZn.ContainsKey(visibility.Trim())
    End Function

    Private Function ResolveZnValue(visibility As String, loopFormatted As String) As String
        Dim key As String = If(visibility, "").Trim()
        If AddressableDetectors.Contains(key) Then
            Return loopFormatted
        End If
        If AddressableFixedZn.ContainsKey(key) Then
            Return AddressableFixedZn(key)
        End If
        Return ""
    End Function

    Private Function DetectFireGapTolerance(layerSegments As List(Of FireLoopSegment),
                                        allBlocks As List(Of FireDeviceBlock),
                                        originPt As Point3d) As Double
        Dim pOrigin As New Point2d(originPt.X, originPt.Y)
        For Each blk In allBlocks
            Dim pBlk As New Point2d(blk.Position.X, blk.Position.Y)
            If pOrigin.GetDistanceTo(pBlk) <= 500.0 Then
                Dim minDist As Double = layerSegments.Min(Function(s) s.DistanceToPoint(blk.Position))
                If minDist > 45.0 AndAlso minDist <= 85.0 Then
                    Return BLOCK_SIZE_SCALE_100
                End If
            End If
        Next
        Return BLOCK_SIZE_SCALE_50
    End Function

    Private Sub TraverseFireLoop(startSeg As FireLoopSegment,
                                 layerSegments As List(Of FireLoopSegment),
                                 gapTol As Double,
                                 ByRef visited As List(Of FireLoopSegment))
        Dim queue As New Queue(Of FireLoopSegment)()
        startSeg.IsVisited = True
        queue.Enqueue(startSeg)
        visited.Add(startSeg)

        While queue.Count > 0
            Dim curr As FireLoopSegment = queue.Dequeue()

            For Each nxt In layerSegments
                If nxt.IsVisited Then Continue For
                If AreFireEndpointsWithinGap(curr, nxt, gapTol) Then
                    nxt.IsVisited = True
                    queue.Enqueue(nxt)
                    visited.Add(nxt)
                End If
            Next
        End While
    End Sub

    Private Sub CollectDevicesAlongLoop(visitedSegments As List(Of FireLoopSegment),
                                        allBlocks As List(Of FireDeviceBlock),
                                        gapTol As Double,
                                        ByRef result As List(Of FireDeviceBlock))
        If visitedSegments.Count = 0 Then Return

        For Each blk In allBlocks
            Dim minDist As Double = Double.MaxValue
            For Each seg In visitedSegments
                Dim d As Double = seg.DistanceToPoint(blk.Position)
                If d < minDist Then minDist = d
            Next

            If minDist <= gapTol Then
                blk.DistanceToTrace = minDist
                result.Add(blk)
            End If
        Next
    End Sub

    Private Function AreFireEndpointsWithinGap(s1 As FireLoopSegment, s2 As FireLoopSegment, tol As Double) As Boolean
        Dim a1 As New Point2d(s1.StartPoint.X, s1.StartPoint.Y)
        Dim b1 As New Point2d(s1.EndPoint.X, s1.EndPoint.Y)
        Dim a2 As New Point2d(s2.StartPoint.X, s2.StartPoint.Y)
        Dim b2 As New Point2d(s2.EndPoint.X, s2.EndPoint.Y)

        Return a1.GetDistanceTo(a2) <= tol OrElse
               a1.GetDistanceTo(b2) <= tol OrElse
               b1.GetDistanceTo(a2) <= tol OrElse
               b1.GetDistanceTo(b2) <= tol
    End Function

    Private Sub ExtractFireLoopSegments(db As Database, tr As Transaction, ByRef segments As List(Of FireLoopSegment))
        Dim bt As BlockTable = DirectCast(tr.GetObject(db.BlockTableId, OpenMode.ForRead), BlockTable)
        Dim ms As BlockTableRecord = DirectCast(tr.GetObject(bt(BlockTableRecord.ModelSpace), OpenMode.ForRead), BlockTableRecord)

        For Each id As ObjectId In ms
            Dim ent As Entity = TryCast(tr.GetObject(id, OpenMode.ForRead), Entity)
            If ent Is Nothing Then Continue For
            If Not ent.Layer.StartsWith("EL_", StringComparison.OrdinalIgnoreCase) Then Continue For

            If TypeOf ent Is Line Then
                Dim ln As Line = DirectCast(ent, Line)
                segments.Add(New FireLoopSegment With {
                    .ObjectId = ln.ObjectId,
                    .SegmentIndex = 0,
                    .StartPoint = ln.StartPoint,
                    .EndPoint = ln.EndPoint,
                    .LayerName = ln.Layer
                })
            ElseIf TypeOf ent Is Arc Then
                Dim ac As Arc = DirectCast(ent, Arc)
                segments.Add(New FireLoopSegment With {
                    .ObjectId = ac.ObjectId,
                    .SegmentIndex = 0,
                    .StartPoint = ac.StartPoint,
                    .EndPoint = ac.EndPoint,
                    .LayerName = ac.Layer,
                    .CurveEnt = ac
                })
            ElseIf TypeOf ent Is Spline Then
                Dim sp As Spline = DirectCast(ent, Spline)
                segments.Add(New FireLoopSegment With {
                    .ObjectId = sp.ObjectId,
                    .SegmentIndex = 0,
                    .StartPoint = sp.StartPoint,
                    .EndPoint = sp.EndPoint,
                    .LayerName = sp.Layer,
                    .CurveEnt = sp
                })
            ElseIf TypeOf ent Is Polyline Then
                Dim pl As Polyline = DirectCast(ent, Polyline)
                Dim numSegs As Integer = If(pl.Closed, pl.NumberOfVertices, pl.NumberOfVertices - 1)
                For i As Integer = 0 To numSegs - 1
                    If pl.GetSegmentType(i) = SegmentType.Line Then
                        Dim seg2d As LineSegment2d = pl.GetLineSegment2dAt(i)
                        segments.Add(New FireLoopSegment With {
                            .ObjectId = pl.ObjectId,
                            .SegmentIndex = i,
                            .StartPoint = New Point3d(seg2d.StartPoint.X, seg2d.StartPoint.Y, 0),
                            .EndPoint = New Point3d(seg2d.EndPoint.X, seg2d.EndPoint.Y, 0),
                            .LayerName = pl.Layer
                        })
                    ElseIf pl.GetSegmentType(i) = SegmentType.Arc Then
                        Dim arc2d As CircularArc2d = pl.GetArcSegment2dAt(i)
                        Dim subArc As New Arc(New Point3d(arc2d.Center.X, arc2d.Center.Y, 0),
                                              arc2d.Radius,
                                              arc2d.StartAngle,
                                              arc2d.EndAngle)
                        segments.Add(New FireLoopSegment With {
                            .ObjectId = pl.ObjectId,
                            .SegmentIndex = i,
                            .StartPoint = New Point3d(arc2d.StartPoint.X, arc2d.StartPoint.Y, 0),
                            .EndPoint = New Point3d(arc2d.EndPoint.X, arc2d.EndPoint.Y, 0),
                            .LayerName = pl.Layer,
                            .CurveEnt = subArc
                        })
                    End If
                Next
            End If
        Next
    End Sub

    Private Sub ExtractPabBlocks(db As Database, tr As Transaction, ByRef blocks As List(Of FireDeviceBlock))
        Dim bt As BlockTable = DirectCast(tr.GetObject(db.BlockTableId, OpenMode.ForRead), BlockTable)
        Dim ms As BlockTableRecord = DirectCast(tr.GetObject(bt(BlockTableRecord.ModelSpace), OpenMode.ForRead), BlockTableRecord)

        For Each id As ObjectId In ms
            Dim br As BlockReference = TryCast(tr.GetObject(id, OpenMode.ForRead), BlockReference)
            If br Is Nothing Then Continue For

            Dim effName As String = GetFireEffectiveName(br, tr)
            If Not String.Equals(effName, "Датчик_ПАБ", StringComparison.OrdinalIgnoreCase) Then Continue For

            blocks.Add(New FireDeviceBlock With {
                .ObjectId = br.ObjectId,
                .EffectiveName = effName,
                .Position = br.Position,
                .VisibilityState = If(GetFireDynamicPropertyString(br, "Visibility"), ""),
                .ZnValue = If(GetFireAttributeValue(br, tr, "ZN"), ""),
                .NomValue = If(GetFireAttributeValue(br, tr, "NOM"), ""),
                .AdValue = If(GetFireAttributeValue(br, tr, "AD"), "")
            })
        Next
    End Sub

    Private Function GetFireEffectiveName(br As BlockReference, tr As Transaction) As String
        If br.IsDynamicBlock Then
            Dim btr As BlockTableRecord = DirectCast(tr.GetObject(br.DynamicBlockTableRecord, OpenMode.ForRead), BlockTableRecord)
            Return btr.Name
        End If
        Return br.Name
    End Function

    Private Function GetFireAttributeValue(br As BlockReference, tr As Transaction, tagName As String) As String
        If br.AttributeCollection Is Nothing Then Return Nothing
        For Each attId As ObjectId In br.AttributeCollection
            Dim attRef As AttributeReference = TryCast(tr.GetObject(attId, OpenMode.ForRead), AttributeReference)
            If attRef IsNot Nothing AndAlso String.Equals(attRef.Tag.Trim(), tagName, StringComparison.OrdinalIgnoreCase) Then
                Return attRef.TextString.Trim()
            End If
        Next
        Return Nothing
    End Function

    Private Sub SetFireAttributeValue(br As BlockReference, tr As Transaction, tagName As String, value As String)
        If br.AttributeCollection Is Nothing Then Return
        For Each attId As ObjectId In br.AttributeCollection
            Dim attRef As AttributeReference = TryCast(tr.GetObject(attId, OpenMode.ForWrite), AttributeReference)
            If attRef IsNot Nothing AndAlso String.Equals(attRef.Tag.Trim(), tagName, StringComparison.OrdinalIgnoreCase) Then
                attRef.TextString = value
            End If
        Next
    End Sub

    Private Function GetFireDynamicPropertyString(br As BlockReference, propName As String) As String
        If Not br.IsDynamicBlock Then Return Nothing
        For Each prop As DynamicBlockReferenceProperty In br.DynamicBlockReferencePropertyCollection
            If String.Equals(prop.PropertyName.Trim(), propName, StringComparison.OrdinalIgnoreCase) AndAlso prop.Value IsNot Nothing Then
                Return prop.Value.ToString()
            End If
        Next
        Return Nothing
    End Function

End Class