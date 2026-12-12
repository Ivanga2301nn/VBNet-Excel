Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.EditorInput
Imports Autodesk.AutoCAD.Geometry
Imports Autodesk.AutoCAD.Runtime
Imports System
Imports System.Collections.Generic
Imports System.Linq

Public Class FireLoopCommands
    ' Толеранси за разпознаване на контура (сегменти / прекъсвания по трасето)
    Public Const LoopToleranceScale50 As Double = 6.0
    Public Const LoopToleranceScale100 As Double = 12.0

    ' Толеранси за блоковете (Датчик_ПАБ)
    Public Const BlockToleranceScale50 As Double = 39.25
    Public Const BlockToleranceScale100 As Double = 78.5

    Public Property LoopTolerance As Double = LoopToleranceScale50
    Public Property BlockTolerance As Double = BlockToleranceScale50

    <CommandMethod("NUMBER_FIRE_LOOP")>
    Public Sub NUMBER_FIRE_LOOP()
        Dim doc As Document = Application.DocumentManager.MdiActiveDocument
        Dim db As Database = doc.Database
        Dim ed As Editor = doc.Editor

        Dim util As New CommonUtil()
        Dim ss As SelectionSet = util.GetObjects("LINE",
                                                 vbLf & "Избери началена линия за пожарен контур (EL_*): ",
                                                 allowMultiple:=False,
                                                 doc:=doc)
        Dim selectedLineId As ObjectId = ObjectId.Null
        If ss IsNot Nothing AndAlso ss.Count > 0 Then
            selectedLineId = ss.Item(0).ObjectId
        Else
            Return
        End If

        Dim startSeg As СегментТрасе = Nothing
        Using tr As Transaction = db.TransactionManager.StartTransaction()
            Dim ent As Entity = TryCast(tr.GetObject(selectedLineId, OpenMode.ForRead), Entity)
            Dim coreCommands As New КръговеКоманди()
            Dim allElSegments As New List(Of СегментТрасе)()
                Dim allDonuts As New List(Of ВъзелРазклонение)()
                coreCommands.ExtractGeometryFromModelSpace(db, tr, allElSegments, allDonuts)
                startSeg = allElSegments _
                    .Where(Function(s) s.ObjectId = selectedLineId) _
                    .OrderBy(Function(s) s.DistanceToPoint(ent.GeometricExtents.MinPoint)) _
                    .FirstOrDefault()
            tr.Commit()
        End Using
        ПИЦ_РазпознайТолеранси(doc, db, ed, startSeg)

        ПИЦ_РазпознайГеометрияНаКонтур()
    End Sub
    Public Sub ПИЦ_РазпознайТолеранси(doc As Document, db As Database, ed As Editor, startSeg As СегментТрасе)
        LoopTolerance = LoopToleranceScale50
        BlockTolerance = BlockToleranceScale50

        Dim dirStart As Vector2d = ПИЦ_ПосокаСегмент2D(startSeg)
        Dim midPt As New Point3d((startSeg.StartPoint.X + startSeg.EndPoint.X) * 0.5,
                                 (startSeg.StartPoint.Y + startSeg.EndPoint.Y) * 0.5,
                                 startSeg.StartPoint.Z
                                 )

        Dim matchedDistance As Double? = Nothing
        Const eps As Double = 0.5
        Const parallelCosThreshold As Double = 0.99

        Using tr As Transaction = db.TransactionManager.StartTransaction()
            ' Отваря BlockTable за четене, за да получи достъп до всички
            ' блокови записи в чертожната база данни.
            Dim bt As BlockTable = CType(tr.GetObject(db.BlockTableId, OpenMode.ForRead), BlockTable)
            ' Обхожда всички записи в BlockTable.
            For Each btrId As ObjectId In bt
                ' Отваря текущия BlockTableRecord за четене.
                Dim btr As BlockTableRecord = CType(tr.GetObject(btrId, OpenMode.ForRead), BlockTableRecord)
                ' Обхожда всички обекти, съдържащи се в текущия блоков запис.
                For Each entId As ObjectId In btr
                    ' Пропуска началния сегмент, за да не бъде сравняван със самия себе си.
                    If entId = startSeg.ObjectId Then Continue For
                    ' Опитва да получи обекта като Line.
                    ' Обектите от друг тип не участват в търсенето.
                    Dim ln As Line = TryCast(tr.GetObject(entId, OpenMode.ForRead), Line)
                    If ln Is Nothing Then Continue For
                    ' Допуска за проверка само линии, разположени на същия слой
                    ' като началния сегмент. Сравнението не е чувствително към регистъра.
                    If Not String.Equals(ln.Layer, startSeg.LayerName, StringComparison.OrdinalIgnoreCase) Then Continue For
                    ' Измерва отстоянието на намерената линия спрямо зададената
                    ' начална посока и средна точка, като проверява допустимите
                    ' разстояния и използва зададените числени допуски.
                    matchedDistance = ПИЦ_ИзмериОтстояниеДоКрива(ln, dirStart, midPt, {6.0, 12.0, 24.0}, eps, parallelCosThreshold)
                    ' При успешно измерване прекратява обхождането на текущия блоков запис.
                    If matchedDistance.HasValue Then Exit For
                Next
                ' При намерено съвпадение прекратява и обхождането на BlockTable.
                If matchedDistance.HasValue Then Exit For
            Next
            ' Потвърждава транзакцията.
            tr.Commit()
        End Using

        If matchedDistance.HasValue Then
            Select Case matchedDistance.Value
                Case 6.0
                    LoopTolerance = LoopToleranceScale50
                    BlockTolerance = BlockToleranceScale50
                Case 12.0, 24.0
                    LoopTolerance = LoopToleranceScale100
                    BlockTolerance = BlockToleranceScale100
            End Select

            ed.WriteMessage(vbLf & $"Открита успоредна линия в слой '{startSeg.LayerName}' на отстояние {matchedDistance.Value}. Толеранси: контур={LoopTolerance}, блок={BlockTolerance}.")
            Return
        End If

        Dim pko As New PromptKeywordOptions(vbLf & "Избери мащаб [1:50/1:100]: ", "1:50 1:100")
        pko.AllowNone = False
        Dim pkr As PromptResult = ed.GetKeywords(pko)

        If pkr.Status = PromptStatus.OK Then
            If String.Equals(pkr.StringResult, "1:100", StringComparison.OrdinalIgnoreCase) Then
                LoopTolerance = LoopToleranceScale100
                BlockTolerance = BlockToleranceScale100
            Else
                LoopTolerance = LoopToleranceScale50
                BlockTolerance = BlockToleranceScale50
            End If
            ed.WriteMessage(vbLf & $"Избран мащаб {pkr.StringResult}. Толеранси: контур={LoopTolerance}, блок={BlockTolerance}.")
        End If
    End Sub
    Private Function ПИЦ_ИзмериОтстояниеДоКрива(crv As Curve,
                                            dirStart As Vector2d,
                                            midPt As Point3d,
                                            distances As Double(),
                                            eps As Double,
                                            parallelCosThreshold As Double) As Double?
        If crv Is Nothing OrElse dirStart.Length < 0.000001 Then Return Nothing

        Dim candDir As Vector2d = ПИЦ_ПосокаКрива2D(crv)
        If candDir.Length < 0.000001 Then Return Nothing
        If Math.Abs(dirStart.DotProduct(candDir)) < parallelCosThreshold Then Return Nothing

        Dim closestPt As Point3d = crv.GetClosestPointTo(New Point3d(midPt.X, midPt.Y, crv.StartPoint.Z), False)
        Dim actualDist As Double = New Point2d(midPt.X, midPt.Y).GetDistanceTo(New Point2d(closestPt.X, closestPt.Y))

        For Each targetDist In distances
            If Math.Abs(actualDist - targetDist) <= eps Then
                Return targetDist
            End If
        Next

        Return Nothing
    End Function
    ''' <summary>
    ''' Разпознава геометрията на затворен ПИЦ контур в слой EL_*,
    ''' верижно прескача прекъсванията по зададения контурен толеранс,
    ''' рисува маркер (донат) при липса на следващ сегмент и маркира обходените сегменти.
    ''' </summary>
    Public Function ПИЦ_РазпознайГеометрияНаКонтур(Optional overrideLoopTolerance As Double? = Nothing) As List(Of СегментТрасе)
        Dim loopSegments As New List(Of СегментТрасе)()

        Dim doc As Document = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then Return loopSegments
        Dim db As Database = doc.Database
        Dim ed As Editor = doc.Editor

        Dim peo As New PromptEntityOptions(vbLf & "Избери начален елемент от пожарен контур (EL_*): ")
        Dim per As PromptEntityResult = ed.GetEntity(peo)
        If per.Status <> PromptStatus.OK Then Return loopSegments

        Dim coreCommands As New КръговеКоманди()
        Dim allElSegments As New List(Of СегментТрасе)()
        Dim allDonuts As New List(Of ВъзелРазклонение)()

        Using tr As Transaction = db.TransactionManager.StartTransaction()
            coreCommands.ExtractGeometryFromModelSpace(db, tr, allElSegments, allDonuts)
            tr.Commit()
        End Using

        Dim pickedSeg As СегментТрасе = allElSegments _
            .Where(Function(s) s.ObjectId = per.ObjectId) _
            .OrderBy(Function(s) s.DistanceToPoint(per.PickedPoint)) _
            .FirstOrDefault()

        If pickedSeg Is Nothing Then
            ed.WriteMessage(vbLf & "Избраният обект не е разпознат в слой EL_*.")
            Return loopSegments
        End If

        ' Определяне на толерансите спрямо избрания начален сегмент
        ПИЦ_РазпознайТолеранси(doc, db, ed, pickedSeg)
        Dim activeLoopTolerance As Double = If(overrideLoopTolerance.HasValue, overrideLoopTolerance.Value, LoopTolerance)

        Dim visitedSegmentKeys As New HashSet(Of String)()

        Dim currentCircle As Токов_кръг = coreCommands.ExecuteTraceTree(
                                          per.ObjectId,
                                          per.PickedPoint)

        If currentCircle Is Nothing OrElse currentCircle.Сегменти.Count = 0 Then
            ed.WriteMessage(vbLf & "Не е открита валидна геометрия в слой EL_*.")
            Return loopSegments
        End If

        ПИЦ_ДобавиНовиСегменти(currentCircle.Сегменти, loopSegments, visitedSegmentKeys)

        Dim startAnchorSeg As СегментТрасе = loopSegments.First()
        Dim currentSeg As СегментТрасе = loopSegments.Last()

        Const maxSteps As Integer = 500
        Dim stepCount As Integer = 0

        While stepCount < maxSteps
            stepCount += 1

            Dim nextSeg As СегментТрасе = ПИЦ_НамериСледващСегментПриПрекъсване(
                currentSeg,
                allElSegments,
                visitedSegmentKeys,
                activeLoopTolerance)

            If nextSeg Is Nothing Then
                Dim breakPt As Point3d = currentSeg.EndPoint
                ed.WriteMessage(vbLf & $"Няма следващ сегмент в зададения толеранс ({activeLoopTolerance}). Контурът може да е незатворен.")
                ed.WriteMessage(vbLf & $"Прекъсване около точка: X={breakPt.X:F2}, Y={breakPt.Y:F2}")
                ПИЦ_ПокажиМаркерПрекъсване(db, breakPt)
                Exit While
            End If

            ' Проверка дали сме се върнали близо до началния сегмент (затваряне на контура)
            Dim distToStart As Double = ПИЦ_РазстояниеМеждуСегменти(nextSeg, startAnchorSeg)
            If loopSegments.Count > 1 AndAlso distToStart <= activeLoopTolerance Then
                ПИЦ_ДобавиНовиСегменти(New List(Of СегментТрасе) From {nextSeg}, loopSegments, visitedSegmentKeys)
                ed.WriteMessage(vbLf & $"Контурът е затворен. Общо сегменти: {loopSegments.Count}")
                Exit While
            End If

            Dim nextCircle As Токов_кръг = coreCommands.ExecuteTraceTree(
                                           nextSeg.ObjectId,
                                           nextSeg.StartPoint)


            If nextCircle IsNot Nothing AndAlso nextCircle.Сегменти.Count > 0 Then
                ПИЦ_ДобавиНовиСегменти(nextCircle.Сегменти, loopSegments, visitedSegmentKeys)
                currentSeg = loopSegments.Last()
            Else
                ПИЦ_ДобавиНовиСегменти(New List(Of СегментТрасе) From {nextSeg}, loopSegments, visitedSegmentKeys)
                currentSeg = nextSeg
            End If
        End While

        ' Маркиране на обходените сегменти в чертежа
        Dim selectedIds As New HashSet(Of ObjectId)()
        For Each seg In loopSegments
            If seg IsNot Nothing AndAlso Not seg.ObjectId.IsNull Then
                selectedIds.Add(seg.ObjectId)
            End If
        Next

        If selectedIds.Count > 0 Then
            ed.SetImpliedSelection(selectedIds.ToArray())
        End If

        Return loopSegments
    End Function

    Private Sub ПИЦ_ДобавиНовиСегменти(sourceSegments As IEnumerable(Of СегментТрасе),
                                     targetLoop As List(Of СегментТрасе),
                                     visitedKeys As HashSet(Of String))
        For Each seg In sourceSegments
            If seg IsNot Nothing AndAlso Not visitedKeys.Contains(seg.Key) Then
                visitedKeys.Add(seg.Key)
                targetLoop.Add(seg)
            End If
        Next
    End Sub

    Private Function ПИЦ_НамериСледващСегментПриПрекъсване(currentSeg As СегментТрасе,
                                                         allSegments As List(Of СегментТрасе),
                                                         visitedKeys As HashSet(Of String),
                                                         tolerance As Double) As СегментТрасе
        If currentSeg Is Nothing Then Return Nothing

        Dim endPt2d As New Point2d(currentSeg.EndPoint.X, currentSeg.EndPoint.Y)
        Dim startPt2d As New Point2d(currentSeg.StartPoint.X, currentSeg.StartPoint.Y)

        Dim bestCandidate As СегментТрасе = Nothing
        Dim bestDist As Double = Double.MaxValue

        For Each candidate In allSegments
            If candidate Is Nothing OrElse visitedKeys.Contains(candidate.Key) Then Continue For

            Dim candStart2d As New Point2d(candidate.StartPoint.X, candidate.StartPoint.Y)
            Dim candEnd2d As New Point2d(candidate.EndPoint.X, candidate.EndPoint.Y)

            Dim d1 As Double = endPt2d.GetDistanceTo(candStart2d)
            Dim d2 As Double = endPt2d.GetDistanceTo(candEnd2d)
            Dim d3 As Double = startPt2d.GetDistanceTo(candStart2d)
            Dim d4 As Double = startPt2d.GetDistanceTo(candEnd2d)

            Dim minDist As Double = Math.Min(Math.Min(d1, d2), Math.Min(d3, d4))
            If minDist <= tolerance AndAlso minDist < bestDist Then
                bestDist = minDist
                bestCandidate = candidate
            End If
        Next

        Return bestCandidate
    End Function

    Private Function ПИЦ_РазстояниеМеждуСегменти(segA As СегментТрасе, segB As СегментТрасе) As Double
        If segA Is Nothing OrElse segB Is Nothing Then Return Double.MaxValue

        Dim aStart As New Point2d(segA.StartPoint.X, segA.StartPoint.Y)
        Dim aEnd As New Point2d(segA.EndPoint.X, segA.EndPoint.Y)
        Dim bStart As New Point2d(segB.StartPoint.X, segB.StartPoint.Y)
        Dim bEnd As New Point2d(segB.EndPoint.X, segB.EndPoint.Y)

        Return Math.Min(
            Math.Min(aStart.GetDistanceTo(bStart), aStart.GetDistanceTo(bEnd)),
            Math.Min(aEnd.GetDistanceTo(bStart), aEnd.GetDistanceTo(bEnd))
        )
    End Function

    ''' <summary>
    ''' Рисува червен маркер-донат с фиксирани размери:
    ''' вътрешен диаметър 0.5 (радиус 0.25) и външен 50 (радиус 25.0).
    ''' </summary>
    Private Sub ПИЦ_ПокажиМаркерПрекъсване(db As Database, pt As Point3d)
        Const innerRadius As Double = 0.25 ' вътрешен диаметър 0.5
        Const outerRadius As Double = 25.0 ' външен диаметър 50
        Const ringWidth As Double = outerRadius - innerRadius
        Const midRadius As Double = innerRadius + (ringWidth * 0.5)

        Using tr As Transaction = db.TransactionManager.StartTransaction()
            Dim space As BlockTableRecord = TryCast(tr.GetObject(db.CurrentSpaceId, OpenMode.ForWrite), BlockTableRecord)
            If space IsNot Nothing Then
                Dim donut As New Polyline()
                donut.AddVertexAt(0, New Point2d(pt.X - midRadius, pt.Y), 1.0, ringWidth, ringWidth)
                donut.AddVertexAt(1, New Point2d(pt.X + midRadius, pt.Y), 1.0, ringWidth, ringWidth)
                donut.Closed = True
                donut.ConstantWidth = ringWidth
                donut.ColorIndex = 1 ' Червен

                space.AppendEntity(donut)
                tr.AddNewlyCreatedDBObject(donut, True)
            End If
            tr.Commit()
        End Using
    End Sub
    Private Function ПИЦ_НамериУспореднаЛинияПоОтстояние(startSeg As СегментТрасе,
                                                          candidateCurves As List(Of Curve),
                                                          distances As Double()) As Double?
        If startSeg Is Nothing OrElse candidateCurves Is Nothing OrElse candidateCurves.Count = 0 Then
            Return Nothing
        End If

        Dim dirStart As Vector2d = ПИЦ_ПосокаСегмент2D(startSeg)
        If dirStart.Length < 0.000001 Then Return Nothing

        Dim midPt As New Point3d(
            (startSeg.StartPoint.X + startSeg.EndPoint.X) * 0.5,
            (startSeg.StartPoint.Y + startSeg.EndPoint.Y) * 0.5,
            startSeg.StartPoint.Z
        )

        Const eps As Double = 0.5
        Const parallelCosThreshold As Double = 0.99

        For Each targetDist In distances
            For Each crv In candidateCurves
                Dim candDir As Vector2d = ПИЦ_ПосокаКрива2D(crv)
                If candDir.Length < 0.000001 Then Continue For

                Dim cosAngle As Double = Math.Abs(dirStart.DotProduct(candDir))
                If cosAngle < parallelCosThreshold Then Continue For

                Dim closestPt As Point3d = crv.GetClosestPointTo(New Point3d(midPt.X, midPt.Y, crv.StartPoint.Z), False)
                Dim p1 As New Point2d(midPt.X, midPt.Y)
                Dim p2 As New Point2d(closestPt.X, closestPt.Y)
                Dim actualDist As Double = p1.GetDistanceTo(p2)

                If Math.Abs(actualDist - targetDist) <= eps Then
                    Return targetDist
                End If
            Next
        Next

        Return Nothing
    End Function

    Private Function ПИЦ_ПосокаСегмент2D(seg As СегментТрасе) As Vector2d
        Dim v As New Vector2d(seg.EndPoint.X - seg.StartPoint.X, seg.EndPoint.Y - seg.StartPoint.Y)
        If v.Length > 0.000001 Then Return v.GetNormal()
        Return New Vector2d(0, 0)
    End Function

    Private Function ПИЦ_ПосокаКрива2D(crv As Curve) As Vector2d
        If crv Is Nothing Then Return New Vector2d(0, 0)
        Dim v As New Vector2d(crv.EndPoint.X - crv.StartPoint.X, crv.EndPoint.Y - crv.StartPoint.Y)
        If v.Length > 0.000001 Then Return v.GetNormal()
        Return New Vector2d(0, 0)
    End Function

End Class