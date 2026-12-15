Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.Colors
Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.EditorInput
Imports Autodesk.AutoCAD.Geometry
Imports Autodesk.AutoCAD.Runtime

Public Class FireLoopCommands
    ' Толеранси за разпознаване на контура (сегменти / прекъсвания по трасето)
    Public Const LoopToleranceScale50 As Double = 6.0
    Public Const LoopToleranceScale100 As Double = 12.0

    ' Толеранси за блоковете (Датчик_ПАБ)
    Public Const BlockToleranceScale50 As Double = 39.25
    Public Const BlockToleranceScale100 As Double = 78.5

    Public Property LoopTolerance As Double = LoopToleranceScale50
    Public Property BlockTolerance As Double = BlockToleranceScale50

    Public Property startSeg As СегментТрасе = Nothing
    Public Property endSeg As СегментТрасе = Nothing

    Public Structure ЛинияКонтурДанни
        Public Property Id As ObjectId
        Public Property StartPoint As Point3d
        Public Property EndPoint As Point3d
    End Structure

    Public Structure БлокДатчикДанни
        Public Property SequenceNumber As Integer
        Public Property Id As ObjectId
        Public Property Position As Point3d
        Public Property AssignedAd As String
        Public Property AssignedNom As String
        Public Property AssignedZn As String
    End Structure

    <CommandMethod("NUMBER_FIRE_LOOP")>
    Public Sub NUMBER_FIRE_LOOP()
        Dim doc As Document = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then Return
        Dim db As Database = doc.Database
        Dim ed As Editor = doc.Editor

        Dim util As New CommonUtil()
        Dim ss As SelectionSet = util.GetObjects("LINE",
                                                 vbLf & "Избери начална линия за пожарен контур (EL_*): ",
                                                 allowMultiple:=False,
                                                 doc:=doc)
        Dim selectedLineId As ObjectId = ObjectId.Null
        If ss IsNot Nothing AndAlso ss.Count > 0 Then
            selectedLineId = ss.Item(0).ObjectId
        Else
            Return
        End If

        startSeg = Nothing
        endSeg = Nothing

        Using tr As Transaction = db.TransactionManager.StartTransaction()
            Dim ent As Entity = TryCast(tr.GetObject(selectedLineId, OpenMode.ForRead), Entity)
            If ent Is Nothing Then
                tr.Abort()
                Return
            End If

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

        If startSeg Is Nothing Then
            ed.WriteMessage(vbLf & "Избраният обект не е в слой EL_*.")
            Return
        End If

        ПИЦ_РазпознайТолеранси(doc, db, ed)

        Dim recognizedSegments As List(Of СегментТрасе) = ПИЦ_РазпознайГеометрияНаКонтур(doc, db, ed)

        If recognizedSegments IsNot Nothing AndAlso recognizedSegments.Count > 0 Then
            Dim idsToSelect As ObjectId() = recognizedSegments _
                .Where(Function(s) s IsNot Nothing AndAlso Not s.ObjectId.IsNull) _
                .Select(Function(s) s.ObjectId) _
                .Distinct() _
                .ToArray()

            If idsToSelect.Length > 0 Then
                ed.SetImpliedSelection(idsToSelect)
            End If
        End If
    End Sub
    Public Sub ПИЦ_РазпознайТолеранси(doc As Document, db As Database, ed As Editor)
        LoopTolerance = LoopToleranceScale50
        BlockTolerance = BlockToleranceScale50
        endSeg = Nothing

        If startSeg Is Nothing Then Return

        Dim dirStart As Vector2d = ПИЦ_ПосокаСегмент2D(startSeg)
        Dim midPt As New Point3d(
        (startSeg.StartPoint.X + startSeg.EndPoint.X) * 0.5,
        (startSeg.StartPoint.Y + startSeg.EndPoint.Y) * 0.5,
        startSeg.StartPoint.Z
    )

        Dim matchedDistance As Double? = Nothing
        Dim matchedLine As Line = Nothing
        Const eps As Double = 0.5
        Const parallelCosThreshold As Double = 0.99

        Using tr As Transaction = db.TransactionManager.StartTransaction()
            Dim bt As BlockTable = CType(tr.GetObject(db.BlockTableId, OpenMode.ForRead), BlockTable)

            For Each btrId As ObjectId In bt
                Dim btr As BlockTableRecord = CType(tr.GetObject(btrId, OpenMode.ForRead), BlockTableRecord)

                For Each entId As ObjectId In btr
                    If entId = startSeg.ObjectId Then Continue For

                    Dim ln As Line = TryCast(tr.GetObject(entId, OpenMode.ForRead), Line)
                    If ln Is Nothing OrElse Not String.Equals(ln.Layer, startSeg.LayerName, StringComparison.OrdinalIgnoreCase) Then Continue For

                    Dim dist As Double? = ПИЦ_ИзмериОтстояниеДоКрива(ln, dirStart, midPt, {6.0, 12.0, 24.0}, eps, parallelCosThreshold)
                    If dist.HasValue Then
                        matchedDistance = dist
                        matchedLine = ln
                        Exit For
                    End If
                Next

                If matchedDistance.HasValue Then Exit For
            Next

            If matchedLine IsNot Nothing Then
                endSeg = New СегментТрасе With {
                .ObjectId = matchedLine.ObjectId,
                .SegmentIndex = 0,
                .StartPoint = matchedLine.StartPoint,
                .EndPoint = matchedLine.EndPoint,
                .LayerName = matchedLine.Layer,
                .CurveEnt = matchedLine
            }
            End If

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

        Dim pko As New PromptKeywordOptions(vbLf & "Избери мащаб [50/100] (1:50 / 1:100): ")
        pko.Keywords.Add("50")
        pko.Keywords.Add("100")
        pko.Keywords.Default = "50"
        pko.AllowNone = True

        Dim pkr As PromptResult = ed.GetKeywords(pko)

        If pkr.Status = PromptStatus.OK Then
            If String.Equals(pkr.StringResult, "100", StringComparison.OrdinalIgnoreCase) Then
                LoopTolerance = LoopToleranceScale100
                BlockTolerance = BlockToleranceScale100
                ed.WriteMessage(vbLf & $"Избран мащаб 1:100. Толеранси: контур={LoopTolerance}, блок={BlockTolerance}.")
            Else
                LoopTolerance = LoopToleranceScale50
                BlockTolerance = BlockToleranceScale50
                ed.WriteMessage(vbLf & $"Избран мащаб 1:50. Толеранси: контур={LoopTolerance}, блок={BlockTolerance}.")
            End If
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
    Private Function ПИЦ_РазпознайГеометрияНаКонтур(doc As Document,
                                                    db As Database,
                                                    ed As Editor) As List(Of СегментТрасе)
        Dim loopSegments As New List(Of СегментТрасе)()
        If startSeg Is Nothing Then Return loopSegments

        Dim coreCommands As New КръговеКоманди()
        Dim allSegments As New List(Of СегментТрасе)()
        Dim allDonuts As New List(Of ВъзелРазклонение)()
        Dim контур As New Токов_кръг()

        Using tr As Transaction = db.TransactionManager.StartTransaction()
            coreCommands.ExtractGeometryFromModelSpace(db, tr, allSegments, allDonuts)
            tr.Commit()
        End Using

        Dim rootSeg As СегментТрасе = allSegments.FirstOrDefault(
        Function(s) s IsNot Nothing AndAlso
                    s.ObjectId = startSeg.ObjectId AndAlso
                    s.SegmentIndex = startSeg.SegmentIndex)
        If rootSeg Is Nothing Then
            rootSeg = startSeg
            allSegments.Add(rootSeg)
        End If

        контур.ТипКабел = startSeg.LayerName
        coreCommands.TraverseTree(rootSeg, allSegments, allDonuts, контур)

        Dim visitedKeys As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        Dim loopStartPt2d As New Point2d(rootSeg.StartPoint.X, rootSeg.StartPoint.Y)
        Dim loopEndPt2d As New Point2d(rootSeg.EndPoint.X, rootSeg.EndPoint.Y)

        While контур.Сегменти.Count > 0
            Dim gapOriginPt As Point3d = ПИЦ_ДействителнаКрайнаТочка(контур.Сегменти)
            Dim pOrigin2d As New Point2d(gapOriginPt.X, gapOriginPt.Y)

            Dim stateKey As String = $"{Math.Round(pOrigin2d.X, 3)}_{Math.Round(pOrigin2d.Y, 3)}_{контур.Сегменти.Count}"
            If visitedKeys.Contains(stateKey) Then
                Exit While
            End If
            visitedKeys.Add(stateKey)

            Dim nextSeg As СегментТрасе = Nothing
            Dim bestDist As Double = Double.MaxValue

            Dim currentLayer As String = If(endSeg IsNot Nothing AndAlso Not String.IsNullOrWhiteSpace(endSeg.LayerName),
                                 endSeg.LayerName,
                                 startSeg.LayerName)

            For Each cand In allSegments
                If cand Is Nothing OrElse cand.IsVisited Then Continue For

                ' Задължително условие: следващият сегмент трябва да е в същия слой
                If Not String.Equals(cand.LayerName, currentLayer, StringComparison.OrdinalIgnoreCase) Then Continue For

                Dim pStart2d As New Point2d(cand.StartPoint.X, cand.StartPoint.Y)
                Dim pEnd2d As New Point2d(cand.EndPoint.X, cand.EndPoint.Y)

                Dim dist As Double = Math.Min(pOrigin2d.GetDistanceTo(pStart2d), pOrigin2d.GetDistanceTo(pEnd2d))
                If dist <= LoopTolerance AndAlso dist < bestDist Then
                    bestDist = dist
                    nextSeg = cand
                End If
            Next

            If nextSeg Is Nothing Then
                Dim nearStart As Boolean = (pOrigin2d.GetDistanceTo(loopStartPt2d) <= LoopTolerance) OrElse
                                     (pOrigin2d.GetDistanceTo(loopEndPt2d) <= LoopTolerance)

                If Not nearStart AndAlso контур.Сегменти.Count > 1 Then
                    ПИЦ_ПокажиМаркерПрекъсване(db, gapOriginPt, startSeg.LayerName)
                End If
                Exit While
            End If

            endSeg = nextSeg
            nextSeg.IsVisited = True
            coreCommands.TraverseTree(nextSeg, allSegments, allDonuts, контур)
        End While

        loopSegments.AddRange(контур.Сегменти)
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
    ''' Създава и визуализира червен маркер за прекъсване на трасе
    ''' чрез затворена полилиния с формата на пръстен (донат).
    ''' 
    ''' Геометрията на маркера е с фиксирани размери:
    ''' - Вътрешен диаметър: 0.5 чертожни единици (радиус 0.25).
    ''' - Външен диаметър: 50 чертожни единици (радиус 25.0).
    ''' - Ширина на пръстена: 24.75 чертожни единици.
    ''' 
    ''' Маркерът се създава в текущото пространство на чертежа,
    ''' като се използва зададеният слой, ако той съществува.
    ''' При липса на валидно име на слой се използва текущият
    ''' слой на чертежа.
    ''' 
    ''' Цветът на полилинията е зададен като ByLayer, така че
    ''' визуалният цвят на маркера се определя от настройките
    ''' на избрания слой.
    ''' </summary>
    ''' <param name="db">
    ''' Базата данни на чертежа, в която ще бъде създаден маркерът.
    ''' </param>
    ''' <param name="pt">
    ''' Централната точка на маркера в координатната система
    ''' на чертежа.
    ''' </param>
    ''' <param name="targetLayerName">
    ''' Име на слоя, върху който да бъде създаден маркерът.
    ''' Ако името е празно, съдържа само интервали или слоят
    ''' не съществува, се използва текущият слой на чертежа.
    ''' </param>
    ''' <remarks>
    ''' Маркерът се представя чрез затворена полилиния с два върха,
    ''' разположени симетрично спрямо централната точка.
    ''' Дъгите се формират чрез bulge стойност 1.0 за двата сегмента.
    ''' 
    ''' Ширината на полилинията е постоянна и е равна на разликата
    ''' между външния и вътрешния радиус. Върховете са разположени
    ''' на средния радиус, така че получената геометрия образува
    ''' пръстен с предварително зададените вътрешен и външен размер.
    ''' 
    ''' Създаването на обекта се извършва в рамките на AutoCAD
    ''' транзакция, която се потвърждава след приключване на операцията.
    ''' </remarks>
    Private Sub ПИЦ_ПокажиМаркерПрекъсване(db As Database, pt As Point3d, targetLayerName As String)

        ' Фиксирани геометрични размери на маркера.
        Const innerRadius As Double = 0.25 ' Вътрешен радиус (диаметър 0.5).
        Const outerRadius As Double = 25.0 ' Външен радиус (диаметър 50).

        ' Ширина на пръстена, определена като разлика между двата радиуса.
        Const ringWidth As Double = outerRadius - innerRadius

        ' Среден радиус на пръстена.
        ' Използва се за позициониране на двата върха на полилинията,
        ' така че постоянната ѝ ширина да формира зададените размери.
        Const midRadius As Double = innerRadius + (ringWidth * 0.5)

        ' Стартиране на транзакция за достъп и създаване на обекти
        ' в базата данни на чертежа.
        Using tr As Transaction = db.TransactionManager.StartTransaction()

            ' Отваряне на текущото пространство на чертежа за запис,
            ' в което ще бъде добавен новият маркер.
            Dim space As BlockTableRecord = TryCast(tr.GetObject(db.CurrentSpaceId, OpenMode.ForWrite), BlockTableRecord)

            If space IsNot Nothing Then

                ' Отваряне на таблицата със слоевете само за четене.
                Dim lt As LayerTable = DirectCast(tr.GetObject(db.LayerTableId, OpenMode.ForRead), LayerTable)

                ' По подразбиране се използва текущият слой на чертежа.
                Dim targetLayerId As ObjectId = db.Clayer

                ' Проверка дали е зададено валидно име на съществуващ слой.
                ' При успешно съвпадение се използва идентификаторът на този слой.
                If Not String.IsNullOrWhiteSpace(targetLayerName) AndAlso lt.Has(targetLayerName) Then
                    targetLayerId = lt(targetLayerName)
                End If

                ' Създаване на полилинията, която ще представлява маркера.
                Dim donut As New Polyline()

                ' Първи връх – лявата крайна точка на диаметъра.
                ' Bulge = 1.0 задава полукръгла дъга между двата върха.
                ' Началната и крайната ширина на сегмента са равни на ringWidth.
                donut.AddVertexAt(0, New Point2d(pt.X - midRadius, pt.Y), 1.0, ringWidth, ringWidth)

                ' Втори връх – дясната крайна точка на диаметъра.
                ' Bulge = 1.0 задава втората полукръгла дъга,
                ' с която се затваря кръглата форма на маркера.
                donut.AddVertexAt(1, New Point2d(pt.X + midRadius, pt.Y), 1.0, ringWidth, ringWidth)

                ' Затваряне на полилинията, за да се образува непрекъснат контур.
                donut.Closed = True

                ' Задаване на постоянна ширина на полилинията.
                donut.ConstantWidth = ringWidth

                ' Присвояване на избрания слой.
                donut.LayerId = targetLayerId

                ' Цветът се задава ByLayer – наследява цвета на слоя.
                donut.Color = Color.FromColorIndex(ColorMethod.ByLayer, 256)

                ' Добавяне на полилинията в текущото пространство на чертежа.
                space.AppendEntity(donut)

                ' Регистриране на новосъздадения обект в транзакцията,
                ' така че AutoCAD да управлява неговото състояние.
                tr.AddNewlyCreatedDBObject(donut, True)

            End If

            ' Потвърждаване на транзакцията.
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
    ''' <summary>
    ''' Определя нормализираната посока на сегмент от трасе в равнината XY.
    ''' </summary>
    ''' <param name="seg">Сегмент от трасето, за който се определя посоката.</param>
    ''' <returns>
    ''' Единичен вектор в посока от началната към крайната точка на сегмента.
    ''' Ако дължината на вектора е по-малка или равна на 0.000001,
    ''' връща нулев двумерен вектор (0, 0).
    ''' </returns>
    Private Function ПИЦ_ПосокаСегмент2D(seg As СегментТрасе) As Vector2d
        Dim v As New Vector2d(seg.EndPoint.X - seg.StartPoint.X, seg.EndPoint.Y - seg.StartPoint.Y)
        If v.Length > 0.000001 Then Return v.GetNormal()
        Return New Vector2d(0, 0)
    End Function

    ''' <summary>
    ''' Определя нормализираната посока на крива в равнината XY
    ''' чрез координатите на нейните крайни точки.
    ''' </summary>
    ''' <param name="crv">Крива, за която се определя посоката.</param>
    ''' <returns>
    ''' Единичен вектор от началната към крайната точка на кривата.
    ''' Ако кривата е Nothing или дължината на получения вектор
    ''' е по-малка или равна на 0.000001, връща нулев двумерен вектор (0, 0).
    ''' </returns>
    Private Function ПИЦ_ПосокаКрива2D(crv As Curve) As Vector2d
        If crv Is Nothing Then Return New Vector2d(0, 0)
        Dim v As New Vector2d(crv.EndPoint.X - crv.StartPoint.X, crv.EndPoint.Y - crv.StartPoint.Y)
        If v.Length > 0.000001 Then Return v.GetNormal()
        Return New Vector2d(0, 0)
    End Function
    Private Function ПИЦ_ДействителнаКрайнаТочка(segments As List(Of СегментТрасе)) As Point3d
        Dim lastSeg As СегментТрасе = segments.Last()
        If segments.Count < 2 Then Return lastSeg.EndPoint

        Dim prevSeg As СегментТрасе = segments(segments.Count - 2)

        Dim pLastStart2d As New Point2d(lastSeg.StartPoint.X, lastSeg.StartPoint.Y)
        Dim pLastEnd2d As New Point2d(lastSeg.EndPoint.X, lastSeg.EndPoint.Y)

        Dim pPrevStart2d As New Point2d(prevSeg.StartPoint.X, prevSeg.StartPoint.Y)
        Dim pPrevEnd2d As New Point2d(prevSeg.EndPoint.X, prevSeg.EndPoint.Y)

        Dim dStartToPrev As Double = Math.Min(pLastStart2d.GetDistanceTo(pPrevStart2d), pLastStart2d.GetDistanceTo(pPrevEnd2d))
        Dim dEndToPrev As Double = Math.Min(pLastEnd2d.GetDistanceTo(pPrevStart2d), pLastEnd2d.GetDistanceTo(pPrevEnd2d))

        Return If(dStartToPrev >= dEndToPrev, lastSeg.StartPoint, lastSeg.EndPoint)
    End Function
End Class