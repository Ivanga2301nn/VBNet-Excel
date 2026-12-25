Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Text
Imports System.Text.RegularExpressions
Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.Colors
Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.EditorInput
Imports Autodesk.AutoCAD.Geometry
Imports Autodesk.AutoCAD.Runtime
Imports iTextSharp.text.pdf

Public Class FireLoopCommands
    ' Толеранси за разпознаване на контура (сегменти / прекъсвания по трасето)
    Public Const LoopToleranceScale50 As Double = 6.0
    Public Const LoopToleranceScale100 As Double = 12.0

    ' Толеранси за блоковете (Датчик_ПАБ)
    Public Const BlockToleranceScale50 As Double = 42.0
    Public Const BlockToleranceScale100 As Double = 83.0

    Public Property LoopTolerance As Double = LoopToleranceScale50
    Public Property BlockTolerance As Double = BlockToleranceScale50
    Public Property startSeg As СегментТрасе = Nothing
    Public Property endSeg As СегментТрасе = Nothing

    ''' <summary>
    ''' Представлява структура с данни за блок на датчик в чертежа.
    ''' Съхранява идентификационна информация, геометрично положение,
    ''' стойности на присвоени атрибути и информация за принадлежността
    ''' на датчика към шлейф.
    ''' </summary>
    ''' <remarks>
    ''' Структурата обединява данните за отделен блок на датчик,
    ''' необходими за неговото идентифициране, обработка и проследяване
    ''' в рамките на съответните операции с чертежа.
    ''' </remarks>
    Public Structure БлокДатчикДанни
        Public Property SequenceNumber As Integer   ' Пореден номер на датчика в обработваната последователност.
        Public Property Id As ObjectId              ' AutoCAD ObjectId на блока на датчика в базата данни на чертежа.
        Public Property Visibility As String        ' Стойност на атрибута за видимost на блока.
        Public Property Position As Point3d         ' Пространствени координати на позицията на блока в чертежа.
        Public Property AssignedAd As String        ' Стойност на присвоения атрибут AD - Адрес на датчика.
        Public Property AssignedNom As String       ' Стойност на присвоения атрибут NOM - Пореден номер в контура на датчика.
        Public Property AssignedZn As String        ' Стойност на присвоения атрибут ZN - Зона/означение на датчика.
        ''' <summary>
        ''' Указва дали датчикът е включен към шлейф.
        ''' True – датчикът е включен към шлейф.
        ''' False – датчикът не е включен към шлейф.
        ''' </summary>
        Public Property IsOnLoop As Boolean
    End Structure
    <CommandMethod("FIRE_LOOP")>
    Public Sub FIRE_LOOP()
        Dim нещо = NUMBER_FIRE_LOOP()
    End Sub
    Public Function NUMBER_FIRE_LOOP() As List(Of СегментТрасе)
        Dim doc As Document = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then Return Nothing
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
            Return Nothing
        End If

        startSeg = Nothing
        endSeg = Nothing

        Using tr As Transaction = db.TransactionManager.StartTransaction()
            Dim ent As Entity = TryCast(tr.GetObject(selectedLineId, OpenMode.ForRead), Entity)
            If ent Is Nothing Then
                tr.Abort()
                Return Nothing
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
            Return Nothing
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
        Return recognizedSegments
    End Function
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
    ''' <summary>
    ''' Команда за разпознаване на пожароизвестителния контур и номериране на блоковете
    ''' „Датчик_ПАБ“, разположени по него.
    ''' Извиква разпознаването на сегментите, зарежда блоковете датчици, определя кои от тях
    ''' принадлежат към контура, визуално избира съответните обекти, номерира датчиците
    ''' и записва получените стойности в техните атрибути.
    ''' </summary>
    <CommandMethod("NUMBER_FIRE_DEVICES")>
    Public Sub NUMBER_FIRE_DEVICES()
        ' Получава активния документ в AutoCAD.
        Dim doc As Document = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then Return
        ' Получава базата данни и редактора на активния документ.
        Dim db As Database = doc.Database
        Dim ed As Editor = doc.Editor
        ' Разпознава сегментите, изграждащи пожароизвестителния контур.
        Dim recognizedSegments As List(Of СегментТрасе) = NUMBER_FIRE_LOOP()
        ' Ако няма разпознати сегменти, извежда съобщение и прекратява командата.
        If recognizedSegments Is Nothing OrElse recognizedSegments.Count = 0 Then
            ed.WriteMessage(vbLf & "Не са разпознати сегменти по контура.")
            Return
        End If
        ' Създава списък за съхраняване на данните за блоковете датчици.
        Dim sensorBlocks As New List(Of БлокДатчикДанни)()
        ' Зарежда блоковете „Датчик_ПАБ“ от Model Space в рамките на транзакция.
        Using tr As Transaction = db.TransactionManager.StartTransaction()
            sensorBlocks = ЗаредиБлоковеДатчикПАБ(db, tr)
            tr.Commit()
        End Using
        ' Определя толеранса за проверка дали даден датчик принадлежи към контура.
        ' Използва стойността BlockTolerance, съобразена с толеранса от ПИЦ_РазпознайТолеранси.
        Dim loopTolerance As Double = BlockTolerance
        ' Маркира блоковете, които попадат върху разпознатите сегменти,
        ' и определя последователността им по контура.
        МаркирайБлоковеПоКонтур(sensorBlocks, recognizedSegments, loopTolerance)
        ' Допълнително проверява всеки блок спрямо всички разпознати сегменти.
        ' Резултатът от проверката определя дали блокът принадлежи към контура.
        For i As Integer = 0 To sensorBlocks.Count - 1
            ' Получава координатите на текущия блок.
            Dim pt As Point3d = sensorBlocks(i).Position
            ' По подразбиране приема, че блокът не принадлежи към контура.
            Dim belongsToLoop As Boolean = False
            ' Проверява разстоянието от блока до всеки разпознат сегмент.
            For Each seg As СегментТрасе In recognizedSegments
                If seg Is Nothing Then Continue For
                ' Ако разстоянието е в рамките на толеранса,
                ' блокът се определя като принадлежащ към контура.
                If seg.DistanceToPoint(pt) <= loopTolerance Then
                    belongsToLoop = True
                    Exit For
                End If
            Next
            ' Записва резултата от проверката в структурата на текущия блок.
            Dim blk As БлокДатчикДанни = sensorBlocks(i)
            blk.IsOnLoop = belongsToLoop
            sensorBlocks(i) = blk
        Next
        ' Извлича ObjectId на всички блокове, определени като част от контура.
        ' Пропуска блоковете с невалиден или нулев ObjectId.
        Dim onLoopBlockIds As IEnumerable(Of ObjectId) = sensorBlocks _
                              .Where(Function(b) b.IsOnLoop AndAlso Not b.Id.IsNull) _
                              .Select(Function(b) b.Id)
        ' Извлича ObjectId на разпознатите сегменти.
        ' Пропуска Nothing сегментите и тези с нулев ObjectId.
        Dim segmentIds As IEnumerable(Of ObjectId) = If(recognizedSegments IsNot Nothing,
                                                     recognizedSegments _
                                                     .Where(Function(s) s IsNot Nothing AndAlso Not s.ObjectId.IsNull) _
                                                     .Select(Function(s) s.ObjectId),
                                                     Enumerable.Empty(Of ObjectId)()
                                                     )
        ' Обединява идентификаторите на блоковете и сегментите.
        ' Distinct премахва евентуалните дублиращи се идентификатори.
        Dim combinedIds As ObjectId() = onLoopBlockIds _
                                        .Concat(segmentIds) _
                                        .Distinct() _
                                        .ToArray()
        ' Ако има обекти за избор, задава ги като текуща подразбираща се селекция в AutoCAD.
        If combinedIds.Length > 0 Then ed.SetImpliedSelection(combinedIds)
        ' Премахва от списъка блоковете извън контура и сортира останалите
        ' по техния SequenceNumber във възходящ ред.
        ФилтрирайИСортирайБлоковеПоКонтур(sensorBlocks)
        ' Извършва номерирането на датчиците според техния тип и избрания контур.
        НомерирайДатчици(sensorBlocks, recognizedSegments, ed)
        ' Записва определените стойности в съответните атрибути на блоковете.
        ЗапишиАтрибутиБлокове(sensorBlocks, db, ed)
        ' Определя броя на блоковете, които са маркирани като принадлежащи към контура.
        Dim onLoopCount As Integer = sensorBlocks.Where(Function(b) b.IsOnLoop).Count()

        ПровериКонтурIFS7002(sensorBlocks, recognizedSegments, ed)

        ' Извежда обобщена информация за общия брой заредени блокове
        ' и броя на блоковете, определени като част от контура.
        ed.WriteMessage(vbLf & $"Блокове Датчик_ПАБ общо: {sensorBlocks.Count}, по контура: {onLoopCount}.")
    End Sub
    ''' <summary>
    ''' Филтрира списъка с датчици, като премахва всички блокове, които не са определени
    ''' като част от контура, и сортира останалите по пореден номер във възходящ ред.
    ''' </summary>
    ''' <param name="blocks">
    ''' Списък с данни за блоковете датчици. Филтрирането и сортирането се извършват
    ''' директно върху подадения списък.
    ''' </param>
    Private Sub ФилтрирайИСортирайБлоковеПоКонтур(blocks As List(Of БлокДатчикДанни))
        ' Ако списъкът не е инициализиран, прекратява изпълнението.
        If blocks Is Nothing Then Return
        ' Премахва всички блокове, които не са част от контура.
        ' Обхождането е в обратен ред, за да не се нарушават индексите
        ' на оставащите елементи при премахване.
        For i As Integer = blocks.Count - 1 To 0 Step -1
            If Not blocks(i).IsOnLoop Then
                blocks.RemoveAt(i)
            End If
        Next
        ' Сортира останалите блокове по SequenceNumber във възходящ ред.
        ' Сравнението се извършва чрез CompareTo на поредните номера.
        blocks.Sort(Function(a As БлокДатчикДанни, b As БлокДатчикДанни) As Integer
                        Return a.SequenceNumber.CompareTo(b.SequenceNumber)
                    End Function)
    End Sub
    ''' <summary>
    ''' Зарежда данните за всички блокове „Датчик_ПАБ“, разположени в Model Space на чертежа.
    ''' Разпознава както статични, така и динамични блокови препратки и извлича стойността
    ''' на динамичното свойство „Visibility“, когато такова е налично.
    ''' </summary>
    ''' <param name="db">Базата данни на чертежа, от който се зареждат блоковете.</param>
    ''' <param name="tr">Активната транзакция, използвана за достъп до обектите в чертежа.</param>
    ''' <returns>
    ''' Списък от структури <see cref="БлокДатчикДанни"/>, съдържащи данните за намерените
    ''' блокове „Датчик_ПАБ“. Ако BlockTable или Model Space не могат да бъдат достъпени,
    ''' се връща празен списък.
    ''' </returns>
    Private Function ЗаредиБлоковеДатчикПАБ(db As Database, tr As Transaction) As List(Of БлокДатчикДанни)
        ' Създава празен списък, в който ще бъдат събрани данните за намерените датчици.
        Dim result As New List(Of БлокДатчикДанни)()
        ' Отваря BlockTable за четене.
        Dim bt As BlockTable = TryCast(tr.GetObject(db.BlockTableId, OpenMode.ForRead), BlockTable)
        If bt Is Nothing Then Return result
        ' Отваря записа на Model Space, в който се намират графичните обекти на чертежа.
        Dim modelSpace As BlockTableRecord = TryCast(tr.GetObject(bt(BlockTableRecord.ModelSpace), OpenMode.ForRead), BlockTableRecord)
        If modelSpace Is Nothing Then Return result
        ' Обхожда всички обекти, записани в Model Space.
        For Each objId As ObjectId In modelSpace
            ' Опитва да получи обекта като блокова препратка.
            ' Обектите, които не са BlockReference, се пропускат.
            Dim br As BlockReference = TryCast(tr.GetObject(objId, OpenMode.ForRead), BlockReference)
            If br Is Nothing Then Continue For
            ' Отваря BlockTableRecord, към който сочи блоковата препратка.
            Dim btr As BlockTableRecord = TryCast(tr.GetObject(br.BlockTableRecord, OpenMode.ForRead), BlockTableRecord)
            If btr Is Nothing Then Continue For
            ' Определя името на блока:
            ' - за динамичен блок използва името на неговия DynamicBlockTableRecord;
            ' - за статичен блок използва името на директно свързания BlockTableRecord.
            Dim blockName As String = If(br.IsDynamicBlock,
                                     TryCast(tr.GetObject(br.DynamicBlockTableRecord, OpenMode.ForRead), BlockTableRecord)?.Name,
                                     btr.Name)
            ' Проверява дали името на блока съвпада с „Датчик_ПАБ“.
            ' Сравнението не прави разлика между главни и малки букви.
            If String.Equals(blockName, "Датчик_ПАБ", StringComparison.OrdinalIgnoreCase) Then
                ' По подразбиране стойността на Visibility е празен текст.
                Dim visValue As String = String.Empty
                ' При динамичен блок обхожда наличните динамични свойства.
                If br.IsDynamicBlock Then
                    For Each prop As DynamicBlockReferenceProperty In br.DynamicBlockReferencePropertyCollection
                        ' Търси свойството с име „Visibility“.
                        If String.Equals(prop.PropertyName, "Visibility", StringComparison.OrdinalIgnoreCase) Then
                            ' Преобразува стойността на свойството в текст.
                            ' Ако стойността е Nothing, запазва празен текст.
                            visValue = If(prop.Value IsNot Nothing, prop.Value.ToString(), String.Empty)
                            Exit For
                        End If
                    Next
                End If
                ' Добавя нов запис за намерения датчик.
                ' Първоначалните стойности показват, че блокът все още не е номериран
                ' и не е определен като част от трасето.
                result.Add(New БлокДатчикДанни With {
                               .SequenceNumber = 0,
                               .Id = br.ObjectId,
                               .Visibility = visValue,
                               .Position = br.Position,
                               .AssignedAd = String.Empty,
                               .AssignedNom = String.Empty,
                               .AssignedZn = String.Empty,
                               .IsOnLoop = False
                           })
            End If
        Next
        ' Връща списъка с данните за всички намерени блокове „Датчик_ПАБ“.
        Return result
    End Function
    ''' <summary>
    ''' Определя кои блокове от списъка принадлежат към зададеното трасе,
    ''' маркира ги като включени към контура и им присвоява поредни номера.
    ''' 
    ''' Обработката се извършва последователно по сегментите на трасето,
    ''' като блоковете върху всеки сегмент се подреждат според разстоянието
    ''' им от началото на съответния сегмент.
    ''' </summary>
    ''' <param name="blocks">
    ''' Списък с данни за блоковете в чертежа.
    ''' Използват се пространствените координати Position и флагът IsOnLoop.
    ''' За намерените блокове се актуализират IsOnLoop и SequenceNumber.
    ''' </param>
    ''' <param name="segments">
    ''' Списък със сегментите, изграждащи трасето.
    ''' Сегментите се обработват в зададения ред, като ориентацията
    ''' на всеки следващ сегмент се определя спрямо крайната точка
    ''' на предходния обработен сегмент.
    ''' </param>
    ''' <param name="tolerance">
    ''' Допустимо разстояние от позицията на блока до текущия сегмент.
    ''' Блок се приема за принадлежащ към сегмента, когато резултатът
    ''' от DistanceToPoint е по-малък или равен на зададения толеранс.
    ''' </param>
    ''' <remarks>
    ''' Първоначално се проверява дали списъците съдържат елементи
    ''' и дали допустимото отклонение не е отрицателно.
    ''' 
    ''' За всеки сегмент се определят неговите начална и крайна точка
    ''' в двумерната равнина XY.
    ''' 
    ''' Ориентацията на сегмента се определя чрез сравнение на
    ''' разстоянията от референтната точка на предходния сегмент
    ''' до двата края на текущия сегмент. За начало се приема
    ''' по-близкият край, а за цел – по-далечният край.
    ''' При първия сегмент се запазва първоначалната му ориентация.
    ''' 
    ''' Като кандидати за маркиране се разглеждат само блоковете,
    ''' които все още не са маркирани с IsOnLoop = True.
    ''' Принадлежността им към текущия сегмент се определя
    ''' чрез разстоянието от позицията на блока до сегмента.
    ''' 
    ''' Намерените блокове се подреждат по разстоянието от
    ''' определения начален край на сегмента. Така се формира
    ''' последователност на блоковете по текущия сегмент.
    ''' 
    ''' Всеки намерен блок получава:
    ''' - IsOnLoop = True – маркиране като принадлежащ към контура;
    ''' - SequenceNumber – пореден номер в общата последователност.
    ''' 
    ''' Номерирането е общо за всички обработени сегменти и започва
    ''' от 1 при изпълнение на метода.
    ''' </remarks>
    Private Sub МаркирайБлоковеПоКонтур(blocks As List(Of БлокДатчикДанни),
                                segments As List(Of СегментТрасе),
                                tolerance As Double)
        ' Проверка за наличен и непразен списък с блокове.
        If blocks Is Nothing OrElse blocks.Count = 0 Then Return
        ' Проверка за наличен и непразен списък със сегменти на трасето.
        If segments Is Nothing OrElse segments.Count = 0 Then Return
        ' Отрицателният толеранс не е допустим.
        If tolerance < 0 Then Return
        ' Общ пореден номер на блоковете, маркирани по контура.
        ' Номерацията започва от 1 и се запазва между отделните сегменти.
        Dim seqNum As Integer = 0
        ' Референтна точка за определяне на ориентацията на следващия сегмент.
        ' Nullable типът позволява да се установи дали вече има обработен сегмент.
        Dim currentRefPt2d As Point2d? = Nothing
        ' Последователно обхождане на всички сегменти на трасето.
        For sIdx As Integer = 0 To segments.Count - 1
            ' Извличане на текущия сегмент.
            Dim seg As СегментТрасе = segments(sIdx)
            ' Пропускане на неинициализиран сегмент.
            If seg Is Nothing Then Continue For
            ' Преобразуване на началната и крайната точка на сегмента
            ' от Point3d към Point2d, като се използват само координатите X и Y.
            Dim pStart2d As New Point2d(seg.StartPoint.X, seg.StartPoint.Y)
            Dim pEnd2d As New Point2d(seg.EndPoint.X, seg.EndPoint.Y)
            ' Определяме началото и края на текущия сегмент спрямо предходната точка по контура.
            ' По подразбиране се запазва първоначалната ориентация на сегмента.
            Dim segOrigin2d As Point2d = pStart2d
            Dim segTarget2d As Point2d = pEnd2d
            If currentRefPt2d.HasValue Then
                ' Изчисляване на разстоянието от референтната точка
                ' до двата края на текущия сегмент.
                Dim dStart As Double = currentRefPt2d.Value.GetDistanceTo(pStart2d)
                Dim dEnd As Double = currentRefPt2d.Value.GetDistanceTo(pEnd2d)
                ' Ако крайната точка е по-близо до референтната точка,
                ' обръщаме посоката на обработка на текущия сегмент.
                If dEnd < dStart Then
                    segOrigin2d = pEnd2d
                    segTarget2d = pStart2d
                End If
            End If
            ' Следващата референтна точка за следващия сегмент е краят на текущия.
            currentRefPt2d = segTarget2d
            ' Събиране на индексите на немаркираните блокове,
            ' които се намират на допустимо разстояние от текущия сегмент.
            Dim matchedIndices As New List(Of Integer)()
            ' Обхождане на всички блокове за проверка на принадлежността им
            ' към текущия сегмент.
            For bIdx As Integer = 0 To blocks.Count - 1
                ' Вече маркираните блокове не се обработват повторно.
                If blocks(bIdx).IsOnLoop Then Continue For
                ' Извличане на пространствената позиция на блока.
                Dim pt As Point3d = blocks(bIdx).Position
                ' Проверка дали разстоянието от блока до сегмента
                ' е в рамките на зададения допустим толеранс.
                If seg.DistanceToPoint(pt) <= tolerance Then
                    matchedIndices.Add(bIdx)
                End If
            Next
            ' Ако няма намерени блокове върху текущия сегмент,
            ' преминаване към следващия сегмент от трасето.
            If matchedIndices.Count = 0 Then Continue For
            ' Подреждане на намерените блокове по разстоянието им
            ' от началото на текущия сегмент (segOrigin2d).
            ' Така се определя последователността им по трасето.
            matchedIndices.Sort(Function(idxA As Integer, idxB As Integer) As Integer
                                    ' Двумерни координати на първия блок.
                                    Dim ptA As New Point2d(blocks(idxA).Position.X, blocks(idxA).Position.Y)
                                    ' Двумерни координати на втория блок.
                                    Dim ptB As New Point2d(blocks(idxB).Position.X, blocks(idxB).Position.Y)
                                    ' Разстояние от началото на сегмента до първия блок.
                                    Dim distA As Double = segOrigin2d.GetDistanceTo(ptA)
                                    ' Разстояние от началото на сегмента до втория блок.
                                    Dim distB As Double = segOrigin2d.GetDistanceTo(ptB)
                                    ' Сравнение на разстоянията за определяне на реда.
                                    Return distA.CompareTo(distB)
                                End Function)
            ' Последователно маркиране и номериране на блоковете,
            ' подредени по текущия сегмент.
            For Each bIdx As Integer In matchedIndices
                ' Допълнителна проверка дали блокът вече не е маркиран.
                If blocks(bIdx).IsOnLoop Then Continue For
                ' Увеличаване на общия пореден номер.
                seqNum += 1
                ' Извличане на текущата структура в локална променлива.
                ' БлокДатчикДанни е стойностен тип (Structure),
                ' затова промените се извършват върху локалното копие.
                Dim item As БлокДатчикДанни = blocks(bIdx)
                ' Маркиране на блока като принадлежащ към контура.
                item.IsOnLoop = True
                ' Присвояване на поредния номер по трасето.
                item.SequenceNumber = seqNum
                ' Записване на променената структура обратно в списъка.
                blocks(bIdx) = item
            Next
        Next
    End Sub
    ''' <summary>
    ''' Определя и присвоява номерата AD, NOM и ZN на датчиците
    ''' и останалите устройства, включени към избрания шлейф.
    ''' Номерирането се извършва според типа на блока,
    ''' определен чрез неговото свойство Visibility.
    ''' </summary>
    ''' <param name="blocks">
    ''' Списък с данни за блоковете на датчиците и устройствата.
    ''' За всеки елемент се използват свойствата IsOnLoop и Visibility,
    ''' а резултатите се записват в AssignedAd, AssignedNom и AssignedZn.
    ''' </param>
    ''' <param name="segments">
    ''' Списък със сегментите на трасето. Използва се като условие
    ''' за допустимост на операцията – при липса на сегменти
    ''' номерирането не се изпълнява.
    ''' </param>
    ''' <param name="ed">
    ''' AutoCAD Editor, чрез който се предоставя възможност
    ''' за избор на номер на контура от командния прозорец.
    ''' </param>
    ''' <remarks>
    ''' Първоначално се проверява дали списъците с блокове и сегменти
    ''' съдържат елементи.
    ''' 
    ''' От потребителя се изисква избор на номер на контур
    ''' измежду предварително зададените стойности от 01 до 08.
    ''' Избраният номер се използва като стойност на ZN
    ''' за адресируемите устройства, които не попадат
    ''' в категориите със специално означение.
    ''' 
    ''' Съответствието между Visibility и стойността на ZN
    ''' се определя чрез речника visibilityZnMap:
    ''' - Адресируеми димооптични и термични датчици – номер на контура.
    ''' - Адресируема сирена – ЗС.
    ''' - Ръчен пожароизвестител – РП.
    ''' - Изпълнително устройство – ИУ.
    ''' - Сирена и звук – СЗС.
    ''' 
    ''' Номерирането използва отделни броячи:
    ''' - NumАdress – общ пореден номер AD за всички обработвани устройства.
    ''' - NumZS – пореден номер NOM за адресируемите сирени.
    ''' - NumRP – пореден номер NOM за ръчните пожароизвестители.
    ''' - NumIU – пореден номер NOM за изпълнителните устройства.
    ''' - NumPD – пореден номер NOM за останалите устройства.
    ''' 
    ''' Обработват се само блоковете, за които IsOnLoop е True.
    ''' 
    ''' Стойностите AD и NOM се форматират като трицифрени числа
    ''' с водещи нули чрез формата D3.
    ''' 
    ''' След определяне на стойностите структурата се записва обратно
    ''' в съответната позиция на списъка blocks.
    ''' </remarks>
    Private Sub НомерирайДатчици(blocks As List(Of БлокДатчикДанни),
                                  segments As List(Of СегментТрасе),
                                  ed As Editor)
        ' Проверка за наличен и непразен списък с блокове.
        If blocks Is Nothing OrElse blocks.Count = 0 Then Return
        ' Проверка за наличен и непразен списък със сегменти на трасето.
        If segments Is Nothing OrElse segments.Count = 0 Then Return
        ' Подготовка на списък с допустимите номера на контури.
        ' Потребителят трябва да избере една от предварително зададените стойности.
        Dim pko As New PromptKeywordOptions(vbLf & "Номер на контур [01/02/03/04]: ", "01 02 03 04")
        ' Не се допуска потвърждаване без избор на ключова дума.
        pko.AllowNone = False
        ' Извеждане на заявката в командния прозорец и получаване на избора.
        Dim pkr As PromptResult = ed.GetKeywords(pko)
        ' Определяне на номера на контура.
        ' При успешно потвърден избор се използва въведената стойност,
        ' а при друг статус се задава резервна стойност "01".
        Dim loopNumber As String = If(pkr.Status = PromptStatus.OK, pkr.StringResult, "01")
        ' Речник за съпоставяне на името на видимостта на блока
        ' със съответната стойност на атрибута ZN.
        ' StringComparer.OrdinalIgnoreCase осигурява сравнение
        ' без разграничаване на главни и малки букви.
        Dim visibilityZnMap As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase) From {
                                   {"ПАБ - Димооптичен адресируем", loopNumber},
                                   {"ПАБ - Термичен адресируем - 7101", loopNumber},
                                   {"ПАБ - Термичен адресируем с адаптер-7120", loopNumber},
                                   {"ПАБ - Термичен адресируем диференциален", loopNumber},
                                   {"ПАБ - Термичен адресируем комбиниран", loopNumber},
                                   {"ПАБ - Сирена адресируема", "ЗС"},
                                   {"Ръчен пожароизвестител адресируем", "РП"},
                                   {"Изпълнително устройство", "ИУ"},
                                   {"ПАБ - Сирена и Звук", "СЗС"}
        }
        ' Инициализиране на броячите за отделните видове номерация.
        ' NumAdress е общият пореден номер за атрибута AD.
        Dim NumAdress As Integer = 1
        ' Самостоятелни броячи за атрибута NOM по категории устройства.
        Dim NumZS As Integer = 1
        Dim NumRP As Integer = 1
        Dim NumIU As Integer = 1
        Dim NumPD As Integer = 1
        ' Последователно обхождане на всички блокове в списъка.
        For i As Integer = 0 To blocks.Count - 1
            ' Пропускане на блоковете, които не са включени към шлейф.
            If Not blocks(i).IsOnLoop Then Continue For
            ' Извличане на името на видимостта.
            ' При липса на стойност се използва празен низ,
            ' след което се премахват водещите и крайните интервали.
            Dim visName As String = If(blocks(i).Visibility, String.Empty).Trim()
            ' Променлива за определяне на стойността на атрибута ZN.
            Dim znValue As String
            ' Извличане на съответната стойност на ZN от речника
            ' според името на видимостта на блока.
            Dim mappedZn As String = visibilityZnMap(visName)
            ' Инициализиране на поредния номер NOM за текущия блок.
            Dim nomValue As Integer = 0
            ' Определяне на категорията на устройството
            ' и използване на съответния самостоятелен брояч за NOM.
            Select Case visName
                Case "ПАБ - Сирена адресируема"
                    ' Адресируемите сирени получават ZN със стойност ЗС.
                    znValue = mappedZn
                    ' Присвояване на текущия пореден номер за сирени.
                    nomValue = NumZS
                    ' Подготовка на следващия номер за тази категория.
                    NumZS += 1
                Case "Ръчен пожароизвестител адресируем"
                    ' Ръчните пожароизвестители получават ZN със стойност РП.
                    znValue = mappedZn
                    ' Присвояване на текущия пореден номер за ръчни пожароизвестители.
                    nomValue = NumRP
                    ' Подготовка на следващия номер за тази категория.
                    NumRP += 1
                Case "Изпълнително устройство"
                    ' Изпълнителните устройства получават ZN със стойност ИУ.
                    znValue = mappedZn
                    ' Присвояване на текущия пореден номер за изпълнителни устройства.
                    nomValue = NumIU
                    ' Подготовка на следващия номер за тази категория.
                    NumIU += 1
                Case Else
                    ' Всички останали категории получават номера на избрания контур.
                    znValue = loopNumber
                    ' Присвояване на текущия пореден номер от общия брояч за NOM
                    ' на останалите устройства.
                    nomValue = NumPD
                    ' Подготовка на следващия номер за тази група.
                    NumPD += 1
            End Select
            ' Извличане на текущия елемент в локална променлива.
            ' Тъй като БлокДатчикДанни е Structure (стойностен тип),
            ' промените се извършват върху локалното копие.
            Dim item As БлокДатчикДанни = blocks(i)
            ' Присвояване на общия пореден номер AD във формат D3.
            ' Например: 001, 002, 003.
            item.AssignedAd = NumAdress.ToString("D3")
            ' Присвояване на номера NOM според категорията на устройството.
            ' Форматирането D3 осигурява трицифрена стойност с водещи нули.
            item.AssignedNom = nomValue.ToString("D3")
            ' Присвояване на определената стойност на атрибута ZN.
            item.AssignedZn = znValue
            ' Записване обратно на променената структура в списъка.
            blocks(i) = item
            ' Увеличаване на общия брояч AD за следващото устройство.
            NumAdress += 1
        Next
    End Sub
    ''' <summary>
    ''' Записва присвоените стойности на атрибутите AD, NOM и ZN
    ''' в блоковете на датчиците, които са маркирани като включени
    ''' към шлейф.
    ''' </summary>
    ''' <param name="blocks">
    ''' Списък с данни за блоковете на датчиците, съдържащи
    ''' идентификаторите на блоковете и новите стойности на атрибутите.
    ''' </param>
    ''' <param name="db">
    ''' Базата данни на AutoCAD чертежа, в която се намират блоковете.
    ''' </param>
    ''' <param name="ed">
    ''' AutoCAD Editor, използван за извеждане на информация
    ''' за броя обработени блокове.
    ''' </param>
    ''' <remarks>
    ''' Обработват се само блокове, за които свойството IsOnLoop
    ''' е със стойност True.
    ''' 
    ''' За всеки блок се проверява валидността на неговия ObjectId,
    ''' след което се извлича съответният BlockReference.
    ''' 
    ''' Атрибутите на блока се обхождат последователно, като
    ''' идентификацията им се извършва по Tag след премахване
    ''' на околните интервали и преобразуване до главни букви.
    ''' 
    ''' При съвпадение на Tag със съответния атрибут се разрешава
    ''' запис и се актуализира неговата текстова стойност:
    ''' - AD – AssignedAd;
    ''' - NOM – AssignedNom;
    ''' - ZN – AssignedZn.
    ''' 
    ''' Всички промени се извършват в рамките на една транзакция,
    ''' която се потвърждава след приключване на обработката.
    ''' 
    ''' Броячът updatedCount отчита броя блокове, преминали
    ''' през обработката след проверките за включване към шлейф,
    ''' валиден ObjectId и успешно извличане на BlockReference.
    ''' Той не представлява брой на реално променените атрибути.
    ''' </remarks>
    Private Sub ЗапишиАтрибутиБлокове(blocks As List(Of БлокДатчикДанни), db As Database, ed As Editor)
        ' Проверка за наличен и непразен списък с блокове.
        If blocks Is Nothing OrElse blocks.Count = 0 Then Return
        ' Проверка за налична база данни на чертежа.
        If db Is Nothing Then Return
        ' Брояч на блоковете, преминали през обработката.
        Dim updatedCount As Integer = 0
        ' Стартиране на транзакция за достъп и промяна на атрибутите.
        Using tr As Transaction = db.TransactionManager.StartTransaction()
            ' Последователно обхождане на всички блокове в списъка.
            For i As Integer = 0 To blocks.Count - 1
                ' Пропускане на датчиците, които не са включени към шлейф.
                If Not blocks(i).IsOnLoop Then Continue For
                ' Проверка дали ObjectId на блока е зададен и валиден.
                If blocks(i).Id.IsNull OrElse Not blocks(i).Id.IsValid Then Continue For
                ' Извличане на BlockReference за съответния датчик
                ' с първоначален достъп само за четене.
                Dim br As BlockReference = TryCast(tr.GetObject(blocks(i).Id, OpenMode.ForRead), BlockReference)
                ' Пропускане, ако обектът не е BlockReference.
                If br Is Nothing Then Continue For
                ' Обхождане на всички атрибути, принадлежащи на блока.
                For Each attId As ObjectId In br.AttributeCollection
                    ' Извличане на AttributeReference с достъп за четене.
                    Dim attRef As AttributeReference = TryCast(tr.GetObject(attId, OpenMode.ForRead), AttributeReference)
                    ' Пропускане на обекти, които не са AttributeReference.
                    If attRef Is Nothing Then Continue For
                    ' Нормализиране на Tag:
                    ' 1. Ако стойността е Nothing, използва се празен низ.
                    ' 2. Премахват се водещите и крайните интервали.
                    ' 3. Преобразува се до главни букви.
                    ' Това осигурява сравнение на имената без зависимост
                    ' от регистъра на буквите и околните интервали.
                    Dim tag As String = If(attRef.Tag, String.Empty).Trim().ToUpperInvariant()
                    ' Определяне на новата стойност според името на атрибута.
                    Select Case tag
                        Case "AD"
                            ' Разрешаване на запис в атрибута.
                            attRef.UpgradeOpen()
                            ' Записване на присвоената стойност за AD.
                            attRef.TextString = blocks(i).AssignedAd
                        Case "NOM"
                            ' Разрешаване на запис в атрибута.
                            attRef.UpgradeOpen()
                            ' Записване на присвоената стойност за NOM.
                            attRef.TextString = blocks(i).AssignedNom
                        Case "ZN"
                            ' Разрешаване на запис в атрибута.
                            attRef.UpgradeOpen()
                            ' Записване на присвоената стойност за ZN.
                            attRef.TextString = blocks(i).AssignedZn
                    End Select
                Next
                ' Увеличаване на брояча след приключване на обхождането
                ' на атрибутите на текущия блок.
                updatedCount += 1
            Next
            ' Потвърждаване на транзакцията и записване на промените.
            tr.Commit()
        End Using
        ' Извеждане на обобщена информация в командния прозорец на AutoCAD,
        ' ако е предоставен валиден Editor обект.
        If ed IsNot Nothing Then
            ed.WriteMessage(vbLf & $"Записани атрибути за {updatedCount} блока по контура.")
        End If
    End Sub

    Private Function ПровериКонтурIFS7002(blocks As List(Of БлокДатчикДанни),
                                     segments As List(Of СегментТрасе),
                                     ed As Editor) As List(Of String)
        ' Константи по изискванията за контур на UniPOS IFS7002
        Const MaxAddressesPerLoop As Integer = 125
        Const MaxLoopLengthMeters As Double = 1000.0
        Const MaxSignalLoopCurrentMa As Double = 200.0
        Const MaxLoopResistanceOhm As Double = 100.0

        ' Чертежът е в сантиметри -> 1 cm = 0.01 m
        Const UnitToMetersFactor As Double = 0.01
        ' Допълнителна дължина за вертикалните участъци:
        ' РП, сирени и изпълнителни устройства – 3.00 m
        Const ExtraMetersForHighDevices As Double = 3.0
        ' Допълнителна дължина за датчици и СЗС – 0.60 m
        Const ExtraMetersForDetectors As Double = 0.6

        ' Проектни допустими падове на напрежение (V)
        Const MaxVoltageDropStandbyV As Double = 2.0
        Const MaxVoltageDropAlarmV As Double = 4.0

        ' Настройки за проверка на по-малко сечение (напр. 1.0 mm2 -> 0.5 mm2)
        Const CurrentSectionLabel As String = "1.0 mm2"
        Const CandidateSmallerSectionLabel As String = "0.5 mm2"
        Const CandidateSmallerOhmPerM As Double = 0.0712 ' двужилно за 0.5 mm2 (rho = 0.0178)

        ' Дежурен ток по код на устройство / контур (mA)
        Dim standbyCurrentMa As New Dictionary(Of String, Double)(StringComparer.OrdinalIgnoreCase) From {
                                    {"ДАТЧИК", 0.2},
                                    {"РП", 0.2},
                                    {"ЗС", 0.2},
                                    {"СЗС", 0.2},
                                    {"ИУ", 0.2}
        }

        ' Ток при задействане / аларма по код на устройство / контур (mA)
        Dim alarmCurrentMa As New Dictionary(Of String, Double)(StringComparer.OrdinalIgnoreCase) From {
                                    {"ДАТЧИК", 0.5},
                                    {"РП", 0.5},
                                    {"ЗС", 15.0},
                                    {"СЗС", 15.0},
                                    {"ИУ", 5.0}
        }
        ' Двужилно съпротивление на 1 m трасе (Ohm/m) по име на слой (rho = 0.0178 Ohm*mm2/m: 2 * rho / S)
        Dim resistanceByLayer As New Dictionary(Of String, Double)(StringComparer.OrdinalIgnoreCase) From {
                                                {"EL_JC_2x05", 0.0712},
                                                {"EL_JC_2x05_sig", 0.0712},
                                                {"EL_JC_2x05_zahr", 0.0712},
                                                {"EL_JC_2x10", 0.0356},
                                                {"EL_JC_2x15_А", 0.0237},
                                                {"EL_JC_2x15_Б", 0.0237},
                                                {"EL_JC_2x75", 0.0475},
                                                {"EL_JC_3x05", 0.0712},
                                                {"EL_JC_3x10", 0.0356},
                                                {"EL_JC_3x75", 0.0475},
                                                {"EL_JC_4x05", 0.0712},
                                                {"EL_JC_4x10", 0.0356},
                                                {"EL_JC_4x75", 0.0475}
        }

        Dim issues As New List(Of String)()
        Dim suggestions As New List(Of String)()

        ' 1. Броене на устройства (вкл. брой РП) и сумиране на токовете по контура

        Dim loopCount As Integer = 0
        Dim rpCount As Integer = 0
        Dim zsCount As Integer = 0
        Dim iuCount As Integer = 0
        Dim detectorCount As Integer = 0
        Dim szsCount As Integer = 0


        Dim totalStandbyMa As Double = 0.0
        Dim totalAlarmMa As Double = 0.0
        For Each b In blocks
            Select Case b.AssignedZn
                Case "РП"
                    rpCount += 1
                    totalStandbyMa += standbyCurrentMa("РП")
                    totalAlarmMa += alarmCurrentMa("РП")
                Case "ЗС"
                    zsCount += 1
                    totalStandbyMa += standbyCurrentMa("ЗС")
                    totalAlarmMa += alarmCurrentMa("ЗС")
                Case "СЗС"
                    szsCount += 1
                    totalStandbyMa += standbyCurrentMa("СЗС")
                    totalAlarmMa += alarmCurrentMa("СЗС")
                Case "ИУ"
                    iuCount += 1
                    totalStandbyMa += standbyCurrentMa("ИУ")
                    totalAlarmMa += alarmCurrentMa("ИУ")
                Case Else
                    detectorCount += 1
                    totalStandbyMa += standbyCurrentMa("ДАТЧИК")
                    totalAlarmMa += alarmCurrentMa("ДАТЧИК")
            End Select
            loopCount += 1
        Next
        If loopCount > MaxAddressesPerLoop Then
            issues.Add($"Превишен брой устройства в контура: {loopCount} (макс. {MaxAddressesPerLoop}).")
        End If

        If totalStandbyMa > MaxSignalLoopCurrentMa Then
            issues.Add($"Превишен дежурен ток на контура: {totalStandbyMa:F2} mA (макс. {MaxSignalLoopCurrentMa:F1} mA).")
        End If

        If totalAlarmMa > MaxSignalLoopCurrentMa Then
            issues.Add($"Превишен ток при задействане на контура: {totalAlarmMa:F2} mA (макс. {MaxSignalLoopCurrentMa:F1} mA).")
        End If

        ' 2. Дължина на трасето в метри (сегменти в cm -> m + добавка за всеки РП)
        Dim geomLengthMeters As Double = 0.0
        If segments IsNot Nothing Then
            For Each seg In segments
                If seg Is Nothing Then Continue For
                Dim segLenCm As Double = If(seg.Length > 0.0, seg.Length, seg.StartPoint.DistanceTo(seg.EndPoint))
                geomLengthMeters += segLenCm * UnitToMetersFactor
            Next
        End If

        Dim totalLengthMeters As Double = geomLengthMeters +
                                          (rpCount + zsCount + iuCount) * ExtraMetersForHighDevices +
                                          (detectorCount + szsCount) * ExtraMetersForDetectors


        If totalLengthMeters > MaxLoopLengthMeters Then
            issues.Add($"Превишена дължина на контура: {totalLengthMeters:F2} m (макс. {MaxLoopLengthMeters:F2} m).")
        End If

        ' 3. Съпротивление и пад на напрежение по заложеното в проекта + симулация с по-малко сечение
        Dim totalResistanceOhm As Double = 0.0
        Dim voltageDropStandbyV As Double = 0.0
        Dim voltageDropAlarmV As Double = 0.0

        Dim simResistanceOhm As Double = 0.0
        Dim simDropStandbyV As Double = 0.0
        Dim simDropAlarmV As Double = 0.0
        Dim hasSmallerCandidate As Boolean = False

        Dim currentStandbyA As Double = totalStandbyMa / 1000.0
        Dim currentAlarmA As Double = totalAlarmMa / 1000.0

        If segments IsNot Nothing Then
            For Each seg In segments
                If seg Is Nothing Then Continue For

                Dim segLenCm As Double = If(seg.Length > 0.0, seg.Length, seg.StartPoint.DistanceTo(seg.EndPoint))
                Dim segLenM As Double = segLenCm * UnitToMetersFactor

                Dim layerKey As String = If(seg.LayerName, String.Empty).Trim()
                Dim ohmPerM As Double = 0.0

                If resistanceByLayer.TryGetValue(layerKey, ohmPerM) AndAlso ohmPerM > 0.0 Then
                    ' Реално изчисление по слоя от проекта
                    Dim segOhm As Double = segLenM * ohmPerM
                    totalResistanceOhm += segOhm
                    voltageDropStandbyV += currentStandbyA * segOhm
                    voltageDropAlarmV += currentAlarmA * segOhm

                    ' Симулация: ако сегментът е с по-дебел кабел (по-малко Ohm/m от кандидата за по-тънък)
                    If ohmPerM < CandidateSmallerOhmPerM Then
                        hasSmallerCandidate = True
                        Dim simSegOhm As Double = segLenM * CandidateSmallerOhmPerM
                        simResistanceOhm += simSegOhm
                        simDropStandbyV += currentStandbyA * simSegOhm
                        simDropAlarmV += currentAlarmA * simSegOhm
                    Else
                        ' За сегменти, които вече са с по-тънък или равен кабел, взимаме реалното им съпротивление
                        simResistanceOhm += segOhm
                        simDropStandbyV += currentStandbyA * segOhm
                        simDropAlarmV += currentAlarmA * segOhm
                    End If
                Else
                    issues.Add($"Сегмент (Id={seg.ObjectId}, слой='{seg.LayerName}'): липсва съпротивление за слоя.")
                End If
            Next
        End If

        If totalResistanceOhm > MaxLoopResistanceOhm Then
            issues.Add($"Превишено съпротивление на контура: {totalResistanceOhm:F2} Ohm (макс. {MaxLoopResistanceOhm:F1} Ohm).")
        End If

        If voltageDropStandbyV > MaxVoltageDropStandbyV Then
            issues.Add($"Превишен пад на напрежение в дежурен режим: {voltageDropStandbyV:F2} V (макс. {MaxVoltageDropStandbyV:F2} V).")
        End If

        If voltageDropAlarmV > MaxVoltageDropAlarmV Then
            issues.Add($"Превишен пад на напрежение при задействане: {voltageDropAlarmV:F2} V (макс. {MaxVoltageDropAlarmV:F2} V).")
        End If

        If hasSmallerCandidate AndAlso
            simResistanceOhm <= MaxLoopResistanceOhm AndAlso
            simDropStandbyV <= MaxVoltageDropStandbyV AndAlso
            simDropAlarmV <= MaxVoltageDropAlarmV Then
            suggestions.Add($"Заложено сечение {CurrentSectionLabel}, но сечение {CandidateSmallerSectionLabel} също ще удовлетвори изискването (R={simResistanceOhm:F2} Ohm, dU деж={simDropStandbyV:F2} V, задеј={simDropAlarmV:F2} V).")
        End If

        ' 4. Проверка за попълнени AD / NOM / ZN и извличане на номера на контура (01..04) от AssignedZn
        Dim loopNumberText As String = ""

        If blocks IsNot Nothing Then
            For Each b In blocks
                If String.IsNullOrWhiteSpace(b.AssignedAd) OrElse
                    String.IsNullOrWhiteSpace(b.AssignedNom) OrElse
                    String.IsNullOrWhiteSpace(b.AssignedZn) Then
                    issues.Add($"Устройство с SequenceNumber={b.SequenceNumber} (Id={b.Id}) няма попълнени AD / NOM / ZN.")
                End If
                Dim zn As String = If(b.AssignedZn, String.Empty).Trim()
                If Not String.IsNullOrEmpty(zn) Then
                    ' Търси 01, 02, 03 или 04 (като отделен токен или част от означение, напр. "K01", "Z02", "03/1", "4")
                    Dim m As Match = Regex.Match(zn, "(?<!\d)0*([1-4])(?!\d)")
                    If m.Success Then
                        Dim num As Integer = Integer.Parse(m.Groups(1).Value)
                        loopNumberText = num.ToString("00")
                    End If
                End If
            Next
        End If
        Dim reportText As String = String.Empty
        Dim sb As New StringBuilder()

        If ed IsNot Nothing Then
            sb.AppendLine($"=== Контур №    {loopNumberText} ===")
            sb.AppendLine($"  Устройства:   {loopCount}/{MaxAddressesPerLoop}")
            sb.AppendLine($"  ДАТЧИК:        {detectorCount}")
            sb.AppendLine($"  РП:                  {rpCount}")
            sb.AppendLine($"  Сирена:          {zsCount}")
            sb.AppendLine($"  Изпъл. у-во:   {iuCount}")

            sb.AppendLine($"  Дължина:       {totalLengthMeters:F2} m")
            sb.AppendLine($"  Ток (mA):деж. {totalStandbyMa:F2} mA | задейст. {totalAlarmMa:F2} mA (макс. {MaxSignalLoopCurrentMa:F1} mA)")
            sb.AppendLine($"  Съпрот. R:    {totalResistanceOhm:F2} Ωm (макс. {MaxLoopResistanceOhm:F1} Ωm)")
            sb.AppendLine($"  Пад ΔU (V):   деж. {voltageDropStandbyV:F2} V | задейст. {voltageDropAlarmV:F2} V")
            If issues.Count + suggestions.Count > 0 Then
                sb.AppendLine($"  Забележки:  {issues.Count}")
                For Each msg In issues
                    sb.AppendLine("    [!] " & msg)
                Next
                For Each tip In suggestions
                    sb.AppendLine("    [i] " & tip)
                Next
            End If
            reportText = sb.ToString().TrimEnd()
            ed.WriteMessage(vbLf & reportText.Replace(vbCrLf, vbLf))
            If Not String.IsNullOrWhiteSpace(reportText) Then
                Dim ppr As PromptPointResult = ed.GetPoint(vbLf & "Посочи точка за вмъкване на отчета (или Esc за пропускане): ")
                If ppr.Status = PromptStatus.OK Then
                    Dim mtextContent As String = reportText.Replace(vbCrLf, "\P").Replace(vbLf, "\P")
                    Dim util As New CommonUtil()
                    util.InsertMText(
                    strMtext:=mtextContent,
                    InsertPoint:=ppr.Value,
                    layer:="EL__DIM",         ' смени с целевия слой
                    dbTextHeight:=2.5 ' съобрази с височината на текста в чертежа
                )
                End If
            End If
        End If

        Return issues
    End Function

End Class