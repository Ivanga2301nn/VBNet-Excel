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

''' <summary>
''' Представя отделен геометричен сегмент от трасето на токов кръг.
''' 
''' Класът съхранява идентификацията на първоначалния AutoCAD обект,
''' геометричните граници на сегмента, слоя, към който принадлежи,
''' и информация за състоянието му при обхождане на трасето.
''' 
''' Използва се при изграждането и обхождането на дървовидната
''' структура на токовия кръг.
''' </summary>
Public Class СегментТрасе
    ''' <summary>
    ''' ObjectId на първоначалния AutoCAD обект,
    ''' от който е получен геометричният сегмент.
    ''' </summary>
    Public Property ObjectId As ObjectId
    ''' <summary>
    ''' Пореден индекс на сегмента в рамките на първоначалния обект.
    ''' Позволява разграничаване на отделните сегменти,
    ''' когато един AutoCAD обект е представен чрез няколко части.
    ''' </summary>
    Public Property SegmentIndex As Integer
    ''' <summary>
    ''' Начална точка на геометричния сегмент в пространството.
    ''' </summary>
    Public Property StartPoint As Point3d
    ''' <summary>
    ''' Крайна точка на геометричния сегмент в пространството.
    ''' </summary>
    Public Property EndPoint As Point3d
    ''' <summary>
    ''' Име на слоя, към който принадлежи първоначалният обект.
    ''' </summary>
    Public Property LayerName As String
    ''' <summary>
    ''' Реалният AutoCAD геометричен обект от тип Curve,
    ''' свързан със сегмента.
    ''' 
    ''' По подразбиране няма зададен обект (Nothing).
    ''' Когато е наличен, може да се използва за геометрични
    ''' операции върху оригиналната крива.
    ''' </summary>
    Public Property CurveEnt As Curve = Nothing
    ''' <summary>
    ''' Показва дали сегментът вече е посетен при обхождането
    ''' на структурата на токовия кръг.
    ''' 
    ''' По подразбиране сегментът е непосетен.
    ''' </summary>
    Public Property IsVisited As Boolean = False
    ''' <summary>
    ''' Уникален текстов ключ за идентифициране на сегмента
    ''' в рамките на неговия първоначален AutoCAD обект.
    ''' 
    ''' Ключът се формира от Handle на AutoCAD обекта
    ''' и индекса на сегмента, разделени с долна черта.
    ''' 
    ''' Свойството е ReadOnly, тъй като стойността му
    ''' се генерира автоматично при всяко извикване.
    ''' </summary>
    Public ReadOnly Property Key As String
        Get
            Return $"{ObjectId.Handle}_{SegmentIndex}"
        End Get
    End Property
    ''' <summary>
    ''' Изчислява минималното двумерно разстояние между зададена точка
    ''' и геометричния обект, представен от текущия сегмент.
    ''' 
    ''' Изчислението се извършва в равнината XY, като координатата Z
    ''' на зададената точка се привежда към нивото на началната точка
    ''' на сегмента, когато се използва реален геометричен обект Curve.
    ''' 
    ''' Функцията поддържа два начина на изчисление:
    ''' 
    ''' 1. Когато CurveEnt не е Nothing:
    '''    Използва AutoCAD метода GetClosestPointTo за намиране на
    '''    най-близката точка върху реалната крива и връща разстоянието
    '''    между двете точки в равнината XY.
    ''' 
    ''' 2. Когато CurveEnt е Nothing:
    '''    Изчислява разстоянието до отсечката, определена от StartPoint
    '''    и EndPoint, чрез векторна проекция.
    '''    Проверяват се три възможни положения на проекцията:
    '''    - преди началото на отсечката;
    '''    - след края на отсечката;
    '''    - между началната и крайната точка.
    ''' 
    ''' Връща минималното разстояние до съответната геометрия.
    ''' </summary>
    Public Function DistanceToPoint(pt As Point3d) As Double
        ' Проверка дали сегментът разполага с реален AutoCAD геометричен обект Curve.
        If CurveEnt IsNot Nothing Then
            ' Привеждане на зададената точка към XY равнината на сегмента.
            ' Използва се Z координатата на началната точка StartPoint.
            Dim pt2dOnPlane As New Point3d(pt.X, pt.Y, StartPoint.Z)
            ' Намиране на най-близката точка върху реалната крива
            ' спрямо зададената точка.
            Dim closestPt As Point3d = CurveEnt.GetClosestPointTo(pt2dOnPlane, False)
            ' Преобразуване на координатите на най-близката точка
            ' в двумерна точка за изчисление в равнината XY.
            Dim pClosest2d As New Point2d(closestPt.X, closestPt.Y)
            ' Преобразуване на зададената точка в двумерна точка.
            Dim p2d As New Point2d(pt.X, pt.Y)
            ' Връщане на разстоянието между зададената точка
            ' и най-близката точка върху кривата.
            Return p2d.GetDistanceTo(pClosest2d)
        End If
        ' Ако няма реален Curve обект, разстоянието се изчислява
        ' спрямо отсечката, определена от StartPoint и EndPoint.
        ' Използват се само координатите X и Y.
        Dim p1 As New Point2d(StartPoint.X, StartPoint.Y)
        Dim p2 As New Point2d(EndPoint.X, EndPoint.Y)
        Dim p As New Point2d(pt.X, pt.Y)
        ' Вектор на отсечката от началната до крайната точка.
        Dim v As Vector2d = p2 - p1
        ' Вектор от началната точка на отсечката до зададената точка.
        Dim w As Vector2d = p - p1
        ' Скалярно произведение на w и v.
        ' Определя положението на проекцията спрямо началото на отсечката.
        Dim c1 As Double = w.DotProduct(v)
        ' Ако проекцията е преди началото на отсечката,
        ' най-близката точка е p1.
        If c1 <= 0 Then Return p.GetDistanceTo(p1)
        ' Квадрат на дължината на вектора v.
        ' Използва се за проверка дали проекцията е след края на отсечката.
        Dim c2 As Double = v.DotProduct(v)
        ' Ако проекцията е след края на отсечката,
        ' най-близката точка е p2.
        If c2 <= c1 Then Return p.GetDistanceTo(p2)
        ' Изчисляване на относителното положение на проекцията
        ' върху отсечката чрез параметър b в интервала (0, 1).
        Dim b As Double = c1 / c2
        ' Определяне на проекцията pb върху отсечката.
        Dim pb As Point2d = p1 + (v * b)
        ' Връщане на разстоянието между зададената точка
        ' и намерената проекция върху отсечката.
        Return p.GetDistanceTo(pb)
    End Function
End Class


''' <summary>
''' Представя възел на разклонение (Donut) в геометричната структура
''' на токов кръг.
''' 
''' Класът съхранява идентификацията на AutoCAD обекта,
''' неговия център, външния радиус и състоянието му при обхождане
''' на трасето.
''' 
''' Използва се за разпознаване и проследяване на местата,
''' в които геометрията на токовия кръг се разклонява.
''' </summary>
Public Class ВъзелРазклонение
    ''' <summary>
    ''' ObjectId на оригиналния AutoCAD обект (Donut),
    ''' който представлява възела на разклонение.
    ''' </summary>
    Public Property ObjectId As ObjectId
    ''' <summary>
    ''' Централна точка на възела на разклонение
    ''' в координатната система на чертежа.
    ''' </summary>
    Public Property Center As Point3d
    ''' <summary>
    ''' Външен радиус на Donut обекта.
    ''' Използва се за описание на геометричните размери
    ''' на възела на разклонение.
    ''' </summary>
    Public Property OuterRadius As Double
    ''' <summary>
    ''' Показва дали възелът вече е посетен при обхождането
    ''' на геометричната структура на токовия кръг.
    ''' 
    ''' По подразбиране възелът е непосетен.
    ''' </summary>
    Public Property IsVisited As Boolean = False
End Class


''' <summary>
''' Представя разпознат блок от AutoCAD чертежа,
''' който е свързан с геометрията на токов кръг.
''' 
''' Класът съхранява идентификационните данни на блока,
''' неговото име, пространствено положение, ориентация,
''' информация за динамичните му свойства и стойностите
''' на определени атрибути.
''' 
''' Използва се при откриването, идентифицирането и
''' свързването на блокове с геометричната структура
''' на токовия кръг.
''' </summary>
Public Class РазпознатБлок

    ''' <summary>
    ''' ObjectId на блока в AutoCAD чертежа.
    ''' Използва се за идентифициране на конкретния блок
    ''' и за последващ достъп до него.
    ''' </summary>
    Public Property ObjectId As ObjectId

    ''' <summary>
    ''' Ефективно име на блока (EffectiveName).
    ''' Използва се за идентифициране на типа блок,
    ''' включително при работа с динамични блокове.
    ''' </summary>
    Public Property EffectiveName As String

    ''' <summary>
    ''' Пространствено положение на блока в чертежа.
    ''' Представено чрез координатите X, Y и Z.
    ''' </summary>
    Public Property Position As Point3d

    ''' <summary>
    ''' Ъгъл на завъртане на блока в радиани.
    ''' </summary>
    Public Property Rotation As Double

    ''' <summary>
    ''' Незадължителен параметър за позицията по трасето.
    ''' Nullable типът Double? позволява стойността да бъде
    ''' както числова, така и Nothing, когато няма зададена стойност.
    ''' </summary>
    Public Property DistanceParam As Double?

    ''' <summary>
    ''' Информация за текущото състояние на видимост
    ''' на динамичния блок.
    ''' </summary>
    Public Property VisibilityState As String

    ''' <summary>
    ''' Стойност на атрибута „КРЪГ“ на блока.
    ''' Съдържа номера на токовия кръг, към който е отнесен блокът.
    ''' </summary>
    Public Property КръгАтрибут As String

    ''' <summary>
    ''' Стойност на атрибута „ТАБЛО“ на блока.
    ''' Съхранява информация за таблото, с което е свързан блокът.
    ''' </summary>
    Public Property ТаблоАтрибут As String

    ''' <summary>
    ''' Разстояние от блока до най-близкия участък от трасето.
    ''' 
    ''' По подразбиране е зададена максималната възможна стойност
    ''' на типа Double, което позволява да се използва като
    ''' начална стойност при търсене на минимално разстояние.
    ''' </summary>
    Public Property ДистанцияДоТрасе As Double = Double.MaxValue

End Class

''' <summary>
''' Представя цялостната структура на един токов кръг.
''' 
''' Обединява информацията за таблото, номера на кръга,
''' типа кабел и всички геометрични и графични обекти,
''' които участват в неговото трасе.
''' 
''' Класът служи като основен контейнер за резултатите
''' от изграждането и обхождането на токов кръг.
''' Съдържа три основни колекции:
''' - геометрични сегменти;
''' - възли на разклонение (Donut);
''' - разпознати блокове, свързани с трасето.
''' </summary>
Public Class Токов_кръг
    ''' <summary>
    ''' Име или идентификатор на електрическото табло,
    ''' към което принадлежи токовият кръг.
    ''' По подразбиране е празен низ.
    ''' </summary>
    Public Property Табло As String = ""
    ''' <summary>
    ''' Номер на токовия кръг.
    ''' По подразбиране е празен низ.
    ''' </summary>
    Public Property НомерКръг As String = ""
    ''' <summary>
    ''' Тип или наименование на кабела,
    ''' използван в трасето на токовия кръг.
    ''' По подразбиране е празен низ.
    ''' </summary>
    Public Property ТипКабел As String = ""
    ''' <summary>
    ''' Колекция от геометричните сегменти,
    ''' които изграждат трасето на токовия кръг.
    ''' Всеки елемент съдържа информация за съответния
    ''' AutoCAD обект и отделния сегмент.
    ''' </summary>
    Public Property Сегменти As New List(Of СегментТрасе)
    ''' <summary>
    ''' Колекция от възлите на разклонение (Donut),
    ''' открити при изграждането на геометричната структура
    ''' на токовия кръг.
    ''' </summary>
    Public Property Разклонения As New List(Of ВъзелРазклонение)
    ''' <summary>
    ''' Колекция от разпознатите AutoCAD блокове,
    ''' свързани с геометрията на токовия кръг.
    ''' Съдържа информация за идентификацията, положението
    ''' и атрибутите на всеки блок.
    ''' </summary>
    Public Property Блокове As New List(Of РазпознатБлок)
End Class
' ==============================================================================
' 2. КОМАНДИ (TEST_TREE С ДЪГИ И СПЛАЙНОВЕ + SET_CIRCLE_ATTR)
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

    Private Sub ConfigureTraceEntityPrompt(ByRef peo As PromptEntityOptions)
        peo.SetRejectMessage(vbLf & "Моля, избери линия, полилиния, дъга или сплайн.")
        peo.AddAllowedClass(GetType(Line), True)
        peo.AddAllowedClass(GetType(Polyline), True)
        peo.AddAllowedClass(GetType(Arc), True)
        peo.AddAllowedClass(GetType(Spline), True)
    End Sub

    ' --------------------------------------------------------------------------
    ' КОМАНДА TEST_TREE — обхожда линии, полилинии, дъги, сплайнове и Donut възли
    ' --------------------------------------------------------------------------
    <CommandMethod("TEST_TREE")>
    Public Sub TestTraceTree()
        Dim doc As Document = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then Return
        Dim ed As Editor = doc.Editor

        Dim resultCircle As Токов_кръг = ExecuteTraceTree()
        If resultCircle Is Nothing Then Return

        Dim idsToSelect As New HashSet(Of ObjectId)
        For Each seg In resultCircle.Сегменти
            idsToSelect.Add(seg.ObjectId)
        Next
        For Each d In resultCircle.Разклонения
            idsToSelect.Add(d.ObjectId)
        Next

        ed.SetImpliedSelection(idsToSelect.ToArray())
        ed.WriteMessage(vbLf & $"Намерени: {resultCircle.Сегменти.Count} сегмента, {resultCircle.Разклонения.Count} разклонения (Donut). Слой/Кабел: {resultCircle.ТипКабел}")
    End Sub

    Public Function ExecuteTraceTree(Optional initialEntityId As ObjectId = Nothing,
                               Optional initialPickedPoint As Point3d? = Nothing) As Токов_кръг
        Dim doc As Document = Application.DocumentManager.MdiActiveDocument
        If doc Is Nothing Then Return Nothing
        Dim db As Database = doc.Database
        Dim ed As Editor = doc.Editor

        Dim targetId As ObjectId = initialEntityId
        Dim pickedPt As Point3d = If(initialPickedPoint.HasValue, initialPickedPoint.Value, Point3d.Origin)

        If targetId.IsNull Then
            Dim peo As New PromptEntityOptions(vbLf & "Избери начален елемент от токов кръг (EL_*): ")
            ConfigureTraceEntityPrompt(peo)

            Dim per As PromptEntityResult = ed.GetEntity(peo)
            If per.Status <> PromptStatus.OK Then Return Nothing

            targetId = per.ObjectId
            pickedPt = per.PickedPoint
        End If

        If targetId.IsNull Then Return Nothing

        Dim кръг As New Токов_кръг()
        Dim polylineCount As Integer = 0
        Dim arcCount As Integer = 0
        Dim splineCount As Integer = 0

        Using tr As Transaction = db.TransactionManager.StartTransaction()
            Dim allSegments As New List(Of СегментТрасе)
            Dim allDonuts As New List(Of ВъзелРазклонение)

            ExtractGeometryFromModelSpace(db, tr, allSegments, allDonuts)

            Dim candidateSegments = allSegments.Where(Function(s) s.ObjectId = targetId).ToList()
            If candidateSegments.Count = 0 Then
                ed.WriteMessage(vbLf & "Избраният обект не е в слой EL_*.")
                Return Nothing
            End If

            Dim startSeg As СегментТрасе = If(initialPickedPoint.HasValue,
                                           candidateSegments.OrderBy(Function(s) s.DistanceToPoint(pickedPt)).FirstOrDefault(),
                                           candidateSegments.FirstOrDefault())

            If startSeg Is Nothing Then Return Nothing

            кръг.ТипКабел = startSeg.LayerName
            TraverseTree(startSeg, allSegments, allDonuts, кръг)
            CountSpecialCurvesInCircle(tr, кръг, polylineCount, arcCount, splineCount)

            tr.Commit()
        End Using

        If polylineCount > 0 Then
            MsgBox($"В обходеното трасе са открити {polylineCount} полилинии (не са разбивани).",
               MsgBoxStyle.Exclamation Or MsgBoxStyle.OkOnly,
               "Предупреждение — полилинии")
        End If

        Return кръг
    End Function

    ' --------------------------------------------------------------------------
    ' КОМАНДА SET_CIRCLE_ATTR: геометрия -> свързани блокове -> номер -> атрибут "КРЪГ"
    ' --------------------------------------------------------------------------

    ''' <summary>
    ''' Команда за задаване на нов номер на токов кръг на атрибутите „КРЪГ“
    ''' на всички блокове, свързани с избрана геометрия на токов кръг.
    ''' 
    ''' Последователността на изпълнение е:
    ''' 1. Изисква от потребителя да избере елемент от токов кръг (EL_*).
    ''' 2. Извлича геометричните елементи от ModelSpace.
    ''' 3. Изгражда структурата на токовия кръг въз основа на избраната геометрия.
    ''' 4. Извлича блоковете от ModelSpace и ги свързва с изградената геометрия.
    ''' 5. Проверява дали са открити свързани блокове.
    ''' 6. Изисква от потребителя въвеждане на нов номер на токов кръг.
    ''' 7. Записва новия номер в атрибута „КРЪГ“ на всеки свързан блок.
    ''' 8. Маркира откритите блокове в чертежа и извежда резултат от операцията.
    ''' 
    ''' При отказ от потребителя, неуспешен избор или липса на изградена
    ''' геометрия командата прекратява изпълнението си.
    ''' </summary>
    <CommandMethod("SET_CIRCLE_ATTR")>
    Public Sub SetCircleAttributeOnConnectedBlocks()
        ' Вземане на активния чертеж, неговата база данни и редактора.
        Dim doc As Document = Application.DocumentManager.MdiActiveDocument
        Dim db As Database = doc.Database
        Dim ed As Editor = doc.Editor
        ' Подготовка на избор на геометричен елемент от токов кръг.
        ' Допълнителните настройки на избора се задават чрез ConfigureTraceEntityPrompt.
        Dim peo As New PromptEntityOptions(vbLf & "Избери елемент от токов кръг (EL_*): ")
        ConfigureTraceEntityPrompt(peo)
        ' Изчакване на избор от потребителя.
        ' При отказ или неуспешен избор командата приключва.
        Dim per As PromptEntityResult = ed.GetEntity(peo)
        If per.Status <> PromptStatus.OK Then Return
        ' Променлива за изградената структура на токовия кръг.
        ' Списък за съхраняване на разпознатите блокове от чертежа.
        Dim кръг As Токов_кръг = Nothing
        Dim allBlocks As New List(Of РазпознатБлок)
        ' Първа транзакция:
        ' Извличане на геометрията и блоковете от ModelSpace,
        ' изграждане на токовия кръг и свързване на блоковете с него.
        Using tr As Transaction = db.TransactionManager.StartTransaction()
            ' Списък на сегментите от трасето на токовия кръг.
            Dim allSegments As New List(Of СегментТрасе)
            ' Списък на възлите на разклонение (Donut).
            Dim allDonuts As New List(Of ВъзелРазклонение)
            ' Извличане на геометричните елементи от ModelSpace.
            ExtractGeometryFromModelSpace(db, tr, allSegments, allDonuts)
            ' Изграждане на структурата на токовия кръг
            ' въз основа на избрания от потребителя обект и точката на избиране.
            кръг = BuildCircleGeometryFromExisting(allSegments, allDonuts, per.ObjectId, per.PickedPoint, ed)

            ' Ако не може да бъде изградена структура на токовия кръг,
            ' командата прекратява изпълнението си.
            If кръг Is Nothing Then Return
            ' Извличане на блоковете от ModelSpace.
            ExtractBlocksFromModelSpace(db, tr, allBlocks)
            ' Свързване на разпознатите блокове с изграденото дърво
            ' на токовия кръг въз основа на геометричните сегменти.
            AttachBlocksToTree(allBlocks, allSegments, кръг)
            ' Потвърждаване на първата транзакция.
            tr.Commit()
        End Using

        ' Проверка дали към избраната геометрия са открити свързани блокове.
        If кръг.Блокове.Count = 0 Then
            ed.WriteMessage(vbLf & "Не са открити свързани блокове към избраната геометрия.")
            Return
        End If
        ' Информация за потребителя:
        ' Брой на откритите блокове, сегментите и възлите на разклонение.
        ed.WriteMessage(vbLf & $"Намерени {кръг.Блокове.Count} свързани блока (сегменти: {кръг.Сегменти.Count}, Donut-и: {кръг.Разклонения.Count}).")

        ' Подготовка за въвеждане на новия номер на токовия кръг.
        Dim pso As New PromptStringOptions(vbLf & "Въведи нов номер на токов кръг (атрибут КРЪГ): ")

        ' Не се разрешава въвеждане на интервали в номера.
        pso.AllowSpaces = False

        ' Изчакване на въведения от потребителя номер.
        Dim psr As PromptResult = ed.GetString(pso)

        ' Проверка дали потребителят е потвърдил въвеждането
        ' и дали действително е въведен непразен номер.
        If psr.Status <> PromptStatus.OK OrElse String.IsNullOrWhiteSpace(psr.StringResult) Then
            ed.WriteMessage(vbLf & "Операцията е отказана — не е въведен номер на кръг.")
            Return
        End If
        ' Запазване на въведения номер без водещи и завършващи интервали
        ' и присвояването му към свойството НомерКръг на структурата.
        Dim новКръг As String = psr.StringResult.Trim()
        кръг.НомерКръг = новКръг

        ' Брояч на блоковете, чиито атрибути са успешно обновени.
        Dim updatedCount As Integer = 0
        ' Втора транзакция:
        ' Обхождане на всички свързани блокове и задаване на новата
        ' стойност на атрибута „КРЪГ“.
        Using tr As Transaction = db.TransactionManager.StartTransaction()

            For Each blk In кръг.Блокове
                ' Опит за задаване на новата стойност на атрибута „КРЪГ“.
                ' При успешно обновяване се актуализира и информацията
                ' за атрибута в обекта РазпознатБлок.
                If SetBlockAttributeValue(tr, blk.ObjectId, "КРЪГ", новКръг) Then
                    blk.КръгАтрибут = новКръг
                    updatedCount += 1
                End If
            Next
            ' Потвърждаване на промените по блоковете.
            tr.Commit()
        End Using
        ' Маркиране в чертежа на всички блокове, свързани с токовия кръг.
        ed.SetImpliedSelection(кръг.Блокове.Select(Function(b) b.ObjectId).ToArray())
        ' Извеждане на крайния резултат:
        ' Въведеният номер на токовия кръг и броят на успешно обновените блокове.
        ed.WriteMessage(vbLf & $"Готово! Обновен атрибут 'КРЪГ' = '{новКръг}' на {updatedCount} от {кръг.Блокове.Count} блока.")
    End Sub
    ' --------------------------------------------------------------------------
    ' Помощни методи за геометрия, блокове и атрибути
    ' --------------------------------------------------------------------------
    ''' <summary>
    ''' Преброява уникалните геометрични обекти от тип Polyline, Arc и Spline,
    ''' които участват в сегментите на зададен токов кръг.
    ''' 
    ''' При преброяването:
    ''' - Polyline се отчита само ако не представлява Donut.
    ''' - Arc се отчита като дъга.
    ''' - Spline се отчита като сплайн.
    ''' 
    ''' За да не се допусне многократно преброяване на един и същ AutoCAD обект,
    ''' предварително се създава HashSet от неговите ObjectId стойности.
    ''' 
    ''' Всички обекти се отварят само за четене в рамките на подадената
    ''' AutoCAD Transaction.
    ''' Резултатите се връщат чрез параметрите polylineCount, arcCount
    ''' и splineCount.
    ''' </summary>
    ''' <param name="tr">
    ''' Активната AutoCAD Transaction, чрез която се осъществява достъп
    ''' до обектите в чертежа.
    ''' Транзакцията трябва да бъде създадена и управлявана от извикващия метод.
    ''' </param>
    ''' <param name="кръг">
    ''' Обект от тип Токов_кръг, съдържащ колекцията Сегменти.
    ''' Всеки сегмент съдържа ObjectId на съответния геометричен обект
    ''' в AutoCAD чертежа.
    ''' </param>
    ''' <param name="polylineCount">
    ''' Изходен параметър. Връща броя на уникалните Polyline обекти,
    ''' които не са разпознати като Donut.
    ''' </param>
    ''' <param name="arcCount">
    ''' Изходен параметър. Връща броя на уникалните Arc обекти
    ''' в сегментите на токовия кръг.
    ''' </param>
    ''' <param name="splineCount">
    ''' Изходен параметър. Връща броя на уникалните Spline обекти
    ''' в сегментите на токовия кръг.
    ''' </param>
    Private Sub CountSpecialCurvesInCircle(tr As Transaction, кръг As Токов_кръг,
                                       ByRef polylineCount As Integer,
                                       ByRef arcCount As Integer,
                                       ByRef splineCount As Integer)

        ' ----------------------------------------------------------------------
        ' Инициализиране на резултатите.
        ' Преди започване на преброяването всички броячи се нулират,
        ' за да не се натрупват стойности от предишно извикване на процедурата.
        ' ----------------------------------------------------------------------
        polylineCount = 0
        arcCount = 0
        splineCount = 0
        ' ----------------------------------------------------------------------
        ' Проверка за валиден входен обект.
        ' Ако токовият кръг не е зададен (Nothing) или няма нито един сегмент,
        ' няма геометрични обекти за обработване и процедурата приключва.
        ' Проверява се както валидността на самия обект, така и наличието
        ' на елементи в неговата колекция Сегменти.
        ' ----------------------------------------------------------------------
        If кръг Is Nothing OrElse кръг.Сегменти.Count = 0 Then Return
        ' ----------------------------------------------------------------------
        ' Създаване на колекция от уникални ObjectId стойности.
        '
        ' Сегментите на токовия кръг могат да съдържат повторения на един
        ' и същ AutoCAD обект. HashSet премахва тези повторения автоматично,
        ' като запазва само една стойност за всеки уникален ObjectId.
        '
        ' Select(Function(s) s.ObjectId) извлича ObjectId от всеки сегмент.
        ' Така последващото преброяване се извършва по уникални обекти,
        ' а не по броя на записите в колекцията Сегменти.
        ' ----------------------------------------------------------------------
        Dim uniqueIds As New HashSet(Of ObjectId)(кръг.Сегменти.Select(Function(s) s.ObjectId))

        ' ----------------------------------------------------------------------
        ' Последователно обработване на всички уникални AutoCAD обекти.
        ' ----------------------------------------------------------------------
        For Each id In uniqueIds
            ' ------------------------------------------------------------------
            ' Извличане на AutoCAD обекта от базата данни на чертежа.
            '
            ' GetObject получава обекта по неговия ObjectId в рамките
            ' на активната транзакция.
            '
            ' OpenMode.ForRead указва, че обектът се отваря само за четене.
            ' TryCast преобразува получения DBObject към Entity.
            ' Ако обектът не може да бъде преобразуван към Entity,
            ' резултатът ще бъде Nothing.
            ' ------------------------------------------------------------------
            Dim ent As Entity = TryCast(tr.GetObject(id, OpenMode.ForRead), Entity)

            ' Ако обектът не е валиден Entity, той се пропуска и се преминава
            ' към следващия ObjectId в колекцията.
            If ent Is Nothing Then Continue For
            ' ------------------------------------------------------------------
            ' Определяне на конкретния тип геометричен обект.
            ' TypeOf проверява реалния тип на обекта, а не само типа на
            ' променливата Entity, чрез която той е достъпен.
            ' ------------------------------------------------------------------
            If TypeOf ent Is Polyline Then

                ' Преобразуване на Entity към Polyline.
                ' Това позволява използването на специфичните свойства
                ' и методи на полилинията, включително проверката IsDonut.
                Dim pl As Polyline = DirectCast(ent, Polyline)

                ' Проверка дали полилинията представлява Donut.
                ' Ако не е Donut, тя се включва в общия брой полилинии.
                ' Donut обектите умишлено не се отчитат в polylineCount.
                If Not IsDonut(pl) Then polylineCount += 1

            ElseIf TypeOf ent Is Arc Then
                ' Обектът е AutoCAD Arc.
                ' Увеличава се броячът на дъгите с една единица.
                arcCount += 1
            ElseIf TypeOf ent Is Spline Then

                ' Обектът е AutoCAD Spline.
                ' Увеличава се броячът на сплайновете с една единица.
                splineCount += 1
            End If
        Next
    End Sub
    ''' <summary>
    ''' Изгражда геометричната структура на токов кръг
    ''' въз основа на вече извлечени геометрични сегменти и възли на разклонение.
    ''' 
    ''' Началният сегмент се определя чрез ObjectId на избрания от потребителя
    ''' AutoCAD обект и точката, в която той е посочен.
    ''' 
    ''' Последователност на изпълнение:
    ''' 1. Филтрира геометричните сегменти по ObjectId на избрания обект.
    ''' 2. Подрежда намерените сегменти според разстоянието им до избраната точка.
    ''' 3. Определя най-близкия сегмент като начален.
    ''' 4. Проверява дали е намерен подходящ начален сегмент.
    ''' 5. Създава нов обект Токов_кръг.
    ''' 6. Задава типа кабел въз основа на слоя на началния сегмент.
    ''' 7. Извиква TraverseTree за обхождане на свързаната геометрия
    '''    и изграждане на структурата на токовия кръг.
    ''' 
    ''' При липса на подходящ начален сегмент извежда съобщение
    ''' в командния прозорец и връща Nothing.
    ''' 
    ''' <param name="allSegments">
    ''' Списък с предварително извлечените геометрични сегменти от чертежа.
    ''' </param>
    ''' <param name="allDonuts">
    ''' Списък с предварително извлечените възли на разклонение (Donut).
    ''' </param>
    ''' <param name="pickedObjId">
    ''' ObjectId на избрания от потребителя AutoCAD обект.
    ''' </param>
    ''' <param name="pickedPt">
    ''' Точка от чертежа, в която потребителят е избрал обекта.
    ''' Използва се за определяне на най-близкия сегмент.
    ''' </param>
    ''' <param name="ed">
    ''' AutoCAD Editor, използван за извеждане на съобщения към потребителя.
    ''' </param>
    ''' <returns>
    ''' Изграден обект Токов_кръг при успешно определяне на началния сегмент
    ''' или Nothing, ако такъв не е намерен.
    ''' </returns>
    Private Function BuildCircleGeometryFromExisting(allSegments As List(Of СегментТрасе),
                                                     allDonuts As List(Of ВъзелРазклонение),
                                                     pickedObjId As ObjectId,
                                                     pickedPt As Point3d,
                                                     ed As Editor) As Токов_кръг

        ' Определяне на началния сегмент от избрания AutoCAD обект.
        ' Ако един ObjectId е представен чрез няколко сегмента,
        ' те се подреждат според разстоянието си до точката на избиране.
        ' Избира се сегментът с най-малко разстояние.
        Dim startSeg As СегментТрасе = allSegments _
                                       .Where(Function(s) s.ObjectId = pickedObjId) _
                                       .OrderBy(Function(s) s.DistanceToPoint(pickedPt)) _
                                       .FirstOrDefault()

        ' Проверка дали избраният обект е намерен сред извлечените
        ' геометрични сегменти от слоевете EL_*.
        If startSeg Is Nothing Then
            ed.WriteMessage(vbLf & "Избраният обект не е в слой EL_*.")
            Return Nothing
        End If

        ' Създаване на нов обект, който ще съдържа структурата
        ' на установения токов кръг.
        Dim кръг As New Токов_кръг()

        ' Определяне на типа кабел въз основа на слоя
        ' на избрания начален геометричен сегмент.
        кръг.ТипКабел = startSeg.LayerName

        ' Обхождане на свързаните геометрични сегменти и възли
        ' и попълване на структурата на токовия кръг.
        TraverseTree(startSeg, allSegments, allDonuts, кръг)

        ' Връщане на изградената структура на токовия кръг.
        Return кръг
    End Function

    ''' <summary>
    ''' Извлича геометричните обекти от ModelSpace на активния AutoCAD чертеж
    ''' и ги разделя в две колекции:
    ''' - геометрични сегменти на трасето;
    ''' - възли на разклонение (Donut).
    ''' 
    ''' Извличането се извършва в рамките на подадената транзакция.
    ''' Обработват се следните геометрични обекти от слоеве EL_*:
    ''' - Line – записва се като един геометричен сегмент;
    ''' - Arc – записва се като един геометричен сегмент с CurveEnt;
    ''' - Spline – записва се като един геометричен сегмент с CurveEnt;
    ''' - Polyline – разделя се на отделни линейни и дъгови сегменти.
    ''' 
    ''' Затворените и отворените полилинии се обработват според броя
    ''' на техните върхове и състоянието им Closed.
    ''' Линейните сегменти се записват чрез начална и крайна точка,
    ''' а дъговите сегменти допълнително получават геометричен обект Arc
    ''' в свойството CurveEnt.
    ''' 
    ''' Полилиниите, разпознати като Donut чрез IsDonut, се добавят
    ''' в отделната колекция donuts и не се обработват като кабелно трасе.
    ''' За всеки такъв обект се определят центърът и външният радиус.
    ''' 
    ''' <param name="db">
    ''' Базата данни на AutoCAD чертежа, от която се извлича геометрията.
    ''' </param>
    ''' <param name="tr">
    ''' Активната транзакция, използвана за достъп до обектите в ModelSpace.
    ''' </param>
    ''' <param name="segments">
    ''' Колекция, в която се добавят разпознатите геометрични сегменти
    ''' от трасето.
    ''' </param>
    ''' <param name="donuts">
    ''' Колекция, в която се добавят разпознатите възли на разклонение.
    ''' </param>
    ''' </summary>
    Public Sub ExtractGeometryFromModelSpace(db As Database, tr As Transaction,
                                              ByRef segments As List(Of СегментТрасе),
                                              ByRef donuts As List(Of ВъзелРазклонение))

        ' Получаване на BlockTable от базата данни чрез текущата транзакция.
        ' Отваря се в режим Read, тъй като методът само извлича информация.
        Dim bt As BlockTable = DirectCast(tr.GetObject(db.BlockTableId, OpenMode.ForRead), BlockTable)

        ' Получаване на записа за ModelSpace от BlockTable.
        ' Отваря се в режим Read за обхождане на съдържащите се обекти.
        Dim ms As BlockTableRecord = DirectCast(tr.GetObject(bt(BlockTableRecord.ModelSpace), OpenMode.ForRead), BlockTableRecord)

        ' Обхождане на всички обекти, съдържащи се в ModelSpace.
        For Each id As ObjectId In ms

            ' Отваряне на обекта чрез транзакцията и опит за преобразуване
            ' към базовия AutoCAD тип Entity.
            Dim ent As Entity = TryCast(tr.GetObject(id, OpenMode.ForRead), Entity)

            ' Пропускане на обекти, които не могат да бъдат представени като Entity.
            If ent Is Nothing Then Continue For

            ' --------------------------------------------------------------
            ' РАЗПОЗНАВАНЕ НА DONUT ВЪЗЛИ
            ' --------------------------------------------------------------

            ' Първоначална проверка дали обектът е Polyline.
            ' Donut възлите се разпознават сред полилиниите чрез IsDonut.
            If TypeOf ent Is Polyline Then
                Dim pl As Polyline = DirectCast(ent, Polyline)

                If IsDonut(pl) Then

                    ' Получаване на геометричните граници на полилинията.
                    ' От тях се определят центърът и външният радиус.
                    Dim ext As Extents3d = pl.GeometricExtents

                    ' Изчисляване на централната точка по X и Y.
                    ' Z координатата се задава на нула.
                    Dim center As New Point3d((ext.MinPoint.X + ext.MaxPoint.X) / 2.0,
                                          (ext.MinPoint.Y + ext.MaxPoint.Y) / 2.0, 0)

                    ' Определяне на външния радиус въз основа на ширината
                    ' на геометричните граници по оста X.
                    Dim radius As Double = (ext.MaxPoint.X - ext.MinPoint.X) / 2.0

                    ' Създаване на нов възел на разклонение и записване
                    ' на неговия ObjectId, център и външен радиус.
                    donuts.Add(New ВъзелРазклонение With {
                    .ObjectId = pl.ObjectId,
                    .Center = center,
                    .OuterRadius = radius
                })

                    ' Разпознатият Donut е добавен в отделната колекция.
                    ' Пропуска се последващата обработка като кабелна геометрия.
                    Continue For
                End If
            End If

            ' --------------------------------------------------------------
            ' ИЗВЛИЧАНЕ НА ГЕОМЕТРИЯ ОТ СЛОЕВЕ EL_*
            ' --------------------------------------------------------------

            ' Продължават да се обработват само обекти,
            ' чието име на слой започва с EL_.
            ' Сравнението не прави разлика между главни и малки букви.
            If ent.Layer.StartsWith("EL_", StringComparison.OrdinalIgnoreCase) Then

                ' ----------------------------------------------------------
                ' ОБИКНОВЕНА ЛИНИЯ (LINE)
                ' ----------------------------------------------------------

                If TypeOf ent Is Line Then

                    ' Преобразуване на Entity към Line.
                    Dim ln As Line = DirectCast(ent, Line)

                    ' Добавяне на линията като един геометричен сегмент.
                    ' Записват се идентификаторът, индексът, началната
                    ' и крайната точка и името на слоя.
                    segments.Add(New СегментТрасе With {
                    .ObjectId = ln.ObjectId,
                    .SegmentIndex = 0,
                    .StartPoint = ln.StartPoint,
                    .EndPoint = ln.EndPoint,
                    .LayerName = ln.Layer
                })

                    ' ----------------------------------------------------------
                    ' ДЪГА (ARC)
                    ' ----------------------------------------------------------

                ElseIf TypeOf ent Is Arc Then

                    ' Преобразуване на Entity към Arc.
                    Dim ac As Arc = DirectCast(ent, Arc)

                    ' Добавяне на дъгата като един геометричен сегмент.
                    ' Освен крайните точки се запазва и реалният геометричен
                    ' обект в CurveEnt за последващи геометрични изчисления.
                    segments.Add(New СегментТрасе With {
                    .ObjectId = ac.ObjectId,
                    .SegmentIndex = 0,
                    .StartPoint = ac.StartPoint,
                    .EndPoint = ac.EndPoint,
                    .LayerName = ac.Layer,
                    .CurveEnt = ac
                })

                    ' ----------------------------------------------------------
                    ' СПЛАЙН (SPLINE)
                    ' ----------------------------------------------------------

                ElseIf TypeOf ent Is Spline Then

                    ' Преобразуване на Entity към Spline.
                    Dim sp As Spline = DirectCast(ent, Spline)

                    ' Добавяне на сплайна като един геометричен сегмент.
                    ' Оригиналният геометричен обект се записва в CurveEnt.
                    segments.Add(New СегментТрасе With {
                    .ObjectId = sp.ObjectId,
                    .SegmentIndex = 0,
                    .StartPoint = sp.StartPoint,
                    .EndPoint = sp.EndPoint,
                    .LayerName = sp.Layer,
                    .CurveEnt = sp
                })

                    ' ----------------------------------------------------------
                    ' ПОЛИЛИНИЯ (POLYLINE)
                    ' ----------------------------------------------------------

                ElseIf TypeOf ent Is Polyline Then

                    ' Преобразуване на Entity към Polyline.
                    Dim pl As Polyline = DirectCast(ent, Polyline)

                    ' Определяне на броя сегменти в полилинията.
                    ' При затворена полилиния се включва и последният сегмент,
                    ' който свързва последния връх с първия.
                    ' При отворена полилиния се обработват само сегментите
                    ' между последователните върхове.
                    Dim numSegs As Integer = If(pl.Closed, pl.NumberOfVertices, pl.NumberOfVertices - 1)

                    ' Обхождане на отделните сегменти на полилинията.
                    For i As Integer = 0 To numSegs - 1

                        ' --------------------------------------------------
                        ' ЛИНЕЕН СЕГМЕНТ НА ПОЛИЛИНИЯ
                        ' --------------------------------------------------

                        If pl.GetSegmentType(i) = SegmentType.Line Then

                            ' Получаване на двумерната геометрия на линейния сегмент.
                            Dim seg2d As LineSegment2d = pl.GetLineSegment2dAt(i)

                            ' Добавяне на сегмента в общата колекция.
                            ' Координатата Z на началната и крайната точка
                            ' се задава на нула.
                            ' SegmentIndex запазва поредния индекс в полилинията.
                            segments.Add(New СегментТрасе With {
                            .ObjectId = pl.ObjectId,
                            .SegmentIndex = i,
                            .StartPoint = New Point3d(seg2d.StartPoint.X, seg2d.StartPoint.Y, 0),
                            .EndPoint = New Point3d(seg2d.EndPoint.X, seg2d.EndPoint.Y, 0),
                            .LayerName = pl.Layer
                        })

                            ' --------------------------------------------------
                            ' ДЪГОВ СЕГМЕНТ НА ПОЛИЛИНИЯ
                            ' --------------------------------------------------

                        ElseIf pl.GetSegmentType(i) = SegmentType.Arc Then

                            ' Получаване на двумерната геометрия на дъговия сегмент.
                            Dim arc2d As CircularArc2d = pl.GetArcSegment2dAt(i)

                            ' Създаване на отделен AutoCAD Arc обект
                            ' въз основа на центъра, радиуса и ъглите
                            ' на съответния дъгов сегмент.
                            Dim subArc As New Arc(New Point3d(arc2d.Center.X, arc2d.Center.Y, 0),
                                              arc2d.Radius,
                                              arc2d.StartAngle,
                                              arc2d.EndAngle)

                            ' Добавяне на дъговия сегмент в общата колекция.
                            ' Запазват се идентификаторът на оригиналната полилиния,
                            ' индексът на сегмента, крайните точки, слоят
                            ' и създаденият геометричен обект Arc.
                            segments.Add(New СегментТрасе With {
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
            End If
        Next
    End Sub
    ''' <summary>
    ''' Извлича разпознатите блокови препратки от ModelSpace на чертежа.
    ''' За всеки блок извлича ефективното му име, стойностите на атрибутите
    ''' „КРЪГ“ и „ТАБЛО“, както и стойностите на динамичните свойства
    ''' „Distance“ и „Visibility“.
    ''' Блоковете, които отговарят на условията на IsTargetBlock,
    ''' се добавят към подадения списък blocks като обекти от тип РазпознатБлок.
    ''' </summary>
    ''' <param name="db">Базата данни на текущия чертеж.</param>
    ''' <param name="tr">Транзакцията, чрез която се четат обектите от чертежа.</param>
    ''' <param name="blocks">Списък, в който се добавят разпознатите блокове.</param>
    Private Sub ExtractBlocksFromModelSpace(db As Database, tr As Transaction,
                                            ByRef blocks As List(Of РазпознатБлок))

        ' Получаване на BlockTable и отваряне в режим за четене.
        Dim bt As BlockTable = DirectCast(tr.GetObject(db.BlockTableId, OpenMode.ForRead), BlockTable)

        ' Получаване на записа ModelSpace от BlockTable и отваряне за четене.
        Dim ms As BlockTableRecord = DirectCast(tr.GetObject(bt(BlockTableRecord.ModelSpace), OpenMode.ForRead), BlockTableRecord)

        ' Обхождане на всички обекти, съдържащи се в ModelSpace.
        For Each id As ObjectId In ms

            ' Опит за преобразуване на текущия обект в BlockReference.
            ' Ако обектът не е блокова препратка, преминава към следващия.
            Dim br As BlockReference = TryCast(tr.GetObject(id, OpenMode.ForRead), BlockReference)
            If br Is Nothing Then Continue For

            ' Извличане на ефективното име на блоковата препратка.
            Dim effName As String = GetEffectiveBlockName(br, tr)

            ' Извличане на стойностите на атрибутите „КРЪГ“ и „ТАБЛО“.
            Dim кругатр As String = GetAttributeValue(br, tr, "КРЪГ")
            Dim таблоАтр As String = GetAttributeValue(br, tr, "ТАБЛО")

            ' Извличане на динамичното свойство „Distance“ като числова стойност.
            ' Nullable типът позволява стойността да бъде и Nothing.
            Dim distVal As Double? = GetDynamicPropertyDouble(br, "Distance")

            ' Извличане на динамичното свойство „Visibility“ като текстова стойност.
            Dim visVal As String = GetDynamicPropertyString(br, "Visibility")

            ' Проверка дали блокът отговаря на критериите за целеви блок.
            If IsTargetBlock(effName, кругатр, таблоАтр) Then

                ' Създаване на обект РазпознатБлок със събраните данни
                ' и добавянето му към подадения списък.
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
    ''' <summary>
    ''' Свързва разпознатите блокове с подадения токов кръг според
    ''' разстоянието им до сегментите на трасето и разклоненията в кръга.
    ''' Проверява също дали блокът не се намира по-близо до сегмент,
    ''' принадлежащ към друг токов кръг.
    ''' При изпълнение на условията за включване задава разстоянието
    ''' на блока до трасето и добавя блока към колекцията Блокове на кръга.
    ''' </summary>
    ''' <param name="allBlocks">Списък с всички разпознати блокове от ModelSpace.</param>
    ''' <param name="allSegments">Списък с всички сегменти на трасетата в чертежа.</param>
    ''' <param name="кръг">Токовият кръг, към който се проверява и добавя принадлежността на блоковете.</param>
    Private Sub AttachBlocksToTree(allBlocks As List(Of РазпознатБлок),
                                   allSegments As List(Of СегментТрасе),
                                   ByRef кръг As Токов_кръг)

        ' Ако токовият кръг няма сегменти, няма геометрия на трасе,
        ' спрямо която да бъдат проверявани блоковете.
        If кръг.Сегменти.Count = 0 Then Return

        ' Създаване на множество с ключовете на сегментите,
        ' които вече принадлежат към разглеждания токов кръг.
        ' То се използва за изключването им при проверката за други трасета.
        Dim visitedKeys As New HashSet(Of String)(кръг.Сегменти.Select(Function(s) s.Key))

        ' Последователна проверка на всички разпознати блокове.
        For Each blk In allBlocks

            ' Начална стойност за минималното разстояние от блока до трасето.
            Dim distToTree As Double = Double.MaxValue

            ' Проверка на разстоянието от блока до всеки сегмент на текущия кръг.
            ' Запазва се най-малката намерена стойност.
            For Each seg In кръг.Сегменти
                Dim dSeg As Double = seg.DistanceToPoint(blk.Position)
                If dSeg < distToTree Then distToTree = dSeg
            Next

            ' Проверка на разстоянието от блока до всяко разклонение на кръга.
            For Each don In кръг.Разклонения

                ' Преобразуване на позицията на блока и центъра на разклонението
                ' в двумерни точки, така че разстоянието да се изчисли в XY равнината.
                Dim pBlk2d As New Point2d(blk.Position.X, blk.Position.Y)
                Dim pDon2d As New Point2d(don.Center.X, don.Center.Y)

                ' Изчисляване на разстоянието от блока до външната граница
                ' на разклонението. Ако блокът попада в рамките на радиуса,
                ' резултатът се ограничава до нула.
                Dim dDon As Double = Math.Max(0.0, pBlk2d.GetDistanceTo(pDon2d) - don.OuterRadius)

                ' Актуализиране на минималното разстояние до текущия кръг,
                ' ако разстоянието до разклонението е по-малко.
                If dDon < distToTree Then distToTree = dDon
            Next

            ' Задаване на стандартното допустимо разстояние за търсене на блок.
            Dim allowedDist As Double = DEFAULT_BLOCK_SEARCH_DIST

            ' Ако блокът има зададена стойност на динамичното свойство Distance,
            ' допустимото разстояние се определя като по-голямата стойност между
            ' стандартното разстояние и Distance, увеличено с допълнителен буфер.
            If blk.DistanceParam.HasValue Then
                allowedDist = Math.Max(DEFAULT_BLOCK_SEARCH_DIST, blk.DistanceParam.Value + EXTRA_DISTANCE_BUFFER)
            End If

            ' Ако блокът е извън допустимото разстояние от текущия кръг,
            ' той не се добавя към него и се преминава към следващия блок.
            If distToTree > allowedDist Then Continue For

            ' Начална стойност за минималното разстояние от блока
            ' до сегментите, които не принадлежат към текущия кръг.
            Dim distToOtherCircle As Double = Double.MaxValue

            ' Проверка на всички сегменти в чертежа, с изключение на тези,
            ' чиито ключове присъстват в visitedKeys.
            For Each otherSeg In allSegments
                If visitedKeys.Contains(otherSeg.Key) Then Continue For

                ' Изчисляване на разстоянието от блока до текущия чужд сегмент.
                Dim dOther As Double = otherSeg.DistanceToPoint(blk.Position)

                ' Запазване на най-малкото разстояние до сегмент от друг кръг.
                If dOther < distToOtherCircle Then distToOtherCircle = dOther
            Next

            ' Ако блокът е по-близо до сегмент от друг кръг с повече от
            ' зададения допуск OTHER_CIRCLE_MARGIN спрямо текущото трасе,
            ' той не се свързва с разглеждания токов кръг.
            If distToOtherCircle + OTHER_CIRCLE_MARGIN < distToTree Then
                Continue For
            End If

            ' Записване на изчисленото минимално разстояние от блока до трасето.
            blk.ДистанцияДоТрасе = distToTree

            ' Добавяне на блока към колекцията с блокове на текущия токов кръг.
            кръг.Блокове.Add(blk)
        Next
    End Sub
    ''' <summary>
    ''' Променя стойността на атрибут на блокова референция (BlockReference),
    ''' като идентифицира атрибута по неговия TAG.
    ''' 
    ''' Методът търси атрибут с име, съвпадащо с подадения tagName,
    ''' без да прави разлика между главни и малки букви.
    ''' При намиране на съответния атрибут отваря обекта за редактиране
    ''' и задава новата текстова стойност.
    ''' 
    ''' Ако блоковата референция не съществува, няма колекция от атрибути
    ''' или не бъде намерен атрибут със съответния TAG, методът връща False.
    ''' </summary>
    ''' <param name="tr">
    ''' Активната AutoCAD транзакция, чрез която се осъществява достъп
    ''' до блоковата референция и нейните атрибути.
    ''' </param>
    ''' <param name="blockId">
    ''' ObjectId на блоковата референция, чийто атрибут трябва да бъде променен.
    ''' </param>
    ''' <param name="tagName">
    ''' Името (TAG) на атрибута, чиято стойност трябва да бъде променена.
    ''' Сравнението се извършва без значение от регистъра на символите.
    ''' </param>
    ''' <param name="newValue">
    ''' Новата текстова стойност, която трябва да бъде зададена на атрибута.
    ''' </param>
    ''' <returns>
    ''' True – ако е намерен съответният атрибут и неговата стойност е променена.
    ''' False – ако блоковата референция или атрибутът не са достъпни
    ''' или не е намерен атрибут с подадения TAG.
    ''' </returns>
    Private Function SetBlockAttributeValue(tr As Transaction, blockId As ObjectId,
                                        tagName As String, newValue As String) As Boolean

        ' Получава блоковата референция от активната транзакция.
        ' Обектът първоначално се отваря само за четене.
        Dim br As BlockReference = TryCast(tr.GetObject(blockId, OpenMode.ForRead), BlockReference)

        ' Проверява дали полученият обект действително е BlockReference
        ' и дали съдържа колекция от атрибути.
        ' При липса на някое от тези условия няма възможност за промяна.
        If br Is Nothing OrElse br.AttributeCollection Is Nothing Then Return False

        ' Обхожда всички атрибути, асоциирани с блоковата референция.
        For Each attId As ObjectId In br.AttributeCollection

            ' Получава текущия атрибут от транзакцията.
            ' Атрибутът също първоначално се отваря само за четене.
            Dim attRef As AttributeReference = TryCast(tr.GetObject(attId, OpenMode.ForRead), AttributeReference)

            ' Ако обектът не е AttributeReference, преминава към следващия
            ' елемент от колекцията.
            If attRef Is Nothing Then Continue For

            ' Сравнява TAG на текущия атрибут с търсеното име.
            ' Trim() премахва водещите и крайните интервали от TAG.
            ' OrdinalIgnoreCase осигурява сравнение без значение
            ' от главните и малките букви.
            If String.Equals(attRef.Tag.Trim(), tagName, StringComparison.OrdinalIgnoreCase) Then

                ' Превключва режима на достъп на атрибута от четене към запис,
                ' за да може неговата текстова стойност да бъде променена.
                attRef.UpgradeOpen()

                ' Задава новата текстова стойност на намерения атрибут.
                attRef.TextString = newValue

                ' Прекратява търсенето и връща True,
                ' тъй като съответният атрибут е намерен и обработен.
                Return True
            End If
        Next

        ' Ако обхождането приключи без намиране на съответстващ TAG,
        ' връща False.
        Return False
    End Function
    ''' <summary>
    ''' Проверява дали подадената полилиния представлява затворена окръжност,
    ''' съставена от две дъги, всяка от които представлява полуокръжност.
    ''' 
    ''' Проверката се основава на затвореното състояние на полилинията,
    ''' броя на върховете и стойностите на Bulge за двата сегмента.
    ''' За да бъде разпозната като окръжност, абсолютната стойност
    ''' на Bulge за всеки сегмент трябва да бъде приблизително равна на 1.0,
    ''' с допустимо отклонение 0.01.
    ''' </summary>
    ''' <param name="pl">
    ''' Полилинията (Polyline), която трябва да бъде проверена.
    ''' </param>
    ''' <returns>
    ''' True – ако полилинията е затворена, има точно два върха
    ''' и двата сегмента имат абсолютна стойност на Bulge,
    ''' приблизително равна на 1.0.
    ''' False – ако някое от условията не е изпълнено.
    ''' </returns>
    Private Function IsDonut(pl As Polyline) As Boolean

        ' Проверява двете основни геометрични условия:
        ' 1. Полилинията трябва да бъде затворена.
        ' 2. Трябва да съдържа точно два върха.
        ' Ако някое от условията не е изпълнено, проверката приключва.
        If Not pl.Closed OrElse pl.NumberOfVertices <> 2 Then Return False

        ' Извлича абсолютната стойност на Bulge за първия сегмент.
        ' Bulge определя кривината на дъговия сегмент.
        ' Абсолютната стойност премахва влиянието на посоката на дъгата.
        Dim b0 As Double = Math.Abs(pl.GetBulgeAt(0))

        ' Извлича абсолютната стойност на Bulge за втория сегмент.
        Dim b1 As Double = Math.Abs(pl.GetBulgeAt(1))

        ' Проверява дали и двата сегмента представляват полуокръжности.
        ' При Bulge = 1.0 се получава дъга с централен ъгъл 180 градуса.
        ' Допустимото отклонение от 0.01 позволява малка числова разлика.
        ' Връща True само ако и двете условия са изпълнени едновременно.
        Return (Math.Abs(b0 - 1.0) < 0.01 AndAlso Math.Abs(b1 - 1.0) < 0.01)
    End Function


    ''' <summary>
    ''' Определя ефективното име на блокова референция (BlockReference).
    ''' 
    ''' При динамичен блок използва името на оригиналния блок,
    ''' към който е свързана динамичната блокова референция,
    ''' чрез свойството DynamicBlockTableRecord.
    ''' При обикновен блок връща името директно от BlockReference.
    ''' </summary>
    ''' <param name="br">
    ''' Блоковата референция, чието ефективно име трябва да бъде получено.
    ''' </param>
    ''' <param name="tr">
    ''' Активната AutoCAD транзакция, използвана за достъп
    ''' до BlockTableRecord на динамичния блок.
    ''' </param>
    ''' <returns>
    ''' Името на оригиналния блок при динамична блокова референция
    ''' или името на блоковата референция при обикновен блок.
    ''' </returns>
    Private Function GetEffectiveBlockName(br As BlockReference, tr As Transaction) As String

        ' Проверява дали блоковата референция представлява динамичен блок.
        If br.IsDynamicBlock Then

            ' При динамичен блок получава BlockTableRecord,
            ' който идентифицира оригиналното определение на блока.
            ' Обектът се отваря само за четене чрез активната транзакция.
            Dim btr As BlockTableRecord = DirectCast(tr.GetObject(br.DynamicBlockTableRecord, OpenMode.ForRead), BlockTableRecord)

            ' Връща името на оригиналното определение на динамичния блок,
            ' а не името на анонимното блоково определение,
            ' което може да бъде създадено от AutoCAD за конкретната му конфигурация.
            Return btr.Name
        End If

        ' Ако блокът не е динамичен, връща директно неговото име.
        Return br.Name
    End Function


    ''' <summary>
    ''' Извлича текстовата стойност на атрибут от блокова референция
    ''' по зададено име на TAG.
    ''' 
    ''' Методът обхожда колекцията от атрибути на блока и търси
    ''' атрибут, чието име съвпада с подадения tagName.
    ''' Сравнението не прави разлика между главни и малки букви.
    ''' При намиране връща текстовата стойност на атрибута,
    ''' като премахва водещите и крайните интервали.
    ''' </summary>
    ''' <param name="br">
    ''' Блоковата референция, от която трябва да бъде извлечена стойността.
    ''' </param>
    ''' <param name="tr">
    ''' Активната AutoCAD транзакция, използвана за достъп
    ''' до обектите AttributeReference.
    ''' </param>
    ''' <param name="tagName">
    ''' Името (TAG) на търсения атрибут.
    ''' Сравнението се извършва без значение от регистъра на символите.
    ''' </param>
    ''' <returns>
    ''' Текстовата стойност на намерения атрибут след премахване
    ''' на водещите и крайните интервали.
    ''' Nothing – ако блокът няма колекция от атрибути
    ''' или не бъде намерен атрибут със съответния TAG.
    ''' </returns>
    Private Function GetAttributeValue(br As BlockReference, tr As Transaction, tagName As String) As String

        ' Проверява дали блоковата референция разполага с колекция от атрибути.
        ' Ако няма такава колекция, няма стойност, която да бъде извлечена.
        If br.AttributeCollection Is Nothing Then Return Nothing

        ' Обхожда всички атрибути, асоциирани с блоковата референция.
        For Each attId As ObjectId In br.AttributeCollection

            ' Получава текущия атрибут от активната транзакция.
            ' Отваря обекта само за четене, тъй като методът извлича информация,
            ' без да променя съдържанието на атрибута.
            Dim attRef As AttributeReference = TryCast(tr.GetObject(attId, OpenMode.ForRead), AttributeReference)

            ' Ако текущият обект не е AttributeReference,
            ' преминава към следващия елемент от колекцията.
            If attRef Is Nothing Then Continue For

            ' Сравнява TAG на текущия атрибут с търсеното име.
            ' Trim() премахва водещите и крайните интервали от TAG.
            ' OrdinalIgnoreCase осигурява сравнение без значение
            ' от главните и малките букви.
            If String.Equals(attRef.Tag.Trim(), tagName, StringComparison.OrdinalIgnoreCase) Then

                ' При намерено съвпадение връща текстовата стойност на атрибута.
                ' Trim() премахва водещите и крайните интервали от стойността.
                Return attRef.TextString.Trim()
            End If
        Next

        ' Ако обхождането приключи без намиране на съответстващ TAG,
        ' връща Nothing, което указва липса на намерена стойност.
        Return Nothing
    End Function



    ''' <summary>
    ''' Извлича числова стойност от динамично свойство на блокова референция.
    ''' 
    ''' Методът проверява дали блокът е динамичен, след което обхожда
    ''' неговата колекция от динамични свойства и търси свойство
    ''' с име, съвпадащо с подадения propName.
    ''' 
    ''' При намерено свойство се опитва да преобразува неговата стойност
    ''' в Double, като първо използва InvariantCulture, а след това
    ''' стандартните настройки за форматиране на текущата среда.
    ''' 
    ''' Резултатът е Nullable Double, което позволява да се върне
    ''' Nothing при липса на свойство или неуспешно преобразуване.
    ''' </summary>
    ''' <param name="br">
    ''' Блоковата референция, от която трябва да бъде извлечена
    ''' числовата стойност на динамичното свойство.
    ''' </param>
    ''' <param name="propName">
    ''' Името на динамичното свойство, което трябва да бъде намерено.
    ''' Сравнението се извършва без значение от регистъра на символите.
    ''' </param>
    ''' <returns>
    ''' Числовата стойност на намереното свойство като Double,
    ''' ако преобразуването е успешно.
    ''' Nothing – ако блокът не е динамичен, свойството не е намерено,
    ''' няма зададена стойност или тя не може да бъде преобразувана
    ''' в числов тип Double.
    ''' </returns>
    Private Function GetDynamicPropertyDouble(br As BlockReference, propName As String) As Double?

        ' Проверява дали блоковата референция представлява динамичен блок.
        ' Обикновените блокове нямат колекция от динамични свойства,
        ' поради което методът приключва с резултат Nothing.
        If Not br.IsDynamicBlock Then Return Nothing

        ' Обхожда всички динамични свойства на блоковата референция.
        For Each prop As DynamicBlockReferenceProperty In br.DynamicBlockReferencePropertyCollection

            ' Проверява дали името на текущото свойство съвпада
            ' с търсеното propName.
            ' Trim() премахва водещите и крайните интервали от името.
            ' OrdinalIgnoreCase осигурява сравнение без значение
            ' от главните и малките букви.
            ' Допълнително се проверява дали свойството има зададена стойност.
            If String.Equals(prop.PropertyName.Trim(), propName, StringComparison.OrdinalIgnoreCase) AndAlso prop.Value IsNot Nothing Then

                ' Декларира променлива за получената числова стойност.
                Dim val As Double

                ' Опитва преобразуване на стойността в Double.
                ' Първият опит използва InvariantCulture, което осигурява
                ' независимост от регионалните настройки на системата
                ' при разчитане на десетичния разделител.
                ' Ако този опит е неуспешен, се прави втори опит
                ' чрез стандартните настройки на текущата среда.
                If Double.TryParse(prop.Value.ToString(), Globalization.NumberStyles.Any,
                               Globalization.CultureInfo.InvariantCulture, val) OrElse
               Double.TryParse(prop.Value.ToString(), val) Then

                    ' При успешно преобразуване връща получената числова стойност.
                    Return val
                End If
            End If
        Next

        ' Ако свойството не е намерено или стойността му не може
        ' да бъде преобразувана в Double, връща Nothing.
        Return Nothing
    End Function


    ''' <summary>
    ''' Извлича текстова стойност от динамично свойство на блокова референция.
    ''' 
    ''' Методът проверява дали блокът е динамичен, след което обхожда
    ''' колекцията от динамични свойства и търси свойство с име,
    ''' съвпадащо с подадения propName.
    ''' При намиране връща стойността на свойството като текст.
    ''' 
    ''' За разлика от GetDynamicPropertyDouble, тук не се извършва
    ''' преобразуване към числов тип.
    ''' </summary>
    ''' <param name="br">
    ''' Блоковата референция, от която трябва да бъде извлечена
    ''' текстовата стойност на динамичното свойство.
    ''' </param>
    ''' <param name="propName">
    ''' Името на динамичното свойство, което трябва да бъде намерено.
    ''' Сравнението се извършва без значение от регистъра на символите.
    ''' </param>
    ''' <returns>
    ''' Текстовото представяне на стойността на намереното свойство.
    ''' Nothing – ако блокът не е динамичен, свойството не е намерено
    ''' или неговата стойност е Nothing.
    ''' </returns>
    Private Function GetDynamicPropertyString(br As BlockReference, propName As String) As String

        ' Проверява дали блоковата референция представлява динамичен блок.
        ' Ако не е динамичен, няма колекция от динамични свойства,
        ' от която да бъде извлечена търсената стойност.
        If Not br.IsDynamicBlock Then Return Nothing

        ' Обхожда всички динамични свойства на блоковата референция.
        For Each prop As DynamicBlockReferenceProperty In br.DynamicBlockReferencePropertyCollection

            ' Сравнява името на текущото свойство с търсеното propName.
            ' Trim() премахва водещите и крайните интервали от името.
            ' OrdinalIgnoreCase позволява сравнение без значение
            ' от главните и малките букви.
            ' Проверява се също дали свойството има зададена стойност.
            If String.Equals(prop.PropertyName.Trim(), propName, StringComparison.OrdinalIgnoreCase) AndAlso prop.Value IsNot Nothing Then

                ' Връща стойността на намереното динамично свойство
                ' чрез нейното текстово представяне.
                Return prop.Value.ToString()
            End If
        Next

        ' Ако не бъде намерено свойство с търсеното име
        ' или неговата стойност е Nothing, връща Nothing.
        Return Nothing
    End Function


    ''' <summary>
    ''' Определя дали дадена блокова референция отговаря на критериите
    ''' за целеви блок (Target Block).
    ''' 
    ''' Проверката се извършва на два етапа:
    ''' 1. Проверява се дали поне един от атрибутите кръгатр или таблоАтр
    '''    съдържа непразна текстова стойност.
    ''' 2. Ако и двата атрибута са празни, проверява дали ефективното име
    '''    на блока съдържа някое от предварително дефинираните имена
    '''    в KnownBlockNames.
    ''' 
    ''' При сравнението на имената не се прави разлика между главни
    ''' и малки букви.
    ''' </summary>
    ''' <param name="effName">
    ''' Ефективното име на блоковата референция, получено например
    ''' чрез метода GetEffectiveBlockName.
    ''' </param>
    ''' <param name="кръгатр">
    ''' Текстовата стойност на атрибута, съдържащ информация
    ''' за токовия кръг.
    ''' </param>
    ''' <param name="таблоАтр">
    ''' Текстовата стойност на атрибута, съдържащ информация
    ''' за таблото.
    ''' </param>
    ''' <returns>
    ''' True – ако поне един от двата атрибута съдържа текст
    ''' или ефективното име на блока съдържа име от KnownBlockNames.
    ''' False – ако двата атрибута са празни и името на блока
    ''' не съответства на нито едно от предварително зададените имена.
    ''' </returns>
    Private Function IsTargetBlock(effName As String, кругатр As String, таблоАтр As String) As Boolean

        ' Проверява дали поне един от двата подадени атрибута
        ' съдържа непразна текстова стойност.
        ' Ако кръгатр или таблоАтр не са празни, блокът се приема
        ' за целеви независимо от ефективното му име.
        If Not String.IsNullOrEmpty(кругатр) OrElse Not String.IsNullOrEmpty(таблоАтр) Then
            Return True
        End If

        ' Ако двата атрибута са празни, проверява дали е зададено
        ' ефективно име на блока.
        ' При липса на име блокът не може да бъде идентифициран
        ' чрез предварително дефинираните имена.
        If String.IsNullOrEmpty(effName) Then Return False

        ' Проверява дали ефективното име на блока съдържа
        ' поне едно от имената в колекцията KnownBlockNames.
        ' Any() връща True при първото намерено съвпадение.
        ' IndexOf() търси подниз в името на блока,
        ' като StringComparison.OrdinalIgnoreCase осигурява
        ' сравнение без значение от главните и малките букви.
        Return KnownBlockNames.Any(Function(n) effName.IndexOf(n, StringComparison.OrdinalIgnoreCase) >= 0)
    End Function



    ''' <summary>
    ''' Обхожда свързаните сегменти от трасето, започвайки от зададен начален сегмент,
    ''' и определя принадлежността им към конкретен токов кръг.
    ''' 
    ''' Обхождането се реализира чрез опашка (Queue) и алгоритъм за обхождане
    ''' в ширина (Breadth-First Search – BFS).
    ''' 
    ''' Методът установява свързаността между сегментите по два начина:
    ''' 
    ''' 1. Чрез възли на разклонение (donuts):
    '''    Проверява дали текущият сегмент преминава достатъчно близо
    '''    до центъра на даден възел, като отчита външния му радиус
    '''    и допълнителния толеранс TOLERANCE_DONUT_EXTRA.
    '''    При установена близост добавя възела към токовия кръг
    '''    и проверява останалите сегменти за връзка със същия възел.
    ''' 
    ''' 2. Чрез непосредствена близост между краищата на линейни сегменти:
    '''    Проверява сегменти, които принадлежат към един и същ слой (Layer),
    '''    и установява дали техните крайни точки са достатъчно близки
    '''    съгласно TOLERANCE_LINE_END.
    ''' 
    ''' Всеки сегмент и възел се маркира като посетен, за да се избегне
    ''' повторното му добавяне и обработване по време на обхождането.
    ''' 
    ''' В резултат се попълват колекциите със сегменти и разклонения
    ''' на подадения токов кръг.
    ''' </summary>
    ''' <param name="startSeg">
    ''' Началният сегмент на трасето, от който започва обхождането.
    ''' Той се маркира като посетен и се добавя към токовия кръг.
    ''' </param>
    ''' <param name="allSegments">
    ''' Пълният списък със сегментите на трасето, сред които се търсят
    ''' свързаните сегменти, принадлежащи към текущия токов кръг.
    ''' </param>
    ''' <param name="allDonuts">
    ''' Пълният списък с възлите на разклонение, които участват
    ''' в определянето на свързаността между сегментите.
    ''' </param>
    ''' <param name="кръг">
    ''' Токовият кръг, който се изгражда по време на обхождането.
    ''' Предава се ByRef, като се попълват неговите колекции
    ''' Разклонения и Сегменти.
    ''' </param>
    ''' <remarks>
    ''' Методът използва свойствата IsVisited на сегментите и възлите
    ''' като механизъм за проследяване на вече обработените обекти.
    ''' 
    ''' За връзките през възли на разклонение се използва разстоянието
    ''' от сегмента до центъра на възела, съпоставено с външния радиус
    ''' и допълнителния толеранс.
    ''' 
    ''' За непосредствените връзки между сегменти се проверяват
    ''' крайните им точки и принадлежността им към един и същ слой.
    ''' </remarks>
    Public Sub TraverseTree(startSeg As СегментТрасе,
                         allSegments As List(Of СегментТрасе),
                         allDonuts As List(Of ВъзелРазклонение),
                         ByRef кръг As Токов_кръг)

        ' Създава опашка за реализация на обхождането в ширина (BFS).
        ' В нея се поставят сегментите, които предстои да бъдат обработени.
        Dim queue As New Queue(Of СегментТрасе)()

        ' Маркира началния сегмент като посетен,
        ' за да не бъде добавен повторно при последващи проверки.
        startSeg.IsVisited = True

        ' Добавя началния сегмент в опашката за обхождане.
        queue.Enqueue(startSeg)

        ' Включва началния сегмент в колекцията на текущия токов кръг.
        кръг.Сегменти.Add(startSeg)

        ' Продължава обхождането, докато в опашката има необработени сегменти.
        While queue.Count > 0

            ' Извлича следващия сегмент от началото на опашката.
            ' Извлеченият сегмент става текущият сегмент за проверка.
            Dim curr As СегментТрасе = queue.Dequeue()

            ' ============================================================
            ' ПЪРВИ ЕТАП: ПРОВЕРКА ЗА СВЪРЗАНОСТ ЧРЕЗ ВЪЗЛИ НА РАЗКЛОНЕНИЕ
            ' ============================================================

            ' Обхожда всички налични възли на разклонение.
            For Each d In allDonuts

                ' Определя максималното допустимо разстояние
                ' между текущия сегмент и центъра на възела.
                ' Към външния радиус на възела се добавя допълнителен толеранс.
                Dim maxDist As Double = d.OuterRadius + TOLERANCE_DONUT_EXTRA

                ' Проверява дали текущият сегмент преминава достатъчно близо
                ' до центъра на възела на разклонение.
                If curr.DistanceToPoint(d.Center) <= maxDist Then

                    ' Проверява дали възелът все още не е бил посетен.
                    If Not d.IsVisited Then

                        ' Маркира възела като посетен,
                        ' за да не бъде обработван повторно.
                        d.IsVisited = True

                        ' Добавя намерения възел към разклоненията
                        ' на текущия токов кръг.
                        кръг.Разклонения.Add(d)
                    End If

                    ' Обхожда всички сегменти, за да открие останалите
                    ' сегменти, които са свързани със същия възел.
                    For Each nextSeg In allSegments

                        ' Проверява дали сегментът все още не е посетен
                        ' и дали се намира в допустимата близост до центъра
                        ' на текущия възел на разклонение.
                        If Not nextSeg.IsVisited AndAlso nextSeg.DistanceToPoint(d.Center) <= maxDist Then

                            ' Маркира намерения сегмент като посетен,
                            ' за да се предотврати повторното му добавяне.
                            nextSeg.IsVisited = True

                            ' Поставя сегмента в опашката,
                            ' за да бъде обработен на следваща итерация.
                            queue.Enqueue(nextSeg)

                            ' Добавя сегмента към текущия токов кръг.
                            кръг.Сегменти.Add(nextSeg)
                        End If
                    Next
                End If
            Next

            ' ============================================================
            ' ВТОРИ ЕТАП: ПРОВЕРКА ЗА НЕПОСРЕДСТВЕНА ВРЪЗКА МЕЖДУ СЕГМЕНТИ
            ' ============================================================

            ' Обхожда всички сегменти, за да открие непосредствено
            ' свързаните с текущия сегмент линейни участъци.
            For Each nextSeg In allSegments

                ' Пропуска сегментите, които вече са били посетени
                ' и добавени към текущия токов кръг.
                If nextSeg.IsVisited Then Continue For

                ' Проверява дали двата сегмента принадлежат към един и същ слой.
                ' Сравнението не прави разлика между главни и малки букви.
                ' Сегменти от различни слоеве не се приемат за непосредствено
                ' свързани чрез този механизъм.
                If Not nextSeg.LayerName.Equals(curr.LayerName, StringComparison.OrdinalIgnoreCase) Then Continue For

                ' Проверява дали крайните точки на двата сегмента
                ' се намират достатъчно близо една до друга.
                ' Допустимото разстояние се определя от TOLERANCE_LINE_END.
                If AreEndpointsClose(curr, nextSeg, TOLERANCE_LINE_END) Then

                    ' Маркира новооткрития сегмент като посетен.
                    nextSeg.IsVisited = True

                    ' Добавя сегмента в опашката за последваща обработка.
                    queue.Enqueue(nextSeg)

                    ' Включва сегмента в колекцията на текущия токов кръг.
                    кръг.Сегменти.Add(nextSeg)
                End If
            Next
        End While
    End Sub



    ''' <summary>
    ''' Проверява дали два сегмента от трасето имат достатъчно близки крайни точки,
    ''' за да бъдат приети за непосредствено свързани.
    ''' 
    ''' Методът сравнява всички възможни комбинации между крайните точки
    ''' на двата сегмента:
    ''' 
    ''' - Начало на първия сегмент с начало на втория.
    ''' - Начало на първия сегмент с край на втория.
    ''' - Край на първия сегмент с начало на втория.
    ''' - Край на първия сегмент с край на втория.
    ''' 
    ''' За всяка комбинация се изчислява евклидовото разстояние
    ''' между съответните точки в равнината XY.
    ''' 
    ''' Ако поне една от четирите комбинации има разстояние,
    ''' по-малко или равно на зададения толеранс, сегментите
    ''' се приемат за свързани.
    ''' </summary>
    ''' <param name="s1">
    ''' Първият сегмент от трасето, чиито крайни точки участват в проверката.
    ''' </param>
    ''' <param name="s2">
    ''' Вторият сегмент от трасето, чиито крайни точки се сравняват
    ''' с крайните точки на първия сегмент.
    ''' </param>
    ''' <param name="tol">
    ''' Максимално допустимото разстояние между две крайни точки,
    ''' при което те се приемат за достатъчно близки.
    ''' </param>
    ''' <returns>
    ''' True – ако поне една комбинация от крайни точки на двата сегмента
    ''' има разстояние, по-малко или равно на зададения толеранс.
    ''' False – ако всички четири комбинации надвишават толеранса.
    ''' </returns>
    ''' <remarks>
    ''' Изчисленията се извършват в двумерната равнина XY,
    ''' като от координатите на сегментите се създават обекти Point2d.
    ''' 
    ''' Методът проверява само близостта между крайните точки,
    ''' без да проверява принадлежността на сегментите към един и същ слой
    ''' или други условия за геометрична свързаност.
    ''' </remarks>
    Private Function AreEndpointsClose(s1 As СегментТрасе, s2 As СегментТрасе, tol As Double) As Boolean

        ' Създава двумерна точка Point2d за началото на първия сегмент.
        ' Използват се само координатите X и Y от StartPoint.
        Dim p1A As New Point2d(s1.StartPoint.X, s1.StartPoint.Y)

        ' Създава двумерна точка Point2d за края на първия сегмент.
        Dim p1B As New Point2d(s1.EndPoint.X, s1.EndPoint.Y)

        ' Създава двумерна точка Point2d за началото на втория сегмент.
        Dim p2A As New Point2d(s2.StartPoint.X, s2.StartPoint.Y)

        ' Създава двумерна точка Point2d за края на втория сегмент.
        Dim p2B As New Point2d(s2.EndPoint.X, s2.EndPoint.Y)

        ' Проверява четирите възможни комбинации между крайните точки
        ' на двата сегмента.
        '
        ' GetDistanceTo() изчислява разстоянието между две двумерни точки.
        ' Всяка проверка сравнява полученото разстояние с допустимия tol.
        '
        ' OrElse означава, че е достатъчно поне едно от условията
        ' да бъде изпълнено, за да се върне True.
        '
        ' 1. Начало на първия сегмент – начало на втория сегмент.
        ' 2. Начало на първия сегмент – край на втория сегмент.
        ' 3. Край на първия сегмент – начало на втория сегмент.
        ' 4. Край на първия сегмент – край на втория сегмент.
        '
        ' Ако нито една от четирите комбинации не отговаря на толеранса,
        ' резултатът от функцията е False.
        Return p1A.GetDistanceTo(p2A) <= tol OrElse
               p1A.GetDistanceTo(p2B) <= tol OrElse
               p1B.GetDistanceTo(p2A) <= tol OrElse
               p1B.GetDistanceTo(p2B) <= tol
    End Function
End Class