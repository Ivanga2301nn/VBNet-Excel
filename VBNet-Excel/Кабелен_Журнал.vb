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
    ''' <summary>
    ''' Проверява дали подадената полилиния отговаря на използвания
    ''' в проекта геометричен критерий за разпознаване на обект тип Donut.
    ''' 
    ''' Проверката се извършва чрез анализ на стойностите Bulge
    ''' на отделните сегменти на полилинията.
    ''' 
    ''' Първоначално се проверява дали:
    ''' - Подаденият обект съществува.
    ''' - Полилинията е затворена (Closed).
    ''' - Съдържа поне два върха (NumberOfVertices).
    ''' 
    ''' Ако някое от тези условия не е изпълнено, обектът
    ''' не се приема за Donut и функцията връща False.
    ''' 
    ''' След това се обхождат всички върхове на полилинията
    ''' и се проверява абсолютната стойност на Bulge за всеки от тях.
    ''' Ако поне една стойност е по-голяма от 0.2,
    ''' полилинията се разпознава като Donut и се връща True.
    ''' 
    ''' Важно: Функцията използва опростен геометричен критерий,
    ''' а не проверка за конкретна форма или размер на кръг.
    ''' Следователно тя определя обектите като Donut единствено
    ''' въз основа на затворената полилиния и наличието на сегмент
    ''' с достатъчно голяма стойност на Bulge.
    ''' </summary>
    ''' <param name="pl">
    ''' Полилиния от AutoCAD тип Polyline, която трябва да бъде
    ''' проверена за съответствие с критерия за Donut.
    ''' </param>
    ''' <returns>
    ''' Връща True, ако полилинията е затворена, има поне два върха
    ''' и съдържа поне един сегмент с абсолютна стойност на Bulge,
    ''' по-голяма от 0.2.
    ''' Във всички останали случаи връща False.
    ''' </returns>
    Private Shared Function ЕDonut(pl As Polyline) As Boolean

        ' Извършва първоначална проверка на подадената полилиния.
        ' Ако обектът липсва, не е затворен или съдържа по-малко
        ' от два върха, той не отговаря на минималните условия
        ' за разпознаване като Donut.
        ' В тези случаи проверката приключва незабавно с резултат False.
        If pl Is Nothing OrElse Not pl.Closed OrElse pl.NumberOfVertices < 2 Then Return False

        ' Обхожда всички върхове на полилинията.
        ' Индексът започва от 0 и достига до последния връх,
        ' чийто индекс е NumberOfVertices - 1.
        For i As Integer = 0 To pl.NumberOfVertices - 1

            ' Извлича Bulge стойността за сегмента, започващ
            ' от текущия връх на полилинията.
            ' Bulge определя геометричната характеристика на дъговия
            ' сегмент между текущия връх и следващия връх.
            ' При стойност 0 сегментът е права линия.
            ' Абсолютната стойност се използва, за да не се отчита
            ' посоката на дъгата при проверката.
            '
            ' Ако абсолютната стойност е по-голяма от 0.2,
            ' текущият сегмент отговаря на зададения критерий
            ' за наличие на дъгов елемент.
            ' Достатъчно е един сегмент да изпълни условието,
            ' за да бъде цялата полилиния разпозната като Donut.
            If Math.Abs(pl.GetBulgeAt(i)) > 0.2 Then Return True
        Next

        ' Ако обхождането приключи без нито един сегмент
        ' с абсолютна стойност на Bulge над 0.2,
        ' полилинията не отговаря на критерия за Donut.
        Return False

    End Function
    ''' <summary>
    ''' Определя и връща действителното име на типа линия (Linetype),
    ''' приложен към подадения AutoCAD обект (Entity).
    ''' 
    ''' При проверката се взема предвид начинът, по който е зададен
    ''' типът на линията:
    ''' - Ако обектът използва конкретен тип линия, се извлича неговото
    '''   име директно от таблицата с типове линии (LinetypeTableRecord).
    ''' - Ако типът на линията е зададен като ByLayer, се извлича
    '''   типът линия, дефиниран за слоя, към който принадлежи обектът.
    ''' 
    ''' Достъпът до обектите в базата данни се осъществява чрез подадената
    ''' транзакция, като записите се отварят само за четене.
    ''' 
    ''' Ако подаденият обект или транзакцията липсват, функцията връща
    ''' празен низ. Ако записът за типа линия не може да бъде получен,
    ''' се връща стойността на свойството Linetype на първоначалния обект.
    ''' </summary>
    ''' <param name="ent">
    ''' AutoCAD обект от тип Entity, за който трябва да бъде определен
    ''' действителният тип на линията.
    ''' </param>
    ''' <param name="tr">
    ''' Активна транзакция, използвана за достъп до записите на слоя
    ''' и типа линия в базата данни на чертежа.
    ''' </param>
    ''' <returns>
    ''' Името на действителния тип линия, приложен към обекта.
    ''' При липса на входен обект или транзакция връща празен низ.
    ''' </returns>
    Private Shared Function ПрочетиТипЛиния(ent As Entity, tr As Transaction) As String
        ' Проверява дали са предоставени валидни входни обекти.
        ' Без Entity или Transaction не може да бъде извършено
        ' извличане на информация от базата данни на чертежа.
        If ent Is Nothing OrElse tr Is Nothing Then Return String.Empty
        ' Взема идентификатора на типа линия, зададен директно
        ' към разглеждания AutoCAD обект.
        ' Този идентификатор се използва първоначално при търсенето
        ' на съответния запис в таблицата с типове линии.
        Dim ltId As ObjectId = ent.LinetypeId
        ' Проверява дали типът линия на обекта е зададен като ByLayer.
        ' При ByLayer обектът наследява типа линия от слоя,
        ' към който принадлежи, вместо да използва собствена
        ' конкретна дефиниция на тип линия.
        If String.Equals(ent.Linetype, "ByLayer", StringComparison.OrdinalIgnoreCase) Then
            ' Отваря записа на слоя, към който принадлежи обектът.
            ' Използва се LayerId на Entity, а записът се отваря
            ' в режим само за четене.
            ' TryCast проверява дали полученият DBObject е от тип
            ' LayerTableRecord, без да предизвиква грешка при
            ' несъответствие на типа.
            Dim ltr As LayerTableRecord = TryCast(tr.GetObject(ent.LayerId, OpenMode.ForRead), LayerTableRecord)
            ' Ако записът на слоя е успешно получен, заменя първоначалния
            ' идентификатор на типа линия с идентификатора на типа,
            ' дефиниран за този слой.
            ' По този начин последващото извличане ще използва
            ' действителната настройка на слоя, а не стойността ByLayer.
            If ltr IsNot Nothing Then ltId = ltr.LinetypeObjectId
        End If
        ' Извлича записа на конкретния тип линия от базата данни
        ' чрез идентификатора, определен по-горе.
        ' Записът се отваря само за четене и се преобразува
        ' до LinetypeTableRecord.
        Dim ltRec As LinetypeTableRecord = TryCast(tr.GetObject(ltId, OpenMode.ForRead), LinetypeTableRecord)
        ' Връща името на намерения запис за тип линия.
        ' Ако записът не е получен или преобразуването е неуспешно,
        ' използва първоначалната стойност на свойството Linetype
        ' от подадения Entity като резервен резултат.
        Return If(ltRec Is Nothing, ent.Linetype, ltRec.Name)
    End Function
    ''' <summary>
    ''' Търси и връща най-близкия електрически обект до зададена
    ''' тримерна точка в пространството на AutoCAD.
    ''' 
    ''' Търсенето се извършва сред елементите на предварително
    ''' подготвен индекс от електрически обекти (ОбектЕлектро).
    ''' За всеки обект се изчислява пространственото разстояние
    ''' между неговата позиция и зададената точка.
    ''' 
    ''' Максималното допустимо разстояние се определя чрез параметъра
    ''' радиус. Обекти, намиращи се извън този радиус, не се включват
    ''' в резултата.
    ''' 
    ''' Чрез параметъра толькоБлок може допълнително да се ограничи
    ''' търсенето само до обекти от тип БлокЕлектро.
    ''' 
    ''' Ако в индекса няма обекти или не бъде намерен подходящ обект
    ''' в зададения радиус, функцията връща Nothing.
    ''' 
    ''' При наличие на няколко обекта на еднакво разстояние се избира
    ''' последният срещнат в колекцията, тъй като условието допуска
    ''' разстояния, равни на текущото най-малко разстояние.
    ''' </summary>
    ''' <param name="точка">
    ''' Тримерна координатна точка (Point3d), спрямо която се извършва
    ''' търсенето на най-близкия електрически обект.
    ''' </param>
    ''' <param name="индексЕлектро">
    ''' Предварително подготвен списък с електрически обекти от тип
    ''' ОбектЕлектро. Всеки елемент съдържа информация за вида на обекта
    ''' и неговата пространствена позиция.
    ''' </param>
    ''' <param name="радиус">
    ''' Максимално допустимо разстояние от зададената точка до търсения
    ''' обект. Използва се като начална стойност на най-малкото
    ''' допустимо разстояние и като ограничение на търсенето.
    ''' </param>
    ''' <param name="толькоБлок">
    ''' Определя дали търсенето да бъде ограничено само до обекти
    ''' от тип ВидВъзел.БлокЕлектро.
    ''' Когато стойността е True, всички останали видове обекти
    ''' се пропускат.
    ''' </param>
    ''' <returns>
    ''' Най-близкия подходящ електрически обект от списъка,
    ''' който се намира на разстояние, по-малко или равно на зададения
    ''' радиус. Ако няма подходящ обект, връща Nothing.
    ''' </returns>
    Private Shared Function НамериНайБлизъкЕлектро(точка As Point3d,
                                                  индексЕлектро As List(Of ОбектЕлектро),
                                                  радиус As Double,
                                                  толькоБлок As Boolean) As ОбектЕлектро

        ' Проверява дали е подаден валиден индекс с електрически обекти
        ' и дали в него има поне един елемент.
        ' При липса на колекция или при празен списък няма какво
        ' да бъде проверявано и функцията приключва с резултат Nothing.
        If индексЕлектро Is Nothing OrElse индексЕлектро.Count = 0 Then Return Nothing

        ' Съхранява най-близкия обект, открит до момента.
        ' Първоначално няма избран обект, затова стойността е Nothing.
        Dim найДобър As ОбектЕлектро = Nothing

        ' Съхранява най-малкото намерено разстояние.
        ' Първоначалната стойност е зададеният радиус, което гарантира,
        ' че ще бъдат разглеждани само обекти в неговите граници.
        Dim найМалкоРазстояние As Double = радиус

        ' Обхожда последователно всички електрически обекти
        ' в предварително подготвения индекс.
        For Each обект As ОбектЕлектро In индексЕлектро

            ' Когато е зададено ограничение само за блокове,
            ' проверява вида на текущия обект.
            ' Всички обекти, които не са от тип БлокЕлектро,
            ' се пропускат и не участват в изчисляването на разстоянието.
            If толькоБлок AndAlso обект.Вид <> ВидВъзел.БлокЕлектро Then Continue For

            ' Изчислява пространственото разстояние между позицията
            ' на текущия електрически обект и зададената точка.
            ' Методът DistanceTo използва координатите на Point3d
            ' и връща разстоянието между двете тримерни точки.
            Dim dist As Double = обект.Позиция.DistanceTo(точка)

            ' Проверява дали текущият обект е на по-малко или равно
            ' разстояние спрямо най-добрия резултат до момента.
            ' Условието <= позволява и обекти на точно зададения радиус.
            If dist <= найМалкоРазстояние Then

                ' Записва новото най-малко разстояние.
                ' То ще служи като граница за сравнение при следващите
                ' обекти от колекцията.
                найМалкоРазстояние = dist

                ' Запазва текущия обект като най-близък намерен обект.
                найДобър = обект
            End If
        Next

        ' Връща най-близкия обект, установен при обхождането.
        ' Ако не е намерен обект, отговарящ на зададените условия,
        ' стойността остава Nothing.
        Return найДобър

    End Function
    ''' <summary>
    ''' Определя текстовото представяне на електрически възел според
    ''' най-близкия електрически обект, намерен около зададена точка.
    ''' 
    ''' Функцията използва предварително подготвен индекс от електрически
    ''' обекти и търси най-близкия обект в рамките на зададения радиус.
    ''' 
    ''' В зависимост от вида на намерения обект се изпълнява различна
    ''' логика за формиране на крайния текст:
    ''' 
    ''' 1. При липса на намерен обект се връща предварително зададеният
    '''    текст по подразбиране.
    ''' 
    ''' 2. При обект от тип РазклонениеDonut се формира означение
    '''    на разклонителна кутия (РК) във формат:
    '''    РК-[номер на ТК]-[пореден номер].
    '''    Поредният номер се управлява чрез речник, в който ключът
    '''    е Handle на съответния обект. Така един и същ обект запазва
    '''    своя номер при повторно обработване.
    ''' 
    ''' 3. При останалите видове обекти се формира текст от наличните
    '''    информационни полета Табло, Кръг и Visibility.
    '''    Непопълнените полета се пропускат, а наличните се обединяват
    '''    с разделител " / ".
    ''' 
    ''' Ако нито едно от информационните полета не съдържа стойност,
    ''' се връща текстът по подразбиране.
    ''' 
    ''' Функцията може да актуализира подадения речник броячРК,
    ''' когато срещне нов обект от тип РазклонениеDonut.
    ''' </summary>
    ''' <param name="точка">
    ''' Тримерна координатна точка (Point3d), около която се търси
    ''' най-близкият електрически обект.
    ''' </param>
    ''' <param name="индексЕлектро">
    ''' Предварително подготвен списък с електрически обекти от тип
    ''' ОбектЕлектро, използван като източник на информация при търсенето.
    ''' </param>
    ''' <param name="номерТК">
    ''' Текстов идентификатор на текущата ТК, който се включва
    ''' във формираното означение на разклонителните кутии (РК).
    ''' </param>
    ''' <param name="броячРК">
    ''' Речник за съхраняване на поредните номера на разклонителните
    ''' кутии. Ключът е Handle на електрическия обект, а стойността
    ''' е присвоеният му пореден номер.
    ''' Позволява повторното разпознаване на един и същ обект
    ''' без присвояване на нов номер.
    ''' </param>
    ''' <param name="радиус">
    ''' Максимално допустимо разстояние за търсене на най-близкия
    ''' електрически обект спрямо зададената точка.
    ''' </param>
    ''' <param name="поПодразбиране">
    ''' Текст, който се връща, когато не бъде намерен подходящ
    ''' електрически обект или когато намереният обект няма
    ''' попълнени информационни полета за формиране на резултата.
    ''' </param>
    ''' <returns>
    ''' Форматиран текст, определен според намерения електрически обект.
    ''' Възможните резултати са означение на РК, комбинация от наличните
    ''' полета Табло, Кръг и Visibility или текстът по подразбиране.
    ''' </returns>
    Private Shared Function ФорматирайВъзел(точка As Point3d,
                                            индексЕлектро As List(Of ОбектЕлектро),
                                            номерТК As String,
                                            броячРК As Dictionary(Of String, Integer),
                                            радиус As Double,
                                            поПодразбиране As String) As String

        ' Търси най-близкия електрически обект до зададената точка.
        ' Параметърът толькоБлок е False, което означава, че при търсенето
        ' не се ограничава видът на обектите само до електрически блокове.
        ' Използва се общият индекс на електрическите обекти и зададеният
        ' радиус за определяне на най-близкия подходящ елемент.
        Dim найБлизък As ОбектЕлектро = НамериНайБлизъкЕлектро(точка, индексЕлектро, радиус, толькоБлок:=False)

        ' Ако не е намерен електрически обект в зададения радиус,
        ' няма информация, въз основа на която да бъде формиран
        ' специфичен текст за възела.
        ' В този случай се връща предварително зададеният текст
        ' по подразбиране.
        If найБлизък Is Nothing Then Return поПодразбиране

        ' Проверява дали най-близкият обект представлява разклонение
        ' от тип РазклонениеDonut.
        ' За този вид обекти се използва специално означение на РК,
        ' вместо стандартното комбиниране на информационните полета.
        If найБлизък.Вид = ВидВъзел.РазклонениеDonut Then

            ' Променлива за поредния номер на разклонителната кутия.
            ' Първоначално е нула, като впоследствие се определя
            ' чрез речника броячРК или се присвоява нов номер.
            Dim пореден As Integer = 0

            ' Проверява дали текущият разклонителен обект вече присъства
            ' в речника броячРК.
            ' Като уникален ключ за разпознаване на обекта се използва
            ' неговият Handle.
            ' Ако ключът съществува, TryGetValue записва съхранения
            ' пореден номер в променливата пореден.
            If Not броячРК.TryGetValue(найБлизък.Handle, пореден) Then

                ' Ако обектът все още няма присвоен номер,
                ' определя нов пореден номер въз основа на броя
                ' на записите, които вече се съдържат в речника.
                ' Към текущия брой се добавя единица, за да се получи
                ' следващият номер в последователността.
                пореден = броячРК.Count + 1

                ' Записва новия пореден номер в речника.
                ' Така при следващо намиране на същия обект по неговия
                ' Handle ще бъде използван вече присвоеният номер,
                ' вместо да се генерира нов.
                броячРК(найБлизък.Handle) = пореден
            End If

            ' Формира и връща означението на разклонителната кутия.
            ' Форматът включва:
            ' - Префикс "РК".
            ' - Номера на текущата ТК.
            ' - Поредния номер на конкретния разклонителен обект.
            ' Частите се разделят с тире.
            Return "РК-" & номерТК & "-" & пореден.ToString()
        End If

        ' Създава списък за съхраняване на текстовите компоненти,
        ' от които ще бъде формирано означението на намерения обект.
        ' Използва се List(Of String), защото броят на включените
        ' компоненти зависи от това кои информационни полета
        ' съдържат валидни текстови стойности.
        Dim части As New List(Of String)()

        ' Проверява дали полето Табло съдържа текстова стойност.
        ' String.IsNullOrWhiteSpace връща True при Nothing, празен низ
        ' или низ, съдържащ единствено интервали.
        ' Ако полето е попълнено, неговата стойност се добавя
        ' като първа част от крайното означение.
        If Not String.IsNullOrWhiteSpace(найБлизък.Табло) Then части.Add(найБлизък.Табло)

        ' Проверява дали полето Кръг съдържа текстова стойност.
        ' При наличие на информация тя се добавя след полето Табло.
        If Not String.IsNullOrWhiteSpace(найБлизък.Кръг) Then части.Add(найБлизък.Кръг)

        ' Проверява дали свойството Visibility съдържа текстова стойност.
        ' При наличие на информация тя се добавя като следваща част
        ' от крайното текстово представяне на електрическия обект.
        If Not String.IsNullOrWhiteSpace(найБлизък.Visibility) Then части.Add(найБлизък.Visibility)

        ' Проверява дали в списъка има поне един валиден текстов компонент.
        ' Ако има, обединява всички добавени стойности в един низ,
        ' като между отделните части поставя разделител " / ".
        ' Редът на информацията е същият, в който полетата са добавени:
        ' Табло, Кръг и Visibility.
        If части.Count > 0 Then
            Return String.Join(" / ", части)
        End If
        ' Ако нито едно от полетата Табло, Кръг и Visibility
        ' не съдържа използваема текстова стойност,
        ' не може да бъде формирано конкретно означение.
        ' В този случай се връща зададеният текст по подразбиране.
        Return поПодразбиране
    End Function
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
    ''' <summary>
    ''' Един участък от веригата на токовия кръг (ред в журнала).
    ''' Запазва съвместимостта с текущия Excel експорт и добавя Слой/ТипЛиния + следи за произход (без ObjectId).
    ''' </summary>
    Public Class ЗаписУчастък
        Public Property НомерТК As String
        Public Property ОтВъзел As String
        Public Property ДоВъзел As String
        Public Property Дължина As Double
        Public Property ТипЛиния As String
        Public Property Слой As String

        ' Текстови следи за междучертежова работа и дедупликация (без ObjectId)
        Public Property ИзточникDWG As String
        Public Property Handle As String
        Public Property КанониченКлючРебро As String
    End Class
    ''' <summary>
    ''' Събран токов кръг в буфера за текущата сесия.
    ''' </summary>
    Public Class ЗаписТоковКръг
        Public Property НомерТК As String
        Public Property Участъци As New List(Of ЗаписУчастък)()
        Public Property Експортиран As Boolean
        Public Property ПоследенИзточникDWG As String

        Public ReadOnly Property ОбщаДължина As Double
            Get
                Return Участъци.Sum(Function(u) u.Дължина)
            End Get
        End Property
    End Class
    ''' <summary>
    ''' Пер-кръг състояние за разклонителни кутии (РК1, РК2...) и дедупликация на ребра.
    ''' </summary>
    Public Class СъстояниеКръгТК
        Public Property Запис As ЗаписТоковКръг
        Public Property РкРечник As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
        Public Property РкБрояч As Integer = 0
        Public Property ДобавениКлючове As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
    End Class
    ''' <summary>
    ''' Сесиен буфер за токовите кръгове (оцелява при смяна на чертеж; без ObjectId).
    ''' </summary>
    Public NotInheritable Class БуферТК
        Private Shared ReadOnly _lockObj As New Object()
        Private Shared ReadOnly _записиПоКръг As New Dictionary(Of String, СъстояниеКръгТК)(StringComparer.OrdinalIgnoreCase)
        Private Sub New()
        End Sub

        Public Shared Function НормализирайНомерТК(номерТК As String) As String
            If String.IsNullOrWhiteSpace(номерТК) Then Return "НЕИЗВЕСТЕН"
            Return номерТК.Trim().ToUpperInvariant()
        End Function

        Public Shared Function ТекущИзточникDWG() As String
            Dim doc = Application.DocumentManager.MdiActiveDocument
            If doc Is Nothing Then Return String.Empty
            Return If(String.IsNullOrWhiteSpace(doc.Name), "UNSAVED_DWG", doc.Name)
        End Function

        Public Shared Function ПостройКлючСегмент(източникDwg As String, handleStr As String, канониченКлючРебро As String) As String
            Dim dwgPart = If(източникDwg, String.Empty).Trim().ToUpperInvariant()
            Dim hPart = If(handleStr, String.Empty).Trim().ToUpperInvariant()
            Dim edgePart = If(канониченКлючРебро, String.Empty).Trim().ToUpperInvariant()
            Return $"{dwgPart}|{hPart}|{edgePart}"
        End Function

        Public Shared Function ВземиИлиСъздайСъстояние(номерТК As String) As СъстояниеКръгТК
            Dim key = НормализирайНомерТК(номерТК)
            SyncLock _lockObj
                Dim state As СъстояниеКръгТК = Nothing
                If Not _записиПоКръг.TryGetValue(key, state) Then
                    state = New СъстояниеКръгТК With {
                        .Запис = New ЗаписТоковКръг With {.НомерТК = key}
                    }
                    _записиПоКръг(key) = state
                End If
                Return state
            End SyncLock
        End Function

        Public Shared Function ВземиКръговеЗаЕкспорт(Optional самоНеекспортирани As Boolean = False) As List(Of ЗаписТоковКръг)
            SyncLock _lockObj
                Dim query = _записиПоКръг.Values.Select(Function(s) s.Запис)
                If самоНеекспортирани Then
                    query = query.Where(Function(z) Not z.Експортиран)
                End If
                Return query.ToList()
            End SyncLock
        End Function

        Public Shared Function ВземиИлиСъздайРК(номерТК As String, coordKey2D As String) As String
            Dim key = НормализирайНомерТК(номерТК)
            SyncLock _lockObj
                Dim state = ВземиИлиСъздайСъстояние(key)
                Dim rkName As String = Nothing
                If state.РкРечник.TryGetValue(coordKey2D, rkName) Then
                    Return rkName
                End If

                state.РкБрояч += 1
                rkName = "РК" & state.РкБрояч.ToString(CultureInfo.InvariantCulture)
                state.РкРечник(coordKey2D) = rkName
                Return rkName
            End SyncLock
        End Function

        ''' <summary>
        ''' Долепя недублирани участъци към съществуващ или нов кръг в буфера (поддържа разпокъсани кръгове между DWG).
        ''' </summary>
        Public Shared Function ДобавиИлиДолепиУчастъци(
            номерТК As String,
            участъци As IEnumerable(Of ЗаписУчастък),
            Optional източникDwg As String = Nothing
        ) As Integer
            Dim key = НормализирайНомерТК(номерТК)
            Dim dwg = If(String.IsNullOrWhiteSpace(източникDwg), ТекущИзточникDWG(), източникDwg.Trim())
            Dim добавени As Integer = 0

            SyncLock _lockObj
                Dim state = ВземиИлиСъздайСъстояние(key)
                state.Запис.ПоследенИзточникDWG = dwg

                If участъци Is Nothing Then Return 0

                For Each u In участъци
                    If u Is Nothing Then Continue For
                    u.НомерТК = key
                    If String.IsNullOrWhiteSpace(u.ИзточникDWG) Then u.ИзточникDWG = dwg

                    Dim dedupKey = ПостройКлючСегмент(u.ИзточникDWG, u.Handle, u.КанониченКлючРебро)
                    If Not String.IsNullOrWhiteSpace(u.Handle) OrElse Not String.IsNullOrWhiteSpace(u.КанониченКлючРебро) Then
                        If Not state.ДобавениКлючове.Add(dedupKey) Then
                            Continue For
                        End If
                    End If

                    state.Запис.Участъци.Add(u)
                    добавени += 1
                Next

                If добавени > 0 Then
                    state.Запис.Експортиран = False
                End If
            End SyncLock

            Return добавени
        End Function

        ''' <summary>
        ''' Пълно презаписване на конкретен кръг (и нулиране на неговия РК речник/брояч).
        ''' </summary>
        Public Shared Sub ЗамениКръг(номерТК As String, участъци As IEnumerable(Of ЗаписУчастък), Optional източникDwg As String = Nothing)
            Dim key = НормализирайНомерТК(номерТК)
            Dim dwg = If(String.IsNullOrWhiteSpace(източникDwg), ТекущИзточникDWG(), източникDwg.Trim())

            SyncLock _lockObj
                Dim fresh As New СъстояниеКръгТК With {
                    .Запис = New ЗаписТоковКръг With {
                        .НомерТК = key,
                        .ПоследенИзточникDWG = dwg
                    }
                }

                If участъци IsNot Nothing Then
                    For Each u In участъци
                        If u Is Nothing Then Continue For
                        u.НомерТК = key
                        If String.IsNullOrWhiteSpace(u.ИзточникDWG) Then u.ИзточникDWG = dwg

                        Dim dedupKey = ПостройКлючСегмент(u.ИзточникDWG, u.Handle, u.КанониченКлючРебро)
                        If Not String.IsNullOrWhiteSpace(u.Handle) OrElse Not String.IsNullOrWhiteSpace(u.КанониченКлючРебро) Then
                            fresh.ДобавениКлючове.Add(dedupKey)
                        End If
                        fresh.Запис.Участъци.Add(u)
                    Next
                End If

                _записиПоКръг(key) = fresh
            End SyncLock
        End Sub

        Public Shared Sub МаркирайКатоЕкспортирани(кръгове As IEnumerable(Of ЗаписТоковКръг))
            If кръгове Is Nothing Then Return
            SyncLock _lockObj
                For Each z In кръгове
                    If z Is Nothing Then Continue For
                    Dim key = НормализирайНомерТК(z.НомерТК)
                    Dim state As СъстояниеКръгТК = Nothing
                    If _записиПоКръг.TryGetValue(key, state) Then
                        state.Запис.Експортиран = True
                    End If
                Next
            End SyncLock
        End Sub

        Public Shared Sub ИзчистиКръг(номерТК As String)
            Dim key = НормализирайНомерТК(номерТК)
            SyncLock _lockObj
                _записиПоКръг.Remove(key)
            End SyncLock
        End Sub

        Public Shared Sub ИзчистиВсички()
            SyncLock _lockObj
                _записиПоКръг.Clear()
            End SyncLock
        End Sub

        ' Помощен метод за превод на Handle -> ObjectId само при нужда в активната Database
        Public Shared Function ОпитайObjectIdПоHandle(db As Database, handleHex As String, ByRef objectId As ObjectId) As Boolean
            objectId = ObjectId.Null
            If db Is Nothing OrElse String.IsNullOrWhiteSpace(handleHex) Then Return False
            Try
                Dim h = New Handle(Convert.ToInt64(handleHex.Trim(), 16))
                Return db.TryGetObjectId(h, objectId)
            Catch
                Return False
            End Try
        End Function
    End Class




End Class