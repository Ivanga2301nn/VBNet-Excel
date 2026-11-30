Imports System.Reflection
Imports System.Windows.Forms
Imports Autodesk.AutoCAD.EditorInput
Imports iTextSharp.text.pdf.qrcode.Version

Public Class DataGridViewChangeManager
    ' Пазим препратки към шестте компонента
    Private ReadOnly _cableCatalog As CableCatalog
    Private ReadOnly _breakerCatalog As BreakerCatalog
    Private ReadOnly _disconnectorCatalog As DisconnectorCatalog
    Private ReadOnly _rcdCatalog As RCDCatalog
    Private ReadOnly _calculationEngine As ElectricalCalculationEngine
    Private ReadOnly _allCircuits As List(Of clsTokow)
    Private ReadOnly _boardManager As BoardStructureManager
    Private ReadOnly _PanelBalanceManager As PanelBalanceManager
    Private ReadOnly _DataGridViewManager As DataGridViewManager
    ''' <summary>
    ''' Конструкторът вече приема точно шестте компонента от формата
    ''' </summary>
    Public Sub New()
        Me._breakerCatalog = AppSettings.BreakerCatalog
        Me._disconnectorCatalog = AppSettings.DisconnectorCatalog
        Me._rcdCatalog = AppSettings.RcdCatalog
        Me._cableCatalog = AppSettings.CableCatalog
        Me._calculationEngine = AppSettings.ElectricalCalculationEngine
        Me._allCircuits = AppSettings.ListTokow
        Me._boardManager = AppSettings.BoardStructureManager
    End Sub
    ''' <summary>
    ''' Главната входна точка. Взема името на процедурата от формата (Индекс 4) 
    ''' и я извиква динамично чрез Reflection.
    ''' </summary>
    Public Sub UpdateCircuitProperty(ByVal tokow As clsTokow,
                                 ByVal procedureToExecute As String,
                                 ByVal newValue As String,
                                 Optional ByVal isBoardTotal As Boolean = False)
        ' ------------------------------------------------------------
        ' 🛡️ ОБЩА ПРОВЕРКА ЗА КОРЕКТНОСТ (За трите параметъра)
        ' ------------------------------------------------------------
        If tokow Is Nothing OrElse
           String.IsNullOrEmpty(procedureToExecute) Then
            ' Показваме съобщение за грешни/непълни данни
            MessageBox.Show(
                "Операцията е прекратена! Подадени са некоректни или празни данни за токовия кръг, процедурата или стойността.",
                "Невалидни данни",
                MessageBoxButtons.OK,
                MessageBoxIcon.Exclamation
            )
            ' Изход от процедурата
            Exit Sub
        End If
        'If tokow.Device = "Разединител" OrElse
        '   tokow.Device = "Съществуващ" OrElse
        '   tokow.Device = "Резерва" Then Exit Sub
        If tokow.Device = "Съществуващ" OrElse
           tokow.Device = "Резерва" Then Exit Sub
        ' Тъй като вече си подсигурил защитите във формата, тук директно търсим метода
        Try
            ' Намира публичния метод със съответното име в този клас
            Dim method As MethodInfo = Me.GetType().GetMethod(procedureToExecute)
            If method IsNot Nothing Then
                ' Изпълнява намерената процедура, подавайки tokow и newValue като аргументи
                Dim parameters As ParameterInfo() = method.GetParameters()
                If parameters.Length = 3 Then
                    method.Invoke(Me, New Object() {tokow, newValue, isBoardTotal})
                Else
                    method.Invoke(Me, New Object() {tokow, newValue})
                End If
            End If
        Catch ex As TargetInvocationException
            ' Улавяме грешка, възникнала вътре в самата инженерна процедура (напр. в изчислителния модул)
            ' Извличаме реалната инженерна грешка, която е възникнала вътре в извикания метод
            Dim realException As Exception = ex.InnerException
            Dim errorMessage As String = If(realException IsNot Nothing, realException.Message, ex.Message)
            ' Показваме елегантно съобщение на потребителя, вместо да чупим AutoCAD
            MessageBox.Show(
                $"Възникна грешка при обработка на промяната ({procedureToExecute}):{Environment.NewLine}{errorMessage}",
                "Инженерен изчислителен модул",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning)
        Finally
            ' Тук може да добавиш код, който винаги трябва да се изпълни след опита за извикване на процедурата
            ' Например, ако искаш да обновиш някакъв статус в UI-то или да логнеш действието

        End Try
    End Sub
    ' =================================================================
    ' === СЪЩИНСКИ ПРОЦЕДУРИ (Пренесени от стария Select Case) ===
    ' =================================================================
    ''' <summary>
    ''' Обработва промяната на групата на ДТЗ Нула за конкретен токов кръг в електрическото табло.
    ''' Проверява и валидира въведената стойност, записва я в съответния обект и при необходимост
    ''' задейства преизчисляване на логиката за ДТЗ в таблото.
    ''' 
    ''' Процедурата има два режима на работа:
    ''' 1. При активно вътрешно обработване на ДТЗ (IsProcessingRcd = True) се извършва
    '''    единствено валидиране и записване на стойността, без повторно стартиране на
    '''    логиката за обработване на таблото. Това предотвратява нежелано рекурсивно
    '''    задействане на същите операции при автоматични промени.
    ''' 2. При нормална промяна от потребителя се валидира и записва стойността,
    '''    извличат се всички токови кръгове от същото табло, след което се преизчислява
    '''    логиката за ДТЗ и се обновяват съответните стойности в DataGridView.
    ''' 
    ''' По време на операциите за обновяване на структурата и визуализацията се използва
    ''' EnterGridUpdate / ExitGridUpdate, за да се контролира обработването на събитията
    ''' от таблицата и да се предотврати нежелано повторно изпълнение на логиката
    ''' вследствие на програмно променени стойности.
    ''' Използването на Try...Finally гарантира, че режимът за обновяване ще бъде
    ''' освободен дори при възникване на изключение по време на обработката.
    ''' </summary>
    ''' <param name="panelCircuits">
    ''' Обект от клас clsTokow, представляващ токовия кръг, за който се променя
    ''' групата на ДТЗ Нула. От него се използват идентификаторите BuildingName
    ''' и Tablo за определяне на всички останали токови кръгове в същото табло,
    ''' както и свойството RCD_Нула за записване на новата стойност.
    ''' </param>
    ''' <param name="value">
    ''' Нова стойност на групата на ДТЗ Нула, подадена от потребителския интерфейс
    ''' или от вътрешна програмна операция. Преди записване се проверява чрез
    ''' ValidateRCDNulla, която определя дали стойността е допустима.
    ''' </param>
    Public Sub HandleRcdZeroChange(ByVal panelCircuits As clsTokow, ByVal value As String)
        ' Проверява дали в момента вече се изпълнява вътрешна операция по обработване
        ' на логиката за ДТЗ. Този режим се използва за разграничаване на автоматичните
        ' промени от директните промени, направени от потребителя.
        If AppSettings.IsProcessingRcd Then
            ' Валидира подадената стойност на групата на ДТЗ Нула.
            ' Ако стойността е допустима, функцията връща нормализираната ѝ стойност.
            ' При невалидна стойност резултатът е Nothing и записване не се извършва.
            Dim validatedSilent = ValidateRCDNulla(value)
            ' Проверява дали валидирането е успешно.
            ' При успешно валидиране стойността се записва в обекта без да се задейства
            ' повторно цялата логика за обработване на таблото.
            If validatedSilent IsNot Nothing Then
                ' Активира режим за програмно обновяване на таблицата.
                ' Целта е промените в обекта да не предизвикат нежелано повторно
                ' изпълнение на обработващите процедури, свързани със събитията на DataGridView.
                AppSettings.EnterGridUpdate()
                Try
                    ' Записва валидираната стойност на групата на ДТЗ Нула
                    ' в съответния токов кръг.
                    panelCircuits.RCD_Нула = validatedSilent
                Finally
                    ' Освобождава режима за програмно обновяване независимо дали
                    ' присвояването е приключило успешно или е възникнало изключение.
                    ' Това предотвратява оставането на приложението в режим на блокирани
                    ' или потиснати събития за обновяване на таблицата.
                    AppSettings.ExitGridUpdate()
                End Try
            End If
            ' Прекратява изпълнението на процедурата.
            ' При вътрешно обработване не трябва да се извършва повторно преизчисляване
            ' на логиката за ДТЗ и обновяване на цялото табло.
            Return
        End If
        ' Валидира стойността, подадена при нормална промяна на групата на ДТЗ Нула.
        ' Полученият резултат съдържа допустимата стойност, която трябва да бъде записана
        ' в обекта clsTokow.
        Dim validatedValue As String = ValidateRCDNulla(value)
        ' При успешно валидиране записва новата стойност в съответния токов кръг.
        ' Ако валидирането върне Nothing, съществуващата стойност остава непроменена.
        If validatedValue IsNot Nothing Then panelCircuits.RCD_Нула = validatedValue
        ' Извлича всички токови кръгове от списъка AppSettings.ListTokow,
        ' които принадлежат на същата сграда и същото електрическо табло,
        ' към които принадлежи промененият токов кръг.
        '
        ' BuildingName определя сградата, а Tablo определя конкретното табло.
        ' По този начин последващата обработка се извършва върху цялата структура
        ' на съответното табло, а не само върху отделния променен токов кръг.
        '
        ' Where филтрира записите, а ToList създава отделен списък с резултатите,
        ' който се подава към процедурите за обработване на логиката и обновяване
        ' на потребителския интерфейс.
        Dim panels = AppSettings.ListTokow.Where(Function(t) t.BuildingName = panelCircuits.BuildingName AndAlso t.Tablo = panelCircuits.Tablo).ToList()

        ' Активира режим за програмно обновяване на DataGridView.
        ' Предотвратява нежелано задействане на обработващи събития по време
        ' на преизчисляването на логиката и обновяването на визуализираните стойности.
        AppSettings.EnterGridUpdate()
        Try
            ' Стартира обработването на логиката за ДТЗ за всички токови кръгове
            ' от съответното табло.
            '
            ' BoardStructureManager отговаря за логиката, свързана със структурата
            ' на електрическото табло. ProcessPanelRCDLogic обработва зависимостите
            ' между токовите кръгове и техните групи на ДТЗ и при необходимост
            ' актуализира съответните данни в обектите.
            AppSettings.BoardStructureManager.ProcessPanelRCDLogic(panels)
            ' Обновява стойностите за ДТЗ в DataGridView въз основа на вече
            ' обработения списък с токови кръгове.
            ' По този начин визуализираните данни се синхронизират с актуалното
            ' състояние на обектите и резултата от обработването на логиката за ДТЗ.
            AppSettings.DataGridViewManager.UpdateRcdGridValues(panels)
            AppSettings.DataGridViewManager.DisplayBoardStructure(panelCircuits)
        Finally

            ' Освобождава режима за програмно обновяване на таблицата.
            ' Изпълнява се задължително при нормално приключване или при изключение,
            ' така че приложението да не остане в състояние, в което събитията
            ' за обновяване на DataGridView се потискат.
            AppSettings.ExitGridUpdate()
        End Try
    End Sub
    ' =================================================================
    ' === ПОМОЩНИ ФУНКЦИИ (Валидации и санитарни филтри) ===
    ' =================================================================
    ''' <summary>
    ''' Изчиства текста и проверява дали форматът отговаря на "N" + число (напр. N1, N2)
    ''' </summary>
    Private Function ValidateRCDNulla(ByVal inputValue As String) As String
        ' Проверка 1: Дали е празно и дали започва с "N"
        If String.IsNullOrEmpty(inputValue) OrElse Not inputValue.ToUpper().StartsWith("N") Then Return Nothing
        ' Извлечи числото след "N"
        Dim numberPart As String = inputValue.Substring(1).Trim()
        ' Премахни всичко, което НЕ е цифра
        numberPart = New String(numberPart.Where(Function(c) Char.IsDigit(c)).ToArray())
        ' Проверка 2: Дали има останали числа след чистенето
        If String.IsNullOrEmpty(numberPart) Then Return Nothing
        ' Проверка 3: Дали числото е валидно
        Dim rcdNumber As Integer
        If Not Integer.TryParse(numberPart, rcdNumber) Then Return Nothing
        ' Проверка 4: Дали числото е строго по-голямо от 0
        If rcdNumber <= 0 Then Return Nothing
        ' ✅ Всички проверки минаха → връщаме стандартизирания текст с главна буква
        Return "N" & rcdNumber.ToString()
    End Function
    ''' <summary>
    ''' Сменя: "Тип на апарата". 
    ''' Филтрира каталозите според вида на устройството и връща новите списъци за ComboBox клетките.
    ''' </summary>
    Public Function HandleBreakerTypeChange(ByVal circuit As clsTokow,
                                         ByVal value As String,
                                         ByVal isBoardTotal As Boolean) As Dictionary(Of String, List(Of String))
        Dim resultLists As New Dictionary(Of String, List(Of String))()
        If circuit Is Nothing OrElse String.IsNullOrEmpty(value) Then Return resultLists
        ' 1. Определяме вида на апарата
        Dim isDisconnector As Boolean = isBoardTotal OrElse
        String.Equals(circuit.Device, "Разединител", StringComparison.OrdinalIgnoreCase)
        ' 2. РАЗЕДИНИТЕЛ
        If isDisconnector Then
            circuit.Disconnector_Тип_Апарат = value
            If _disconnectorCatalog IsNot Nothing Then
                Dim filteredDisco = _disconnectorCatalog.Disconnectors _
                .Where(Function(b) b.Type = value).ToList()
                Dim valuesForCombo = filteredDisco _
                .Select(Function(b) b.NominalCurrent.ToString()) _
                .Distinct() _
                .ToList()
                resultLists.Add("Номинален ток", valuesForCombo)
            End If
        Else
            ' 3. АВТОМАТИЧЕН ПРЕКЪСВАЧ
            circuit.Breaker_Тип_Апарат = value
            If _breakerCatalog IsNot Nothing Then
                Dim filteredBreakers = _breakerCatalog.Breakers _
                .Where(Function(b) b.Series = value).ToList()
                If filteredBreakers.Count = 0 Then Return resultLists
                circuit.Breaker_Изкл_Възможност = filteredBreakers.First().Ics_kA & "kA"
                Dim valuesNominal = filteredBreakers _
                .Select(Function(b) b.NominalCurrent.ToString()) _
                .Distinct().ToList()
                resultLists.Add("Номинален ток", valuesNominal)
                Dim valuesCurve = filteredBreakers _
                .Select(Function(b) b.Curve.ToString()) _
                .Distinct().ToList()
                resultLists.Add("Крива", valuesCurve)
                Dim valuesTripUnit = filteredBreakers _
                .Select(Function(b) b.TripUnit) _
                .Distinct().ToList()
                resultLists.Add("Защитен блок", valuesTripUnit)
            End If
        End If

        Return resultLists
    End Function
    ''' <summary>
    ''' Сменя: "Номинален ток"
    ''' </summary>
    Public Sub HandleNominalCurrentChange(ByVal circuit As clsTokow,
                                      ByVal value As String,
                                      ByVal isBoardTotal As Boolean)
        If circuit Is Nothing OrElse String.IsNullOrEmpty(value) Then Exit Sub
        ' 1. Определяме вида на апарата
        Dim isDisconnector As Boolean = isBoardTotal OrElse
        String.Equals(circuit.Device, "Разединител", StringComparison.OrdinalIgnoreCase)
        ' 2. Вземаме текущия номинален ток
        Dim currentNominal As String = If(isDisconnector,
                                      circuit.Disconnector_Номинален_Ток,
                                      circuit.Breaker_Номинален_Ток)
        ' 3. Проверяваме дали новият номинал е по-малък
        If Val(value) < Val(currentNominal) Then
            Dim msg As String = "Сигурен ли си в това, което правиш? " & vbCrLf &
                           "Избраният ток е по-малък от текущия." & vbCrLf &
                           "Искаш ли наистина да продължиш към Тъмната страна?"
            Dim result As DialogResult = MessageBox.Show(
            msg, "Внимание: Инженерна мисъл в действие!",
            MessageBoxButtons.YesNo, MessageBoxIcon.Warning)
            If result <> DialogResult.Yes Then
                MessageBox.Show("Мъдро решение! Спести си един ремонт.",
                            "Браво!",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information)
                Exit Sub
            End If
        End If
        ' 4. Записваме номиналния ток в правилното поле
        If isDisconnector Then
            circuit.Disconnector_Номинален_Ток = value
        Else
            circuit.Breaker_Номинален_Ток = value
        End If
        ' 5. Преизчисляваме кабела
        _cableCatalog.CalculateCable(circuit)
    End Sub

    ' =============================================================
    ' Процедура: HandleRcdToggleChange
    ' =============================================================
    ''' <summary>
    ''' Обработва промяна на настройката за използване
    ''' на ДТЗ (RCD) за конкретен токов кръг.
    '''
    ''' Процедурата променя състоянието на ДТЗ,
    ''' нулира предварително избраните защитни апарати,
    ''' при необходимост избира подходяща ДТЗ
    ''' и преизчислява свързаните параметри.
    '''
    ''' При промяна на защитата се извършва
    ''' ново изчисление на прекъсвача и кабела,
    ''' тъй като изборът на ДТЗ влияе
    ''' върху крайната конфигурация на кръга.
    '''
    ''' За главни записи от тип "Табло"
    ''' използването на ДТЗ не се допуска.
    ''' </summary>
    ''' <param name="circuit">
    ''' Токовият кръг, за който се променя
    ''' настройката на ДТЗ.
    ''' </param>
    ''' <param name="value">
    ''' Нова стойност на настройката,
    ''' подадена като текст,
    ''' която се преобразува до Boolean.
    ''' </param>
    Public Sub HandleRcdToggleChange(ByVal circuit As clsTokow, ByVal value As String)
        If circuit.Device = "Табло" Then
            circuit.ДТЗ_RCD = False
            Exit Sub
        End If
        Dim result As Boolean
        If Boolean.TryParse(value, result) Then circuit.ДТЗ_RCD = result
        circuit.RCD_Автомат = True
        _breakerCatalog.ClearBreaker(circuit)
        _rcdCatalog.ClearRCD(circuit)
        If circuit.ДТЗ_RCD Then
            circuit.RCD_Нула = "N0"
            _rcdCatalog.SetRCD(circuit)
            circuit.RCD_Нула = "N"
        Else
            _breakerCatalog.CalculateBreaker(circuit)
        End If
        _cableCatalog.CalculateCable(circuit)
    End Sub
    ' =============================================================
    ' Процедура: HandleCableTypeChange
    ' =============================================================
    ''' <summary>
    ''' Обработва промяна на типа кабел
    ''' за даден токов кръг.
    '''
    ''' След промяна на типа кабел
    ''' извиква преизчисляване на кабелните параметри,
    ''' като използва новия тип кабел.
    ''' </summary>
    ''' <param name="circuit">
    ''' Токовият кръг,
    ''' за който се променя кабелът.
    ''' </param>
    ''' <param name="value">
    ''' Новият тип кабел,
    ''' избран от потребителя.
    ''' </param>
    Public Sub HandleCableTypeChange(ByVal circuit As clsTokow, ByVal value As String)
        _cableCatalog.CalculateCable(circuit, Cable_Type:=value)
    End Sub
    ' =============================================================
    ' Процедура: HandleCableRoutingChange
    ' =============================================================
    ''' <summary>
    ''' Обработва промяна на начина
    ''' на полагане на кабела.
    '''
    ''' При промяна на начина на монтаж
    ''' преизчислява параметрите на кабела,
    ''' тъй като условията на полагане
    ''' влияят върху допустимия ток.
    ''' </summary>
    ''' <param name="circuit">
    ''' Токовият кръг,
    ''' за който се променя
    ''' начинът на полагане.
    ''' </param>
    ''' <param name="value">
    ''' Новият начин на полагане,
    ''' избран от потребителя.
    ''' </param>
    Public Sub HandleCableRoutingChange(ByVal circuit As clsTokow, ByVal value As String)
        _cableCatalog.CalculateCable(circuit, layMethod:=value)
    End Sub
    ' =============================================================
    ' Процедура: HandleGroupCablesChange
    ' =============================================================
    ''' <summary>
    ''' Обработва промяна на броя
    ''' паралелно положени кабели
    ''' за даден токов кръг.
    '''
    ''' След промяна извършва ново изчисление
    ''' на кабелните параметри,
    ''' като отчита новия брой кабели.
    ''' </summary>
    ''' <param name="circuit">
    ''' Токовият кръг,
    ''' за който се променя
    ''' броят кабели.
    ''' </param>
    ''' <param name="value">
    ''' Новият брой кабели,
    ''' въведен или избран от потребителя.
    ''' </param>
    Public Sub HandleGroupCablesChange(ByVal circuit As clsTokow, ByVal value As String)
        _cableCatalog.CalculateCable(circuit, Broj_Cable:=value)
    End Sub
    ' =============================================================
    ' Процедура: HandleBusbarChange
    ' =============================================================
    ''' <summary>
    ''' Обработва промяна на настройката за използване на шина.
    ''' Записва избраната стойност директно в свойството на токовия кръг.
    ''' Използва се при управление на параметрите на таблата и техните свързващи елементи.
    ''' </summary>
    ''' <param name="circuit">
    ''' Токовият кръг или елементът, към който принадлежи шината.
    ''' </param>
    ''' <param name="value">
    ''' Нова стойност на параметъра за шината.
    ''' </param>
    Public Sub HandleBusbarChange(ByVal circuit As clsTokow, ByVal value As String)
        If circuit Is Nothing Then Exit Sub
        ' Записваме новата стойност на тикчето
        Boolean.TryParse(value, circuit.Шина)
    End Sub
    ''' <summary>
    ''' Обработва промяна в предназначението на токов кръг и при необходимост преизчислява коефициента Ке.
    '''
    ''' Процедурата записва подаденото предназначение в свойството
    ''' „предназначение“ на съответния обект clsTokow.
    '''
    ''' Когато промяната се отнася до общия ред „ОБЩО“ на главното
    ''' разпределително табло, извлича предоставената мощност от текста
    ''' на предназначението и изчислява коефициента Ке спрямо
    ''' инсталираната мощност на таблото.
    '''
    ''' Резултатът се записва в свойството „Консуматор“ във формат
    ''' „Ке=0.00“. Ако липсват необходимите данни или мощността
    ''' не може да бъде разчетена, преизчисляване не се извършва.
    ''' </summary>
    ''' <param name="circuit">Обект clsTokow, чийто токов кръг или общ ред се актуализира.</param>
    ''' <param name="value">Новото текстово предназначение, съдържащо при необходимост предоставената мощност.</param>
    ''' <param name="isBoardTotal">Указва дали обработваният ред е общият ред „ОБЩО“ на таблото.</param>
    Public Sub HandlePurposeChange(ByVal circuit As clsTokow,
                               ByVal value As String,
                               ByVal isBoardTotal As Boolean)
        If circuit Is Nothing Then Exit Sub
        ' Записваме новото предназначение
        circuit.предназначение = value
        ' Преизчисляваме Ке само за ОБЩО на главното табло
        If Not isBoardTotal OrElse
       Not circuit.Tablo.Contains("Гл.Р.Т.") Then Exit Sub
        ' Извличаме предоставената мощност
        Dim equalIndex As Integer = value.IndexOf("="c)
        Dim kwIndex As Integer = value.IndexOf("кW",
                                           StringComparison.OrdinalIgnoreCase)
        If kwIndex < 0 Then
            kwIndex = value.IndexOf("kW",
                                StringComparison.OrdinalIgnoreCase)
        End If
        If equalIndex < 0 OrElse kwIndex <= equalIndex Then Exit Sub
        Dim powerText As String =
        value.Substring(equalIndex + 1,
                        kwIndex - equalIndex - 1).Trim()
        Dim providedPower As Double
        If Double.TryParse(powerText,
                       Globalization.NumberStyles.Number,
                       Globalization.CultureInfo.CurrentCulture,
                       providedPower) AndAlso circuit.Мощност > 0 Then
            circuit.Консуматор =
            "Ке=" & (providedPower / circuit.Мощност).ToString("F2")
        End If
    End Sub
End Class