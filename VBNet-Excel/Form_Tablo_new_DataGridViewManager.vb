Imports System.Drawing
Imports System.Windows.Forms
Public Class DataGridViewManager
    ' Всички технически каталози
    Private ReadOnly _disconnectorCatalog As DisconnectorCatalog
    Private ReadOnly _breakerCatalog As BreakerCatalog
    Private ReadOnly _cableCatalog As CableCatalog
    Private ReadOnly _rcdCatalog As RCDCatalog
    Private ReadOnly _changeManager As DataGridViewChangeManager
    ' --- Специфични списъци за зареждане на ComboBox клетките в таблицата ---
    ' Вътрешен списък с опции за ComboBox-а на ред "Управление"
    Private ReadOnly _ComboItems_control As String() = {
                     "Фото реле",
                     "Стълбищен автомат",
                     "Импулсно реле",
                     "Контактор",
                     "Моторна защита",
                     "Моторен механизъм",
                     "Честотен регулатор",
                     "Електромер",
                     "Часовник"
                     }
    ' Динамични списъци (зареждат се в паметта от каталога за прекъсвачи BreakerCatalog)
    Private ReadOnly _ComboItems_breakerType As New List(Of String)        ' Списък за ред "Тип на апарата" (сериите: iC60, EZ9 и др.)
    Private ReadOnly _ComboItems_breakerIn As New List(Of String)          ' Списък за ред "Номинален ток" (амперажите: 10А, 16А, 25А и др.)
    Private ReadOnly _ComboItems_breakerCurve As New List(Of String)       ' Списък за ред "Крива" (характеристиките: B, C, D)
    Private ReadOnly _ComboItems_breakerUnit As New List(Of String)        ' Списък за ред "Защитен блок" (Vigi модули и електронни блокове)

    ' Динамични списъци (зареждат се в паметта от каталога за кабели CableCatalog)
    Private ReadOnly _ComboItems_cableType As New List(Of String)          ' Списък за ред "Тип кабел" (материалите: СВТ, NYM, ПВ-А1 и др.)
    Private ReadOnly _ComboItems_cableInstallation As New List(Of String)  ' Списък за ред "Начин на монтаж" (кодовете по стандарт: A1, B1, C, E и др.)
    Private ReadOnly _ComboItems_cableEnvironment As String() = {
                     "Във въздух", "В земя"}                        ' Списък за ред "Начин на полагане" (Основна среда за охлаждане на кабела)

    ' Динамични списъци (зареждат се в паметта от каталога за разединители DisconnectorCatalog)
    Private ReadOnly _ComboItems_disconType As New List(Of String)       ' Списък за ред "Тип на апарата" при разединители (напр. Interpact INS, iSW)
    Private ReadOnly _ComboItems_disconIn As New List(Of String)         ' Списък за ред "Номинален ток" за разединители (напр. 40А, 63А, 100А...)

    ' Пазим референция към контролата, за да може целият клас да си я знае
    Private ReadOnly _dgv As DataGridView
    ''' <summary>
    ''' Конструктор на мениджъра за DataGridView.
    ''' </summary>
    Public Sub New()
        ' Запомняме таблицата веднъж завинаги в този клас
        _dgv = AppSettings.TargetDataGridView
        ' Записваме референциите към данните и каталозите
        _disconnectorCatalog = AppSettings.DisconnectorCatalog
        _breakerCatalog = AppSettings.BreakerCatalog
        _cableCatalog = AppSettings.CableCatalog
        _rcdCatalog = AppSettings.RcdCatalog
        _changeManager = AppSettings.DataGridViewChangeManager
        ' Зареждаме динамичните списъци за ComboBox клетките от съответните каталози    
        _ComboItems_cableType = _cableCatalog.GetUniqueCableTypes()                      ' Взима уникалните типове кабели от каталога
        _ComboItems_breakerType = _breakerCatalog.GetUniqueBreakerTypes("63А", "1p")     ' Взима уникалните типове прекъсвачи от каталога
        _ComboItems_breakerIn = _breakerCatalog.GetUniqueBreakerCurrents("NSXm", "1p")   ' Взима уникалните амперажи от каталога
        _ComboItems_breakerCurve = _breakerCatalog.GetUniqueBreakerCurves("NSXm", "1p")  ' Взима уникалните криви от каталога
        _ComboItems_breakerUnit = _breakerCatalog.GetUniqueBreakerUnits("NSXm", "1p")    ' Взима уникалните защитни блокове от каталога

        _ComboItems_disconType = _disconnectorCatalog.GetUniqueDisconnectorTypes("63А", "1p")       ' Взима уникалните типове разединители от каталога 
        _ComboItems_disconIn = _disconnectorCatalog.GetUniqueDisconnectorCurrents("iSW", "1p")      ' Взима уникалните амперажи за разединители от каталога
    End Sub
    Public ReadOnly Property rowTemplate As List(Of Object())
        Get
            Return New List(Of Object()) From {
            New Object() {"Прекъсвач", "", "Text", "", ""},
            New Object() {"Изчислен ток", "A", "Text", Function(c As clsTokow) c.Ток.ToString("F2"), ""},
            New Object() {"Тип на апарата", "", "Combo", Function(c As clsTokow) c.Breaker_Тип_Апарат, "HandleBreakerTypeChange"},
            New Object() {"Номинален ток", "A", "Combo", Function(c As clsTokow) c.Breaker_Номинален_Ток, "HandleNominalCurrentChange"},
            New Object() {"Изкл. възможн.", "kA", "Text", Function(c As clsTokow) c.Breaker_Изкл_Възможност, "HandleBreakingCapacityChange"},
            New Object() {"Крива", "", "Combo", Function(c As clsTokow) c.Breaker_Крива, "HandleCurveChange"},
            New Object() {"Защитен блок", "", "Combo", Function(c As clsTokow) c.Breaker_Защитен_блок, "HandleTripUnitChange"},
            New Object() {"Брой полюси", "бр.", "Text", Function(c As clsTokow) c.Брой_Полюси.ToString() & "p", "HandlePolesChange"},
            New Object() {"ДТЗ (RCD)", "", "Text", "", ""},
            New Object() {"ДТЗ Нула", "", "Text", Function(c As clsTokow) c.RCD_Нула, "HandleRcdZeroChange"},
            New Object() {"Вид на апарата", "", "Text", Function(c As clsTokow) c.RCD_Тип, "HandleRcdTypeChange"},
            New Object() {"Клас на апарата", "", "Text", Function(c As clsTokow) c.RCD_Клас, "HandleRcdClassChange"},
            New Object() {"ДТЗ(RCD) Ном. ток", "A", "Text", Function(c As clsTokow) c.RCD_Ток, "HandleRcdCurrentChange"},
            New Object() {"Чувствителност", "mA", "Text", Function(c As clsTokow) c.RCD_Чувствителност, "HandleRcdSensitivityChange"},
            New Object() {"ДТЗ(RCD) полюси", "бр.", "Text", Function(c As clsTokow) c.RCD_Полюси, "HandleRcdPolesChange"},
            New Object() {"---------", "", "Text", "", ""},
            New Object() {"Брой лампи", "бр.", "Text", Function(c As clsTokow) c.brLamp.ToString(), "HandleLampCountChange"},
            New Object() {"Брой контакти", "бр.", "Text", Function(c As clsTokow) c.brKontakt.ToString(), "HandleSocketCountChange"},
            New Object() {"Инст. мощност", "kW", "Text", Function(c As clsTokow) c.Мощност.ToString("F2"), "HandlePowerChange"},
            New Object() {"---------", "", "Text", "", ""},
            New Object() {"Кабел", "", "Text", "", ""},
            New Object() {"Начин на монтаж", "--", "Combo", Function(c As clsTokow) c.Кабел_Монтаж, "HandleCableInstallationChange"},
            New Object() {"Начин на полагане", "--", "Combo", Function(c As clsTokow) c.Кабел_Полагане, "HandleCableRoutingChange"},
            New Object() {"Паралелни кабели (фаза): ", "бр.", "Text", Function(c As clsTokow) c.Кабел_Брой_Фаза, "HandleParallelCablesChange"},
            New Object() {"Съседни кабели (група):", "бр.", "Text", Function(c As clsTokow) c.Кабел_Брой_Група, "HandleGroupCablesChange"},
            New Object() {"Тип кабел", "---", "Combo", Function(c As clsTokow) c.Кабел_Тип, "HandleCableTypeChange"},
            New Object() {"Сечение", "mm²", "Text", Function(c As clsTokow) c.Кабел_Сечение, "HandleCableSectionChange"},
            New Object() {"---------", "", "Text", "", ""},
            New Object() {"Фаза", "", "Text", Function(c As clsTokow) c.Фаза, "HandlePhaseChange"},
            New Object() {"Консуматор", "---", "Text", Function(c As clsTokow) c.Консуматор, "HandleConsumerChange"},
            New Object() {"предназначение", "---", "Text", Function(c As clsTokow) c.предназначение, "HandlePurposeChange"},
            New Object() {"Управление", "---", "Combo", Function(c As clsTokow) c.Управление, "HandleControlChange"},
            New Object() {"---------", "", "Text", "", ""},
            New Object() {"Шина", "---", "Check", Function(c As clsTokow) c.Шина, "HandleBusbarChange"},
            New Object() {"Постави ДТЗ (RCD)", "---", "Check", Function(c As clsTokow) c.ДТЗ_RCD, "HandleRcdToggleChange"}
        }
        End Get
    End Property

    ''' <summary>
    ''' Създава и конфигурира основната структура на DataGridView за показване на електрически табла и кръгове.
    ''' Изграждат се фиксирани колони (Параметър, Мерна единица, ОБЩО) и динамични колони според rowData.
    ''' Клетките се генерират според тип (ComboBox, CheckBox, TextBox), след което се прилага визуално форматиране.
    ''' </summary>
    Public Sub InitializeGridStructure()
        ' Изчистване на старата структура
        _dgv.Columns.Clear()
        _dgv.Rows.Clear()
        _dgv.RowHeadersVisible = False
        _dgv.SelectionMode = DataGridViewSelectionMode.CellSelect
        ' Сменя синия фон на селекцията за целия грид на лек, незабележим цвят или сиво
        _dgv.DefaultCellStyle.SelectionBackColor = Color.White
        _dgv.DefaultCellStyle.SelectionForeColor = Color.Black
        ' =====================================================
        ' 1. ПЪРВА КОЛОНА: Параметри (описателна колона)
        ' =====================================================
        Dim colParam As New DataGridViewTextBoxColumn()
        colParam.Name = "colParameter"
        colParam.HeaderText = "Параметър"
        colParam.Width = 200
        colParam.Frozen = True
        colParam.DefaultCellStyle.Font = New Drawing.Font("Arial", 10, FontStyle.Bold)
        colParam.DefaultCellStyle.BackColor = Color.FromArgb(200, 220, 255)
        colParam.SortMode = DataGridViewColumnSortMode.NotSortable
        _dgv.Columns.Add(colParam)
        ' =====================================================
        ' 2. ВТОРА КОЛОНА: Мерни единици
        ' =====================================================
        Dim colUnit As New DataGridViewTextBoxColumn()
        colUnit.Name = "colUnit"
        colUnit.HeaderText = ""
        colUnit.Width = 50
        colUnit.Frozen = True
        colUnit.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
        colUnit.DefaultCellStyle.Font = New Drawing.Font("Arial", 10, FontStyle.Italic)
        colUnit.DefaultCellStyle.ForeColor = Color.Gray
        colUnit.SortMode = DataGridViewColumnSortMode.NotSortable
        _dgv.Columns.Add(colUnit)
        ' =====================================================
        ' 3. КОЛОНА: ОБЩО (резултатна колона)
        ' =====================================================
        Dim colTotal As New DataGridViewTextBoxColumn()
        colTotal.Name = "colTotal"
        colTotal.HeaderText = "ОБЩО"
        colTotal.Width = 130
        colTotal.DefaultCellStyle.Font = New Drawing.Font("Arial", 10, FontStyle.Bold)
        colTotal.DefaultCellStyle.BackColor = Color.FromArgb(230, 240, 255)
        colTotal.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
        colTotal.SortMode = DataGridViewColumnSortMode.NotSortable
        _dgv.Columns.Add(colTotal)
        ' =====================================================
        ' 4. РЕДОВЕ: попълване от rowData шаблона
        ' =====================================================
        For Each row As Object() In rowTemplate
            Dim dgvRow As New DataGridViewRow()
            dgvRow.CreateCells(_dgv)
            ' Параметър
            dgvRow.Cells(0).Value = row(0)
            ' Мерна единица
            dgvRow.Cells(1).Value = row(1)
            ' Тип на клетките за останалите колони
            Dim cellType As String = row(2)
            ' Генериране на клетки за динамичните колони
            For colIndex As Integer = 2 To _dgv.Columns.Count - 2
                Dim cell As DataGridViewCell
                Select Case cellType
                    Case "Combo"
                        cell = New DataGridViewComboBoxCell()
                    Case "Check"
                        cell = New DataGridViewCheckBoxCell()
                    Case Else
                        cell = New DataGridViewTextBoxCell()
                End Select
                cell.Style.Alignment = DataGridViewContentAlignment.MiddleCenter
                dgvRow.Cells(colIndex) = cell
            Next
            ' =====================================================
            ' Оцветяване на редове според типа параметър
            ' =====================================================
            Select Case row(0).ToString()
                Case "---------"
                    dgvRow.DefaultCellStyle.BackColor = Color.FromArgb(220, 220, 220)
                Case "Прекъсвач", "ДТЗ (RCD)", "Кабел"
                    dgvRow.DefaultCellStyle.BackColor = Color.FromArgb(180, 200, 255)
                    dgvRow.DefaultCellStyle.Font = New Drawing.Font("Arial", 10, FontStyle.Bold)
                Case Else
                    ' стандартен стил
            End Select
            _dgv.Rows.Add(dgvRow)
        Next
        ' =====================================================
        ' 5. НАСТРОЙКИ
        ' =====================================================
        _dgv.AllowUserToAddRows = False                                    ' Забранява на потребителя да добавя празен нов ред в края на таблицата
        _dgv.AllowUserToDeleteRows = False                                 ' Забранява на потребителя да изтрива редове с натискане на Delete
        _dgv.ReadOnly = False                                              ' Позволява редакция на клетките (важно за ComboBox и CheckBox)
        _dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None    ' Изключва автоматичното оразмеряване (разчита на зададен Width)
        _dgv.ColumnHeadersDefaultCellStyle.Font = New Drawing.Font("Arial", 10, FontStyle.Bold) ' Задава шрифт Bold за заглавния ред
        _dgv.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter ' Центрира текста в заглавията на колоните
        _dgv.ColumnHeadersHeight = 25                                      ' Фиксира височината на заглавната лента на 170 пиксела
        _dgv.RowTemplate.Height = 25                                       ' Задава стандартна височина на всеки нов ред с данни
        _dgv.BackgroundColor = Color.White                                 ' Променя цвета на фона на самата контрола (зад редовете) на бял
        _dgv.GridColor = Color.Gray                                        ' Задава сив цвят за линиите на мрежата между клетките
        _dgv.BorderStyle = BorderStyle.Fixed3D                             ' Прави рамката на цялата таблица да изглежда обемна (3D)
        _dgv.CellBorderStyle = DataGridViewCellBorderStyle.Single          ' Задава единична тънка линия за граница между отделните клетки
    End Sub
    ''' <summary>
    ''' Изгражда и визуализира структурата на избраното табло в DataGridView.
    '''
    ''' Процедурата изчиства предишното съдържание,
    ''' създава колони за всички токови кръгове на таблото
    ''' и накрая добавя колоната "ОБЩО".
    '''
    ''' Всяка създадена колона преминава през:
    ''' - изграждане на структурата
    ''' - зареждане на ComboBox опциите
    ''' - попълване на реалните данни
    '''
    ''' По този начин цялото табло се визуализира
    ''' чрез еднаква логика както за токовите кръгове,
    ''' така и за общите параметри на таблото.
    ''' </summary>
    ''' <param name="selectedObject">
    ''' Избраният обект от тип clsTokow, представляващ таблото, 
    ''' което трябва да бъде визуализирано.
    '''
    ''' От него се извличат:
    ''' - токовите кръгове
    ''' - общите параметри на таблото
    ''' </param>
    Public Sub DisplayBoardStructure(ByVal selectedObject As clsTokow)
        ' 1. Защита: Ако няма избран обект, няма какво да изобразяваме
        If selectedObject Is Nothing Then Exit Sub
        ' Запазваме последната видима колона преди презареждането
        Dim lastVisibleColumnName As String = Nothing

        For i As Integer = _dgv.Columns.Count - 1 To 0 Step -1
            If _dgv.Columns(i).Visible Then
                lastVisibleColumnName = _dgv.Columns(i).Name
                Exit For
            End If
        Next
        ' 2. Изчистваме абсолютно всичко след първите две колони (Параметър и Мярка)
        ' Така излитат и старите кръгове, и старата колона ОБЩО на един замах
        For i As Integer = _dgv.Columns.Count - 1 To 2 Step -1
            _dgv.Columns.RemoveAt(i)
        Next
        ' 3. Взимаме токовите кръгове за това табло БЕЗ ТАБЛАТА КЪМ НЕГО
        Dim circuitsList As List(Of clsTokow) = selectedObject.GetMyCircuits()
        Dim disconnectorList As List(Of clsTokow) = circuitsList.Where(Function(c) c.Device = "Разединител").ToList()
        ' 3. АКО ИМА РАЗЕДИНИТЕЛ: Едва тогава "мъчим компа" да дели и пренарежда шините!
        If disconnectorList.Count > 0 Then
            Dim busTrueCircuits As List(Of clsTokow) = circuitsList.Where(Function(c) c.Шина = True AndAlso
                                                                          c.Device <> "Разединител").ToList()
            Dim busFalseCircuits As List(Of clsTokow) = circuitsList.Where(Function(c) c.Шина = False AndAlso
                                                                           c.Device <> "Разединител").ToList()
            ' Сглобяваме пренаредения списък
            circuitsList = New List(Of clsTokow)()
            circuitsList.AddRange(busTrueCircuits)
            circuitsList.AddRange(disconnectorList)
            circuitsList.AddRange(busFalseCircuits)
        End If
        ' 4. ПЪРВИ ЦИКЪЛ: Добавяме и пълним колоните за всеки токов кръг (ако има такива)
        If circuitsList IsNot Nothing Then
            For Each circuit As clsTokow In circuitsList
                ' Извикваме споделения майстор
                CreateAndFillColumn(circuit)
            Next
        End If

        ' 5. ДОБАВЯНЕ НА ДЪЩЕРНИТЕ ТАБЛА
        Dim childPanels As List(Of clsTokow) = AppSettings.ListTokow _
    .Where(Function(p) String.Equals(p.Device, "Табло", StringComparison.OrdinalIgnoreCase) AndAlso
                      String.Equals(p.BuildingName, selectedObject.BuildingName, StringComparison.OrdinalIgnoreCase) AndAlso
                      String.Equals(p.Табло_Родител, selectedObject.Tablo, StringComparison.OrdinalIgnoreCase) AndAlso
                      String.Equals(p.ТоковКръг, "ОБЩО", StringComparison.OrdinalIgnoreCase)) _
    .GroupBy(Function(p) p.Tablo, StringComparer.OrdinalIgnoreCase) _
    .Select(Function(g) g.First()) _
    .ToList()

        For Each childPanel As clsTokow In childPanels
            CreateAndFillColumn(childPanel, True)
        Next

        ' 5. ФИНАЛЕН АКОРД: Добавяме и пълним колоната за ОБЩО
        ' Гарантираме, че за ОБЩО винаги подаваме обекта "Табло", а не Разединителя
        Dim mainBoardObject As clsTokow = AppSettings.ListTokow.FirstOrDefault(
            Function(c) c.BuildingName = selectedObject.BuildingName AndAlso
                        c.Tablo = selectedObject.Tablo AndAlso
                        c.Device = "Табло"
        )
        CreateAndFillColumn(mainBoardObject)
        ' Възстановяваме хоризонталната позиция на DataGridView
        If Not String.IsNullOrEmpty(lastVisibleColumnName) AndAlso
           _dgv.Columns.Contains(lastVisibleColumnName) AndAlso
           _dgv.Columns(lastVisibleColumnName).Visible Then

            _dgv.FirstDisplayedScrollingColumnIndex =
                _dgv.Columns(lastVisibleColumnName).Index
        End If
    End Sub
    ''' <summary>
    ''' Зарежда възможните стойности в конкретна ComboBox клетка
    ''' според параметъра и данните на текущия токов кръг.
    '''
    ''' Процедурата анализира характеристиките на circuit
    ''' и динамично зарежда подходящите опции от съответните каталози.
    '''
    ''' Поддържа:
    ''' - прекъсвачи
    ''' - разединители
    ''' - кабели
    ''' - начини на монтаж
    ''' - начини на полагане
    ''' - управление
    '''
    ''' Използва текущите параметри на кръга
    ''' (тип апарат, номинален ток и брой полюси)
    ''' за филтриране на допустимите стойности.
    '''
    ''' Всяка ComboBox клетка получава начална стойност "---",
    ''' която служи като неутрален избор при липсващи данни
    ''' или когато все още няма избрана стойност.
    ''' </summary>
    ''' <param name="colIndex">
    ''' Индекс на колоната в DataGridView,
    ''' представяща текущия токов кръг.
    ''' </param>
    ''' <param name="rowIndex">
    ''' Индекс на реда в DataGridView,
    ''' определящ кой параметър се обработва.
    ''' </param>
    ''' <param name="parameterName">
    ''' Име на параметъра, за който трябва
    ''' да бъдат заредени възможните стойности.
    '''
    ''' Примери:
    ''' - Тип на апарата
    ''' - Номинален ток
    ''' - Крива
    ''' - Защитен блок
    ''' - Тип кабел
    ''' - Управление
    ''' </param>
    ''' <param name="circuit">
    ''' Обектът clsTokow, съдържащ текущите данни
    ''' за обработвания токов кръг.
    '''
    ''' Използва се за определяне на филтрите,
    ''' които се прилагат към каталозите.
    ''' </param>
    Private Sub PopulateComboBoxItems(ByVal colIndex As Integer,
                                      ByVal rowIndex As Integer,
                                      ByVal parameterName As String,
                                      ByVal circuit As clsTokow)
        ' Извличаме клетката директно от грида и я кастваме към ComboBoxCell
        Dim comboCell As DataGridViewComboBoxCell = DirectCast(_dgv.Rows(rowIndex).Cells(colIndex), DataGridViewComboBoxCell)
        comboCell.Items.Clear()
        comboCell.Items.Add("---") ' Опция по подразбиране

        ' 1. Вземане на текущите филтри от обекта
        Dim currentPoles As String = If(circuit.Брой_Полюси > 0, circuit.Брой_Полюси.ToString() & "p", "1p")

        ' 2. Определяне дали работим с колоната ОБЩО на текущото табло
        Dim isBoardTotal As Boolean = _dgv.Columns(colIndex).Name.StartsWith("colTotal|", StringComparison.OrdinalIgnoreCase)

        ' 3. Определяне на каталога
        Dim isDisconnector As Boolean = isBoardTotal OrElse
                                String.Equals(circuit.Device, "Разединител", StringComparison.OrdinalIgnoreCase)

        ' 4. Вземане на правилните характеристики на апарата
        Dim currentApparatusType As String
        Dim currentIn As String

        If isDisconnector Then
            currentApparatusType = circuit.Disconnector_Тип_Апарат
            currentIn = circuit.Disconnector_Номинален_Ток
        Else
            currentApparatusType = circuit.Breaker_Тип_Апарат
            currentIn = circuit.Breaker_Номинален_Ток
        End If
        ' 3. Наливане на опциите според параметъра
        Select Case parameterName
            Case "Тип на апарата"
                If isDisconnector Then
                    comboCell.Items.AddRange(_disconnectorCatalog.GetUniqueDisconnectorTypes(currentIn, currentPoles).ToArray())
                Else
                    comboCell.Items.AddRange(_breakerCatalog.GetUniqueBreakerTypes(currentIn, currentPoles).ToArray())
                End If
            Case "Номинален ток"
                If isDisconnector Then
                    comboCell.Items.AddRange(_disconnectorCatalog.GetUniqueDisconnectorCurrents(currentApparatusType, currentPoles).ToArray())
                Else
                    comboCell.Items.AddRange(_breakerCatalog.GetUniqueBreakerCurrents(currentApparatusType, currentPoles).ToArray())
                End If
            Case "Крива"
                If Not isDisconnector Then
                    comboCell.Items.AddRange(_breakerCatalog.GetUniqueBreakerCurves(currentApparatusType, currentPoles).ToArray())
                End If
            Case "Защитен блок"
                If Not isDisconnector Then
                    comboCell.Items.AddRange(_breakerCatalog.GetUniqueBreakerUnits(currentApparatusType, currentPoles).ToArray())
                End If
        ' --- Кабели и Управление ---
            Case "Тип кабел"
                comboCell.Items.AddRange(_ComboItems_cableType.ToArray())
            Case "Начин на монтаж"
                comboCell.Items.AddRange(_ComboItems_cableInstallation.ToArray())
            Case "Начин на полагане"
                comboCell.Items.AddRange(_ComboItems_cableEnvironment.ToArray())
            Case "Управление"
                comboCell.Items.AddRange(_ComboItems_control.ToArray())
        End Select
    End Sub
    ''' <summary>
    ''' Създава нова колона в DataGridView и я попълва
    ''' с данните от подадения токов кръг.
    '''
    ''' Процедурата изпълнява целия процес по изграждане
    ''' на една колона:
    '''
    ''' 1. Определя име и заглавие на колоната.
    ''' 2. Създава колоната в DataGridView.
    ''' 3. Настройва типовете клетки според rowTemplate.
    ''' 4. Зарежда необходимите каталожни данни в ComboBox клетките.
    ''' 5. Попълва реалните стойности от обекта circuit.
    '''
    ''' Ако ТоковКръг е празен, колоната се третира
    ''' като обща колона за таблото и се именува "ОБЩО".
    '''
    ''' Използва се при динамично изграждане на таблицата,
    ''' където всяка колона представя отделен токов кръг.
    ''' </summary>
    ''' <param name="circuit">
    ''' Обект от тип clsTokow, съдържащ данните
    ''' за токовия кръг, който ще бъде визуализиран
    ''' в новосъздадената колона.
    '''
    ''' Ако параметърът е Nothing,
    ''' процедурата прекратява изпълнението си.
    ''' </param>
    Private Sub CreateAndFillColumn(ByVal circuit As clsTokow,
                                Optional ByVal isChildBoard As Boolean = False)
        If circuit Is Nothing Then Exit Sub
        ' 1. Определяме името и заглавието на колоната спрямо обекта
        Dim columnName As String = ""
        Dim columnHeader As String = ""
        Dim NameColumn As String = circuit.Tablo & "|" & circuit.BuildingName

        'If circuit.Device = "Табло" Then
        '    columnName = "colTotal|" & NameColumn
        '    columnHeader = "ОБЩО"
        'Else
        '    ' Ако има име (напр. "Кръг 1"), правим динамично име на колоната
        '    columnName = "col|" & NameColumn & "|" & circuit.ТоковКръг
        '    columnHeader = circuit.ТоковКръг
        'End If

        If isChildBoard Then
            ' ДЪЩЕРНО ТАБЛО
            columnName = "col|" & NameColumn & "|ОБЩО"
            columnHeader = circuit.Tablo
        ElseIf circuit.Device = "Табло" Then
            ' ТЕКУЩО ТАБЛО
            columnName = "colTotal|" & NameColumn
            columnHeader = "ОБЩО"
        Else
            ' ОБИКНОВЕН ТОКОВ КРЪГ
            columnName = "col|" & NameColumn & "|" & circuit.ТоковКръг
            columnHeader = circuit.ТоковКръг
        End If

        ' 2. Създаваме самата колона в края на Grid-a
        Dim newCol As New DataGridViewColumn()
        With newCol
            .Name = columnName
            .HeaderText = columnHeader
            .CellTemplate = New DataGridViewTextBoxCell()
            .DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
            Select Case True
                Case columnName.Contains("Шина")
                    .Width = 135
                    .DefaultCellStyle.Font = New Drawing.Font("Segoe UI", 11, FontStyle.Bold)
                Case columnName.Contains("colTotal")
                    .Width = 135
                    .DefaultCellStyle.Font = New Drawing.Font("Segoe UI", 11, FontStyle.Bold)
                Case Else
                    .Width = 110
                    .DefaultCellStyle.Font = New Drawing.Font("Segoe UI", 11, FontStyle.Regular)
            End Select
            .SortMode = DataGridViewColumnSortMode.NotSortable
        End With
        Dim colIndex As Integer = _dgv.Columns.Add(newCol)
        ' 3. Структура: Конфигуриране на типовете клетки (Combo, Check, Text)
        SetupDataGridView_ColumnStructure(colIndex)
        ' 4. Каталози: Наливане на опциите в ComboBox клетките
        FillColumnComboBoxOptions(colIndex, circuit)
        ' 5. Данни: Наливане на реалните стойности от AutoCAD обекта
        FillColumnValues(colIndex, circuit)
    End Sub
    ''' <summary>
    ''' Изгражда структурата на клетките за конкретна колона
    ''' в DataGridView.
    '''
    ''' Според описанието в rowTemplate създава
    ''' подходящ тип клетка (TextBox, ComboBox или CheckBox),
    ''' прилага необходимото визуално оформление
    ''' и настройва специалните редове.
    '''
    ''' При обработка на колоната "ОБЩО"
    ''' използва различно форматиране,
    ''' за да се отличава визуално от останалите колони.
    '''
    ''' Използва се при създаване на нови колони,
    ''' преди зареждането на каталожните данни
    ''' и реалните стойности.
    ''' </summary>
    ''' <param name="colIndex">
    ''' Индекс на колоната в DataGridView,
    ''' за която ще бъде изградена структурата.
    ''' </param>
    Public Sub SetupDataGridView_ColumnStructure(ByVal colIndex As Integer)
        If colIndex < 0 OrElse colIndex >= _dgv.Columns.Count Then Exit Sub
        AppSettings.EnterGridUpdate()
        ' ВЗЕМАНЕ НА ИМЕТО НА КОЛОНАТА И ОПРЕДЕЛЯНЕ ДАЛИ Е "ОБЩО"
        Dim ColumnName As String = _dgv.Columns(colIndex).Name
        Dim isTotalColumn As Boolean = ColumnName.Contains("colTotal")

        ' Подготвяме шрифтовете предварително
        Dim fontRegular As New Drawing.Font("Segoe UI", 11, FontStyle.Regular)
        Dim fontBold As New Drawing.Font("Segoe UI", 11, FontStyle.Bold)

        For i As Integer = 0 To _dgv.Rows.Count - 1
            Dim dgvRow As DataGridViewRow = _dgv.Rows(i)
            If i >= rowTemplate.Count Then Continue For
            Dim data As Object() = rowTemplate(i)
            Dim parameterName As String = data(0).ToString()
            Dim cellType As String = data(2).ToString()

            Dim specialCell As DataGridViewCell

            Select Case cellType
                Case "Combo"
                    Dim comboCell As New DataGridViewComboBoxCell()
                    ' Запазваме обемния 3D вид
                    ' Обемна класическа визия
                    comboCell.FlatStyle = FlatStyle.Flat
                    comboCell.DisplayStyle = DataGridViewComboBoxDisplayStyle.ComboBox
                    ' === ЧИСТЕНЕ НА СИНИЯ БОРДЕР И ФОКУС ===
                    ' Казваме на клетката да използва стандартния бял цвят за фон, 
                    ' дори когато е маркирана или на фокус, за да не светва в синьо
                    comboCell.Style.SelectionBackColor = Color.White
                    comboCell.Style.SelectionForeColor = Color.Black
                    ' Центриране на текста в комбото
                    comboCell.Style.Alignment = DataGridViewContentAlignment.MiddleCenter
                    specialCell = comboCell
                Case "Check"
                    specialCell = New DataGridViewCheckBoxCell()
                    specialCell.Style.Alignment = DataGridViewContentAlignment.MiddleCenter
                    specialCell.Value = False
                Case Else
                    specialCell = New DataGridViewTextBoxCell()
                    ' РЕАЛНО ЦЕНТРИРАНЕ НА ТЕКСТА ЗА ТЕКСТОВИТЕ КЛЕТКИ:
                    specialCell.Style.Alignment = DataGridViewContentAlignment.MiddleCenter
            End Select
            ' ПОДДЪРЖАНЕ НА ШРИФТА: Задължително го пренабиваме на клетъчно ниво
            If isTotalColumn Then
                specialCell.Style.Font = New Drawing.Font("Segoe UI", 11, FontStyle.Bold)
            Else
                specialCell.Style.Font = New Drawing.Font("Segoe UI", 11, FontStyle.Regular)
            End If
            ' Записваме клетката в реалния ред
            dgvRow.Cells(colIndex) = specialCell
            ' Визуално форматиране за разделителите
            If parameterName = "---------" Then
                specialCell.Style.BackColor = Color.FromArgb(220, 220, 220)
                specialCell.ReadOnly = True
                specialCell.Value = ""
            End If
            ' Заглавните редове също ги заключваме да са ReadOnly за сигурност
            Dim readOnlyParams As String() = {"Прекъсвач",
                                              "ДТЗ (RCD)",
                                              "Кабел",
                                              "Фаза",
                                              "Инст. мощност",
                                              "Брой контакти",
                                              "Брой лампи",
                                              "Брой полюси"}
            If readOnlyParams.Contains(parameterName) Then
                specialCell.ReadOnly = True
            End If
        Next
        AppSettings.ExitGridUpdate()
    End Sub
    ''' <summary>
    ''' Попълва наличните стойности в ComboBox клетките
    ''' за конкретна колона от DataGridView.
    '''
    ''' Процедурата обхожда редовете, описани в rowTemplate,
    ''' и проверява кои от тях са дефинирани като ComboBox клетки.
    '''
    ''' За всяка намерена ComboBox клетка извиква
    ''' PopulateComboBoxItems, която зарежда подходящите
    ''' стойности според параметъра и данните на текущия токов кръг.
    '''
    ''' Използва се преди задаване на реалните стойности,
    ''' за да се гарантира, че ComboBox клетките вече съдържат
    ''' необходимите елементи за избор.
    ''' </summary>
    Private Sub FillColumnComboBoxOptions(ByVal colIndex As Integer, ByVal circuit As clsTokow)
        For rowIndex As Integer = 0 To _dgv.Rows.Count - 1
            If rowIndex >= rowTemplate.Count Then Continue For
            Dim data As Object() = rowTemplate(rowIndex)
            Dim parameterName As String = data(0).ToString()
            Dim cellType As String = data(2).ToString()
            ' Пълним списъците само ако клетката е Combo
            If cellType = "Combo" Then
                PopulateComboBoxItems(colIndex, rowIndex, parameterName, circuit)
            End If
        Next
    End Sub
    ''' <summary>
    ''' Попълва една колона от DataGridView с данните на конкретен токов кръг.
    '''
    ''' Процедурата използва rowTemplate като описание на редовете
    ''' и чрез делегатите в него извлича съответните стойности
    ''' от подадения обект circuit.
    '''
    ''' Поддържа различни типове клетки:
    ''' - ComboBox клетки
    ''' - CheckBox клетки
    ''' - стандартни текстови клетки
    '''
    ''' При ComboBox клетките се извършва проверка дали стойността
    ''' съществува в заредения списък от елементи. Ако липсва,
    ''' се задава резервна стойност "---".
    '''
    ''' Използва се при зареждане на съществуващи данни в DataGridView,
    ''' когато всяка колона представя отделен токов кръг,
    ''' а всеки ред представя конкретен параметър от този кръг.
    ''' </summary>
    Private Sub FillColumnValues(ByVal colIndex As Integer, ByVal circuit As clsTokow)
        Try
            For rowIndex As Integer = 0 To _dgv.Rows.Count - 1
                If rowIndex >= rowTemplate.Count Then Continue For
                Dim data As Object() = rowTemplate(rowIndex)
                Dim cellType As String = data(2).ToString()
                Dim rawValue As Object = Nothing
                ' ПРОВЕРКА: Дали на позиция 3 имаме реална функция (Делегат)
                If data.Length > 3 AndAlso TypeOf data(3) Is [Delegate] Then
                    Dim resolver As [Delegate] = DirectCast(data(3), [Delegate])
                    rawValue = resolver.DynamicInvoke(circuit)
                Else
                    ' Ако не е делегат (а е текст, например за разделител или празен ред),
                    ' просто вземаме самия текст или го оставяме празно
                    rawValue = If(data.Length > 3, data(3), "")
                End If
                ' 1. Определяме вида на параметъра и колоната
                Dim parameterName As String = data(0).ToString()
                Dim isBoardTotal As Boolean =
                _dgv.Columns(colIndex).Name.StartsWith(
                    "colTotal|",
                    StringComparison.OrdinalIgnoreCase)
                ' Само колоната ОБЩО използва данните за разединител
                Dim isDisconnector As Boolean = isBoardTotal
                ' 2. Зареждаме правилните стойности
                Select Case parameterName
                    Case "Тип на апарата"
                        If isDisconnector Then
                            rawValue = circuit.Disconnector_Тип_Апарат
                        Else
                            rawValue = circuit.Breaker_Тип_Апарат
                        End If
                    Case "Номинален ток"
                        If isDisconnector Then
                            rawValue = circuit.Disconnector_Номинален_Ток
                        Else
                            rawValue = circuit.Breaker_Номинален_Ток
                        End If
                    Case "Изкл. възможн.", "Крива", "Защитен блок"
                        If isDisconnector Then rawValue = ""
                End Select
                ' 3. Специално представяне на дъщерно табло в родителското табло
                If Not isBoardTotal AndAlso
               String.Equals(circuit.Device, "Табло",
                             StringComparison.OrdinalIgnoreCase) Then
                    Select Case parameterName.Trim().ToLowerInvariant()
                        Case "консуматор"
                            rawValue = "Табло"
                        Case "предназначение"
                            rawValue = ChrW(34) & circuit.Tablo & ChrW(34)
                    End Select
                End If
                ' 4. Записваме стойността в клетката
                Dim targetCell As DataGridViewCell = _dgv.Rows(rowIndex).Cells(colIndex)
                If cellType = "Combo" Then
                    Dim comboCell = DirectCast(targetCell, DataGridViewComboBoxCell)
                    Dim valStr As String = If(rawValue IsNot Nothing, rawValue.ToString(), "")
                    ' Избираме стойността, ако я има в заредения каталог
                    If comboCell.Items.Contains(valStr) Then
                        comboCell.Value = valStr
                    Else
                        comboCell.Value = "---"
                    End If
                ElseIf cellType = "Check" Then
                    If TypeOf rawValue Is Boolean Then
                        targetCell.Value = DirectCast(rawValue, Boolean)
                    Else
                        targetCell.Value = False
                    End If
                Else
                    targetCell.Value = rawValue
                End If
            Next
        Catch ex As Exception
        End Try
    End Sub
    ''' <summary>
    ''' Обработва промяна на стойност в клетка от DataGridView.
    '''
    ''' Определя кой параметър е променен,
    ''' намира съответния токов кръг,
    ''' извършва обновяване на данните
    ''' и актуализира визуализацията на колоната.
    '''
    ''' Използва информацията от rowTemplate
    ''' и структурата на имената на колоните,
    ''' за да свърже редакцията в потребителския интерфейс
    ''' с конкретен обект от модела на данните.
    ''' </summary>
    Public Sub ProcessCellValueChanged(ByVal rowIndex As Integer, ByVal colIndex As Integer, ByVal newValue As String)
        ' 1. Защита: Проверяваме дали индексът съответства на нашия шаблон
        If rowTemplate Is Nothing OrElse rowIndex >= rowTemplate.Count Then Exit Sub
        ' 2. Намираме името на параметъра от нашия собствен шаблон
        Dim data As Object() = rowTemplate(rowIndex)
        ' Ако масивът е къс или на позиция 4 няма нищо, или е празен низ -> излизаме ВЕДНАГА!
        If data.Length <= 4 OrElse
           data(4) Is Nothing OrElse
           String.IsNullOrEmpty(data(4).ToString()) Then Exit Sub
        ' Щом кодът премине защитата, си взимаме името на процедурата за изпълнение
        Dim procedureToExecute As String = data(4).ToString()

        Dim parameterName As String = data(0).ToString()
        ' ====================================================================
        ' СЛЕДВАЩА СТЪПКА: ИЗВЛИЧАНЕ НА ИМЕНАТА ОТ КОЛОНАТА
        ' ====================================================================
        ' А. Взимаме физическото име на колоната по нейния индекс
        Dim columnName As String = _dgv.Columns(colIndex).Name
        ' Г. Разделяме останалия текст по символа "|"
        Dim nameParts As String() = columnName.Split("|"c)
        Dim isBoardTotal As Boolean = nameParts(0).Equals("colTotal", StringComparison.OrdinalIgnoreCase)
        ' Декларираме си променливите предварително, за да са достъпни надолу в кода
        Dim extractedTablo As String = ""
        Dim extractedBuilding As String = ""
        Dim extractedCircuit As String = ""
        ' В. ПРОВЕРКА: Дали колоната НЕ Е сумарна
        If nameParts(0) <> "colTotal" Then
            ' Записваме ги в отделни променливи
            extractedTablo = nameParts(1)        ' Име на таблото
            extractedBuilding = nameParts(2)     ' Име на сградата
            extractedCircuit = nameParts(3)      ' Име на токовия кръг
        Else
            extractedTablo = nameParts(1)        ' Име на таблото
            extractedBuilding = nameParts(2)     ' Име на сградата
            extractedCircuit = "ОБЩО"            ' Име на токовия кръг
        End If
        '' Намираме 100% точния обект по трите критерия наведнъж
        'Dim currentCircuit As clsTokow = AppSettings.ListTokow.FirstOrDefault(
        '                                 Function(c) c.Tablo = extractedTablo AndAlso
        '                                 c.BuildingName = extractedBuilding AndAlso
        '                                 c.ТоковКръг = extractedCircuit
        '                                 )
        ' Намираме точния обект по трите критерия
        Dim currentCircuit As clsTokow = AppSettings.ListTokow.FirstOrDefault(
                              Function(c) c.Tablo = extractedTablo AndAlso
                              c.BuildingName = extractedBuilding AndAlso
                              c.ТоковКръг = extractedCircuit AndAlso
                              (extractedCircuit <> "ОБЩО" OrElse c.Device = "Табло")
)
        _changeManager.UpdateCircuitProperty(currentCircuit, procedureToExecute, newValue, isBoardTotal)
        FillColumnValues(colIndex, currentCircuit)
    End Sub
    ''' <summary>
    ''' Обновява автоматично изчисляемите параметри
    ''' на ДТЗ (RCD) за всички токови кръгове в таблото.
    '''
    ''' Процедурата обхожда редовете, свързани с ДТЗ,
    ''' преизчислява необходимите стойности
    ''' и актуализира съответните клетки в DataGridView.
    '''
    ''' Работи само с колоните, представящи
    ''' реални токови кръгове, като използва
    ''' подадения списък с обекти clsTokow.
    '''
    ''' По време на обновяването запазва
    ''' текущата позиция на хоризонталния скрол,
    ''' за да не се нарушава работата на потребителя.
    ''' </summary>
    ''' <param name="panelCircuits">
    ''' Списък с токовите кръгове на текущото табло, 
    ''' използван за преизчисляване и обновяване на данните.
    ''' </param>
    Public Sub UpdateRcdGridValues(ByVal panelCircuits As List(Of clsTokow))
        ' Защита против безкраен цикъл: 
        ' Изпълняваме процедурата САМО ако IsGridLoading е False (т.е. когато тече контролирано софтуерно обновяване)
        'If AppSettings.IsGridLoading Then Exit Sub
        ' 1. БЕЗОПАСНОСТ: Ако списъкът е празен, няма какво да обновяваме
        If panelCircuits Is Nothing OrElse panelCircuits.Count = 0 Then Exit Sub
        ' 2. ДЕФИНИРАНЕ НА ТОЧНИЯ СПИСЪК СЪС ЗАГЛАВИЯ ЗА ДТЗ ГРУПАТА
        Dim rcdRowTitles As New List(Of String) From {
                            "ДТЗ Нула",
                            "Вид на апарата",
                            "Клас на апарата",
                            "ДТЗ(RCD) Ном. ток",
                            "Чувствителност",
                            "ДТЗ(RCD) полюси"
        }
        ' 3. ЗАПАЗВАМЕ КОМФОРТА НА ПОТРЕБИТЕЛЯ (Позицията на скрола)
        Dim currentFirstVisibleColumn As Integer = _dgv.FirstDisplayedScrollingColumnIndex
        ' 4. ВЪНШЕН ЦИКЪЛ: Обхождаме абсолютно всички редове в шаблона (Вертикално)
        For r As Integer = 0 To rowTemplate.Count - 1
            Dim rowData As Object() = rowTemplate(r)
            ' Взимаме заглавието на текущия ред (първия елемент)
            Dim currentTitle As String = rowData(0).ToString()
            ' ПРОВЕРКА 1: Този ред част ли е от нашето ДТЗ семейство?
            If rcdRowTitles.Contains(currentTitle) Then
                ' Защита: Ако редът е просто заглавен (като "ДТЗ (RCD)") и няма функция на позиция 3, го пропускаме
                If rowData.Length <= 3 OrElse
                    rowData(3) Is Nothing OrElse
                    String.IsNullOrEmpty(rowData(3).ToString()) Then
                    Continue For
                End If
                ' Взимаме изчислителната функция (делегата) за този конкретен ред
                Dim valueFunction As [Delegate] = CType(rowData(3), [Delegate])
                ' 5. ВЪТРЕШЕН ЦИКЪЛ: Обхождаме всички колони на екрана (Хоризонтално)
                For col As Integer = 0 To _dgv.ColumnCount - 1
                    Dim columnName As String = _dgv.Columns(col).Name
                    ' Разделяме името на колоната по твоя точен разделител "|"
                    Dim nameParts As String() = columnName.Split("|"c)
                    ' ПРОВЕРКА 2: Дали колоната е редовен токов кръг (започва с "col")
                    If nameParts(0) = "col" Then
                        ' Взимаме името на токовия кръг от позиция 3 в името на колоната
                        Dim circuitName As String = nameParts(3)
                        ' ПРОВЕРКА 3: Намираме съответния обект директно от подаденото табло (panelCircuits)
                        Dim currentCircuit As clsTokow = panelCircuits.FirstOrDefault(Function(c) c.ТоковКръг = circuitName)
                        ' Ако обектът съществува в това табло, преизчисляваме стойността и я отпечатваме
                        If currentCircuit IsNot Nothing Then
                            Dim updatedValue As Object = valueFunction.DynamicInvoke(currentCircuit)
                            _dgv.Rows(r).Cells(col).Value = If(updatedValue IsNot Nothing OrElse
                                                               updatedValue = "0", updatedValue.ToString(), " ")
                        End If
                    End If
                Next ' Край на колоните
            End If
        Next ' Край на редовете
        ' 6. ВЪЗСТАНОВЯВАМЕ ПОЗИЦИЯТА НА СКРОЛА (Екранът не мърда)
        If currentFirstVisibleColumn >= 0 AndAlso
           currentFirstVisibleColumn < _dgv.ColumnCount Then
            _dgv.FirstDisplayedScrollingColumnIndex = currentFirstVisibleColumn
        End If
    End Sub
End Class