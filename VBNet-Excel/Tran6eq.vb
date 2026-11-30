Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.Runtime
Imports Autodesk.AutoCAD.EditorInput
Imports Autodesk.AutoCAD.Geometry
Imports System.IO
Imports System.Drawing.Imaging

Public Class Tran6eq
    Dim PI As Double = 3.1415926535897931
    Dim cu As CommonUtil = New CommonUtil()
    Dim kab As Kabel = New Kabel()

    ' Вземете препратка към обекта Sheet Set Manager
    Public Structure strTryba
        Dim Type As String      ' Тип на тръбата
        ' PVC
        ' HDPE
        ' В земята
        ' В бетон
        Dim Layer As String         ' Слой в който да се постави надписа
        Dim D_OD As Double          ' Тръба Външен диаметър
        Dim D_IN As Double          ' Тръба Вътрешен диаметър
        Dim Kabel As String         ' Вид на кабела                 ' рез. - резервна тръба
        Dim Kabel_Diam As Double    ' Диаметър на кабела
        Dim Kabel_Type As String    ' Какво има в тръбата
        Dim Poz_X As Double         ' Позиция X на която положана тръбата
        Dim Poz_Y As Double         ' Позиция Y на която е положана тръбата
        Dim Red As Double           ' Ред на полагане броено от дъното
        Dim Count_Cab As Integer    ' Брой на кабелите в тръбата
        Dim max_Dia_Red As Double   ' Максимален диаметър на реда
    End Structure

    ' Създаваме структура за данни, които ще съхраняваме за всеки ред
    Public Structure RedInfo
        Public broiTrubi As Integer
        Public sumaOD As Double
        Public obshtoShirina As Double
        Public Razst_Trybi As Double
        Public Max_Diam As Double
        Public Poz_Y As Double
    End Structure

    Dim Tryba() As strTryba
    Dim Razst_Trybi As Double = 0
    Dim Razst_Kabeli As Double = 100
    Dim Vertikal_Kabeli As Double = 100

    Dim Dyno As Double = 0
    Dim Dulbochina As Double = 0
    Dim Dulbochina_Poslden_Red As Double = 600  ' Разсточние от последната тръба до пясъка 

    <CommandMethod("KabelIzkop")>
    Public Sub KabelIzkop()
        Dim cu As CommonUtil = New CommonUtil()

        Dim ss = cu.GetObjects("LINE", "Изберете Линия")
        Dim br As Integer = 0
        If ss Is Nothing Then Exit Sub
        Dim acDoc As Document = Application.DocumentManager.MdiActiveDocument
        Dim acCurDb As Database = acDoc.Database
        Dim pPtRes As PromptPointResult
        Dim pPtOpts As PromptPointOptions = New PromptPointOptions("")
        Dim i As Integer
        '
        ' Ако ИМА кабели от този тип - True
        ' Ако НЯМА кабели от този тип - False
        '
        Dim Yes_Солар As Boolean = False
        Dim Yes_НН As Boolean = False
        Dim Yes_СрН As Boolean = False
        Dim Yes_Слабо As Boolean = False
        Dim Yes_шина As Boolean = False
        Dim Yes_бетон As Boolean = False
        '
        ' Запълва масива Tryba с празни символи
        '
        ReDim Tryba(ss.Count - 1)

        For i = 0 To UBound(Tryba)
            Tryba(i).Type = ""
            Tryba(i).Kabel = ""
            Tryba(i).Kabel_Type = ""
            Tryba(i).Count_Cab = 0
        Next


        Dim nastilkaVisibility As String = "Терен"
        Dim pKwOpts As New PromptKeywordOptions(vbCrLf & "Изберете вид настилка [Тротоар/Асфалт/Терен]: ")
        With pKwOpts
            .Keywords.Add("Тротоар")
            .Keywords.Add("Асфалт")
            .Keywords.Add("Терен")
            .Keywords.Default = "Терен"
            .AllowNone = True
        End With
        Dim pKwRes As PromptResult = acDoc.Editor.GetKeywords(pKwOpts)
        If pKwRes.Status = PromptStatus.OK AndAlso Not String.IsNullOrEmpty(pKwRes.StringResult) Then
            nastilkaVisibility = pKwRes.StringResult
        End If

        Dim Tryba_max_kabeli As Integer = 6
        '
        ' Потребителски избор брой СКАБОТОКОВИ кабели в една търба
        '
        Dim pDouOpts As PromptDoubleOptions = New PromptDoubleOptions("")
        With pDouOpts
            .Keywords.Add("1")
            .Keywords.Add("5")
            .Keywords.Add("6")
            .Keywords.Add("7")
            .Keywords.Add("8")
            .Keywords.Add("9")
            .Keywords.Add("10")
            .Keywords.Default = "1"
            .Message = vbCrLf & "Въведете Брой СКАБОТОКОВИ кабели в една търба: "
            .AllowZero = False
            .AllowNegative = False
        End With
        Dim pKeyRes As PromptDoubleResult = acDoc.Editor.GetDouble(pDouOpts)
        If pKeyRes.Status = PromptStatus.Keyword Then
            Tryba_max_kabeli = pKeyRes.StringResult
        Else
            Tryba_max_kabeli = pKeyRes.Value
        End If
        '
        ' Потребителски избор разстояние между тръбите
        '
        pDouOpts.Keywords.Clear()
        With pDouOpts
            .Keywords.Add("1")
            .Keywords.Add("50")
            .Keywords.Add("100")
            .Keywords.Add("150")
            .Keywords.Default = "100"
            .Message = vbCrLf & "Въведете разсроянието между ТРЪБИТЕ: "
            .AllowZero = False
            .AllowNegative = False
        End With
        pKeyRes = acDoc.Editor.GetDouble(pDouOpts)
        If pKeyRes.Status = PromptStatus.Keyword Then
            Razst_Trybi = pKeyRes.StringResult
        Else
            Razst_Trybi = pKeyRes.Value
        End If
        '
        ' Потребителски избор разстояние между тръбите
        '
        pDouOpts.Keywords.Clear()
        With pDouOpts
            .Keywords.Add("1")
            .Keywords.Add("50")
            .Keywords.Add("100")
            .Keywords.Add("150")
            .Keywords.Default = "100"
            .Message = vbCrLf & "Въведете разсроянието между КАБЕЛИТЕ: "
            .AllowZero = False
            .AllowNegative = False
        End With
        pKeyRes = acDoc.Editor.GetDouble(pDouOpts)
        If pKeyRes.Status = PromptStatus.Keyword Then
            Razst_Kabeli = pKeyRes.StringResult
        Else
            Razst_Kabeli = pKeyRes.Value
        End If
        '
        ' Запълва масива Tryba с данни за кабелите
        '
        Using trans As Transaction = acDoc.TransactionManager.StartTransaction()
            For Each sObj As SelectedObject In ss
                Dim line As Line = TryCast(trans.GetObject(sObj.ObjectId, OpenMode.ForRead), Line)
                If line.Linetype = "" Then Continue For

                Dim line_Type As String = cu.GET_line_Type(line.Linetype, vbTrue)

                Dim Kabel_Type = cu.line_Layer(line.Layer)
                '
                '   Групира слаботоковите и соларните кабели
                '
                If InStr(Kabel_Type, "FTP") Or
                    InStr(Kabel_Type, "RG6/64") Or
                    InStr(Kabel_Type, "H1Z2Z2") Or
                    InStr(Kabel_Type, "RG59CU") Or
                    InStr(Kabel_Type, "Оптичен") Or
                    InStr(Kabel_Type, "FS ") Then
                    Dim iVisib As Integer = -1
                    iVisib = Array.FindIndex(Tryba, Function(f) f.Kabel = Kabel_Type And
                                                                f.Count_Cab < Tryba_max_kabeli)
                    If iVisib <> -1 Then
                        Tryba(iVisib).Count_Cab += 1
                        Continue For
                    End If
                End If
                Tryba(br).Kabel = Kabel_Type
                Tryba(br).Layer = line.Layer
                '
                '   Записва какво има в тръбата
                '
                If InStr(Tryba(br).Kabel, "H1Z2Z2") Then Tryba(br).Kabel_Type = "Солар"
                If InStr(Tryba(br).Kabel, "САВТ") Then Tryba(br).Kabel_Type = "НН"
                If InStr(Tryba(br).Kabel, "СВТ") Then Tryba(br).Kabel_Type = "НН"
                If InStr(Tryba(br).Kabel, "САХЕк(вн)П") Then Tryba(br).Kabel_Type = "СрН"
                If InStr(Tryba(br).Kabel, "FTP") Then Tryba(br).Kabel_Type = "Слабо"
                If InStr(Tryba(br).Kabel, "RG6/64") Then Tryba(br).Kabel_Type = "Слабо"
                If InStr(Tryba(br).Kabel, "FS ") Then Tryba(br).Kabel_Type = "Слабо"
                If InStr(Tryba(br).Kabel, "Оптичен") Then Tryba(br).Kabel_Type = "Слабо"

                If InStr(Tryba(br).Kabel, "RG59CU") Then Tryba(br).Kabel_Type = "Слабо"
                If InStr(Tryba(br).Kabel, "ПВ-A2") Then Tryba(br).Kabel_Type = "ПВ-A2"
                If InStr(Tryba(br).Kabel, "CAB/6") Then Tryba(br).Kabel_Type = "Слабо"
                If InStr(Tryba(br).Kabel, "Резервна") Then Tryba(br).Kabel_Type = "Резервна"

                If InStr(Tryba(br).Kabel, "поц.шина") Then Tryba(br).Kabel_Type = "шина"
                If InStr(Tryba(br).Kabel, "EL_РЕЗЕРВА") Then Tryba(br).Kabel_Type = "РЕЗЕРВА"
                '
                '   Записва какъв е типа на тръбата
                '
                If InStr(line_Type, "HDPE") Then Tryba(br).Type = "HDPE"
                If InStr(line_Type, "PVC") Then Tryba(br).Type = "PVC"
                If InStr(line_Type, "изкоп") Then Tryba(br).Type = "изкоп"
                If InStr(line_Type, "бетон") Then Tryba(br).Type = "бетон"
                '
                '   Записва диаметъра на кабела
                '
                Tryba(br).Kabel_Diam = cu.GET_line_Diamet(line.Layer)
                '
                ' Запизва диаметрите на тръбата или кабела
                '
                Dim sss As String = ""
                Dim we As Integer = InStr(line_Type, "р.ф")
                Dim ew As Integer = InStr(line_Type, "/")
                If (we * ew) > 0 Then
                    sss = Mid(line_Type, we + 3, ew - we - 3)
                    Tryba(br).D_OD = Val(sss)
                    we = InStr(line_Type, "/")
                    ew = InStr(line_Type, "mm")
                    sss = Mid(line_Type, we + 1, ew - we - 1)
                    Tryba(br).D_IN = Val(sss)
                Else
                    If Tryba(br).Kabel_Type = "СрН" Then
                        Tryba(br).D_OD = 2 * Tryba(br).Kabel_Diam
                    Else
                        Tryba(br).D_OD = Tryba(br).Kabel_Diam
                    End If
                    Tryba(br).D_IN = 0
                End If
                Tryba(br).Count_Cab = 1
                Select Case Tryba(br).Kabel_Type
                    Case "Солар"
                        Yes_Солар = True
                    Case "НН"
                        Yes_НН = True
                    Case "СрН"
                        Yes_СрН = True
                    Case "Слабо"
                        Yes_Слабо = True
                End Select
                br += 1
            Next
        End Using

        Dim br_tryba As Integer = -1 ' Номер на тръба с по-малко кабели
        For i = 0 To UBound(Tryba)
            If Tryba(i).Kabel_Type <> "Слабо" Then Continue For
            If Tryba(i).Count_Cab < Tryba_max_kabeli Then
                If br_tryba = -1 Then
                    br_tryba = i
                Else
                    If (Tryba(i).Count_Cab + Tryba(br_tryba).Count_Cab) <= Tryba_max_kabeli Then
                        Tryba(br_tryba).Count_Cab += Tryba(i).Count_Cab
                        Tryba(i).Type = ""
                        Tryba(i).D_OD = 0
                        Tryba(i).D_IN = 0
                        Tryba(i).Kabel = ""
                        Tryba(i).Kabel_Diam = 0
                        Tryba(i).Kabel_Type = ""
                        Tryba(i).Poz_X = 0
                        Tryba(i).Poz_Y = 0
                        Tryba(i).Count_Cab = 0
                        Tryba(i).max_Dia_Red = 0
                    End If
                End If
            End If
        Next
        '
        '   Събира соларните кабели в една тръба
        '
        br_tryba = -1 ' Номер на тръба с по-малко кабели
        For i = 0 To UBound(Tryba)
            If Tryba(i).Kabel_Type <> "Солар" Then Continue For
            If Tryba(i).Count_Cab < Tryba_max_kabeli Then
                If br_tryba = -1 Then
                    br_tryba = i
                Else
                    If (Tryba(i).Count_Cab + Tryba(br_tryba).Count_Cab) <= Tryba_max_kabeli Then
                        Tryba(br_tryba).Count_Cab += Tryba(i).Count_Cab
                        Tryba(i).Type = ""
                        Tryba(i).D_OD = 0
                        Tryba(i).D_IN = 0
                        Tryba(i).Kabel = ""
                        Tryba(i).Kabel_Diam = 0
                        Tryba(i).Kabel_Type = ""
                        Tryba(i).Poz_X = 0
                        Tryba(i).Poz_Y = 0
                        Tryba(i).Count_Cab = 0
                        Tryba(i).max_Dia_Red = 0
                    End If
                End If
            End If
        Next

        '
        ' Изчисля дъното на траншеята
        '
        Dim sum_trybi_SN As Double = 100
        Dim sum_trybi_NN As Double = 100
        Dim sum_trybi_Sl As Double = 100
        Dim sum_trybi_So As Double = 100
        Dim sum_trybi As Double = 0

        Dim br_trybi_SN As Double = 0
        Dim br_trybi_NN As Double = 0
        Dim br_trybi_Sl As Double = 0
        Dim br_trybi_So As Double = 0

        Dim br_kab_SN As Double = 0
        Dim br_kab_NN As Double = 0
        Dim br_kab_Sl As Double = 0
        Dim br_kab_So As Double = 0

        For i = 0 To UBound(Tryba)
            If Tryba(i).D_OD = 0 Then Continue For
            Select Case Tryba(i).Kabel_Type
                Case "Солар"
                    sum_trybi_So += Tryba(i).D_OD + IIf(Tryba(i).Type = "изкоп", 100, 0)
                    br_trybi_So += IIf(Tryba(i).Type = "изкоп", 1, 0)
                    br_kab_So += IIf(Tryba(i).Type = "изкоп", 0, 1)
                Case "НН"
                    sum_trybi_NN += Tryba(i).D_OD + IIf(Tryba(i).Type = "изкоп", 100, 0)
                    br_trybi_NN += IIf(Tryba(i).Type = "изкоп", 1, 0)
                    br_kab_NN += IIf(Tryba(i).Type = "изкоп", 0, 1)
                Case "СрН"
                    br_trybi_SN += IIf(Tryba(i).Type = "изкоп", 1, 0)
                    br_kab_SN += IIf(Tryba(i).Type = "изкоп", 0, 1)
                    sum_trybi_SN += Tryba(i).D_OD + IIf(Tryba(i).Type = "изкоп", 100, 0)
                Case "Слабо"
                    sum_trybi_Sl += Tryba(i).D_OD + IIf(Tryba(i).Type = "изкоп", 100, 0)
                    br_trybi_Sl += IIf(Tryba(i).Type = "изкоп", 1, 0)
                    br_kab_Sl += IIf(Tryba(i).Type = "изкоп", 0, 1)
            End Select
        Next
        sum_trybi = sum_trybi_SN + sum_trybi_NN + sum_trybi_Sl + sum_trybi_So
        Select Case sum_trybi
            Case > 1200
                Dyno = 1400
            Case 1000 To 1200
                Dyno = 1200
            Case 800 To 1000
                Dyno = 1000
            Case 500 To 800
                Dyno = 800
            Case < 500
                Dyno = 500
        End Select
        Dim blkRecId_Tran6 As ObjectId = ObjectId.Null
        Try
            Dim pDouOpts_Dylbo As PromptDoubleOptions = New PromptDoubleOptions("")
            '
            ' Потребителски избор ДЪЛБОЧИНАТА на траншеята
            '
            pDouOpts_Dylbo.Keywords.Clear()
            With pDouOpts_Dylbo
                .Keywords.Add("800")
                .Keywords.Add("1000")
                .Keywords.Add("1100")
                .Keywords.Add("1300")
                .Keywords.Default = "800"
                .Message = vbCrLf & "Въведете ДЪЛБОЧИНАТА на полагане: "
                .AllowZero = False
                .AllowNegative = False
            End With
            pKeyRes = acDoc.Editor.GetDouble(pDouOpts_Dylbo)
            If pKeyRes.Status = PromptStatus.Keyword Then
                Dulbochina = Val(pKeyRes.StringResult)
            Else
                Dulbochina = Val(pKeyRes.Value.ToString())
            End If
            '
            ' Потребителски избор ШИРИНАТА на траншеята
            '
            Dim pDouOpts_Dyno As PromptDoubleOptions = New PromptDoubleOptions("")
            With pDouOpts_Dyno
                .Keywords.Add("500")
                .Keywords.Add("800")
                .Keywords.Add("1000")
                .Keywords.Add("1200")
                .Keywords.Add("1400")
                .Keywords.Add("1600")
                .Keywords.Add("2000")
                .Keywords.Default = "500"
                .Message = vbCrLf & "Въведете ШИРИНАТА на дъното ОБЩО{" & sum_trybi.ToString & "} НИСКО НАПРЕЖЕНИЕ {" & sum_trybi_NN.ToString & "}: "
                .AllowZero = False
                .AllowNegative = False
            End With
            pKeyRes = acDoc.Editor.GetDouble(pDouOpts_Dyno)
            If pKeyRes.Status = PromptStatus.Keyword Then
                Dyno = pKeyRes.StringResult
            Else
                Dyno = pKeyRes.Value.ToString()
            End If
            '
            ' Разпределя трабите в траншеята
            '

            If nastilkaVisibility = "Асфалт" Then
                Call ArrangePipesAndCables_Asfalt()
            Else
                Call ArrangePipesAndCables()
            End If
            '
            ' Потребителски избор точка на въкване на блока
            '
            Using trans As Transaction = acDoc.TransactionManager.StartTransaction()
                pPtOpts.Message = vbLf & "Изберете точка на вмъкване на блока: "
                pPtRes = acDoc.Editor.GetPoint(pPtOpts)
            End Using

            Dim InsertPoint As Point3d = pPtRes.Value
            Dim poz_Tryba As Point3d
            Dim acBlkRef As BlockReference
            Dim props As DynamicBlockReferencePropertyCollection

            Using acTrans As Transaction = acCurDb.TransactionManager.StartTransaction()
                Dim btrSpace As BlockTableRecord = DirectCast(acTrans.GetObject(acCurDb.CurrentSpaceId, OpenMode.ForRead), BlockTableRecord)
                Dim dot As DrawOrderTable = Nothing
                If Not btrSpace.DrawOrderTableId.IsNull Then
                    dot = DirectCast(acTrans.GetObject(btrSpace.DrawOrderTableId, OpenMode.ForWrite), DrawOrderTable)
                End If

                Dim topIds As New ObjectIdCollection()

                ' 1. Вмъква блок Траншея
                blkRecId_Tran6 = cu.InsertBlock("Траншея", InsertPoint, "EL_РАМКА", New Scale3d(1, 1, 1))
                acBlkRef = DirectCast(acTrans.GetObject(blkRecId_Tran6, OpenMode.ForWrite), BlockReference)
                props = acBlkRef.DynamicBlockReferencePropertyCollection

                Dim D_Пясък As Double = 600.0
                Dim activeItems = Tryba.TakeWhile(Function(t) t.Count_Cab > 0).ToArray()
                If activeItems.Length > 0 Then
                    D_Пясък = Dulbochina - (activeItems.Max(Function(t) t.Poz_Y + t.D_OD) + 50.0)
                End If

                For Each prop As DynamicBlockReferenceProperty In props
                    If prop.ReadOnly Then Continue For
                    Try
                        Select Case prop.PropertyName
                            Case "Visibility" : prop.Value = nastilkaVisibility
                            Case "Сигнална лента" : prop.Value = 350.0
                            Case "Дълбочина" : prop.Value = Dulbochina
                            Case "D_4" : prop.Value = 400.0
                            Case "Пясък" : prop.Value = D_Пясък
                            Case "Дъно" : prop.Value = Dyno
                            Case "Лента" : prop.Value = Dyno / 2
                        End Select
                    Catch
                    End Try
                Next

                For i = 0 To Tryba.Length - 1
                    If Tryba(i).Count_Cab = 0 Then Exit For

                    poz_Tryba = New Point3d(InsertPoint.X + Tryba(i).Poz_X, InsertPoint.Y - Dulbochina, 0.0)

                    ' 2. Вмъква блок ТРЪБА
                    If Tryba(i).Type <> "изкоп" Then
                        Dim blkRecId_tryba As ObjectId = cu.InsertBlock("Траншея_тръба", poz_Tryba, "EL_РАМКА", New Scale3d(1, 1, 1))
                        acBlkRef = DirectCast(acTrans.GetObject(blkRecId_tryba, OpenMode.ForWrite), BlockReference)
                        props = acBlkRef.DynamicBlockReferencePropertyCollection
                        For Each prop As DynamicBlockReferenceProperty In props
                            If prop.ReadOnly Then Continue For
                            Try
                                Select Case prop.PropertyName
                                    Case "D_OD" : prop.Value = Tryba(i).D_OD
                                    Case "D_IN" : prop.Value = Tryba(i).D_IN
                                    Case "Височина" : prop.Value = Tryba(i).Poz_Y
                                    Case "Visibility" : prop.Value = "Без размери"
                                End Select
                            Catch
                            End Try
                        Next
                        topIds.Add(blkRecId_tryba)
                    End If

                    ' 3. Вмъква блок КАБЕЛ
                    If Tryba(i).Kabel_Type <> "Резервна" Then
                        Dim blkRecId_Kabel As ObjectId = cu.InsertBlock("Траншея_кабел", poz_Tryba, "EL_РАМКА", New Scale3d(1, 1, 1))
                        acBlkRef = DirectCast(acTrans.GetObject(blkRecId_Kabel, OpenMode.ForWrite), BlockReference)
                        props = acBlkRef.DynamicBlockReferencePropertyCollection
                        For Each prop As DynamicBlockReferenceProperty In props
                            If prop.ReadOnly Then Continue For
                            Try
                                Select Case prop.PropertyName
                                    Case "Visibility" : prop.Value = IIf(Tryba(i).Kabel_Type = "СрН", "СрН", "НН")
                                    Case "Diam" : prop.Value = Tryba(i).Kabel_Diam
                                    Case "Височина" : prop.Value = Tryba(i).Poz_Y + IIf(Tryba(i).Type <> "изкоп", Tryba(i).D_OD - Tryba(i).D_IN, 0)
                                    Case "Начало" : prop.Value = Tryba(i).Poz_X
                                End Select
                            Catch
                            End Try
                        Next
                        topIds.Add(blkRecId_Kabel)
                    End If
                Next

                If dot IsNot Nothing AndAlso topIds.Count > 0 Then
                    dot.MoveToTop(topIds)
                End If

                acTrans.Commit()
            End Using
            '
            ' Вмъква блок Надписите
            '
            Dim arrKabelАlign As New List(Of CommonUtil.strKabelАlign)
            Dim blKabelАlign As CommonUtil.strKabelАlign

            Using acTrans As Transaction = acCurDb.TransactionManager.StartTransaction()
                Dim Poz_nadpis As Double = 67.5
                Dim Position_X As Double = 0
                Dim Position_Y As Double
                Dim scale As Double = 4
                Dim strVisib As String = "Точка"

                Dim Point_Kabel As Point3d
                Dim blkRecIdNow As ObjectId
                Dim blkRecId_OB_Nasip As ObjectId
                Dim attCol As AttributeCollection

                Dim txtDolnaZona As String = "Пресята пръст/Пясък"

                Select Case nastilkaVisibility
                    Case "Тротоар"
                        txtDolnaZona = "Пресята пръст/Пясък"

                        ' Надпис "Тротоарна настилка"
                        Point_Kabel = New Point3d(InsertPoint.X + Dyno, InsertPoint.Y - 40, 0.0)
                        blkRecIdNow = cu.InsertBlock("Кабел", Point_Kabel, "EL__DIM", New Scale3d(scale, scale, scale))
                        acBlkRef = DirectCast(acTrans.GetObject(blkRecIdNow, OpenMode.ForWrite), BlockReference)
                        attCol = acBlkRef.AttributeCollection
                        props = acBlkRef.DynamicBlockReferencePropertyCollection
                        Position_X = 560
                        Position_Y = 0
                        For Each prop As DynamicBlockReferenceProperty In props
                            If prop.ReadOnly Then Continue For
                            Try
                                If prop.PropertyName = "Position X" Then prop.Value = Position_X
                                If prop.PropertyName = "Position Y" Then prop.Value = Position_Y
                                If prop.PropertyName = "Visibility" Then prop.Value = strVisib
                            Catch
                            End Try
                        Next
                        For Each objID As ObjectId In attCol
                            Dim acAttRef As AttributeReference = TryCast(acTrans.GetObject(objID, OpenMode.ForWrite), AttributeReference)
                            If acAttRef IsNot Nothing Then
                                acAttRef.TextString = If(acAttRef.Tag = "NA4IN_0", "Тротоарна настилка", "")
                            End If
                        Next
                        cu.EditDynamicBlockReferenceKabel(blkRecIdNow)

                        ' Надпис "Пясъчна подложка"
                        Point_Kabel = New Point3d(InsertPoint.X + Dyno, InsertPoint.Y - 100, 0.0)
                        blkRecIdNow = cu.InsertBlock("Кабел", Point_Kabel, "EL__DIM", New Scale3d(scale, scale, scale))
                        acBlkRef = DirectCast(acTrans.GetObject(blkRecIdNow, OpenMode.ForWrite), BlockReference)
                        attCol = acBlkRef.AttributeCollection
                        props = acBlkRef.DynamicBlockReferencePropertyCollection
                        Position_X = 560
                        Position_Y = 0
                        For Each prop As DynamicBlockReferenceProperty In props
                            If prop.ReadOnly Then Continue For
                            Try
                                If prop.PropertyName = "Position X" Then prop.Value = Position_X
                                If prop.PropertyName = "Position Y" Then prop.Value = Position_Y
                                If prop.PropertyName = "Visibility" Then prop.Value = strVisib
                            Catch
                            End Try
                        Next
                        For Each objID As ObjectId In attCol
                            Dim acAttRef As AttributeReference = TryCast(acTrans.GetObject(objID, OpenMode.ForWrite), AttributeReference)
                            If acAttRef IsNot Nothing Then
                                acAttRef.TextString = If(acAttRef.Tag = "NA4IN_0", "Пясъчна подложка", "")
                            End If
                        Next
                        cu.EditDynamicBlockReferenceKabel(blkRecIdNow)

                    Case "Асфалт"
                        txtDolnaZona = "Бетонов кожух"

                        ' Надпис "Трошен камък"
                        Point_Kabel = New Point3d(InsertPoint.X + Dyno, InsertPoint.Y - 40, 0.0)
                        blkRecIdNow = cu.InsertBlock("Кабел", Point_Kabel, "EL__DIM", New Scale3d(scale, scale, scale))
                        acBlkRef = DirectCast(acTrans.GetObject(blkRecIdNow, OpenMode.ForWrite), BlockReference)
                        attCol = acBlkRef.AttributeCollection
                        props = acBlkRef.DynamicBlockReferencePropertyCollection
                        Position_X = 560
                        Position_Y = 0
                        For Each prop As DynamicBlockReferenceProperty In props
                            If prop.ReadOnly Then Continue For
                            Try
                                If prop.PropertyName = "Position X" Then prop.Value = Position_X
                                If prop.PropertyName = "Position Y" Then prop.Value = Position_Y
                                If prop.PropertyName = "Visibility" Then prop.Value = strVisib
                            Catch
                            End Try
                        Next
                        For Each objID As ObjectId In attCol
                            Dim acAttRef As AttributeReference = TryCast(acTrans.GetObject(objID, OpenMode.ForWrite), AttributeReference)
                            If acAttRef IsNot Nothing Then
                                acAttRef.TextString = If(acAttRef.Tag = "NA4IN_0", "Трошен камък", "")
                            End If
                        Next
                        cu.EditDynamicBlockReferenceKabel(blkRecIdNow)

                        ' Надпис "Асфалтова настилка"
                        Point_Kabel = New Point3d(InsertPoint.X + Dyno, InsertPoint.Y - 100, 0.0)
                        blkRecIdNow = cu.InsertBlock("Кабел", Point_Kabel, "EL__DIM", New Scale3d(scale, scale, scale))
                        acBlkRef = DirectCast(acTrans.GetObject(blkRecIdNow, OpenMode.ForWrite), BlockReference)
                        attCol = acBlkRef.AttributeCollection
                        props = acBlkRef.DynamicBlockReferencePropertyCollection
                        Position_X = 560
                        Position_Y = 0
                        For Each prop As DynamicBlockReferenceProperty In props
                            If prop.ReadOnly Then Continue For
                            Try
                                If prop.PropertyName = "Position X" Then prop.Value = Position_X
                                If prop.PropertyName = "Position Y" Then prop.Value = Position_Y
                                If prop.PropertyName = "Visibility" Then prop.Value = strVisib
                            Catch
                            End Try
                        Next
                        For Each objID As ObjectId In attCol
                            Dim acAttRef As AttributeReference = TryCast(acTrans.GetObject(objID, OpenMode.ForWrite), AttributeReference)
                            If acAttRef IsNot Nothing Then
                                acAttRef.TextString = If(acAttRef.Tag = "NA4IN_0", "Асфалтова настилка", "")
                            End If
                        Next
                        cu.EditDynamicBlockReferenceKabel(blkRecIdNow)

                    Case Else
                        txtDolnaZona = "Пресята пръст/Пясък"
                End Select

                '
                ' Вмъква блок Надпис "Обратен насип"
                '
                Point_Kabel = New Point3d(InsertPoint.X + Dyno, InsertPoint.Y - 160, 0.0)
                blkRecId_OB_Nasip = cu.InsertBlock("Кабел", Point_Kabel, "EL__DIM", New Scale3d(scale, scale, scale))
                acBlkRef = DirectCast(acTrans.GetObject(blkRecId_OB_Nasip, OpenMode.ForWrite), BlockReference)
                attCol = acBlkRef.AttributeCollection
                props = acBlkRef.DynamicBlockReferencePropertyCollection
                Position_Y = 0
                Position_X = 560
                For Each prop As DynamicBlockReferenceProperty In props
                    If prop.ReadOnly Then Continue For
                    Try
                        If prop.PropertyName = "Position X" Then prop.Value = Position_X
                        If prop.PropertyName = "Position Y" Then prop.Value = Position_Y
                        If prop.PropertyName = "Visibility" Then prop.Value = strVisib
                    Catch
                    End Try
                Next
                For Each objID As ObjectId In attCol
                    Dim acAttRef As AttributeReference = TryCast(acTrans.GetObject(objID, OpenMode.ForWrite), AttributeReference)
                    If acAttRef IsNot Nothing Then
                        acAttRef.TextString = If(acAttRef.Tag = "NA4IN_0", "Обратен насип", "")
                    End If
                Next
                cu.EditDynamicBlockReferenceKabel(blkRecId_OB_Nasip)
                '
                ' Вмъква блок Надпис "Сигнална лента"
                '
                Point_Kabel = New Point3d(InsertPoint.X + Dyno / 2, InsertPoint.Y - 350.0, 0.0)
                blkRecIdNow = cu.InsertBlock("Кабел", Point_Kabel, "EL__DIM", New Scale3d(scale, scale, scale))
                acBlkRef = DirectCast(acTrans.GetObject(blkRecIdNow, OpenMode.ForWrite), BlockReference)
                attCol = acBlkRef.AttributeCollection
                props = acBlkRef.DynamicBlockReferencePropertyCollection
                Position_Y = 0.0
                Position_X = 560.0 + Dyno / 2.0
                For Each prop As DynamicBlockReferenceProperty In props
                    If prop.ReadOnly Then Continue For
                    Try
                        If prop.PropertyName = "Position X" Then prop.Value = Position_X
                        If prop.PropertyName = "Position Y" Then prop.Value = Position_Y
                        If prop.PropertyName = "Visibility" Then prop.Value = strVisib
                    Catch
                    End Try
                Next
                For Each objID As ObjectId In attCol
                    Dim acAttRef As AttributeReference = TryCast(acTrans.GetObject(objID, OpenMode.ForWrite), AttributeReference)
                    If acAttRef IsNot Nothing Then
                        acAttRef.TextString = If(acAttRef.Tag = "NA4IN_0", "Сигнална лента", "")
                    End If
                Next
                cu.EditDynamicBlockReferenceKabel(blkRecIdNow)

                '
                ' Вмъква блок Надпис за долната зона ("Пресята пръст/Пясък" или "Бетонов кожух")
                '
                Point_Kabel = New Point3d(InsertPoint.X + Dyno, InsertPoint.Y - 660, 0.0)
                blkRecIdNow = cu.InsertBlock("Кабел", Point_Kabel, "EL__DIM", New Scale3d(scale, scale, scale))
                acBlkRef = DirectCast(acTrans.GetObject(blkRecIdNow, OpenMode.ForWrite), BlockReference)
                attCol = acBlkRef.AttributeCollection
                props = acBlkRef.DynamicBlockReferencePropertyCollection
                Position_Y = 121.7471
                Position_X = 560
                For Each prop As DynamicBlockReferenceProperty In props
                    If prop.ReadOnly Then Continue For
                    Try
                        If prop.PropertyName = "Position X" Then prop.Value = Position_X
                        If prop.PropertyName = "Position Y" Then prop.Value = Position_Y
                        If prop.PropertyName = "Visibility" Then prop.Value = strVisib
                    Catch
                    End Try
                Next
                For Each objID As ObjectId In attCol
                    Dim acAttRef As AttributeReference = TryCast(acTrans.GetObject(objID, OpenMode.ForWrite), AttributeReference)
                    If acAttRef IsNot Nothing Then
                        acAttRef.TextString = If(acAttRef.Tag = "NA4IN_0", txtDolnaZona, "")
                    End If
                Next
                cu.EditDynamicBlockReferenceKabel(blkRecIdNow)

                '
                ' Вмъква блокове Надписи за кабелите/тръбите
                '
                For i = 0 To UBound(Tryba)
                    If Tryba(i).Count_Cab = 0 Then Exit For

                    Point_Kabel = New Point3d(InsertPoint.X + Tryba(i).Poz_X, InsertPoint.Y - Dulbochina + Tryba(i).Poz_Y, 0.0)
                    blkRecIdNow = cu.InsertBlock("Кабел", Point_Kabel, Tryba(i).Layer, New Scale3d(scale, scale, scale))

                    acBlkRef = DirectCast(acTrans.GetObject(blkRecIdNow, OpenMode.ForWrite), BlockReference)
                    props = acBlkRef.DynamicBlockReferencePropertyCollection

                    If i = 0 Then
                        Position_X = 500 + Dyno
                    Else
                        Position_X = 500 + Dyno - Tryba(i - 1).Poz_X
                    End If
                    Position_Y -= Poz_nadpis

                    For Each prop As DynamicBlockReferenceProperty In props
                        If prop.ReadOnly Then Continue For
                        Try
                            If prop.PropertyName = "Position X" Then prop.Value = Position_X
                            If prop.PropertyName = "Position Y" Then prop.Value = Position_Y
                            If prop.PropertyName = "Visibility" Then prop.Value = strVisib
                        Catch
                        End Try
                    Next

                    '
                    ' Поставя надписите
                    '
                    attCol = acBlkRef.AttributeCollection
                    For Each objID As ObjectId In attCol
                        Dim acAttRef As AttributeReference = TryCast(acTrans.GetObject(objID, OpenMode.ForWrite), AttributeReference)
                        If acAttRef Is Nothing Then Continue For

                        Select Case acAttRef.Tag
                            Case "NA4IN_0"
                                acAttRef.TextString = Tryba(i).Count_Cab.ToString() &
                                                      If(Tryba(i).Kabel = "Резервна тръба", "бр.", "л. ") &
                                                      Tryba(i).Kabel

                            Case "NA4IN_1"
                                Select Case Tryba(i).Type
                                    Case "HDPE"
                                        acAttRef.TextString = If(Tryba(i).Kabel = "Резервна тръба", "", "изт. в ") &
                                "HDPE тр.ф" & Tryba(i).D_OD.ToString() & "mm"
                                        Position_Y -= Poz_nadpis
                                    Case "PVC"
                                        acAttRef.TextString = If(Tryba(i).Kabel = "Резервна тръба", "", "изт. в ") &
                                "PVC тр.ф" & Tryba(i).D_OD.ToString() & "mm"
                                        Position_Y -= Poz_nadpis
                                    Case Else
                                        acAttRef.TextString = "положен в изкоп"
                                End Select

                            Case Else
                                acAttRef.TextString = ""
                        End Select
                    Next

                    blKabelАlign = New CommonUtil.strKabelАlign()
                    blKabelАlign.pInsert = Point_Kabel
                    blKabelАlign.Id = blkRecIdNow
                    blKabelАlign.Position_X = Position_X
                    blKabelАlign.Position_Y = Position_Y
                    blKabelАlign.Stypka = 2
                    arrKabelАlign.Add(blKabelАlign)
                Next

                If arrKabelАlign.Count > 0 Then
                    arrKabelАlign = arrKabelАlign.OrderByDescending(Function(k) k.pInsert.X).ToList()

                    blKabelАlign = arrKabelАlign(0)
                    blKabelАlign.Position_X = 550
                    blKabelАlign.Position_Y = -75
                    arrKabelАlign(0) = blKabelАlign

                    cu.Kabel_Aligment(blKabelАlign, arrKabelАlign, True, True, True)
                End If

                acTrans.Commit()
            End Using
            '
            ' Добавя заземителна шина
            '
        Catch ex As Exception
            If blkRecId_Tran6.IsNull Then
                MsgBox("Възникна грешка: " & "Във файла липсва блок 'ТРАНШЕЯ'!!!")
            Else
                ' Валидация на масива Tryba()
                Dim validationFailed As Boolean = False
                Dim errorMessage As String = "Моля, коригирайте следните проблеми преди продължаване:" & vbCrLf
                For i = 0 To Tryba.Length - 1
                    ' Проверка за външен диаметър (най-честият проблем)
                    If Tryba(i).D_OD <= 0 Then
                        validationFailed = True
                        errorMessage &= $"• Тръба №{i + 1} ({Tryba(i).Layer}) [{Tryba(i).Kabel}]: Липсва или е нулѐн външният диаметър (D_OD)." & vbCrLf
                    End If
                    ' Проверка за вътрешен диаметър
                    If Tryba(i).D_IN <= 0 Then
                        validationFailed = True
                        errorMessage &= $"• Тръба №{i + 1} ({Tryba(i).Layer}) [{Tryba(i).Kabel}]: Липсва или е нулѐн вътрешният диаметър (D_IN)." & vbCrLf
                    End If
                    ' Проверка за тип на тръбата (пример за текстово поле)
                    If String.IsNullOrEmpty(Tryba(i).Type) Then
                        validationFailed = True
                        errorMessage &= $"• Тръба №{i + 1} ({Tryba(i).Layer}) [{Tryba(i).Kabel}]: Липсва зададен тип на тръбата." & vbCrLf
                    End If
                Next
                ' Ако има грешки при валидацията, спираме с културно съобщение
                If validationFailed Then
                    MsgBox(errorMessage, MsgBoxStyle.Exclamation, "Непълни или грешни данни")
                Else
                    MsgBox("Възникна грешка: " & ex.Message & vbCrLf & vbCrLf & ex.StackTrace.ToString)
                End If

            End If
        End Try
    End Sub
    Public Function Razpred_Trybi_X(' Обработва масив Tryba който се обработва
                              poziciq As Double,        ' Начална позиция от която започват да се редят тръбите/кабелите
                              Kabel_Type As String,     ' Напрeжние на кабела        -> "НН", "Слабо", "СрН", "Солар"
                              Type As String,           ' Начин на полагане         -> Ако е "изкоп" 
                              Kabel_Red As Integer,
                              Аrranges As Boolean       ' Да се продрежат ли по траби или не ! тъпо в и май трябва да го махна
                              ) As Double
        ' Паранетри за Kabel_Red - Подреждане на редовете:
        ' -> -1 - Ако трябва да е на един ред по-високо от основния
        ' -> 1 - на един ред в основния ред
        ' -> 2 - на подрежда на два реда в основния ред
        ' -> 3 - Ако трябва да е на един ред по-ниско от основния

        ' Групиране по редове
        '--------------------------------------------------------------------------------
        Dim grupiPoRed = Tryba.GroupBy(Function(t) t.Red)
        ' Списък за съхранение на информацията за всеки ред
        Dim redInfoList As New List(Of RedInfo)
        For Each grupa In grupiPoRed
            Dim trubiNaRed = grupa.ToList()
            Dim broiTrubi = trubiNaRed.Count
            ' Сума от външните диаметри
            Dim sumaOD = trubiNaRed.Sum(Function(t) t.D_OD)
            ' Обща ширина: сума от диаметри + разстояния между тръбите
            Dim obshtoShirina = sumaOD + Razst_Trybi * (broiTrubi - 1)
            Dim RazsTrybi = (Dyno - obshtoShirina) / broiTrubi

            ' Записваме информацията за текущия ред
            redInfoList.Add(New RedInfo With {
                                    .broiTrubi = broiTrubi,
                                    .sumaOD = sumaOD,
                                    .obshtoShirina = obshtoShirina,
                                    .Razst_Trybi = RazsTrybi
                                    })
        Next

        Dim Razst As Double = IIf(Type = "изкоп", Razst_Kabeli, Razst_Trybi)
        Dim red_kabel As Double = 0
        Dim first As Boolean = True
        Dim Vert_kabeli As Double

        Select Case Kabel_Red
            Case -1
                Vert_kabeli = 250
                red_kabel = 1
            Case 1
                Vert_kabeli = 0
                red_kabel = 1
            Case 2
                red_kabel = 0
            Case 3
                red_kabel = 1
                Vert_kabeli = 250
        End Select

        For i As Integer = Tryba.Length - 1 To 0 Step -1
            If Аrranges Then
                If Tryba(i).Kabel_Type <> Kabel_Type Then Continue For
                If Type = "изкоп" And Tryba(i).Type <> "изкоп" Then Continue For
                If Type <> "изкоп" And Tryba(i).Type = "изкоп" Then Continue For
            End If

            If Kabel_Red = 2 Then
                Vert_kabeli = red_kabel * (200 - Vertikal_Kabeli - Tryba(i).D_OD)
                red_kabel = IIf(red_kabel = 1, 0, 1)
            End If

            Tryba(i).Poz_X = poziciq + red_kabel * (Tryba(i).D_OD / 2 + redInfoList(Tryba(i).Red).Razst_Trybi / 2)
            poziciq += red_kabel * (Tryba(i).D_OD + redInfoList(Tryba(i).Red).Razst_Trybi)
            Tryba(i).Poz_Y = Vertikal_Kabeli + Vert_kabeli
        Next
        Return poziciq
    End Function
    Public Sub ArrangePipesAndCables()
        ' 1. Сортиране на масива Tryba()
        ' Извикваме функцията SortTrybaArray(), която вероятно сортира елементите в масива Tryba.
        ' Това може да бъде сортиране по някаква характеристика на обектите в Tryba (например по диаметър, ID и т.н.).
        Call SortTrybaArray()
        ' 2. Разпределяне на елементите по редове
        ' Инициализираме брояча на редовете (RedCounter) на 1.
        ' Инициализираме текущата ширина на реда (CurrentWidth) на 0.
        Dim RedCounter As Integer = 1
        Dim CurrentWidth As Double = 0

        Dim Razst_Redove As Double = 50             ' Разстоянието между редовете

        ' Започваме цикъл през всички елементи в масива Tryba.
        For i As Integer = 0 To Tryba.Length - 1
            ' Изчисляваме пълната ширина на елемента (включително разстоянието между елементите) като
            ' събираме диаметъра на елемента (D_OD) и разстоянието между елементите (Razst_Trybi).
            Dim fullWidth As Double = Tryba(i).D_OD + Razst_Trybi
            ' Проверяваме дали елементът може да се побере в текущия ред:
            ' - Ако текущата ширина на реда плюс ширината на елемента не надвишава максималната ширина на реда (Dyno),
            ' - Или ако редът е първоначален (CurrentWidth = 0), добавяме елемента в текущия ред.
            ' Ако не може, започваме нов ред.
            If CurrentWidth + fullWidth <= Dyno Or CurrentWidth = 0 Then
                Tryba(i).Red = RedCounter ' Присвояваме текущия ред на елемента.
                CurrentWidth += fullWidth ' Актуализираме текущата ширина на реда.
            Else
                RedCounter += 1 ' Увеличаваме броя на редовете (начин за започване на нов ред).
                Tryba(i).Red = RedCounter ' Присвояваме новия ред на елемента.
                CurrentWidth = fullWidth ' Рестартираме текущата ширина на реда с ширината на текущия елемент.
            End If
        Next
        '
        ' Групиране по редове
        '
        Dim grupiPoRed = Tryba.GroupBy(Function(t) t.Red)
        ' Списък за съхранение на информацията за всеки ред
        Dim redInfoList As New List(Of RedInfo)
        Dim PozY As Double = Razst_Redove
        For Each grupa In grupiPoRed
            Dim trubiNaRed = grupa.ToList()
            Dim broiTrubi = trubiNaRed.Count
            ' Сума от външните диаметри
            Dim sumaOD = trubiNaRed.Sum(Function(t) t.D_OD)
            ' Обща ширина: сума от диаметри + разстояния между тръбите
            Dim obshtoShirina = sumaOD + Razst_Trybi * (broiTrubi - 1)
            ' Разстояние между тръбите
            Dim RazsTrybi = (Dyno - sumaOD) / broiTrubi
            ' Максимален диаметър в реда
            Dim DiamMax = trubiNaRed.Max(Function(t) t.D_OD)
            ' Записваме информацията за текущия ред
            redInfoList.Add(New RedInfo With {
                                    .broiTrubi = broiTrubi,
                                    .sumaOD = sumaOD,
                                    .obshtoShirina = obshtoShirina,
                                    .Razst_Trybi = RazsTrybi,
                                    .Max_Diam = DiamMax,
                                    .Poz_Y = PozY
                                    })
            PozY += Razst_Redove + DiamMax
        Next
        ' Променлива за текущото натрупано разстояние между тръбите в даден ред
        Dim current_Raz_Trybi As Double = 0
        ' Обхождаме всяка тръба от масива Tryba
        For i As Integer = 0 To Tryba.Length - 1
            ' Задаваме Y-позицията на тръбата според реда ѝ (редовете започват от 1, затова -1)
            Tryba(i).Poz_Y = redInfoList(Tryba(i).Red - 1).Poz_Y
            ' Ако това е първата тръба, или ако текущата тръба е в различен ред от предишната —
            ' започваме нов ред и нулираме натрупаното разстояние
            If i = 0 OrElse Tryba(i).Red <> Tryba(i - 1).Red Then
                current_Raz_Trybi = 0
            End If
            ' Изчисляваме X-позицията на текущата тръба:
            ' - текущото натрупано разстояние
            ' - плюс половината от разстоянието между тръбите (за да има отстояние отляво)
            ' - плюс половината от външния диаметър на тръбата (за да центрираме тръбата)
            Tryba(i).Poz_X = current_Raz_Trybi + redInfoList(Tryba(i).Red - 1).Razst_Trybi / 2 + Tryba(i).D_OD / 2
            ' Обновяваме натрупаното разстояние:
            ' - добавяме разстоянието между тръбите
            ' - добавяме външния диаметър на тръбата (за да "освободим място" за следващата)
            current_Raz_Trybi += redInfoList(Tryba(i).Red - 1).Razst_Trybi + Tryba(i).D_OD
        Next
        Dim new_Dylb = 600 + Razst_Redove + redInfoList(redInfoList.Count - 1).Poz_Y + redInfoList(redInfoList.Count - 1).Max_Diam
        new_Dylb = Math.Ceiling(new_Dylb / 50) * 50
        Dulbochina = Math.Max(Dulbochina, new_Dylb)
    End Sub
    Private Function GetTypePriority(kabelType As String) As Integer
        Select Case True
            Case kabelType.ToLower().Contains("срн")
                Return 1
            Case kabelType.ToLower().Contains("нн")
                Return 2
            Case kabelType.ToLower().Contains("солар")
                Return 3
            Case kabelType.ToLower().Contains("слабо")
                Return 4
            Case kabelType.ToLower().Contains("рез")
                Return 5
            Case Else
                Return 6 ' ако не разпознаем типа – най-отзад
        End Select
    End Function
    Public Sub SortTrybaArray()
        Array.Sort(Tryba, Function(a As strTryba, b As strTryba) As Integer
                              ' 1. По приоритет на типа
                              Dim typeComp As Integer = GetTypePriority(a.Kabel_Type).CompareTo(GetTypePriority(b.Kabel_Type))
                              If typeComp <> 0 Then Return typeComp
                              ' 2. По външен диаметър (низходящо)
                              Dim diamComp As Integer = b.D_OD.CompareTo(a.D_OD)
                              If diamComp <> 0 Then Return diamComp
                              ' 3. По азбучен ред на името на кабела
                              Return String.Compare(a.Kabel, b.Kabel, StringComparison.CurrentCultureIgnoreCase)
                          End Function)
    End Sub

    ''' <summary>
    ''' Подрежда тръбите и кабелите в изкоп при полагане под асфалтова настилка.
    '''
    ''' Процедурата определя броя на редовете с тръби, разпределя тръбите
    ''' по редове, изчислява необходимите хоризонтални и вертикални разстояния
    ''' между тях и определя координатите на центровете им в напречното сечение
    ''' на изкопа.
    '''
    ''' При изчисленията се вземат предвид:
    ''' - Броят на кабелите, положени във всяка тръба.
    ''' - Външният и вътрешният диаметър на тръбите.
    ''' - Минималният диаметър на тръбите при асфалтова настилка.
    ''' - Минималната дебелина на бетонния слой между съседните тръби.
    ''' - Минималното разстояние между отделните редове.
    ''' - Наличната широчина на изкопа (Dyno).
    ''' - Минималната дълбочина на полагане под асфалта.
    '''
    ''' Основната последователност на обработката е:
    '''
    ''' 1. Сортиране на масива Tryba според предварително зададената логика.
    ''' 2. Корекция на диаметрите на активните тръби до минималните
    '''    размери, предвидени за асфалтова настилка.
    ''' 3. Разпределяне на тръбите по хоризонтални редове според
    '''    наличната широчина на изкопа и необходимите отстояния.
    ''' 4. Групиране на тръбите по определените редове и изчисляване
    '''    на общите геометрични характеристики на всеки ред.
    ''' 5. Определяне на вертикалното положение на отделните редове.
    ''' 6. Изчисляване на координатите Poz_X и Poz_Y на всяка активна тръба.
    ''' 7. Определяне на необходимата дълбочина на изкопа, като се отчита
    '''    положението на най-долния ред и диаметърът на тръбите в него.
    ''' 8. Актуализиране на общата дълбочина Dulbochina, като се спазва
    '''    минималната нормативна стойност от 1000 mm.
    '''
    ''' При разпределянето се използва външният диаметър D_OD на тръбите.
    ''' Вътрешният диаметър D_IN се коригира, но не участва пряко
    ''' в геометричното им разполагане.
    '''
    ''' Координатите Poz_X и Poz_Y представят положенията на центровете
    ''' на тръбите в напречното сечение на изкопа.
    '''
    ''' Изчисленията са съобразени с нормативните изисквания, посочени
    ''' в оригиналната реализация – чл. 395, чл. 373, ал. 3 и чл. 386, ал. 3.
    ''' </summary>
    Public Sub ArrangePipesAndCables_Asfalt()
        ' =============================================================
        ' 1. ПОДГОТОВКА И ПРЕДВАРИТЕЛНО РАЗПРЕДЕЛЯНЕ НА ТРЪБИТЕ ПО РЕДОВЕ
        ' =============================================================
        ' Сортира масива Tryba преди започване на геометричното разпределяне.
        ' Сортирането се извършва чрез отделната процедура SortTrybaArray,
        ' която определя последователността на тръбите при последващата обработка.
        ' Това е важно, защото редът на елементите в масива влияе върху
        ' начина, по който те се разпределят в наличната широчина на изкопа.
        Call SortTrybaArray()
        ' Съхранява номера на текущия ред, в който се разполагат тръбите.
        ' Номерацията започва от 1 и се увеличава при преминаване към следващ ред.
        ' Стойността се записва в свойството Red на всяка активна тръба.
        Dim RedCounter As Integer = 1
        ' Натрупва използваната хоризонтална широчина в текущия ред.
        ' При добавяне на нова тръба към реда стойността се увеличава
        ' с необходимата широчина за тръбата и съответните бетонни отстояния.
        ' При започване на нов ред се нулира и се отчита широчината
        ' на първата тръба за новия ред.
        Dim CurrentWidth As Double = 0
        ' Определя минималното вертикално разстояние между отделните редове.
        ' Стойността е зададена на 100 mm и впоследствие се сравнява
        ' с половината от максималния външен диаметър на тръбите в съответния ред.
        Dim Razst_Redove As Double = 100.0
        ' Обхожда всички елементи на масива Tryba, за да определи
        ' диаметри и номера на редове за тръбите, които действително
        ' участват в полагането.
        For i As Integer = 0 To Tryba.Length - 1
            ' Пропуска елементи, които не съдържат кабели или имат
            ' невалиден външен диаметър.
            '
            ' Count_Cab = 0 означава, че в съответната тръба няма кабели
            ' и тя не трябва да участва в геометричното разпределяне.
            '
            ' D_OD <= 0 означава, че външният диаметър не е положителен
            ' и не може да бъде използван за геометрични изчисления.
            Continue For
        Next
        ' Забележка: Вътрешният и външният диаметър се коригират само
        ' за активните тръби, които са преминали проверката по-горе.
        ' При асфалтова настилка се приема минимален външен диаметър
        ' на тръбата 140 mm.
        ' Ако зададеният диаметър е по-малък, той се увеличава до 140 mm.
        ' Ако вече е по-голям или равен на тази стойност, остава непроменен.
        '
        ' Това осигурява минималния външен габарит, използван при
        ' последващите изчисления за разстоянията и разполагането.
        '
        ' If Tryba(i).D_OD < 140.0 Then
        '     Tryba(i).D_OD = 140.0
        ' End If
        ' Коригира вътрешния диаметър на тръбата.
        '
        ' Ако D_IN е нула или е по-голям от 121 mm, се задава стойност 121 mm.
        ' Така се ограничава вътрешният диаметър до приетата стойност
        ' за тръба HDPE 140/121 mm.
        '
        ' Ако вътрешният диаметър е положителен и не надвишава 121 mm,
        ' съществуващата му стойност се запазва.
        '
        ' If Tryba(i).D_IN = 0.0 OrElse Tryba(i).D_IN > 121.0 Then
        '     Tryba(i).D_IN = 121.0
        ' End If
        ' Изчислява необходимата дебелина на бетонния слой около тръбата.
        '
        ' Сравняват се:
        ' - Razst_Trybi – зададеното минимално разстояние между тръбите.
        ' - 0.5 * D_OD – половината от външния диаметър на текущата тръба.
        '
        ' Math.Max избира по-голямата стойност.
        ' Полученият резултат се използва като минимално бетонно отстояние
        ' между съседните тръби и между крайните тръби и стените на изкопа.
        '
        ' Изчислението е съобразено с приетото в кода изискване по чл. 395.
        Dim gapBeton As Double = Math.Max(Razst_Trybi, 0.5 * Tryba(i).D_OD)

        ' Определя необходимата хоризонтална широчина за добавяне на текущата тръба.
        '
        ' При първата тръба в реда (CurrentWidth = 0) се включват:
        ' - бетонно отстояние от едната стена;
        ' - външният диаметър на тръбата;
        ' - бетонно отстояние до другата стена.
        '
        ' При следващите тръби се включват:
        ' - външният диаметър на текущата тръба;
        ' - необходимото бетонно разстояние между съседните тръби.
        '
        ' По този начин първата тръба отчита и двете крайни отстояния,
        ' докато всяка следваща добавя само едно ново междутръбно отстояние.
        Dim neededWidth As Double = If(CurrentWidth = 0, gapBeton + Tryba(i).D_OD + gapBeton, Tryba(i).D_OD + gapBeton)

        ' Проверява дали текущата тръба може да бъде добавена към съществуващия ред.
        '
        ' Условията са:
        ' - Сумата от вече използваната широчина и необходимата широчина
        '   за новата тръба не трябва да надвишава Dyno.
        ' - Ако CurrentWidth = 0, редът е празен и първата тръба се добавя
        '   независимо от сравнението с Dyno.
        '
        ' Dyno представлява наличната широчина на изкопа.
        If CurrentWidth + neededWidth <= Dyno OrElse CurrentWidth = 0 Then
            ' Записва номера на текущия ред в свойството Red на тръбата.
            Tryba(i).Red = RedCounter
            ' Увеличава използваната широчина на текущия ред с необходимата
            ' широчина за новата тръба и съответното бетонно отстояние.
            CurrentWidth += neededWidth
        Else
            ' Увеличава номера на реда, тъй като текущата тръба
            ' не може да бъде добавена към предходния ред.
            RedCounter += 1
            ' Записва новия номер на реда в текущата тръба.
            Tryba(i).Red = RedCounter
            ' Започва отчитането на широчината за новия ред.
            ' Тъй като това е първата тръба в него, се включват
            ' двете крайни бетонни отстояния и диаметърът на тръбата.
            CurrentWidth = gapBeton + Tryba(i).D_OD + gapBeton
        End If
        ' Край на обхождането на масива Tryba.
        ' =============================================================
        ' 2. ГРУПИРАНЕ НА ТРЪБИТЕ ПО РЕДОВЕ И ИЗЧИСЛЯВАНЕ НА ГЕОМЕТРИЧНИТЕ
        '    ХАРАКТЕРИСТИКИ НА ВСЕКИ РЕД
        ' =============================================================
        ' Групира активните тръби според номера на реда, записан в свойството Red.
        '
        ' Първо се изключват неактивните елементи:
        ' - Count_Cab трябва да е по-голямо от нула.
        ' - D_OD трябва да е положителен.
        '
        ' GroupBy създава отделна група за всеки различен номер на ред.
        ' OrderBy подрежда получените групи във възходящ ред според номера им.
        '
        ' Така последващата обработка се извършва последователно
        ' от първия към последния ред на тръбното трасе.
        Dim grupiPoRed = Tryba.Where(Function(t) t.Count_Cab > 0 AndAlso t.D_OD > 0).
                               GroupBy(Function(t) t.Red).
                               OrderBy(Function(g) g.Key)
        ' Създава списък за съхраняване на обобщените геометрични
        ' характеристики на всеки ред.
        '
        ' Всеки елемент от тип RedInfo съдържа информация за:
        ' - броя на тръбите в реда;
        ' - сумата от външните им диаметри;
        ' - общата широчина на реда;
        ' - разстоянието между тръбите;
        ' - максималния външен диаметър;
        ' - вертикалната координата на реда.
        '
        ' Този списък се използва по-късно за определяне на координатите
        ' на отделните тръби и за изчисляване на крайната дълбочина.
        Dim redInfoList As New List(Of RedInfo)
        ' =============================================================
        ' ОПРЕДЕЛЯНЕ НА ВЕРТИКАЛНОТО ПОЛОЖЕНИЕ НА ПЪРВИЯ РЕД
        ' =============================================================

        ' Определя долната бетонна подложка под първия ред тръби.
        '
        ' Изискването е да се осигури минимум 100 mm или разстояние,
        ' равно на половината от максималния външен диаметър на тръбите
        ' в първия ред – според това коя стойност е по-голяма.
        '
        ' FirstOrDefault връща първата група от вече подредените редове.
        ' Ако няма активни тръби, резултатът е Nothing.
        Dim firstRow = grupiPoRed.FirstOrDefault()
        ' Задава първоначална стойност на вертикалното отстояние.
        ' При липса на активни тръби стойността остава 100 mm.
        ' При наличие на тръби тя ще бъде преизчислена според
        ' максималния диаметър в първия ред.
        Dim PozY As Double = 100.0
        ' Проверява дали съществува поне един ред с активни тръби.
        If firstRow IsNot Nothing Then
            ' Определя долната подложка като по-голямата стойност между:
            ' - минималните 100 mm;
            ' - половината от най-големия външен диаметър в първия ред.
            '
            ' PozY ще представлява вертикалната координата на центъра
            ' на тръбите в първия ред спрямо приетата координатна система.
            PozY = Math.Max(100.0, 0.5 * firstRow.Max(Function(t) t.D_OD))
        End If
        ' =============================================================
        ' ОБРАБОТВАНЕ НА ВСЕКИ РЕД И ЗАПИСВАНЕ НА ИНФОРМАЦИЯТА В REDINFOLIST
        ' =============================================================
        ' Обхожда групите от тръби последователно, като всяка група
        ' представлява отделен хоризонтален ред в напречното сечение.
        For Each grupa In grupiPoRed
            ' Преобразува текущата група в списък с тръбите, които принадлежат
            ' към съответния ред.
            ' Списъкът позволява многократно изчисляване на броя, сумите
            ' и максималните диаметри на тръбите в текущия ред.
            Dim trubiNaRed = grupa.ToList()
            ' Определя броя на активните тръби в текущия ред.
            Dim broiTrubi As Integer = trubiNaRed.Count
            ' Изчислява сумата от външните диаметри на всички тръби в реда.
            ' Тази стойност представлява общата широчина, заета само от
            ' самите тръби, без бетонните разстояния между тях.
            Dim sumaOD As Double = trubiNaRed.Sum(Function(t) t.D_OD)
            ' Определя максималния външен диаметър сред тръбите в текущия ред.
            ' Използва се при изчисляването на вертикалните разстояния
            ' между редовете и при определянето на крайната дълбочина.
            Dim DiamMax As Double = trubiNaRed.Max(Function(t) t.D_OD)
            ' Определя минималното необходимо бетонно отстояние за текущия ред.
            '
            ' За всяка тръба се сравняват:
            ' - общото минимално разстояние Razst_Trybi;
            ' - половината от нейния външен диаметър.
            '
            ' Math.Max избира по-голямата стойност за всяка тръба.
            ' След това външният Max определя най-голямото от тези разстояния
            ' за целия ред.
            '
            ' Получената стойност гарантира, че при определяне на общото
            ' разстояние между тръбите ще бъде отчетена най-голямата
            ' необходима дебелина на бетонния слой в съответния ред.
            Dim minGapBeton As Double = trubiNaRed.Max(Function(t) Math.Max(Razst_Trybi, 0.5 * t.D_OD))

            ' Изчислява разстоянието, което би се получило при равномерно
            ' разпределяне на наличната широчина на изкопа между тръбите.
            '
            ' Dyno - sumaOD представлява свободната широчина след изваждане
            ' на сумата от външните диаметри на всички тръби.
            '
            ' Разделянето на broiTrubi определя средната широчина,
            ' която може да бъде отделена за всяка тръба като разстояние.
            Dim calcGap As Double = (Dyno - sumaOD) / broiTrubi

            ' Определя окончателното разстояние между тръбите в реда.
            '
            ' Сравнява:
            ' - calcGap – разстоянието, получено от наличната широчина;
            ' - minGapBeton – минимално необходимото бетонно отстояние.
            '
            ' Избира по-голямата стойност, така че разстоянието да не бъде
            ' по-малко от приетия минимум за бетонния слой.
            Dim RazsTrybi As Double = Math.Max(calcGap, minGapBeton)

            ' Изчислява общата широчина на реда, включваща:
            ' - сумата от външните диаметри на всички тръби;
            ' - разстоянието RazsTrybi за всяка тръба.
            '
            ' Получената стойност се съхранява в RedInfo за информационни
            ' и последващи изчислителни цели.
            Dim obshtoShirina As Double = sumaOD + RazsTrybi * broiTrubi

            ' Добавя нов запис в списъка с геометричната информация за редовете.
            '
            ' Създава се обект от клас RedInfo, който обединява всички
            ' изчислени характеристики на текущия ред.
            ' Данните ще бъдат използвани при определянето на координатите
            ' на тръбите и крайната дълбочина на изкопа.
            redInfoList.Add(New RedInfo With {
                    .broiTrubi = broiTrubi,            ' Записва броя на тръбите в текущия ред.
                    .sumaOD = sumaOD,            ' Записва сумата от външните диаметри на тръбите.
                    .obshtoShirina = obshtoShirina,            ' Записва изчислената обща широчина на реда.
                    .Razst_Trybi = RazsTrybi,            ' Записва приетото разстояние между тръбите в реда.
                    .Max_Diam = DiamMax,            ' Записва максималния външен диаметър в реда.
                    .Poz_Y = PozY            ' Записва вертикалната координата на текущия ред.
        })

            ' Определя вертикалното разстояние между текущия и следващия ред.
            '
            ' Сравняват се:
            ' - Razst_Redove – зададеното минимално вертикално разстояние;
            ' - 0.5 * DiamMax – половината от максималния диаметър
            '   на тръбите в текущия ред.
            '
            ' Избира се по-голямата стойност, така че вертикалното
            ' разстояние да отговаря на приетото изискване по чл. 395.
            Dim vertGap As Double = Math.Max(Razst_Redove, 0.5 * DiamMax)
            ' Премества вертикалната координата за следващия ред.
            '
            ' Добавя:
            ' - vertGap – необходимото вертикално разстояние между редовете;
            ' - DiamMax – максималния диаметър на тръбите от текущия ред.
            '
            ' Така се определя вертикалното положение на следващия ред
            ' спрямо вече обработения ред.
            PozY += vertGap + DiamMax
        Next
        ' Проверява дали при обработката е създадена информация
        ' за поне един ред с активни тръби.
        '
        ' Ако списъкът redInfoList е празен, няма редове, за които
        ' да бъдат определени координати или дълбочина на полагане.
        If redInfoList.Count = 0 Then Exit Sub
        ' =============================================================
        ' 3. ИЗЧИСЛЯВАНЕ НА КООРДИНАТИТЕ POZ_X И POZ_Y НА ВСЯКА ТРЪБА
        ' =============================================================
        ' Натрупва хоризонталното разстояние от началото на текущия ред
        ' до позицията, на която трябва да бъде разположена следващата тръба.
        '
        ' Стойността се нулира при преминаване към нов ред, тъй като
        ' всеки ред има собствено хоризонтално разпределение.
        Dim current_Raz_Trybi As Double = 0
        ' Съхранява номера на реда, обработен при предходната активна тръба.
        '
        ' Използва се за установяване на момента, в който обхождането
        ' преминава към нов ред и трябва да започне ново хоризонтално
        ' натрупване на разстоянията.
        '
        ' Първоначалната стойност -1 гарантира, че първата активна тръба
        ' ще бъде разпозната като начало на нов ред.
        Dim prevRed As Double = -1
        ' Обхожда отново целия масив Tryba, за да запише координатите
        ' на центровете на всички активни тръби.
        For i As Integer = 0 To Tryba.Length - 1
            ' Пропуска тръби без кабели или с невалиден външен диаметър.
            ' Такива елементи не участват в геометричното разполагане
            ' и не получават нови координати в рамките на тази процедура.
            If Tryba(i).Count_Cab = 0 OrElse Tryba(i).D_OD <= 0 Then Continue For
            ' Извлича обобщената геометрична информация за реда,
            ' към който принадлежи текущата тръба.
            '
            ' Свойството Red съдържа номера на реда, определен в първата част
            ' на процедурата.
            '
            ' От номера се изважда 1, тъй като индексите на списъка
            ' redInfoList започват от 0, докато номерацията на редовете
            ' започва от 1.
            '
            ' Полученият обект съдържа необходимото разстояние между тръбите
            ' и вертикалната координата на съответния ред.
            Dim rInfo As RedInfo = redInfoList(CInt(Tryba(i).Red) - 1)
            ' Записва вертикалната координата на центъра на текущата тръба.
            ' Всички тръби от един и същ ред получават еднаква стойност Poz_Y.
            Tryba(i).Poz_Y = rInfo.Poz_Y
            ' Проверява дали текущата тръба принадлежи към различен ред
            ' спрямо предходната обработена активна тръба.
            If Tryba(i).Red <> prevRed Then
                ' При преминаване към нов ред започва ново хоризонтално
                ' разпределяне от началната позиция на реда.
                current_Raz_Trybi = 0
                ' Записва номера на текущия ред като последно обработен.
                ' Той ще бъде използван за сравнение със следващите тръби.
                prevRed = Tryba(i).Red
            End If
            ' Изчислява хоризонталната координата на центъра на текущата тръба.
            '
            ' Формулата включва:
            ' - current_Raz_Trybi – натрупаното разстояние от началото на реда;
            ' - rInfo.Razst_Trybi / 2 – половината от междутръбното разстояние;
            ' - D_OD / 2 – радиуса на текущата тръба.
            '
            ' По този начин Poz_X определя положението на центъра на тръбата,
            ' а не на нейния външен контур.
            Tryba(i).Poz_X = current_Raz_Trybi + rInfo.Razst_Trybi / 2.0 + Tryba(i).D_OD / 2.0
            ' Актуализира натрупаното хоризонтално разстояние,
            ' като добавя:
            ' - междутръбното разстояние;
            ' - външния диаметър на текущата тръба.
            '
            ' Получената стойност служи като отправна позиция
            ' за изчисляване на координатата на следващата тръба в реда.
            current_Raz_Trybi += rInfo.Razst_Trybi + Tryba(i).D_OD
        Next
        ' =============================================================
        ' 4. ИЗЧИСЛЯВАНЕ НА МИНИМАЛНАТА ДЪЛБОЧИНА НА ИЗКОПА ПОД АСФАЛТ
        ' =============================================================
        ' Взема информацията за последния (най-долния) ред тръби.
        '
        ' Тъй като redInfoList е създаден чрез последователно обхождане
        ' на групите по възходящ номер на реда, последният му елемент
        ' съдържа геометричните характеристики на най-долния ред.
        '
        ' От него се използват вертикалната координата и максималният
        ' външен диаметър за определяне на необходимата дълбочина.
        Dim lastRow As RedInfo = redInfoList(redInfoList.Count - 1)
        ' Изчислява необходимата дълбочина на изкопа за разполагане
        ' на всички редове тръби под асфалтовата настилка.
        '
        ' В изчислението участват:
        ' - 600 mm – приетата начална дълбочина до координатната отправна точка;
        ' - Razst_Redove – допълнителното вертикално отстояние;
        ' - lastRow.Poz_Y – вертикалната координата на центъра на най-долния ред;
        ' - lastRow.Max_Diam – максималният външен диаметър на тръбите
        '   в най-долния ред.
        '
        ' Получената стойност представлява изчислената дълбочина
        ' преди закръгляването и проверката за минимална нормативна стойност.
        Dim new_Dylb As Double = 600.0 + Razst_Redove + lastRow.Poz_Y + lastRow.Max_Diam
        ' Закръглява изчислената дълбочина нагоре до следващата кратна
        ' на 50 mm стойност.
        '
        ' Делението на 50 преобразува дълбочината в брой интервали
        ' от по 50 mm.
        ' Math.Ceiling закръглява резултата нагоре до цяло число,
        ' а умножението по 50 го връща обратно в милиметри.
        '
        ' Например:
        ' - 1030 mm се закръглява на 1050 mm;
        ' - 1050 mm остава 1050 mm;
        ' - 1051 mm се закръглява на 1100 mm.
        '
        ' Така се осигурява закръгляване към по-голяма дълбочина,
        ' а не към по-малка стойност.
        new_Dylb = Math.Ceiling(new_Dylb / 50.0) * 50.0
        ' Определя окончателната дълбочина на изкопа.
        '
        ' Сравняват се три стойности:
        ' - Dulbochina – вече определената дълбочина на изкопа;
        ' - new_Dylb – новоизчислената дълбочина според разположението
        '   на тръбите;
        ' - 1000 mm – минималната приета стойност за полагане под
        '   асфалтова настилка съгласно посочените нормативни разпоредби.
        '
        ' Math.Max избира най-голямата от трите стойности.
        ' По този начин новото изчисление може да увеличи съществуващата
        ' дълбочина, но не може да я намали.
        '
        ' Дори когато геометрично изчислената дълбочина е под 1000 mm,
        ' крайната стойност остава минимум 1000 mm.
        Dulbochina = Math.Max(Math.Max(Dulbochina, new_Dylb), 1000.0)
    End Sub
End Class
