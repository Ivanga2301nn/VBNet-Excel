Imports System.Linq
Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.EditorInput
Imports Autodesk.AutoCAD.Geometry
Imports Autodesk.AutoCAD.Runtime

Public Class ReplaceDialuxDynamicLights

    ' =========================================================================
    ' ЕДИННО МЯСТО ЗА НАСТРОЙКИ
    ' =========================================================================
    Private NotInheritable Class Config
        Public Const TargetLayer As String = ""              ' Празно = взима слоя на групата (или на шаблона при UseTemplateLayer = True)
        Public Const UseTemplateLayer As Boolean = False     ' True = копира слоя на посочения блок-шаблон
        Public Const MergeTolerance As Double = 1.0         ' Допуск за групиране на сегментите на едно тяло
        Public Const EraseOldSegments As Boolean = False     ' True след проверка на позицията
        Public Const UseDynamicRecord As Boolean = True      ' True = клонира конкретното *U състояние; False = базов блок + копиране на свойства
    End Class
    ' =========================================================================

    Private Class FixtureGroup
        Public Property Bounds As Extents3d
        Public Property LayerName As String = "0"
        Public ReadOnly Property Ids As New List(Of ObjectId)()
    End Class

    <CommandMethod("ReplaceDialuxByClone")>
    Public Sub ReplaceDialuxByClone()
        Dim doc As Document = Application.DocumentManager.MdiActiveDocument
        Dim db As Database = doc.Database
        Dim ed As Editor = doc.Editor

        ' 1. Посочваме готовия динамичен блок-шаблон в чертежа
        Dim entOpts As New PromptEntityOptions(vbLf & "Посочи готовия динамичен блок-шаблон (например LED_ULTRALUX_нов): ")
        entOpts.SetRejectMessage(vbLf & "Моля, посочи BlockReference.")
        entOpts.AddAllowedClass(GetType(BlockReference), exactMatch:=False)

        Dim entRes As PromptEntityResult = ed.GetEntity(entOpts)
        If entRes.Status <> PromptStatus.OK Then Return

        ' 2. Маркираме 3D полилиниите (без фиксиран слой)
        Dim selOpts As New PromptSelectionOptions()
        selOpts.MessageForAdding = vbLf & "Маркирай 3D полилиниите на осветителните тела: "
        Dim selRes As PromptSelectionResult = ed.GetSelection(selOpts)
        If selRes.Status <> PromptStatus.OK Then Return

        Dim groups As New List(Of FixtureGroup)()
        Dim polyCount As Integer = 0
        Dim templateId As ObjectId = entRes.ObjectId

        Using tr As Transaction = db.TransactionManager.StartTransaction()
            Dim templateBr As BlockReference = TryCast(tr.GetObject(templateId, OpenMode.ForRead), BlockReference)
            If templateBr Is Nothing Then Return

            Dim templatePos As Point3d = templateBr.Position
            Dim templateRot As Double = templateBr.Rotation
            Dim templateLayer As String = templateBr.Layer

            ' 3. Групиране на Polyline3d по осветителни тела
            For Each so As SelectedObject In selRes.Value
                Dim p3 As Polyline3d = TryCast(tr.GetObject(so.ObjectId, OpenMode.ForRead), Polyline3d)
                If p3 Is Nothing Then Continue For

                polyCount += 1
                Dim ext As Extents3d = p3.GeometricExtents
                Dim entLayer As String = p3.Layer

                Dim matching = groups.Where(Function(g) BoxesOverlap(g.Bounds, ext, Config.MergeTolerance)).ToList()
                Dim target As FixtureGroup

                If matching.Count = 0 Then
                    target = New FixtureGroup With {
                        .Bounds = ext,
                        .LayerName = entLayer
                    }
                    groups.Add(target)
                Else
                    target = matching(0)
                    Dim merged As Extents3d = target.Bounds
                    merged.AddExtents(ext)

                    For i As Integer = 1 To matching.Count - 1
                        Dim other = matching(i)
                        merged.AddExtents(other.Bounds)
                        target.Ids.AddRange(other.Ids)
                        groups.Remove(other)
                    Next

                    target.Bounds = merged
                End If

                target.Ids.Add(p3.ObjectId)
            Next

            ed.WriteMessage(vbLf & $"Polyline3d: {polyCount} -> Групи (тела): {groups.Count}")

            Dim msId As ObjectId = SymbolUtilityServices.GetBlockModelSpaceId(db)
            Dim ms As BlockTableRecord = CType(tr.GetObject(msId, OpenMode.ForWrite), BlockTableRecord)

            ' 4. Копираме блока-шаблон във всяка група
            For Each g In groups
                Dim cx As Double = (g.Bounds.MinPoint.X + g.Bounds.MaxPoint.X) / 2.0
                Dim cy As Double = (g.Bounds.MinPoint.Y + g.Bounds.MaxPoint.Y) / 2.0
                Dim insPt As New Point3d(cx, cy, templatePos.Z)

                Dim finalLayer As String = If(Not String.IsNullOrWhiteSpace(Config.TargetLayer),
                                              Config.TargetLayer,
                                              If(Config.UseTemplateLayer, templateLayer, g.LayerName))

                CreateClonedDynamicBlock(tr, ms, templateBr, insPt, templateRot, finalLayer, ed)

                If Config.EraseOldSegments Then
                    For Each id In g.Ids
                        Dim ent As Entity = CType(tr.GetObject(id, OpenMode.ForWrite), Entity)
                        ent.Erase()
                    Next
                End If
            Next

            tr.Commit()
        End Using
    End Sub

    Private Function CreateClonedDynamicBlock(
        tr As Transaction,
        ms As BlockTableRecord,
        templateBr As BlockReference,
        insPt As Point3d,
        templateRot As Double,
        finalLayer As String,
        ed As Editor
    ) As BlockReference
        Dim useDynamicRecord As Boolean = Config.UseDynamicRecord AndAlso templateBr.IsDynamicBlock
        Dim btrId As ObjectId = If(useDynamicRecord, templateBr.DynamicBlockTableRecord, templateBr.BlockTableRecord)
        Dim btr As BlockTableRecord = CType(tr.GetObject(btrId, OpenMode.ForRead), BlockTableRecord)

        Dim copyBr As New BlockReference(insPt, btrId)
        copyBr.ScaleFactors = templateBr.ScaleFactors
        copyBr.Rotation = templateBr.Rotation
        copyBr.Normal = templateBr.Normal
        copyBr.Layer = finalLayer

        ms.AppendEntity(copyBr)
        tr.AddNewlyCreatedDBObject(copyBr, True)

        If Not useDynamicRecord AndAlso templateBr.IsDynamicBlock AndAlso copyBr.IsDynamicBlock Then
            CopyDynamicPropertiesVisibilityFirst(templateBr, copyBr, ed)
        End If

        Dim posDelta As Vector3d = insPt - templateBr.Position
        Dim rotDelta As Double = copyBr.Rotation - templateRot
        CopyAttributesWithOffset(templateBr, copyBr, btr, tr, posDelta, rotDelta)

        Return copyBr
    End Function

    Private Sub CopyDynamicPropertiesVisibilityFirst(sourceBr As BlockReference, targetBr As BlockReference, ed As Editor)
        Dim srcProps = sourceBr.DynamicBlockReferencePropertyCollection.Cast(Of DynamicBlockReferenceProperty)().
            Where(Function(p) Not p.ReadOnly).
            OrderByDescending(Function(p) p.PropertyName.IndexOf("Visibility", StringComparison.OrdinalIgnoreCase) >= 0)

        Dim dstProps = targetBr.DynamicBlockReferencePropertyCollection.Cast(Of DynamicBlockReferenceProperty)().
            Where(Function(p) Not p.ReadOnly).ToList()

        For Each srcProp In srcProps
            Dim dstProp = dstProps.FirstOrDefault(Function(p) String.Equals(p.PropertyName, srcProp.PropertyName, StringComparison.OrdinalIgnoreCase))
            If dstProp Is Nothing Then Continue For
            Try
                dstProp.Value = srcProp.Value
            Catch ex As Exception
                ed.WriteMessage(vbLf & $"Предупреждение за параметър '{srcProp.PropertyName}': {ex.Message}")
            End Try
        Next
    End Sub

    Private Sub CopyAttributesWithOffset(
        sourceBr As BlockReference,
        targetBr As BlockReference,
        btr As BlockTableRecord,
        tr As Transaction,
        posDelta As Vector3d,
        rotDelta As Double
    )
        If Not btr.HasAttributeDefinitions Then Return

        Dim srcMap As New Dictionary(Of String, (Text As String, Pos As Point3d, Rot As Double))(StringComparer.OrdinalIgnoreCase)
        For Each attId As ObjectId In sourceBr.AttributeCollection
            Dim att As AttributeReference = TryCast(tr.GetObject(attId, OpenMode.ForRead), AttributeReference)
            If att IsNot Nothing Then
                srcMap(att.Tag) = (att.TextString, att.Position, att.Rotation)
            End If
        Next

        For Each entId As ObjectId In btr
            Dim attDef As AttributeDefinition = TryCast(tr.GetObject(entId, OpenMode.ForRead), AttributeDefinition)
            If attDef Is Nothing OrElse attDef.Constant Then Continue For

            Dim attRef As New AttributeReference()
            attRef.SetAttributeFromBlock(attDef, targetBr.BlockTransform)

            Dim info As (Text As String, Pos As Point3d, Rot As Double) = Nothing
            If srcMap.TryGetValue(attDef.Tag, info) Then
                attRef.TextString = info.Text
                attRef.Position = info.Pos + posDelta
                attRef.Rotation = info.Rot + rotDelta
            End If

            targetBr.AttributeCollection.AppendAttribute(attRef)
            tr.AddNewlyCreatedDBObject(attRef, True)
        Next
    End Sub

    Private Function BoxesOverlap(a As Extents3d, b As Extents3d, tol As Double) As Boolean
        Return Not (b.MaxPoint.X < a.MinPoint.X - tol OrElse
                    b.MinPoint.X > a.MaxPoint.X + tol OrElse
                    b.MaxPoint.Y < a.MinPoint.Y - tol OrElse
                    b.MinPoint.Y > a.MaxPoint.Y + tol)
    End Function

End Class