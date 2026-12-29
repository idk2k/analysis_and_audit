Option Explicit

Sub BuildFullGOSTDocument()
    Dim doc As Document
    Dim sec As Section
    Dim i As Integer
    Dim headings As Variant
    Dim h As Variant
    
    Set doc = ActiveDocument
    Application.ScreenUpdating = False
    
    ' 1. Список заголовков для разбиения на разделы
    headings = Array("СОДЕРЖАНИЕ", "ВВЕДЕНИЕ", "ГЛАВА 1", "ГЛАВА 2", "ГЛАВА 3", "ЗАКЛЮЧЕНИЕ", "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", "СПИСОК ЛИТЕРАТУРЫ")
    
    For Each h In headings
        InsertSectionBreakBeforeText doc, CStr(h)
    Next h
    
    If doc.Sections.Count < 2 Then
        Application.ScreenUpdating = True
        MsgBox "Не найдено ни одного заголовка для создания разделов! Сначала запустите скрипт создания каркаса или добавьте заголовки в текст.", vbExclamation
        Exit Sub
    End If
    
    ' 2. Настраиваем разделы начиная со 2-го (1-й — титульный лист)
    For i = 2 To doc.Sections.Count
        Set sec = doc.Sections(i)
        
        With sec.PageSetup
            .PaperSize = wdPaperA4
            .Orientation = wdOrientPortrait
            .LeftMargin = MillimetersToPoints(25)
            .RightMargin = MillimetersToPoints(10)
            .TopMargin = MillimetersToPoints(10)
            .BottomMargin = MillimetersToPoints(25)
            .FooterDistance = MillimetersToPoints(5)
            .HeaderDistance = MillimetersToPoints(5)
            .DifferentFirstPageHeaderFooter = True
        End With
        
        sec.Headers(wdHeaderFooterFirstPage).LinkToPrevious = False
        sec.Headers(wdHeaderFooterPrimary).LinkToPrevious = False
        sec.Footers(wdHeaderFooterFirstPage).LinkToPrevious = False
        sec.Footers(wdHeaderFooterPrimary).LinkToPrevious = False
        
        sec.Headers(wdHeaderFooterFirstPage).Range.Delete
        sec.Headers(wdHeaderFooterPrimary).Range.Delete
        sec.Footers(wdHeaderFooterFirstPage).Range.Delete
        sec.Footers(wdHeaderFooterPrimary).Range.Delete
        
        ' Внешняя рамка листа
        DrawOuterBorder sec.Headers(wdHeaderFooterFirstPage)
        DrawOuterBorder sec.Headers(wdHeaderFooterPrimary)
        
        ' Штампы
        CreateBigStamp sec.Footers(wdHeaderFooterFirstPage)
        CreateSmallStamp sec.Footers(wdHeaderFooterPrimary)
    Next i
    
    doc.Fields.Update
    Application.ScreenUpdating = True
    MsgBox "Готово! Создано разделов с рамками: " & (doc.Sections.Count - 1), vbInformation
End Sub

Private Sub InsertSectionBreakBeforeText(doc As Document, targetText As String)
    Dim p As Paragraph
    Dim cleanTxt As String
    
    For Each p In doc.Paragraphs
        cleanTxt = UCase(Trim(p.Range.Text))
        cleanTxt = Replace(cleanTxt, Chr(13), "")
        cleanTxt = Replace(cleanTxt, Chr(7), "")
        
        If Len(cleanTxt) > 0 And Len(cleanTxt) < 60 Then
            If InStr(1, cleanTxt, UCase(targetText), vbTextCompare) > 0 Then
                If Not IsNumeric(Right(cleanTxt, 1)) Or InStr(1, cleanTxt, "ГЛАВА", vbTextCompare) > 0 Then
                    If p.Range.Start > 10 Then
                        Dim prevChar As String
                        prevChar = doc.Range(p.Range.Start - 1, p.Range.Start).Text
                        If prevChar <> Chr(12) Then
                            Dim rng As Range
                            Set rng = p.Range
                            rng.Collapse wdCollapseStart
                            rng.InsertBreak Type:=wdSectionBreakNextPage
                        End If
                    End If
                End If
            End If
        End If
    Next p
End Sub

Private Sub DrawOuterBorder(hdr As HeaderFooter)
    Dim shp As Shape
    Set shp = hdr.Shapes.AddShape(msoShapeRectangle, _
        Left:=MillimetersToPoints(20), _
        Top:=MillimetersToPoints(5), _
        Width:=MillimetersToPoints(185), _
        Height:=MillimetersToPoints(287), _
        Anchor:=hdr.Range)
        
    With shp
        .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
        .RelativeVerticalPosition = wdRelativeVerticalPositionPage
        .Fill.Visible = msoFalse
        .Line.Visible = msoTrue
        .Line.ForeColor.RGB = RGB(0, 0, 0)
        .Line.Weight = 1.5
        .WrapFormat.Type = wdWrapNone
    End With
End Sub
Private Sub CreateBigStamp(ftr As HeaderFooter)
    Dim tbl As Table
    Dim colWidths As Variant
    
    Set tbl = ftr.Range.Tables.Add(Range:=ftr.Range, NumRows:=8, NumColumns:=9)
    colWidths = Array(7, 10, 23, 15, 10, 70, 15, 15, 20)
    
    ' 252 мм от верхнего края страницы + 40 мм высота = 292 мм (ровно стык с нижней линией рамки!)
    FormatStampTable tbl, colWidths, 8, 252
    
    tbl.Cell(6, 7).Merge MergeTo:=tbl.Cell(8, 9) ' Вуз / кафедра
    tbl.Cell(4, 6).Merge MergeTo:=tbl.Cell(8, 6) ' Наименование
    tbl.Cell(1, 6).Merge MergeTo:=tbl.Cell(3, 9) ' Шифр документа
    
    SetCellText tbl.Cell(3, 1), "Изм.", 7
    SetCellText tbl.Cell(3, 2), "Лист", 7
    SetCellText tbl.Cell(3, 3), "№ докум.", 7
    SetCellText tbl.Cell(3, 4), "Подпись", 7
    SetCellText tbl.Cell(3, 5), "Дата", 7
    
    SetCellText tbl.Cell(4, 1), "Разраб.", 7
    SetCellText tbl.Cell(5, 1), "Провер.", 7
    SetCellText tbl.Cell(6, 1), "Реценз.", 7
    SetCellText tbl.Cell(7, 1), "Н. контр.", 7
    SetCellText tbl.Cell(8, 1), "Утверд.", 7
    
    SetCellText tbl.Cell(4, 7), "Лит.", 8
    SetCellText tbl.Cell(4, 8), "Лист", 8
    SetCellText tbl.Cell(4, 9), "Листов", 8
    
    InsertPageField tbl.Cell(5, 8), "PAGE"
    InsertPageField tbl.Cell(5, 9), "NUMPAGES"
    
    SetCellText tbl.Cell(1, 6), "ВКР 00.00.00 0.000-0", 12, True
    SetCellText tbl.Cell(4, 6), "НАИМЕНОВАНИЕ РАЗДЕЛА", 11, True
    SetCellText tbl.Cell(6, 7), "АлтГУ, кафедра ИБ", 9, True
End Sub

Private Sub CreateSmallStamp(ftr As HeaderFooter)
    Dim tbl As Table
    Dim colWidths As Variant
    
    Set tbl = ftr.Range.Tables.Add(Range:=ftr.Range, NumRows:=3, NumColumns:=7)
    colWidths = Array(7, 10, 23, 15, 10, 110, 10)
    
    ' 277 мм от верхнего края страницы + 15 мм высота = 292 мм (ровно стык с нижней линией рамки!)
    FormatStampTable tbl, colWidths, 3, 277
    
    tbl.Cell(2, 7).Merge MergeTo:=tbl.Cell(3, 7) ' Номер листа
    tbl.Cell(1, 6).Merge MergeTo:=tbl.Cell(3, 6) ' Шифр документа
    
    SetCellText tbl.Cell(3, 1), "Изм.", 7
    SetCellText tbl.Cell(3, 2), "Лист", 7
    SetCellText tbl.Cell(3, 3), "№ докум.", 7
    SetCellText tbl.Cell(3, 4), "Подпись", 7
    SetCellText tbl.Cell(3, 5), "Дата", 7
    SetCellText tbl.Cell(1, 7), "Лист", 8
    
    SetCellText tbl.Cell(1, 6), "ВКР 00.00.00 0.000-0", 12, True
    InsertPageField tbl.Cell(2, 7), "PAGE"
End Sub

Private Sub FormatStampTable(tbl As Table, colWidths As Variant, numRows As Integer, topPosMM As Double)
    Dim r As Integer, c As Integer
    
    With tbl
        .AllowAutoFit = False
        .PreferredWidthType = wdPreferredWidthPoints
        .PreferredWidth = MillimetersToPoints(185)
        
        .Rows.WrapAroundText = True
        .Rows.HorizontalPosition = MillimetersToPoints(20)
        .Rows.RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
        .Rows.VerticalPosition = MillimetersToPoints(topPosMM)
        .Rows.RelativeVerticalPosition = wdRelativeVerticalPositionPage
        .Rows.AllowOverlap = True
        
        .TopPadding = 0
        .BottomPadding = 0
        .LeftPadding = MillimetersToPoints(0.3)
        .RightPadding = MillimetersToPoints(0.3)
        
        .Borders.InsideLineStyle = wdLineStyleSingle
        .Borders.OutsideLineStyle = wdLineStyleSingle
        .Borders.InsideLineWidth = wdLineWidth150pt
        .Borders.OutsideLineWidth = wdLineWidth150pt
    End With
    
    For r = 1 To numRows
        tbl.Rows(r).HeightRule = wdRowHeightExactly
        tbl.Rows(r).Height = MillimetersToPoints(5)
        For c = 1 To UBound(colWidths) + 1
            With tbl.Cell(r, c)
                .PreferredWidthType = wdPreferredWidthPoints
                .PreferredWidth = MillimetersToPoints(colWidths(c - 1))
                .VerticalAlignment = wdCellAlignVerticalCenter
            End With
        Next c
    Next r
End Sub

Private Sub FormatStampTable(tbl As Table, colWidths As Variant, numRows As Integer)
    Dim r As Integer, c As Integer
    
    With tbl
        .Rows.WrapAroundText = True
        .Rows.HorizontalPosition = MillimetersToPoints(20)
        .Rows.RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
        .Rows.VerticalPosition = wdTableBottom
        .Rows.RelativeVerticalPosition = wdRelativeVerticalPositionMargin
        .Rows.AllowOverlap = True
        
        .TopPadding = 0
        .BottomPadding = 0
        .LeftPadding = MillimetersToPoints(1)
        .RightPadding = MillimetersToPoints(1)
        
        .Borders.InsideLineStyle = wdLineStyleSingle
        .Borders.OutsideLineStyle = wdLineStyleSingle
        .Borders.InsideLineWidth = wdLineWidth150pt
        .Borders.OutsideLineWidth = wdLineWidth150pt
    End With
    
    For r = 1 To numRows
        tbl.Rows(r).HeightRule = wdRowHeightExactly
        tbl.Rows(r).Height = MillimetersToPoints(5)
        For c = 1 To UBound(colWidths) + 1
            tbl.Cell(r, c).Width = MillimetersToPoints(colWidths(c - 1))
            tbl.Cell(r, c).VerticalAlignment = wdCellAlignVerticalCenter
        Next c
    Next r
End Sub

Private Sub SetCellText(cel As Cell, txt As String, fSize As Integer, Optional isBold As Boolean = False)
    cel.Range.Text = txt
    With cel.Range.Font
        .Name = "Times New Roman"
        .Size = fSize
        .Bold = isBold
    End With
    cel.Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
    cel.Range.ParagraphFormat.SpaceBefore = 0
    cel.Range.ParagraphFormat.SpaceAfter = 0
    cel.Range.ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
End Sub

Private Sub InsertPageField(cel As Cell, fieldName As String)
    Dim rng As Range
    cel.Range.Text = ""
    Set rng = cel.Range
    rng.Collapse wdCollapseStart
    
    rng.Fields.Add Range:=rng, Type:=wdFieldEmpty, Text:=fieldName, PreserveFormatting:=True
    
    With cel.Range.Font
        .Name = "Times New Roman"
        .Size = 10
    End With
    cel.Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
End Sub
