Option Explicit

Sub GenerateUSPleadingPaper()
    Dim doc As Document
    Dim sec As Section
    Dim origView As WdViewType
    
    Set doc = ActiveDocument
    origView = doc.ActiveWindow.View.Type
    
    Application.ScreenUpdating = False
    doc.ActiveWindow.View.Type = wdNormalView
    
    Set sec = doc.Sections(1)
    
    ' 1. Формат страницы US Letter (8.5 x 11 дюймов) и стандартные юридические поля
    With sec.PageSetup
        .PaperSize = wdPaperLetter
        .Orientation = wdOrientPortrait
        .TopMargin = InchesToPoints(1#)
        .BottomMargin = InchesToPoints(1#)
        .LeftMargin = InchesToPoints(1.35)   ' Место слева под номера строк (1-28) и двойную линию
        .RightMargin = InchesToPoints(0.75)  ' Место справа под одинарную линию
        .HeaderDistance = InchesToPoints(0.5)
        .FooterDistance = InchesToPoints(0.5)
        .DifferentFirstPageHeaderFooter = False
    End With
    
    ' 2. Очищаем колонтитулы и рисуем вертикальные линии + нумерацию строк 1-28 на всех страницах
    sec.Headers(wdHeaderFooterPrimary).Range.Text = ""
    sec.Footers(wdHeaderFooterPrimary).Range.Text = ""
    
    DrawPleadingLinesAndNumbers sec.Headers(wdHeaderFooterPrimary)
    SetupPleadingFooter sec.Footers(wdHeaderFooterPrimary)
    
    ' 3. Заполняем 1-ю страницу судебного документа (шапка адвокатов, суд, Caption Box и текст ходатайства)
    BuildFirstPageContent doc
    BuildSecondPageContent doc
    
    doc.ActiveWindow.View.Type = origView
    doc.Fields.Update
    Application.ScreenUpdating = True
    MsgBox "Судебный документ (US Pleading Paper) успешно сгенерирован!", vbInformation
End Sub

' --- Отрисовка двойной левой линии, одинарной правой линии и колонки строк 1-28 ---
Private Sub DrawPleadingLinesAndNumbers(hdr As HeaderFooter)
    Dim lineLeft1 As Shape, lineLeft2 As Shape, lineRight As Shape
    Dim numBox As Shape
    Dim i As Integer
    Dim linesText As String
    
    ' Левая двойная вертикальная линия (на отступе 1.15" и 1.20" от левого края листа)
    Set lineLeft1 = hdr.Shapes.AddLine(InchesToPoints(1.15), InchesToPoints(0.8), InchesToPoints(1.15), InchesToPoints(10.2), hdr.Range)
    FormatRuleLine lineLeft1
    
    Set lineLeft2 = hdr.Shapes.AddLine(InchesToPoints(1.2), InchesToPoints(0.8), InchesToPoints(1.2), InchesToPoints(10.2), hdr.Range)
    FormatRuleLine lineLeft2
    
    ' Правая одинарная вертикальная линия (на отступе 7.9" от левого края листа)
    Set lineRight = hdr.Shapes.AddLine(InchesToPoints(7.9), InchesToPoints(0.8), InchesToPoints(7.9), InchesToPoints(10.2), hdr.Range)
    FormatRuleLine lineRight
    
    ' Колонка номеров строк 1..28 слева от двойной линии
    Set numBox = hdr.Shapes.AddTextbox(msoTextOrientationHorizontal, _
        InchesToPoints(0.55), InchesToPoints(1#), InchesToPoints(0.5), InchesToPoints(9#), hdr.Range)
        
    With numBox
        .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
        .RelativeVerticalPosition = wdRelativeVerticalPositionPage
        .Fill.Visible = msoFalse
        .Line.Visible = msoFalse
        .WrapFormat.Type = wdWrapNone
        .TextFrame.MarginLeft = 0
        .TextFrame.MarginRight = 0
        .TextFrame.MarginTop = 0
        .TextFrame.MarginBottom = 0
    End With
    
    linesText = ""
    For i = 1 To 28
        linesText = linesText & CStr(i)
        If i < 28 Then linesText = linesText & vbCrLf
    Next i
    
    With numBox.TextFrame.TextRange
        .Text = linesText
        .Font.Name = "Times New Roman"
        .Font.Size = 12
        .Font.Color = RGB(80, 80, 80)
        .ParagraphFormat.Alignment = wdAlignParagraphRight
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.SpaceAfter = 0
        .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
        .ParagraphFormat.LineSpacing = 23.1 ' Точная синхронизация с двойным интервалом (Double) основного текста
    End With
End Sub

Private Sub FormatRuleLine(shp As Shape)
    With shp
        .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
        .RelativeVerticalPosition = wdRelativeVerticalPositionPage
        .Line.ForeColor.RGB = RGB(0, 0, 0)
        .Line.Weight = 0.75
        .WrapFormat.Type = wdWrapNone
    End With
End Sub

' --- Нижний колонтитул с горизонтальной чертой и номером страницы ---
Private Sub SetupPleadingFooter(ftr As HeaderFooter)
    Dim rng As Range
    Set rng = ftr.Range
    rng.Text = "VERIFIED COMPLAINT FOR SPECIFIC PERFORMANCE  -  "
    rng.Font.Name = "Times New Roman"
    rng.Font.Size = 10
    rng.ParagraphFormat.Alignment = wdAlignParagraphCenter
    
    ' Делаем отступы абзаца точно по вертикальным линиям (1.2" слева и 0.6" справа)
    rng.ParagraphFormat.LeftIndent = InchesToPoints(-0.15)
    rng.ParagraphFormat.RightIndent = InchesToPoints(-0.15)
    
    With rng.ParagraphFormat.Borders(wdBorderTop)
        .LineStyle = wdLineStyleSingle
        .LineWidth = wdLineWidth075pt
        .Color = RGB(0, 0, 0)
    End With
    
    rng.Collapse wdCollapseEnd
    rng.Fields.Add rng, wdFieldEmpty, "PAGE", True
End Sub


' --- Наполнение 1-й страницы (Реквизиты дела Twitter v. Musk) ---
Private Sub BuildFirstPageContent(doc As Document)
    Dim rng As Range
    Dim tbl As Table
    Dim r As Integer
    
    Set rng = doc.Content
    
    ' 1. Блок представителей истца (строки 1-6)
    rng.Text = "POTTER ANDERSON & CORROON LLP" & vbCrLf & _
               "Peter J. Walsh, Jr. (No. 2437)" & vbCrLf & _
               "Kevin R. Shannon (No. 3137)" & vbCrLf & _
               "1313 N. Market Street, Hercules Plaza, 6th Floor" & vbCrLf & _
               "Wilmington, Delaware 19801" & vbCrLf & _
               "Attorneys for Plaintiff Twitter, Inc." & vbCrLf & vbCrLf
               
    With doc.Range(0, rng.End)
        .Font.Name = "Times New Roman"
        .Font.Size = 12
        .ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.SpaceAfter = 0
    End With
    
    ' 2. Название суда по центру (строка 8)
    Set rng = doc.Content
    rng.Collapse wdCollapseEnd
    rng.Text = "IN THE COURT OF CHANCERY OF THE STATE OF DELAWARE" & vbCrLf & vbCrLf
    With doc.Paragraphs(doc.Paragraphs.Count - 2).Range
        .Font.Name = "Times New Roman"
        .Font.Size = 12
        .Font.Bold = True
        .ParagraphFormat.Alignment = wdAlignParagraphCenter
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.SpaceAfter = 0
    End With
    
    ' 3. Судебная шапка-титульник со скобками ")" (Caption Box)
    Set rng = doc.Content
    rng.Collapse wdCollapseEnd
    Set tbl = doc.Tables.Add(rng, 11, 3)
    
    With tbl
        .AllowAutoFit = False
        .Borders.Enable = False
        .TopPadding = 0
        .BottomPadding = 0
        .LeftPadding = InchesToPoints(0.05)
        .RightPadding = InchesToPoints(0.05)
        
        ' Верхняя и нижняя линии левого блока сторон дела (по стандарту Delaware Court of Chancery)
        .Cell(1, 1).Borders(wdBorderTop).LineStyle = wdLineStyleSingle
        .Cell(1, 1).Borders(wdBorderTop).LineWidth = wdLineWidth075pt
        .Cell(11, 1).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
        .Cell(11, 1).Borders(wdBorderBottom).LineWidth = wdLineWidth075pt
    End With
    
    For r = 1 To 11
        tbl.Rows(r).HeightRule = wdRowHeightExactly
        tbl.Rows(r).Height = InchesToPoints(0.18)
        tbl.Cell(r, 1).Width = InchesToPoints(3.55)
        tbl.Cell(r, 2).Width = InchesToPoints(0.25)
        tbl.Cell(r, 3).Width = InchesToPoints(2.75)
        
        ' Центральная колонка со скобками ")"
        SetPleadingCell tbl.Cell(r, 2), ")", False, wdAlignParagraphCenter
    Next r
    
    ' Левая колонка: Истец и Ответчики
    SetPleadingCell tbl.Cell(1, 1), "TWITTER, INC.,", True, wdAlignParagraphLeft
    SetPleadingCell tbl.Cell(3, 1), "        Plaintiff and", False, wdAlignParagraphLeft
    SetPleadingCell tbl.Cell(4, 1), "        Counterclaim-Defendant,", False, wdAlignParagraphLeft
    SetPleadingCell tbl.Cell(6, 1), "    v.", False, wdAlignParagraphLeft
    SetPleadingCell tbl.Cell(8, 1), "ELON R. MUSK, X HOLDINGS I, INC.,", True, wdAlignParagraphLeft
    SetPleadingCell tbl.Cell(9, 1), "and X HOLDINGS II, INC.,", True, wdAlignParagraphLeft
    SetPleadingCell tbl.Cell(10, 1), "        Defendants and", False, wdAlignParagraphLeft
    SetPleadingCell tbl.Cell(11, 1), "        Counterclaim-Plaintiffs.", False, wdAlignParagraphLeft
    
    ' Правая колонка: Номер дела, Судья и Название документа
    SetPleadingCell tbl.Cell(2, 3), "C.A. No. 2022-0613-KSJM", True, wdAlignParagraphLeft
    SetPleadingCell tbl.Cell(4, 3), "Hon. Kathaleen St. Jude McCormick", False, wdAlignParagraphLeft
    SetPleadingCell tbl.Cell(5, 3), "Chancellor", False, wdAlignParagraphLeft
    SetPleadingCell tbl.Cell(7, 3), "VERIFIED COMPLAINT FOR", True, wdAlignParagraphLeft
    SetPleadingCell tbl.Cell(8, 3), "SPECIFIC PERFORMANCE", True, wdAlignParagraphLeft
    
    ' 4. Основной текст ходатайства с двойным междустрочным интервалом (синхронно с цифрами 1-28)
    Set rng = doc.Content
    rng.Collapse wdCollapseEnd
    rng.Text = vbCrLf & "    Plaintiff Twitter, Inc. (""Twitter"" or the ""Company""), by and through its undersigned counsel, alleges upon knowledge as to itself and its own acts, and upon information and belief as to all other matters, as follows:" & vbCrLf & _
               "    1. In April 2022, Elon Musk entered into a binding merger agreement with Twitter, promising to use his best efforts to get the deal done. Now, less than three months later, Musk refuses to honor his obligations to Twitter and its stockholders because the deal he signed no longer serves his personal interests."
               
    With doc.Range(tbl.Range.End + 1, doc.Content.End)
        .Font.Name = "Times New Roman"
        .Font.Size = 12
        .ParagraphFormat.Alignment = wdAlignParagraphJustify
        .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
        .ParagraphFormat.LineSpacing = 23.1 ' Тот же шаг, что и у цифр слева!
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.SpaceAfter = 0
    End With

End Sub

Private Sub SetPleadingCell(cel As Cell, txt As String, isBold As Boolean, alignType As WdParagraphAlignment)
    cel.Range.Text = txt
    With cel.Range.Font
        .Name = "Times New Roman"
        .Size = 11
        .Bold = isBold
    End With
    cel.Range.ParagraphFormat.Alignment = alignType
    cel.Range.ParagraphFormat.SpaceBefore = 0
    cel.Range.ParagraphFormat.SpaceAfter = 0
    cel.Range.ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
End Sub

' --- Наполнение 2-й страницы (Финальное прошение, Подписи адвокатов и Certificate of Service) ---
Private Sub BuildSecondPageContent(doc As Document)
    Dim rng As Range
    Dim startPos As Long
    
    ' 1. Вставляем разрыв страницы для перехода на 2-й лист
    Set rng = doc.Content
    rng.Collapse wdCollapseEnd
    rng.InsertBreak Type:=wdPageBreak
    
    Set rng = doc.Content
    rng.Collapse wdCollapseEnd
    startPos = rng.Start
    
    ' 2. Текст прошения и дата подачи
    rng.Text = "    WHEREFORE, Plaintiff Twitter, Inc. respectfully requests that the Court enter an order specifically enforcing Defendants’ obligations under the Merger Agreement and granting such other and further relief as the Court deems just and proper." & vbCrLf & vbCrLf & _
               "Dated: July 12, 2022" & vbCrLf & vbCrLf
               
    With doc.Range(startPos, doc.Content.End)
        .Font.Name = "Times New Roman"
        .Font.Size = 12
        .ParagraphFormat.Alignment = wdAlignParagraphJustify
        .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
        .ParagraphFormat.LineSpacing = 23.1
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.SpaceAfter = 0
    End With
    
    ' 3. Блок подписей адвокатов (сдвинут в правую половину листа на 3.2 дюйма)
    Set rng = doc.Content
    rng.Collapse wdCollapseEnd
    startPos = rng.Start
    
    rng.Text = "Respectfully submitted," & vbCrLf & vbCrLf & _
               "POTTER ANDERSON & CORROON LLP" & vbCrLf & vbCrLf & _
               "By:  /s/ Peter J. Walsh, Jr." & vbCrLf & _
               "       Peter J. Walsh, Jr. (No. 2437)" & vbCrLf & _
               "       Kevin R. Shannon (No. 3137)" & vbCrLf & _
               "       1313 N. Market Street, Hercules Plaza, 6th Floor" & vbCrLf & _
               "       Wilmington, Delaware 19801" & vbCrLf & _
               "       (302) 984-6000" & vbCrLf & _
               "       Attorneys for Plaintiff Twitter, Inc." & vbCrLf & vbCrLf
               
    With doc.Range(startPos, doc.Content.End)
        .Font.Name = "Times New Roman"
        .Font.Size = 11
        .ParagraphFormat.LeftIndent = InchesToPoints(3.1)
        .ParagraphFormat.Alignment = wdAlignParagraphLeft
        .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
        .ParagraphFormat.LineSpacing = 14
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.SpaceAfter = 0
    End With
    
    ' 4. Подтверждение вручения копии иска ответчикам (Certificate of Service)
    Set rng = doc.Content
    rng.Collapse wdCollapseEnd
    startPos = rng.Start
    
    rng.Text = "CERTIFICATE OF SERVICE" & vbCrLf
    With doc.Range(startPos, doc.Content.End)
        .Font.Name = "Times New Roman"
        .Font.Size = 12
        .Font.Bold = True
        .ParagraphFormat.LeftIndent = 0
        .ParagraphFormat.Alignment = wdAlignParagraphCenter
        .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
        .ParagraphFormat.LineSpacing = 23.1
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.SpaceAfter = 0
    End With
    
    Set rng = doc.Content
    rng.Collapse wdCollapseEnd
    startPos = rng.Start
    
    rng.Text = "    I, Peter J. Walsh, Jr., hereby certify that on July 12, 2022, a true and correct copy of the foregoing Verified Complaint for Specific Performance was caused to be served via File & ServeXpress upon counsel of record for Defendants Elon R. Musk, X Holdings I, Inc., and X Holdings II, Inc." & vbCrLf & vbCrLf
    With doc.Range(startPos, doc.Content.End)
        .Font.Name = "Times New Roman"
        .Font.Size = 12
        .Font.Bold = False
        .ParagraphFormat.LeftIndent = 0
        .ParagraphFormat.Alignment = wdAlignParagraphJustify
        .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
        .ParagraphFormat.LineSpacing = 23.1
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.SpaceAfter = 0
    End With
    
    Set rng = doc.Content
    rng.Collapse wdCollapseEnd
    startPos = rng.Start
    
    rng.Text = "/s/ Peter J. Walsh, Jr." & vbCrLf & _
               "Peter J. Walsh, Jr. (No. 2437)"
    With doc.Range(startPos, doc.Content.End)
        .Font.Name = "Times New Roman"
        .Font.Size = 11
        .ParagraphFormat.LeftIndent = InchesToPoints(3.1)
        .ParagraphFormat.Alignment = wdAlignParagraphLeft
        .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
        .ParagraphFormat.LineSpacing = 14
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.SpaceAfter = 0
    End With
End Sub
