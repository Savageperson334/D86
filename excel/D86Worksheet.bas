Attribute VB_Name = "D86Worksheet"
Option Explicit

' D86 worksheet release candidate 0.8.
' Import into a blank macro-enabled workbook and run D86Build.
' All cut calculations use unrounded corrected temperatures.

Private Function Scalar(ByVal v As Variant) As Variant
    If IsObject(v) Then
        Scalar = v.Value2
    Else
        Scalar = v
    End If
End Function

Private Function Present(ByVal v As Variant) As Boolean
    Dim x As Variant
    x = Scalar(v)
    If IsError(x) Or IsEmpty(x) Or IsNull(x) Then Exit Function
    If Len(Trim$(CStr(x))) = 0 Then Exit Function
    Present = IsNumeric(x)
End Function

Private Function Measured(ByVal v As Variant) As Boolean
    If Not Present(v) Then Exit Function
    Measured = (CDbl(Scalar(v)) <> 0)
End Function

Public Function D86Corrected(ByVal raw As Variant, ByVal manual As Variant, ByVal mode As String, _
    ByVal pressure As Variant, ByVal therm As Variant, ByVal group As Variant, _
    ByVal slope As Variant, ByVal timm As Variant, ByVal tamb As Variant) As Variant
    Dim p As Double, t As Double, g As Double, tp As Double
    raw = Scalar(raw): manual = Scalar(manual): pressure = Scalar(pressure): therm = Scalar(therm)
    group = Scalar(group): slope = Scalar(slope): timm = Scalar(timm): tamb = Scalar(tamb)
    D86Corrected = ""
    If mode = "Manual" Then
        If Measured(manual) Then D86Corrected = CDbl(manual)
        Exit Function
    End If
    If Not Measured(raw) Then Exit Function
    If Not Present(pressure) Or Not Present(therm) Or Not Present(group) Then GoTo Invalid
    p = CDbl(pressure): t = CDbl(therm): g = CDbl(group)
    If p <= 0 Or t < 0 Or g < 0 Or g <> Fix(g) Then GoTo Invalid
    tp = CDbl(raw) + 0.0009 * (101.3 - p) * (273 + CDbl(raw))
    If Int(t + 0.5) = g Then
        If Not Present(slope) Or Not Present(timm) Or Not Present(tamb) Then GoTo Invalid
        tp = tp - CDbl(slope) * (tp - CDbl(timm)) * (tp - CDbl(tamb))
    End If
    D86Corrected = tp
    Exit Function
Invalid:
    D86Corrected = CVErr(xlErrValue)
End Function

Private Function CurveProblem(ByVal temps As Range) As String
    Dim v As Variant, i As Long, seen As Boolean, ended As Boolean, last As Double
    If temps.Rows.Count <> 21 Or temps.Columns.Count <> 1 Then
        CurveProblem = "Invalid curve": Exit Function
    End If
    For i = 1 To 21
        v = temps.Cells(i, 1).Value2
        If IsError(v) Then CurveProblem = "Correction error": Exit Function
        If Measured(v) Then
            If (Not seen And i > 2) Or ended Then
                CurveProblem = "Missing intermediate temperature": Exit Function
            End If
            If seen Then
                If CDbl(v) < last Then CurveProblem = "Non-monotonic curve": Exit Function
            End If
            seen = True: last = CDbl(v)
        ElseIf seen Then
            ended = True
        End If
    Next i
End Function

Private Function Boundary(ByVal temps As Range, ByVal target As Double, ByRef status As String) As Variant
    Dim i As Long, v As Variant, prior As Variant, x As Double
    Boundary = "": status = "Cutoff not reached"
    For i = 1 To 21
        v = temps.Cells(i, 1).Value2
        If Measured(v) Then
            x = CDbl(v)
            If i = 1 And x >= target Then
                Boundary = 0#: status = "At or below IBP": Exit Function
            End If
            If x = target Then
                Boundary = (i - 1) * 0.05: status = "Exact match": Exit Function
            End If
            If x > target Then
                status = "No measured bracket"
                If i = 1 Then Exit Function
                prior = temps.Cells(i - 1, 1).Value2
                If Not Measured(prior) Then Exit Function
                If CDbl(prior) >= target Then Exit Function
                Boundary = ((i - 2) * 5 + 5 * (target - CDbl(prior)) / (x - CDbl(prior))) / 100
                status = "Interpolated": Exit Function
            End If
        End If
    Next i
End Function

Public Function D86Boundary(ByVal temps As Range, ByVal target As Double) As Variant
    Dim st As String
    D86Boundary = ""
    If Len(CurveProblem(temps)) > 0 Then Exit Function
    D86Boundary = Boundary(temps, target, st)
End Function

Private Function CutResult(ByVal temps As Range, ByVal index As Long, ByRef status As String) As Variant
    Dim targets As Variant, i As Long, v As Variant, lo As Double, st As String
    CutResult = ""
    status = CurveProblem(temps)
    If Len(status) > 0 Then Exit Function
    If index < 1 Or index > 3 Then status = "Invalid cutoff": Exit Function
    targets = Array(200#, 275#, 350#)
    v = Boundary(temps, CDbl(targets(index - 1)), st)
    If Not Present(v) Then status = st: Exit Function
    Dim high As Double, highStatus As String
    high = CDbl(v): highStatus = st
    For i = 0 To index - 2
        v = Boundary(temps, CDbl(targets(i)), st)
        If Not Present(v) Then status = "Preceding cut unknown": Exit Function
        lo = CDbl(v)
    Next i
    v = high: st = highStatus
    If CDbl(v) < lo Then status = "Invalid curve": Exit Function
    status = st: CutResult = CDbl(v) - lo
End Function

Public Function D86Fraction(ByVal temps As Range, ByVal index As Long) As Variant
    Dim st As String
    D86Fraction = CutResult(temps, index, st)
End Function

Public Function D86CutStatus(ByVal temps As Range, ByVal index As Long) As String
    Dim v As Variant, st As String
    v = CutResult(temps, index, st): D86CutStatus = st
End Function

Public Function D86ObservedLoss(ByVal state As String, ByVal recovery As Variant, ByVal residue As Variant) As Variant
    Dim v As Double
    recovery = Scalar(recovery): residue = Scalar(residue)
    D86ObservedLoss = ""
    If state <> "Completed" Then Exit Function
    If Not Present(recovery) Or Not Present(residue) Then Exit Function
    If CDbl(recovery) < 0 Or CDbl(recovery) > 100 Or CDbl(residue) < 0 Or CDbl(residue) > 100 Then GoTo Invalid
    v = 100 - CDbl(recovery) - CDbl(residue)
    If Abs(v) < 0.0000000001 Then v = 0
    If v < 0 Then GoTo Invalid
    D86ObservedLoss = v
    Exit Function
Invalid:
    D86ObservedLoss = CVErr(xlErrNum)
End Function

Public Function D86Loss(ByVal lossMl As Variant, ByVal pressure As Variant) As Variant
    Dim d As Double
    lossMl = Scalar(lossMl): pressure = Scalar(pressure)
    D86Loss = ""
    If IsError(lossMl) Then D86Loss = lossMl: Exit Function
    If Not Measured(lossMl) Then Exit Function
    If Not Present(pressure) Then Exit Function
    d = 1 + (101.3 - CDbl(pressure)) / 8
    If CDbl(pressure) <= 0 Or d <= 0 Then D86Loss = CVErr(xlErrNum): Exit Function
    D86Loss = (0.5 + (CDbl(lossMl) - 0.5) / d) / 100
End Function

Public Function D86Recovery(ByVal state As String, ByVal recovery As Variant, ByVal lossMl As Variant, ByVal lc As Variant) As Variant
    recovery = Scalar(recovery): lossMl = Scalar(lossMl): lc = Scalar(lc)
    D86Recovery = ""
    If Not Present(recovery) Then Exit Function
    If CDbl(recovery) < 0 Or CDbl(recovery) > 100 Then D86Recovery = CVErr(xlErrNum): Exit Function
    If state = "Cracked" Then D86Recovery = CDbl(recovery) / 100: Exit Function
    If state <> "Completed" Then Exit Function
    If IsError(lossMl) Then D86Recovery = lossMl: Exit Function
    If Not Present(lossMl) Then Exit Function
    If CDbl(lossMl) = 0 Then D86Recovery = CDbl(recovery) / 100: Exit Function
    If IsError(lc) Then D86Recovery = lc: Exit Function
    If Not Present(lc) Then Exit Function
    D86Recovery = (CDbl(recovery) + CDbl(lossMl)) / 100 - CDbl(lc)
End Function

Public Function D86Residue(ByVal state As String, ByVal residue As Variant) As Variant
    residue = Scalar(residue)
    D86Residue = ""
    If state <> "Completed" Then Exit Function
    If Not Measured(residue) Then Exit Function
    If CDbl(residue) < 0 Or CDbl(residue) > 100 Then D86Residue = CVErr(xlErrNum): Exit Function
    D86Residue = CDbl(residue) / 100
End Function

Private Sub Heading(ByVal r As Range)
    With r
        .Interior.Color = RGB(35, 59, 78)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .RowHeight = 22
    End With
End Sub

Private Sub Entry(ByVal r As Range)
    r.Interior.Color = RGB(231, 242, 250)
    r.Font.Color = RGB(25, 68, 107)
    r.NumberFormat = "0.###"
End Sub

Private Sub AddControl(ByVal ws As Worksheet, ByVal caption As String, ByVal macro As String, ByVal anchor As Range)
    Dim sh As Shape
    Set sh = ws.Shapes.AddShape(msoShapeRoundedRectangle, anchor.Left, anchor.Top + 2, anchor.Width - 4, 23)
    sh.TextFrame.Characters.Text = caption
    sh.TextFrame.Characters.Font.Size = 10
    sh.TextFrame.Characters.Font.Color = RGB(255, 255, 255)
    sh.Fill.ForeColor.RGB = RGB(35, 91, 131)
    sh.Line.Visible = msoFalse
    sh.OnAction = "D86Worksheet." & macro
End Sub

Public Sub D86Build()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("D86")
    On Error GoTo 0
    If Not ws Is Nothing Then
        MsgBox "A D86 worksheet already exists. To preserve your data, use a new workbook or rename the existing sheet.", vbInformation
        Exit Sub
    End If
    Set ws = ThisWorkbook.Worksheets.Add
    ws.Name = "D86"
    BuildSheet ws
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ws.Range("B9").Select
    MsgBox "D86 worksheet created. Save as an Excel Macro-Enabled Workbook (.xlsm).", vbInformation
End Sub

Private Sub BuildSheet(ByVal ws As Worksheet)
    Dim i As Long, r As Long, co As ChartObject, ser As Series, cell As Range
    With ws
        .Cells.Font.Name = "Calibri": .Cells.Font.Size = 11
        .Columns("A").ColumnWidth = 23
        .Columns("B:C").ColumnWidth = 12
        .Columns("D").ColumnWidth = 15
        .Columns("E").ColumnWidth = 12
        .Columns("F").ColumnWidth = 12
        .Columns("G").ColumnWidth = 23
        .Columns("H:J").ColumnWidth = 13
        .Columns("K").ColumnWidth = 27
        .Rows("1:43").RowHeight = 19
        .Range("A1:K1").Merge: .Range("A1") = "D86 | DISTILLATION WORKSHEET"
        Heading .Range("A1:K1"): .Rows(1).RowHeight = 31: .Range("A1").Font.Size = 17
        .Range("A2:K2").Merge: .Range("A2") = "Release candidate 0.8 | Blue cells are inputs. Full-precision corrected temperatures drive all cuts."
        .Range("A3:K3").Merge: .Range("A3") = "Verification build: final reporting, nonzero-loss LIMS comparison and IIF format remain pending."
        .Range("A4") = "Sample reference": .Range("C4") = "Pressure kPa": .Range("E4") = "Calc. therm ID": .Range("G4") = "Room temp C"
        .Range("A5") = "Correction mode": .Range("C5") = "Stem group": .Range("E5") = "Slope": .Range("G5") = "Timm C": .Range("I5") = "Tamb C"
        .Range("B5") = "Automatic": .Range("D5") = 76: .Range("F5") = 0.0001955: .Range("H5") = 76: .Range("J5") = 33
        Entry .Range("B4,D4,F4,H4,B5,D5,F5,H5,J5")
        .Range("B4").NumberFormat = "@": .Range("B5").NumberFormat = "@": .Range("F5").NumberFormat = "0.0000000"
        With .Range("B5").Validation
            .Delete: .Add Type:=xlValidateList, Formula1:="Automatic,Manual"
        End With
        .Range("A7:E7").Merge: .Range("A7") = "TEMPERATURES | 100 mL charge": Heading .Range("A7:E7")
        .Range("A8:E8").Value = Array("Volume / point", "Raw C", "Manual C", "Calculated C", "Reported C")
        Heading .Range("A8:E8")
        For i = 0 To 20
            r = i + 9
            .Cells(r, 1) = i * 5
        Next i
        .Range("A9").NumberFormat = """IBP (""0"" mL)"""
        .Range("A10:A29").NumberFormat = "0"" mL"""
        .Range("A31") = "Dry point": .Range("A32") = "Final boiling point": .Range("A33") = "Cracked"
        For i = 9 To 33
            If i <> 30 Then
                .Cells(i, 4).Formula = "=D86Corrected(B" & i & ",C" & i & ",$B$5,$D$4,$F$4,$D$5,$F$5,$H$5,$J$5)"
                .Cells(i, 5).Formula = "=IFERROR(IF(D" & i & "="""","""",ROUND(D" & i & ",0)),"""")"
            End If
        Next i
        Entry .Range("B9:C29,B31:C33")
        .Range("D9:E33").Interior.Color = RGB(242, 245, 247)
        .Range("D9:D33").NumberFormat = "0.000000"
        .Range("E9:E33").NumberFormat = "0"
        .Range("A35") = "Measured recovery mL": .Range("A36") = "Measured residue mL": .Range("A37") = "Cracked at mL": .Range("A38") = "Observed loss mL"
        Entry .Range("B35:B37"): .Range("B38").NumberFormat = "0.###"
        .Range("C35") = "Run state"
        .Range("D35:E35").Merge
        .Range("D35").Formula = "=IF(OR(N(B33)<>0,IFERROR(N(D33),0)<>0,N(B37)>0),""Cracked"",IF(OR(N(B32)<>0,IFERROR(N(D32),0)<>0),""Completed"",""Incomplete""))"
        .Range("B38").Formula = "=D86ObservedLoss(D35,B35,B36)"
        .Range("A40:E41").Merge: .Range("A40") = "Enter raw readings in B (Automatic) or corrected readings in C (Manual). Zero or blank = unmeasured temperature."
        .Range("A40:E41").WrapText = True
        .Range("A42:E43").Merge: .Range("A42") = "Cracked: recovery only; residue and loss are not measured. FBP: enter measured recovery and residue."
        .Range("A42:E43").WrapText = True
        .Range("G7:K7").Merge: .Range("G7") = "CALCULATED FRACTIONS": Heading .Range("G7:K7")
        .Range("G8:K8").Value = Array("Cut", "Cumulative mL", "Fraction", "Vol %", "Status"): Heading .Range("G8:K8")
        .Range("G9") = "Naphtha 200 C": .Range("G10") = "Kerosene 275 C": .Range("G11") = "Light Gas Oil 350 C"
        For i = 1 To 3
            r = 8 + i
            .Cells(r, 13).Formula = "=D86Boundary($D$9:$D$29," & Choose(i, 200, 275, 350) & ")"
            .Cells(r, 8).Formula = "=IF(ISNUMBER(M" & r & "),M" & r & "*100,"""")"
            .Cells(r, 9).Formula = "=D86Fraction($D$9:$D$29," & i & ")"
            .Cells(r, 10).Formula = "=IF(ISNUMBER(I" & r & "),I" & r & "*100,"""")"
            .Cells(r, 11).Formula = "=D86CutStatus($D$9:$D$29," & i & ")"
        Next i
        .Range("G13:K13").Merge: .Range("G13") = "RECOVERY AND LOSS": Heading .Range("G13:K13")
        .Range("G14") = "Corrected recovery": .Range("G15") = "Residue": .Range("G16") = "Corrected loss"
        .Range("I14").Formula = "=D86Recovery(D35,B35,B38,I16)"
        .Range("I15").Formula = "=D86Residue(D35,B36)"
        .Range("I16").Formula = "=D86Loss(B38,D4)"
        For r = 14 To 16
            .Cells(r, 10).Formula = "=IF(ISNUMBER(I" & r & "),I" & r & "*100,"""")"
        Next r
        .Range("K14").Formula = "=D35"
        .Range("K15").Formula = "=IF(D35=""Cracked"",""Not measured"",IF(D35=""Incomplete"",""Awaiting FBP"",""""))"
        .Range("K16").Formula = "=IF(D35=""Cracked"",""Not measured"",IF(D35=""Incomplete"",""Awaiting FBP"",""""))"
        .Range("H9:H11").NumberFormat = "0.000"
        .Range("I9:I16").NumberFormat = "0.000"
        .Range("J9:J16").NumberFormat = "0.0"
        .Range("H9:K11,I14:K16").Interior.Color = RGB(242, 245, 247)
        .Range("I9:J16").Font.Bold = True
        .Range("G18:K18").Merge: .Range("G18") = "CORRECTED DISTILLATION CURVE": Heading .Range("G18:K18")
        .Range("G19:K19").Merge: .Range("G19") = "Refresh graph before exporting. No extrapolation beyond measured points."
        .Range("G39:K40").Merge: .Range("G39") = "Unreached or invalid cuts are blank. Graph export is a compact monochrome PNG."
        .Range("G39:K40").WrapText = True
        AddControl ws, "Reference run", "D86LoadReference", .Range("G6")
        AddControl ws, "Clear run", "D86Clear", .Range("H6")
        AddControl ws, "Refresh graph", "D86RefreshGraph", .Range("I6")
        AddControl ws, "Export PNG", "D86ExportGraph", .Range("J6:K6")
        .Rows(6).RowHeight = 28
        .Columns("M").Hidden = True
        .PageSetup.PrintArea = "$A$1:$K$43"
        .PageSetup.Orientation = xlLandscape
        .PageSetup.Zoom = False: .PageSetup.FitToPagesWide = 1: .PageSetup.FitToPagesTall = 1
    End With
    ws.Calculate
    BuildGraph ws
End Sub

Private Sub ClearInputs(ByVal ws As Worksheet)
    ws.Range("B4,D4,F4,H4,B9:C29,B31:C33,B35:B37").ClearContents
End Sub

Public Sub D86Clear()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("D86")
    ClearInputs ws
    ws.Calculate
    BuildGraph ws
End Sub

Private Sub ReferenceRun(ByVal ws As Worksheet)
    Dim a As Variant, i As Long
    ClearInputs ws
    ws.Range("B5") = "Automatic": ws.Range("D4") = 92.2: ws.Range("F4") = 76.251: ws.Range("H4") = 22.2
    ws.Range("D5") = 76: ws.Range("F5") = 0.0001955: ws.Range("H5") = 76: ws.Range("J5") = 33
    a = Array(45, 53, 63, 71, 81, 88, 97, 108, 117, 129, 145, 162, 183, 220, 254, 287)
    For i = 0 To UBound(a): ws.Cells(i + 9, 2) = a(i): Next i
    ws.Range("B33") = 320: ws.Range("B35") = 80
    ws.Calculate
    BuildGraph ws
End Sub

Public Sub D86LoadReference()
    ReferenceRun ThisWorkbook.Worksheets("D86")
End Sub

Private Sub AddSegment(ByVal ch As Chart, ByRef x() As Double, ByRef y() As Double, ByVal n As Long)
    Dim s As Series, xs() As Double, ys() As Double, i As Long
    If n = 0 Then Exit Sub
    ReDim xs(1 To n): ReDim ys(1 To n)
    For i = 1 To n: xs(i) = x(i): ys(i) = y(i): Next i
    Set s = ch.SeriesCollection.NewSeries
    s.XValues = xs: s.Values = ys
    s.Format.Line.ForeColor.RGB = RGB(35, 35, 35)
    s.MarkerStyle = xlMarkerStyleCircle: s.MarkerSize = 4
    s.MarkerForegroundColor = RGB(35, 35, 35): s.MarkerBackgroundColor = RGB(35, 35, 35)
End Sub

Private Sub BuildGraph(ByVal ws As Worksheet)
    Dim co As ChartObject, ch As Chart, s As Series, i As Long, n As Long
    Dim x(1 To 21) As Double, y(1 To 21) As Double, v As Variant, targets As Variant
    Dim ymin As Double, ymax As Double, t As Double, b As Variant, problem As String
    On Error Resume Next
    ws.ChartObjects("D86Curve").Delete
    On Error GoTo 0
    Set co = ws.ChartObjects.Add(ws.Range("G20").Left, ws.Range("G20").Top, ws.Range("G20:K20").Width, 270)
    co.Name = "D86Curve": Set ch = co.Chart
    ch.ChartType = xlXYScatterLines
    ch.HasLegend = False: ch.HasTitle = True: ch.ChartTitle.Text = "Corrected distillation curve"
    ch.ChartArea.Format.Fill.ForeColor.RGB = RGB(255, 255, 255)
    ymax = 400: ymin = 0
    targets = Array(200#, 275#, 350#)
    problem = CurveProblem(ws.Range("D9:D29"))
    For i = 0 To 2
        t = targets(i)
        Set s = ch.SeriesCollection.NewSeries
        s.XValues = Array(0, 100): s.Values = Array(t, t)
        s.MarkerStyle = xlMarkerStyleNone
        s.Format.Line.ForeColor.RGB = RGB(175, 175, 175): s.Format.Line.DashStyle = msoLineDash
        b = ws.Cells(9 + i, 13).Value2
        If Len(problem) = 0 And Present(b) Then
            If CDbl(b) > 0 Then
                Set s = ch.SeriesCollection.NewSeries
                s.XValues = Array(CDbl(b) * 100, CDbl(b) * 100): s.Values = Array(0, t)
                s.MarkerStyle = xlMarkerStyleNone
                s.Format.Line.ForeColor.RGB = RGB(145, 145, 145): s.Format.Line.DashStyle = msoLineDash
            End If
        End If
    Next i
    For i = 0 To 20
        v = ws.Cells(9 + i, 4).Value2
        If Measured(v) Then
            n = n + 1: x(n) = i * 5: y(n) = CDbl(v)
            If y(n) > ymax Then ymax = y(n)
            If y(n) < ymin Then ymin = y(n)
        Else
            AddSegment ch, x, y, n: n = 0
        End If
    Next i
    AddSegment ch, x, y, n
    With ch.Axes(xlCategory)
        .MinimumScale = 0: .MaximumScale = 100: .MajorUnit = 20
        .HasTitle = True: .AxisTitle.Text = "Recovered volume (mL)"
    End With
    With ch.Axes(xlValue)
        .MinimumScale = Int(ymin / 100) * 100
        .MaximumScale = -Int(-ymax / 100) * 100
        .HasTitle = True: .AxisTitle.Text = "Temperature (C)"
    End With
    If Len(problem) > 0 Then ch.ChartTitle.Text = "Corrected curve - cut markers withheld"
End Sub

Public Sub D86RefreshGraph()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("D86")
    ws.Calculate
    BuildGraph ws
End Sub

Public Sub D86ExportGraph()
    Dim ws As Worksheet, dest As Variant, co As ChartObject, oldW As Double, oldH As Double, failed As Boolean
    Set ws = ThisWorkbook.Worksheets("D86")
    ws.Calculate
    If WorksheetFunction.Count(ws.Range("D9:D29")) = 0 Then
        MsgBox "Enter corrected temperatures before exporting.", vbInformation: Exit Sub
    End If
    BuildGraph ws
    dest = Application.GetSaveAsFilename("D86_distillation_compact.png", "PNG Image (*.png), *.png")
    If VarType(dest) = vbBoolean Then Exit Sub
    If LCase$(Right$(CStr(dest), 4)) <> ".png" Then dest = CStr(dest) & ".png"
    Set co = ws.ChartObjects("D86Curve")
    oldW = co.Width: oldH = co.Height
    On Error GoTo ExportFailed
    co.Width = 810: co.Height = 495
    failed = Not co.Chart.Export(CStr(dest), "PNG")
    GoTo RestoreChart
ExportFailed:
    failed = True
RestoreChart:
    On Error Resume Next
    co.Width = oldW: co.Height = oldH
    On Error GoTo 0
    If failed Then MsgBox "Excel could not export the chart.", vbExclamation
End Sub

Public Sub D86SelfTest()
    Dim ws As Worksheet, prior As Object, failed As String, alerts As Boolean
    alerts = Application.DisplayAlerts
    On Error GoTo FailedTest
    Set prior = ActiveSheet
    Set ws = ThisWorkbook.Worksheets.Add
    BuildSheet ws
    ReferenceRun ws
    CheckNear ws.Range("D9"), 47.68549404089863
    CheckNear ws.Range("D24"), 280.6877224868
    CheckNear ws.Range("D33"), 310.6574113529
    CheckNear ws.Range("I9"), 0.6236359319757244
    CheckNear ws.Range("I10"), 0.11701002778450487
    If CStr(ws.Range("I11").Value2) <> "" Then Err.Raise 5, , "Unreached LGO must be blank"
    CheckNear ws.Range("I14"), 0.8
    If CStr(ws.Range("I15").Value2) <> "" Or CStr(ws.Range("I16").Value2) <> "" Then Err.Raise 5, , "Cracked residue/loss must be blank"
    ws.Range("B33").ClearContents: ws.Range("B32") = 360: ws.Range("B35") = 96: ws.Range("B36") = 1: ws.Range("D4") = 93.3
    ws.Calculate
    CheckNear ws.Range("B38"), 3
    CheckNear ws.Range("I16"), 0.0175
    CheckNear ws.Range("I14"), 0.9725
    GoTo FinishTest
FailedTest:
    failed = Err.Description
FinishTest:
    On Error Resume Next
    Application.DisplayAlerts = False
    If Not ws Is Nothing Then ws.Delete
    Application.DisplayAlerts = alerts
    If Not prior Is Nothing Then prior.Activate
    On Error GoTo 0
    If Len(failed) = 0 Then
        MsgBox "D86 reference and completed recovery checks passed.", vbInformation
    Else
        MsgBox "D86 self-test failed: " & failed, vbExclamation
    End If
End Sub

Private Sub CheckNear(ByVal c As Range, ByVal expected As Double)
    If Not Present(c.Value2) Then Err.Raise 5, , c.Address & " is not numeric"
    If Abs(CDbl(c.Value2) - expected) > 0.000000001 Then Err.Raise 5, , c.Address & " differs from expected " & expected
End Sub
