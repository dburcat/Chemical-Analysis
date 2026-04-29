VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Private Sub CommandButton1_Click()

Dim lastrow As Long
lastrow = Cells(Rows.Count, 2).End(xlUp).Row
Range("A2:AZ" & lastrow).Sort key1:=Range("A2:A" & lastrow), order1:=xlAscending, key2:=Range("D2:D" & lastrow), order2:=xlAscending, Header:=xlYes

Range("F2:AA" & lastrow).NumberFormat = "0"
Range("K2:M" & lastrow).NumberFormat = "0.0"
Range("A2:A" & lastrow).NumberFormat = "mm/dd/yyyy;@"
Range("B2:B" & lastrow).NumberFormat = "h:mm:ss AM/PM;@"
Range("A2:AA" & lastrow).HorizontalAlignment = xlCenter
Range("A2:AA" & lastrow).Borders(xlInsideHorizontal).LineStyle = xlContinuous
Range("A2:AA" & lastrow).Borders(xlInsideVertical).LineStyle = xlContinuous

Dim i As Integer
i = 1
Dim q As Integer
q = 1
Dim y As Integer
y = 2
Dim j As Integer
j = 3
Dim w As Integer
w = 1
Dim c As Integer
c = 2
Dim f As Integer
f = 2
Dim b As Integer
b = 0
Dim feed() As Variant
Dim product() As Variant
Dim intemp() As Variant
Dim outtemp() As Variant
Dim controltemp() As Variant
Dim timerange() As Variant
Dim chem1() As Variant
Dim chem2() As Variant
Dim chem3() As Variant
Dim chem4() As Variant
Dim chem5() As Variant
Dim chem6() As Variant
Dim chem7() As Variant
Dim chem8() As Variant
Dim chem9() As Variant
Dim chem10() As Variant
Dim chem11_Conv() As Variant
Dim chem12_Conv() As Variant
Dim chem14() As Variant
Dim chem11() As Variant
Dim chem14_mol() As Variant
Dim chem11_mol() As Variant
Dim Product_timerange() As Variant
Dim count1 As Integer
Dim count2 As Integer
count1 = 0
count2 = 0

For i = 2 To 1000
    If Cells(i, 29).Value = "" Then
    Exit For
    End If
    If Cells(i, 29).Value = "Feed" Then
        count1 = count1 + 1
    End If
    If Cells(i, 29).Value = "Product" Then
        count2 = count2 + 1
    End If
Next i

ReDim feed(1 To count1)
ReDim product(1 To count2)
ReDim intemp(1 To lastrow)
ReDim outtemp(1 To lastrow)
ReDim controltemp(1 To lastrow)
ReDim timerange(1 To lastrow)
ReDim chem1(1 To lastrow)
ReDim chem2(1 To lastrow)
ReDim chem3(1 To lastrow)
ReDim chem4(1 To lastrow)
ReDim chem5(1 To lastrow)
ReDim chem6(1 To lastrow)
ReDim chem7(1 To lastrow)
ReDim chem8(1 To lastrow)
ReDim chem9(1 To lastrow)
ReDim chem10(1 To lastrow)
ReDim chem11_Conv(1 To lastrow)
ReDim chem12_Conv(1 To lastrow)
ReDim chem14(1 To lastrow)
ReDim chem11(1 To lastrow)
ReDim Product_timerange(1 To lastrow)
ReDim chem14_mol(1 To lastrow)
ReDim chem11_mol(1 To lastrow)

count1 = 1
count2 = 1
For i = 2 To 1000
    If Cells(i, 29).Value = "" Then
    Exit For
    End If
    If Cells(i, 29).Value = "Feed" Then
        feed(count1) = i
        count1 = count1 + 1
    End If
    If Cells(i, 29).Value = "Product" Then
        product(count2) = i
        count2 = count2 + 1
    End If
Next i

For ind = LBound(feed) To UBound(feed)
    If ind = LBound(feed) Then
        feedtime = "='Combined Results'!$D$" & feed(ind) & ","
    End If
    If ind <> UBound(feed) And ind <> LBound(feed) Then
        feedtime = feedtime + "'Combined Results'!$D$" & feed(ind) & ","
    End If
    If ind = UBound(feed) Then
        feedtime = feedtime + "'Combined Results'!$D$" & feed(ind)
    End If
Next ind

For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        producttime = "='Combined Results'!$D$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        producttime = producttime + "'Combined Results'!$D$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        producttime = producttime + "'Combined Results'!$D$" & product(ind)
    End If
Next ind
    
i = 1
Do While i = 1
    q = q + 1
    If Cells(q, 29).Value = "Product" Then
        i = i + 1
        q = q - 1
    End If
Loop
    
i = 1
y = q
Do While i = 1
    y = y + 1
    If Cells(y, 29).Value = "" Then
        i = i + 1
        y = y - 1
    End If
Loop

i = 1
Do While i = 1
    b = b + 1
    h = "G" & b
    If Sheets("Run Sheet").Range(h) = "chem11" Then
        i = i + 1
        b = b + 1
    End If
Loop

h = "=(AVERAGE(O2:O" & q & ")-AVERAGE(O" & q + 1 & ":O" & y & "))/AVERAGE(O2:O" & q & ")"
Cells(3, 53).Formula = h

Dim rng As Range
Dim cht As ChartObject
Dim srs As Series

g = "J2:M" & y
For i = 2 To lastrow
    intemp(i) = ActiveSheet.Range("K" & i).Value
    outtemp(i) = ActiveSheet.Range("L" & i).Value
    controltemp(i) = ActiveSheet.Range("M" & i).Value
    timerange(i) = ActiveSheet.Range("D" & i).Value
Next i
Set cht = ActiveSheet.ChartObjects("Chart 9")
Set rng = ActiveSheet.Range(g)
cht.Chart.SetSourceData Source:=rng
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = 0
p = "D" & y
p = ActiveSheet.Range(p).Value
cht.Chart.Axes(xlCategory).MaximumScale = p
u = "D2:D" & y
Set srs = cht.Chart.SeriesCollection(1)
srs.Name = ActiveSheet.Range("K1")
srs.Values = intemp
srs.XValues = timerange
Set srs = cht.Chart.SeriesCollection(2)
srs.Name = ActiveSheet.Range("L1")
srs.Values = outtemp
srs.XValues = timerange
Set srs = cht.Chart.SeriesCollection(3)
srs.Name = ActiveSheet.Range("M1")
srs.Values = controltemp
srs.XValues = timerange

Set cht = ActiveSheet.ChartObjects("Chart 10")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
p = "D" & feed(LBound(feed))
cht.Chart.Axes(xlCategory).MinimumScale = ActiveSheet.Range(p)
p = "D" & feed(UBound(feed))
cht.Chart.Axes(xlCategory).MaximumScale = ActiveSheet.Range(p)
cht.Chart.Axes(xlCategory, xlPrimary).HasTitle = True
cht.Chart.Axes(xlCategory, xlPrimary).AxisTitle.Caption = "Elapsed Time, hr"
Set srs = cht.Chart.SeriesCollection(1)
feedpoints = Empty
For ind = LBound(feed) To UBound(feed)
    If ind = LBound(feed) Then
        feedpoints = "='Combined Results'!$O$" & feed(ind) & ","
    End If
    If ind <> UBound(feed) And ind <> LBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$O$" & feed(ind) & ","
    End If
    If ind = UBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$O$" & feed(ind)
    End If
Next ind
srs.Values = feedpoints
srs.Name = ActiveSheet.Range("O1")
srs.XValues = feedtime
Set srs = cht.Chart.SeriesCollection(2)
feedpoints = Empty
For ind = LBound(feed) To UBound(feed)
    If ind = LBound(feed) Then
        feedpoints = "='Combined Results'!$W$" & feed(ind) & ","
    End If
    If ind <> UBound(feed) And ind <> LBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$W$" & feed(ind) & ","
    End If
    If ind = UBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$W$" & feed(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("W1")
srs.Values = feedpoints
srs.XValues = feedtime
Set srs = cht.Chart.SeriesCollection(3)
feedpoints = Empty
For ind = LBound(feed) To UBound(feed)
    If ind = LBound(feed) Then
        feedpoints = "='Combined Results'!$Y$" & feed(ind) & ","
    End If
    If ind <> UBound(feed) And ind <> LBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$Y$" & feed(ind) & ","
    End If
    If ind = UBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$Y$" & feed(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("Y1")
srs.Values = feedpoints
srs.XValues = feedtime

Set cht = ActiveSheet.ChartObjects("Chart 11")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
p = "D" & product(LBound(product))
cht.Chart.Axes(xlCategory).MinimumScale = ActiveSheet.Range(p)
p = "D" & product(UBound(product))
cht.Chart.Axes(xlCategory).MaximumScale = ActiveSheet.Range(p)
Set srs = cht.Chart.SeriesCollection(2)
cht.Chart.Axes(xlCategory, xlPrimary).HasTitle = True
cht.Chart.Axes(xlCategory, xlPrimary).AxisTitle.Caption = "Elapsed Time, hr"
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$S$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$S$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$S$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("S1")
srs.XValues = producttime
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$W$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$W$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$W$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("W1")
srs.Values = productpoints
srs.XValues = producttime

counter4 = 1
For i = LBound(product) To UBound(product)
    chem14(counter4) = ActiveSheet.Range("U" & product(i)).Value
    chem11(counter4) = ActiveSheet.Range("O" & product(i)).Value
    Product_timerange(counter4) = ActiveSheet.Range("D" & product(i)).Value
    counter4 = counter4 + 1
Next i
Set cht = ActiveSheet.ChartObjects("Chart 12")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
p = ActiveSheet.Range("D" & product(LBound(product))).Value
cht.Chart.Axes(xlCategory).MinimumScale = p
p = ActiveSheet.Range("D" & product(UBound(product))).Value
cht.Chart.Axes(xlCategory).MaximumScale = p
cht.Chart.Axes(xlCategory, xlPrimary).HasTitle = True
cht.Chart.Axes(xlCategory, xlPrimary).AxisTitle.Caption = "Elapsed Time, hr"
Set srs = cht.Chart.SeriesCollection(1)
srs.Values = chem11
srs.Name = ActiveSheet.Range("O1")
srs.XValues = Product_timerange
Set srs = cht.Chart.SeriesCollection(2)
srs.Name = ActiveSheet.Range("U1")
srs.Values = chem14
srs.XValues = Product_timerange

Set cht = ActiveSheet.ChartObjects("Chart 13")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
p = "D" & product(LBound(product))
cht.Chart.Axes(xlCategory).MinimumScale = ActiveSheet.Range(p)
p = "D" & product(UBound(product))
cht.Chart.Axes(xlCategory).MaximumScale = ActiveSheet.Range(p)
cht.Chart.Axes(xlCategory, xlPrimary).HasTitle = True
cht.Chart.Axes(xlCategory, xlPrimary).AxisTitle.Caption = "Elapsed Time, hr"
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$Q$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$Q$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$Q$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("Q1")
srs.XValues = producttime
Set srs = cht.Chart.SeriesCollection(2)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$Y$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$Y$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$Y$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("Y1")
srs.Values = productpoints
srs.XValues = producttime
Set srs = cht.Chart.SeriesCollection(3)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AA$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AA$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AA$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AA1")
srs.Values = productpoints
srs.XValues = producttime

f = product(LBound(product))
For ind = LBound(product) To UBound(product)
    If Cells(f, 12).Value < Cells(product(ind), 12).Value Then
        f = product(ind)
    End If
    If ind = UBound(product) Then
        If Cells(f, 12).Value <= 100 Then
            e = 100
        End If
        If Cells(f, 12).Value > 100 And Cells(f, 12).Value <= 200 Then
            e = 200
        End If
        If Cells(f, 12).Value > 200 And Cells(f, 12).Value <= 300 Then
            e = 300
        End If
        If Cells(f, 12).Value > 300 And Cells(f, 12).Value <= 400 Then
            e = 400
        End If
        If Cells(f, 12).Value > 400 And Cells(f, 12).Value <= 500 Then
            e = 500
        End If
        If Cells(f, 12).Value > 500 And Cells(f, 12).Value <= 600 Then
            e = 600
        End If
        If Cells(f, 12).Value > 600 And Cells(f, 12).Value <= 700 Then
            e = 700
        End If
        If Cells(f, 12).Value > 700 And Cells(f, 12).Value <= 800 Then
            e = 800
        End If
        If Cells(f, 12).Value > 800 And Cells(f, 12).Value <= 900 Then
            e = 900
        End If
        If Cells(f, 12).Value > 900 And Cells(f, 12).Value <= 1000 Then
            e = 1000
        End If
        If Cells(f, 12).Value > 1000 And Cells(f, 12).Value <= 1100 Then
            e = 1100
        End If
    End If
Next ind

c = product(LBound(product))
For ind = LBound(product) To UBound(product)
    If Cells(c, 12).Value > Cells(product(ind), 12).Value Then
        c = product(ind)
    End If
    If ind = UBound(product) Then
        If Cells(c, 12).Value < 100 Then
            n = 0
        End If
        If Cells(c, 12).Value >= 100 And Cells(c, 12).Value < 200 Then
            n = 100
        End If
        If Cells(c, 12).Value >= 200 And Cells(c, 12).Value < 300 Then
            n = 200
        End If
        If Cells(c, 12).Value >= 300 And Cells(c, 12).Value < 400 Then
            n = 300
        End If
        If Cells(c, 12).Value >= 400 And Cells(c, 12).Value < 500 Then
            n = 400
        End If
        If Cells(c, 12).Value >= 500 And Cells(c, 12).Value < 600 Then
            n = 500
        End If
        If Cells(c, 12).Value >= 600 And Cells(c, 12).Value < 700 Then
            n = 600
        End If
        If Cells(c, 12).Value >= 700 And Cells(c, 12).Value < 800 Then
            n = 700
        End If
        If Cells(c, 12).Value >= 800 And Cells(c, 12).Value < 900 Then
            n = 800
        End If
        If Cells(c, 12).Value >= 900 And Cells(c, 12).Value < 1000 Then
            n = 900
        End If
        If Cells(c, 12).Value >= 1000 And Cells(c, 12).Value < 1100 Then
            n = 1000
        End If
    End If
Next ind

For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        producttemp = "='Combined Results'!$L$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        producttemp = producttemp + "'Combined Results'!$L$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        producttemp = producttemp + "'Combined Results'!$L$" & product(ind)
    End If
Next ind

Set cht = ActiveSheet.ChartObjects("Chart 14")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = n
cht.Chart.Axes(xlCategory).MaximumScale = e
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$O$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$O$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$O$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("O1")
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(2)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$U$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$U$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$U$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("U1")
srs.Values = productpoints
srs.XValues = producttemp

Set cht = ActiveSheet.ChartObjects("Chart 27")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = n
cht.Chart.Axes(xlCategory).MaximumScale = e
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AD$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AD$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AD$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("AD1")
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(2)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AG$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AG$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AG$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AG1")
srs.Values = productpoints
srs.XValues = producttemp

Set cht = ActiveSheet.ChartObjects("Chart 36")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = n
cht.Chart.Axes(xlCategory).MaximumScale = e
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AO$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AO$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AO$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("AO1")
srs.XValues = producttemp

Set cht = ActiveSheet.ChartObjects("Chart 22")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = n
cht.Chart.Axes(xlCategory).MaximumScale = e
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AU$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AU$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AU$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("AU1")
srs.XValues = producttemp

For ind = LBound(feed) To UBound(feed)
    If ind = LBound(feed) Then
        feedn2 = "H$" & feed(ind) & ","
        feedch4 = "F$" & feed(ind) & ","
        feedno = "G$" & feed(ind) & ","
        feedpch4 = "O$" & feed(ind) & ","
        feedpn2 = "W$" & feed(ind) & ","
        feedpno = "Y$" & feed(ind) & ","
    End If
    If ind <> UBound(feed) And ind <> LBound(feed) Then
        feedn2 = feedn2 + "H$" & feed(ind) & ","
        feedch4 = feedch4 + "F$" & feed(ind) & ","
        feedno = feedno + "G$" & feed(ind) & ","
        feedpch4 = feedpch4 + "O$" & feed(ind) & ","
        feedpn2 = feedpn2 + "w$" & feed(ind) & ","
        feedpno = feedpno + "Y$" & feed(ind) & ","
    End If
    If ind = UBound(feed) Then
        feedn2 = feedn2 + "H$" & feed(ind)
        feedch4 = feedch4 + "F$" & feed(ind)
        feedno = feedno + "G$" & feed(ind)
        feedpch4 = feedpch4 + "O$" & feed(ind)
        feedpn2 = feedpn2 + "W$" & feed(ind)
        feedpno = feedpno + "Y$" & feed(ind)
    End If
Next ind


h = "=(average(" & feedn2 & ")+0.5*average(" & feedno & "))/(average(" & feedch4 & ")+average(" & feedno & ")+average(" & feedn2 & "))*100/average(" & feedpn2 & ")"
Cells(8, 54).Formula = h

h = "=O2*BB$6"
Cells(2, 30).Formula = h
h = "=Y2*BB$7"
Cells(2, 31).Formula = h
h = "=W2*BB$8"
Cells(2, 32).Formula = h
h = "=U2*BB$9"
Cells(2, 33).Formula = h
h = "=S2*BB$10"
Cells(2, 34).Formula = h
h = "=AA2*BB$12"
Cells(2, 36).Formula = h
h = "=Q2*BB$13"
Cells(2, 37).Formula = h

h = "=(abs(AVERAGE(" & feedpch4 & ")-O2))/AVERAGE(" & feedpch4 & ")*100"
Cells(2, 38).Formula = h
h = "=(abs(AVERAGE(" & feedpno & ")-Y2))/AVERAGE(" & feedpno & ")*100"
Cells(2, 39).Formula = h

h = "=abs(W2-average(" & feedpn2 & "))*BB$8/(average(" & feedpch4 & ")* BB$6)*100"
Cells(2, 40).Formula = h
h = "=U2*BB$9/(average(" & feedpch4 & ")* BB$6)*100"
Cells(2, 41).Formula = h
h = "=S2*BB$10/(average(" & feedpch4 & ")* BB$6)*100"
Cells(2, 42).Formula = h
h = "=AA2*BB$12/(average(" & feedpch4 & ")* BB$6)*100"
Cells(2, 44).Formula = h
h = "=Q2*BB$13/(average(" & feedpch4 & ")* BB$6)*100"
Cells(2, 45).Formula = h

h = "=abs(W2-average(" & feedpn2 & "))*BB$8/(average(" & feedpno & ")* BB$7)*100"
Cells(2, 46).Formula = h
h = "=U2*BB$9/(average(" & feedpno & ")* BB$7)*100"
Cells(2, 47).Formula = h
h = "=S2*BB$10/(average(" & feedpno & ")* BB$7)*100"
Cells(2, 48).Formula = h
h = "=AA2*BB$12/(average(" & feedpno & ")* BB$7)*100"
Cells(2, 50).Formula = h
h = "=Q2*BB$13/(average(" & feedpno & ")* BB$7)*100"
Cells(2, 51).Formula = h


Set cht = ActiveSheet.ChartObjects("Chart 16")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
p = "D" & feed(LBound(feed))
cht.Chart.Axes(xlCategory).MinimumScale = ActiveSheet.Range(p)
p = "D" & feed(UBound(feed))
cht.Chart.Axes(xlCategory).MaximumScale = ActiveSheet.Range(p)
cht.Chart.Axes(xlCategory, xlPrimary).HasTitle = True
cht.Chart.Axes(xlCategory, xlPrimary).AxisTitle.Caption = "Elapsed Time, hr"
Set srs = cht.Chart.SeriesCollection(1)
feedpoints = Empty
For ind = LBound(feed) To UBound(feed)
    If ind = LBound(feed) Then
        feedpoints = "='Combined Results'!$AD$" & feed(ind) & ","
    End If
    If ind <> UBound(feed) And ind <> LBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$AD$" & feed(ind) & ","
    End If
    If ind = UBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$AD$" & feed(ind)
    End If
Next ind
srs.Values = feedpoints
srs.Name = ActiveSheet.Range("AD1")
srs.XValues = feedtime
Set srs = cht.Chart.SeriesCollection(2)
feedpoints = Empty
For ind = LBound(feed) To UBound(feed)
    If ind = LBound(feed) Then
        feedpoints = "='Combined Results'!$AF$" & feed(ind) & ","
    End If
    If ind <> UBound(feed) And ind <> LBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$AF$" & feed(ind) & ","
    End If
    If ind = UBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$AF$" & feed(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AF1")
srs.Values = feedpoints
srs.XValues = feedtime
Set srs = cht.Chart.SeriesCollection(3)
feedpoints = Empty
For ind = LBound(feed) To UBound(feed)
    If ind = LBound(feed) Then
        feedpoints = "='Combined Results'!$AE$" & feed(ind) & ","
    End If
    If ind <> UBound(feed) And ind <> LBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$AE$" & feed(ind) & ","
    End If
    If ind = UBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$AE$" & feed(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AE1")
srs.Values = feedpoints
srs.XValues = feedtime

Set cht = ActiveSheet.ChartObjects("Chart 17")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
p = "D" & product(LBound(product))
cht.Chart.Axes(xlCategory).MinimumScale = ActiveSheet.Range(p)
p = "D" & product(UBound(product))
cht.Chart.Axes(xlCategory).MaximumScale = ActiveSheet.Range(p)
cht.Chart.Axes(xlCategory, xlPrimary).HasTitle = True
cht.Chart.Axes(xlCategory, xlPrimary).AxisTitle.Caption = "Elapsed Time, hr"
Set srs = cht.Chart.SeriesCollection(2)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AH$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AH$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AH$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("AH1")
srs.XValues = producttime
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AF$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AF$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AF$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AF1")
srs.Values = productpoints
srs.XValues = producttime

counter4 = 1
For i = LBound(product) To UBound(product)
    chem14_mol(counter4) = ActiveSheet.Range("AG" & product(i)).Value
    chem11_mol(counter4) = ActiveSheet.Range("AD" & product(i)).Value
    counter4 = counter4 + 1
Next i
Set cht = ActiveSheet.ChartObjects("Chart 25")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
p = ActiveSheet.Range("D" & product(LBound(product))).Value
cht.Chart.Axes(xlCategory).MinimumScale = p
p = ActiveSheet.Range("D" & product(UBound(product))).Value
cht.Chart.Axes(xlCategory).MaximumScale = p
cht.Chart.Axes(xlCategory, xlPrimary).HasTitle = True
cht.Chart.Axes(xlCategory, xlPrimary).AxisTitle.Caption = "Elapsed Time, hr"
Set srs = cht.Chart.SeriesCollection(1)
srs.Values = chem11_mol
srs.Name = ActiveSheet.Range("AD1")
srs.XValues = Product_timerange
Set srs = cht.Chart.SeriesCollection(2)
srs.Name = ActiveSheet.Range("AG1")
srs.Values = chem14_mol
srs.XValues = Product_timerange

Set cht = ActiveSheet.ChartObjects("Chart 26")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
p = "D" & product(LBound(product))
cht.Chart.Axes(xlCategory).MinimumScale = ActiveSheet.Range(p)
p = "D" & product(UBound(product))
cht.Chart.Axes(xlCategory).MaximumScale = ActiveSheet.Range(p)
cht.Chart.Axes(xlCategory, xlPrimary).HasTitle = True
cht.Chart.Axes(xlCategory, xlPrimary).AxisTitle.Caption = "Elapsed Time, hr"
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AK$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AK$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AK$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("AK1")
srs.XValues = producttime
Set srs = cht.Chart.SeriesCollection(2)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AE$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AE$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AE$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AE1")
srs.Values = productpoints
srs.XValues = producttime
Set srs = cht.Chart.SeriesCollection(3)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AJ$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AJ$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AJ$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AJ1")
srs.Values = productpoints
srs.XValues = producttime

x = product(LBound(product))
For ind = LBound(product) To UBound(product)
    If Cells(x, 38).Value > Cells(product(ind), 38).Value Then
        x = product(ind)
    End If
    If ind = UBound(product) Then
        If Cells(x, 38).Value < 10 Then
            lowch4 = 0
        End If
        If Cells(x, 38).Value >= 10 And Cells(x, 38).Value < 20 Then
            lowch4 = 10
        End If
        If Cells(x, 38).Value >= 20 And Cells(x, 38).Value < 30 Then
            lowch4 = 20
        End If
        If Cells(x, 38).Value >= 30 And Cells(x, 38).Value < 40 Then
            lowch4 = 30
        End If
        If Cells(x, 38).Value >= 40 And Cells(x, 38).Value < 50 Then
            lowch4 = 40
        End If
        If Cells(x, 38).Value >= 50 And Cells(x, 38).Value < 60 Then
            lowch4 = 50
        End If
        If Cells(x, 38).Value >= 60 And Cells(x, 38).Value < 70 Then
            lowch4 = 60
        End If
        If Cells(x, 38).Value >= 70 And Cells(x, 38).Value < 80 Then
            lowch4 = 70
        End If
        If Cells(x, 38).Value >= 80 And Cells(x, 38).Value < 90 Then
            lowch4 = 80
        End If
        If Cells(x, 38).Value >= 90 And Cells(x, 38).Value < 100 Then
            lowch4 = 90
        End If
        If Cells(x, 38).Value >= 100 And Cells(x, 38).Value < 110 Then
            lowch4 = 100
        End If
    End If
Next ind

x = product(LBound(product))
For ind = LBound(product) To UBound(product)
    If Cells(x, 38).Value < Cells(product(ind), 38).Value Then
        x = product(ind)
    End If
    If ind = UBound(product) Then
        If Cells(x, 38).Value <= 10 Then
            highch4 = 10
        End If
        If Cells(x, 38).Value > 10 And Cells(x, 38).Value <= 20 Then
            highch4 = 20
        End If
        If Cells(x, 38).Value > 20 And Cells(x, 38).Value <= 30 Then
            highch4 = 30
        End If
        If Cells(x, 38).Value > 30 And Cells(x, 38).Value <= 40 Then
            highch4 = 40
        End If
        If Cells(x, 38).Value > 40 And Cells(x, 38).Value <= 50 Then
            highch4 = 50
        End If
        If Cells(x, 38).Value > 50 And Cells(x, 38).Value <= 60 Then
            highch4 = 60
        End If
        If Cells(x, 38).Value > 60 And Cells(x, 38).Value <= 70 Then
            highch4 = 70
        End If
        If Cells(x, 38).Value > 70 And Cells(x, 38).Value <= 80 Then
            highch4 = 80
        End If
        If Cells(x, 38).Value > 80 And Cells(x, 38).Value <= 90 Then
            highch4 = 90
        End If
        If Cells(x, 38).Value > 90 And Cells(x, 38).Value <= 100 Then
            highch4 = 100
        End If
    End If
Next ind

x = product(LBound(product))
For ind = LBound(product) To UBound(product)
    If Cells(x, 39).Value > Cells(product(ind), 39).Value Then
        x = product(ind)
    End If
    If ind = UBound(product) Then
        If Cells(x, 39).Value < 10 Then
            lowno = 0
        End If
        If Cells(x, 39).Value >= 10 And Cells(x, 39).Value < 20 Then
            lowno = 10
        End If
        If Cells(x, 39).Value >= 20 And Cells(x, 39).Value < 30 Then
            lowno = 20
        End If
        If Cells(x, 39).Value >= 30 And Cells(x, 39).Value < 40 Then
            lowno = 30
        End If
        If Cells(x, 39).Value >= 40 And Cells(x, 39).Value < 50 Then
            lowno = 40
        End If
        If Cells(x, 39).Value >= 50 And Cells(x, 39).Value < 60 Then
            lowno = 50
        End If
        If Cells(x, 39).Value >= 60 And Cells(x, 39).Value < 70 Then
            lowno = 60
        End If
        If Cells(x, 39).Value >= 70 And Cells(x, 39).Value < 80 Then
            lowno = 70
        End If
        If Cells(x, 39).Value >= 80 And Cells(x, 39).Value < 90 Then
            lowno = 80
        End If
        If Cells(x, 39).Value >= 90 And Cells(x, 39).Value < 100 Then
            lowno = 90
        End If
        If Cells(x, 39).Value >= 100 And Cells(x, 39).Value < 110 Then
            lowno = 100
        End If
    End If
Next ind

x = product(LBound(product))
For ind = LBound(product) To UBound(product)
    If Cells(x, 39).Value < Cells(product(ind), 39).Value Then
        x = product(ind)
    End If
    If ind = UBound(product) Then
        If Cells(x, 39).Value <= 10 Then
            highno = 10
        End If
        If Cells(x, 39).Value > 10 And Cells(x, 39).Value <= 20 Then
            highno = 20
        End If
        If Cells(x, 39).Value > 20 And Cells(x, 39).Value <= 30 Then
            highno = 30
        End If
        If Cells(x, 39).Value > 30 And Cells(x, 39).Value <= 40 Then
            highno = 40
        End If
        If Cells(x, 39).Value > 40 And Cells(x, 39).Value <= 50 Then
            highno = 50
        End If
        If Cells(x, 39).Value > 50 And Cells(x, 39).Value <= 60 Then
            highno = 60
        End If
        If Cells(x, 39).Value > 60 And Cells(x, 39).Value <= 70 Then
            highno = 70
        End If
        If Cells(x, 39).Value > 70 And Cells(x, 39).Value <= 80 Then
            highno = 80
        End If
        If Cells(x, 39).Value > 80 And Cells(x, 39).Value <= 90 Then
            highno = 90
        End If
        If Cells(x, 39).Value > 90 And Cells(x, 39).Value <= 100 Then
            highno = 100
        End If
    End If
Next ind

For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productconversionch4 = "='Combined Results'!$AL$" & product(ind) & ","
        productconversionno = "='Combined Results'!$AM$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productconversionch4 = productconversionch4 + "'Combined Results'!$AL$" & product(ind) & ","
        productconversionno = productconversionno + "'Combined Results'!$AM$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productconversionch4 = productconversionch4 + "'Combined Results'!$AL$" & product(ind)
        productconversionno = productconversionno + "'Combined Results'!$AM$" & product(ind)
    End If
Next ind

counter3 = 1
For i = LBound(product) To UBound(product)
    chem1(counter3) = ActiveSheet.Range("AP" & product(i)).Value
    chem2(counter3) = ActiveSheet.Range("AN" & product(i)).Value
    chem3(counter3) = ActiveSheet.Range("AR" & product(i)).Value
    chem4(counter3) = ActiveSheet.Range("AS" & product(i)).Value
    chem5(counter3) = ActiveSheet.Range("AO" & product(i)).Value
    chem6(counter3) = ActiveSheet.Range("AV" & product(i)).Value
    chem7(counter3) = ActiveSheet.Range("AT" & product(i)).Value
    chem8(counter3) = ActiveSheet.Range("AX" & product(i)).Value
    chem9(counter3) = ActiveSheet.Range("AY" & product(i)).Value
    chem10(counter3) = ActiveSheet.Range("AU" & product(i)).Value
    chem11_Conv(counter3) = ActiveSheet.Range("AL" & product(i)).Value
    chem12_Conv(counter3) = ActiveSheet.Range("AM" & product(i)).Value
    counter3 = counter3 + 1
Next i
Set cht = ActiveSheet.ChartObjects("Chart 28")
cht.Chart.ChartType = xlXYScatter
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = lowch4
cht.Chart.Axes(xlCategory).MaximumScale = highch4
Set srs = cht.Chart.SeriesCollection(1)
srs.Values = chem5
srs.Name = ActiveSheet.Range("AO1")
srs.XValues = chem11_Conv

Set cht = ActiveSheet.ChartObjects("Chart 29")
cht.Chart.ChartType = xlXYScatter
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = lowno
cht.Chart.Axes(xlCategory).MaximumScale = highno
Set srs = cht.Chart.SeriesCollection(1)
srs.Values = chem10
srs.Name = ActiveSheet.Range("AU1")
srs.XValues = chem12_Conv

Set cht = ActiveSheet.ChartObjects("Chart 30")
cht.Chart.ChartType = xlXYScatter
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = lowch4
cht.Chart.Axes(xlCategory).MaximumScale = highch4
Set srs = cht.Chart.SeriesCollection(1)
srs.Values = chem2
srs.Name = ActiveSheet.Range("AN1")
srs.XValues = chem11_Conv
Set srs = cht.Chart.SeriesCollection(2)
srs.Values = chem1
srs.Name = ActiveSheet.Range("AP1")
srs.XValues = chem11_Conv
Set srs = cht.Chart.SeriesCollection(3)
srs.Values = chem3
srs.Name = ActiveSheet.Range("AR1")
srs.XValues = chem11_Conv
Set srs = cht.Chart.SeriesCollection(4)
srs.Values = chem4
srs.Name = ActiveSheet.Range("AS1")
srs.XValues = CH4_Conv

Set cht = ActiveSheet.ChartObjects("Chart 31")
cht.Chart.ChartType = xlXYScatter
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = lowno
cht.Chart.Axes(xlCategory).MaximumScale = highno
Set srs = cht.Chart.SeriesCollection(1)
srs.Values = chem7
srs.Name = ActiveSheet.Range("AT1")
srs.XValues = chem12_Conv
Set srs = cht.Chart.SeriesCollection(2)
srs.Values = chem6
srs.Name = ActiveSheet.Range("AV1")
srs.XValues = chem12_Conv
Set srs = cht.Chart.SeriesCollection(3)
srs.Values = chem8
srs.Name = ActiveSheet.Range("AX1")
srs.XValues = chem12_Conv
Set srs = cht.Chart.SeriesCollection(4)
srs.Values = chem9
srs.Name = ActiveSheet.Range("AY1")
srs.XValues = chem12_Conv

Set cht = ActiveSheet.ChartObjects("Chart 32")
cht.Chart.ChartType = xlXYScatter
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = lowch4
cht.Chart.Axes(xlCategory).MaximumScale = highch4
Set srs = cht.Chart.SeriesCollection(1)
srs.Values = chem1
srs.Name = ActiveSheet.Range("AP1")
srs.XValues = chem11_Conv

Set cht = ActiveSheet.ChartObjects("Chart 33")
cht.Chart.ChartType = xlXYScatter
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = lowno
cht.Chart.Axes(xlCategory).MaximumScale = highno
Set srs = cht.Chart.SeriesCollection(1)
srs.Values = chem6
srs.Name = ActiveSheet.Range("AV1")
srs.XValues = chem12_Conv

Set cht = ActiveSheet.ChartObjects("Chart 34")
cht.Chart.ChartType = xlXYScatter
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = lowch4
cht.Chart.Axes(xlCategory).MaximumScale = highch4
Set srs = cht.Chart.SeriesCollection(1)
srs.Values = chem2
srs.Name = ActiveSheet.Range("AN1")
srs.XValues = chem11_Conv
Set srs = cht.Chart.SeriesCollection(2)
srs.Values = chem3
srs.Name = ActiveSheet.Range("AR1")
srs.XValues = chem11_Conv
Set srs = cht.Chart.SeriesCollection(3)
srs.Values = chem4
srs.Name = ActiveSheet.Range("AS1")
srs.XValues = chem11_Conv

Set cht = ActiveSheet.ChartObjects("Chart 35")
cht.Chart.ChartType = xlXYScatter
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = lowno
cht.Chart.Axes(xlCategory).MaximumScale = highno
Set srs = cht.Chart.SeriesCollection(1)
srs.Values = chem7
srs.Name = ActiveSheet.Range("AT1")
srs.XValues = chem12_Conv
Set srs = cht.Chart.SeriesCollection(2)
srs.Values = chem8
srs.Name = ActiveSheet.Range("AX1")
srs.XValues = chem12_Conv
Set srs = cht.Chart.SeriesCollection(3)
srs.Values = chem9
srs.Name = ActiveSheet.Range("AY1")
srs.XValues = chem12_Conv

counter3 = 1
For i = LBound(product) To UBound(product)
    HCN_CH4(counter3) = ActiveSheet.Range("AO" & product(i)).Value
    HCN_NO(counter3) = ActiveSheet.Range("AU" & product(i)).Value
    CH4_Conv(counter3) = ActiveSheet.Range("AL" & product(i)).Value
    NO_Conv(counter3) = ActiveSheet.Range("AM" & product(i)).Value
    counter3 = counter3 + 1
Next i
Set cht = ActiveSheet.ChartObjects("Chart 39")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
p = LBound(timerange)
cht.Chart.Axes(xlCategory).MinimumScale = 0
p = "D" & y
p = ActiveSheet.Range(p).Value
cht.Chart.Axes(xlCategory).MaximumScale = p
Set srs = cht.Chart.SeriesCollection(1)
srs.Values = chem5
srs.Name = ActiveSheet.Range("AO1")
srs.XValues = Product_timerange
Set srs = cht.Chart.SeriesCollection(2)
srs.Name = ActiveSheet.Range("AU1")
srs.Values = chem10
srs.XValues = Product_timerange
Set srs = cht.Chart.SeriesCollection(3)
srs.Name = ActiveSheet.Range("AL1")
srs.Values = chem11_Conv
srs.XValues = Product_timerange
Set srs = cht.Chart.SeriesCollection(4)
srs.Name = ActiveSheet.Range("AM1")
srs.Values = chem12_Conv
srs.XValues = Product_timerange

Set cht = ActiveSheet.ChartObjects("Chart 24")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
p = "L" & product(LBound(product))
cht.Chart.Axes(xlCategory).MinimumScale = ActiveSheet.Range(p)
p = "L" & product(UBound(product))
cht.Chart.Axes(xlCategory).MaximumScale = ActiveSheet.Range(p)
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AO$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AO$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AO$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("AO1")
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(2)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AU$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AU$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AU$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AU1")
srs.Values = productpoints
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(3)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AL$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AL$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AL$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AL1")
srs.Values = productpoints
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(4)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AM$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AM$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AM$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AM1")
srs.Values = productpoints
srs.XValues = producttemp

End Sub



Private Sub CommandButton2_Click()

Dim lastrow As Long
lastrow = Cells(Rows.Count, 2).End(xlUp).Row
Range("A2:AZ" & lastrow).Sort key1:=Range("A2:A" & lastrow), order1:=xlAscending, key2:=Range("D2:D" & lastrow), order2:=xlAscending, Header:=xlYes


Dim i As Integer
i = 1
Dim q As Integer
q = 1
Dim y As Integer
y = 2
Dim j As Integer
j = 3
Dim w As Integer
w = 1
Dim c As Integer
c = 2
Dim f As Integer
f = 2
Dim b As Integer
b = 0
Dim feed() As Variant
Dim product() As Variant
Dim count1 As Integer
Dim count2 As Integer
count1 = 0
count2 = 0

For i = 2 To 1000
    If Cells(i, 29).Value = "" Then
    Exit For
    End If
    If Cells(i, 29).Value = "Feed" Then
        count1 = count1 + 1
    End If
    If Cells(i, 29).Value = "Product" Then
        count2 = count2 + 1
    End If
Next i

ReDim feed(1 To count1)
ReDim product(1 To count2)

count1 = 1
count2 = 1
For i = 2 To 1000
    If Cells(i, 29).Value = "" Then
    Exit For
    End If
    If Cells(i, 29).Value = "Feed" Then
        feed(count1) = i
        count1 = count1 + 1
    End If
    If Cells(i, 29).Value = "Product" Then
        product(count2) = i
        count2 = count2 + 1
    End If
Next i

For ind = LBound(feed) To UBound(feed)
    If ind = LBound(feed) Then
        feedtime = "='Combined Results'!$D$" & feed(ind) & ","
    End If
    If ind <> UBound(feed) And ind <> LBound(feed) Then
        feedtime = feedtime + "'Combined Results'!$D$" & feed(ind) & ","
    End If
    If ind = UBound(feed) Then
        feedtime = feedtime + "'Combined Results'!$D$" & feed(ind)
    End If
Next ind

For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        producttime = "='Combined Results'!$D$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        producttime = producttime + "'Combined Results'!$D$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        producttime = producttime + "'Combined Results'!$D$" & product(ind)
    End If
Next ind
    
i = 1
Do While i = 1
    q = q + 1
    If Cells(q, 29).Value = "Product" Then
        i = i + 1
        q = q - 1
    End If
Loop
    
i = 1
y = q
Do While i = 1
    y = y + 1
    If Cells(y, 29).Value = "" Then
        i = i + 1
        y = y - 1
    End If
Loop

i = 1
Do While i = 1
    b = b + 1
    h = "G" & b
    If Sheets("Run Sheet").Range(h) = "chem11" Then
        i = i + 1
        b = b + 1
    End If
Loop

For ind = LBound(feed) To UBound(feed)
    If ind = LBound(feed) Then
        feedn2 = "H$" & feed(ind) & ","
        feedch4 = "F$" & feed(ind) & ","
        feedno = "G$" & feed(ind) & ","
        feedpch4 = "O$" & feed(ind) & ","
        feedpn2 = "W$" & feed(ind) & ","
        feedpno = "Y$" & feed(ind) & ","
    End If
    If ind <> UBound(feed) And ind <> LBound(feed) Then
        feedn2 = feedn2 + "H$" & feed(ind) & ","
        feedch4 = feedch4 + "F$" & feed(ind) & ","
        feedno = feedno + "G$" & feed(ind) & ","
        feedpch4 = feedpch4 + "O$" & feed(ind) & ","
        feedpn2 = feedpn2 + "w$" & feed(ind) & ","
        feedpno = feedpno + "Y$" & feed(ind) & ","
    End If
    If ind = UBound(feed) Then
        feedn2 = feedn2 + "H$" & feed(ind)
        feedch4 = feedch4 + "F$" & feed(ind)
        feedno = feedno + "G$" & feed(ind)
        feedpch4 = feedpch4 + "O$" & feed(ind)
        feedpn2 = feedpn2 + "W$" & feed(ind)
        feedpno = feedpno + "Y$" & feed(ind)
    End If
Next ind


h = "=(average(" & feedn2 & ")+0.5*average(" & feedno & "))/(average(" & feedch4 & ")+average(" & feedno & ")+average(" & feedn2 & "))*100/average(" & feedpn2 & ")"
Cells(8, 54).Formula = h

h = "=O2*BB$6"
Cells(2, 30).Formula = h
h = "=Y2*BB$7"
Cells(2, 31).Formula = h
h = "=W2*BB$8"
Cells(2, 32).Formula = h
h = "=U2*BB$9"
Cells(2, 33).Formula = h
h = "=S2*BB$10"
Cells(2, 34).Formula = h
h = "=AA2*BB$12"
Cells(2, 36).Formula = h
h = "=Q2*BB$13"
Cells(2, 37).Formula = h

h = "=(abs(AVERAGE(" & feedpch4 & ")-O2))/AVERAGE(" & feedpch4 & ")*100"
Cells(2, 38).Formula = h
h = "=(abs(AVERAGE(" & feedpno & ")-Y2))/AVERAGE(" & feedpno & ")*100"
Cells(2, 39).Formula = h

h = "=abs(W2-average(" & feedpn2 & "))*BB$8/(average(" & feedpch4 & ")* BB$6)*100"
Cells(2, 40).Formula = h
h = "=U2*BB$9/(average(" & feedpch4 & ")* BB$6)*100"
Cells(2, 41).Formula = h
h = "=S2*BB$10/(average(" & feedpch4 & ")* BB$6)*100"
Cells(2, 42).Formula = h
h = "=AA2*BB$12/(average(" & feedpch4 & ")* BB$6)*100"
Cells(2, 44).Formula = h
h = "=Q2*BB$13/(average(" & feedpch4 & ")* BB$6)*100"
Cells(2, 45).Formula = h

h = "=abs(W2-average(" & feedpn2 & "))*BB$8/(average(" & feedpno & ")* BB$7)*100"
Cells(2, 46).Formula = h
h = "=U2*BB$9/(average(" & feedpno & ")* BB$7)*100"
Cells(2, 47).Formula = h
h = "=S2*BB$10/(average(" & feedpno & ")* BB$7)*100"
Cells(2, 48).Formula = h
h = "=AA2*BB$12/(average(" & feedpno & ")* BB$7)*100"
Cells(2, 50).Formula = h
h = "=Q2*BB$13/(average(" & feedpno & ")* BB$7)*100"
Cells(2, 51).Formula = h

Dim rng As Range
Dim cht As ChartObject
Dim srs As Series

f = product(LBound(product))
For ind = LBound(product) To UBound(product)
    If Cells(f, 12).Value < Cells(product(ind), 12).Value Then
        f = product(ind)
    End If
    If ind = UBound(product) Then
        If Cells(f, 12).Value <= 100 Then
            e = 100
        End If
        If Cells(f, 12).Value > 100 And Cells(f, 12).Value <= 200 Then
            e = 200
        End If
        If Cells(f, 12).Value > 200 And Cells(f, 12).Value <= 300 Then
            e = 300
        End If
        If Cells(f, 12).Value > 300 And Cells(f, 12).Value <= 400 Then
            e = 400
        End If
        If Cells(f, 12).Value > 400 And Cells(f, 12).Value <= 500 Then
            e = 500
        End If
        If Cells(f, 12).Value > 500 And Cells(f, 12).Value <= 600 Then
            e = 600
        End If
        If Cells(f, 12).Value > 600 And Cells(f, 12).Value <= 700 Then
            e = 700
        End If
        If Cells(f, 12).Value > 700 And Cells(f, 12).Value <= 800 Then
            e = 800
        End If
        If Cells(f, 12).Value > 800 And Cells(f, 12).Value <= 900 Then
            e = 900
        End If
        If Cells(f, 12).Value > 900 And Cells(f, 12).Value <= 1000 Then
            e = 1000
        End If
        If Cells(f, 12).Value > 1000 And Cells(f, 12).Value <= 1100 Then
            e = 1100
        End If
    End If
Next ind

c = product(LBound(product))
For ind = LBound(product) To UBound(product)
    If Cells(c, 12).Value > Cells(product(ind), 12).Value Then
        c = product(ind)
    End If
    If ind = UBound(product) Then
        If Cells(c, 12).Value < 100 Then
            n = 0
        End If
        If Cells(c, 12).Value >= 100 And Cells(c, 12).Value < 200 Then
            n = 100
        End If
        If Cells(c, 12).Value >= 200 And Cells(c, 12).Value < 300 Then
            n = 200
        End If
        If Cells(c, 12).Value >= 300 And Cells(c, 12).Value < 400 Then
            n = 300
        End If
        If Cells(c, 12).Value >= 400 And Cells(c, 12).Value < 500 Then
            n = 400
        End If
        If Cells(c, 12).Value >= 500 And Cells(c, 12).Value < 600 Then
            n = 500
        End If
        If Cells(c, 12).Value >= 600 And Cells(c, 12).Value < 700 Then
            n = 600
        End If
        If Cells(c, 12).Value >= 700 And Cells(c, 12).Value < 800 Then
            n = 700
        End If
        If Cells(c, 12).Value >= 800 And Cells(c, 12).Value < 900 Then
            n = 800
        End If
        If Cells(c, 12).Value >= 900 And Cells(c, 12).Value < 1000 Then
            n = 900
        End If
        If Cells(c, 12).Value >= 1000 And Cells(c, 12).Value < 1100 Then
            n = 1000
        End If
    End If
Next ind

For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        producttemp = "='Combined Results'!$L$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        producttemp = producttemp + "'Combined Results'!$L$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        producttemp = producttemp + "'Combined Results'!$L$" & product(ind)
    End If
Next ind

Set cht = ActiveSheet.ChartObjects("Chart 14")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = n
cht.Chart.Axes(xlCategory).MaximumScale = e
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$O$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$O$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$O$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("O1")
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(2)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$U$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$U$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$U$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("U1")
srs.Values = productpoints
srs.XValues = producttemp

Set cht = ActiveSheet.ChartObjects("Chart 36")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = n
cht.Chart.Axes(xlCategory).MaximumScale = e
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AO$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AO$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AO$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("AO1")
srs.XValues = producttemp

Set cht = ActiveSheet.ChartObjects("Chart 22")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = n
cht.Chart.Axes(xlCategory).MaximumScale = e
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AU$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AU$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AU$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("AU1")
srs.XValues = producttemp

Set cht = ActiveSheet.ChartObjects("Chart 27")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = n
cht.Chart.Axes(xlCategory).MaximumScale = e
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AD$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AD$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AD$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("AD1")
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(2)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AG$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AG$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AG$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AG1")
srs.Values = productpoints
srs.XValues = producttemp

Set cht = ActiveSheet.ChartObjects("Chart 13")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = n
cht.Chart.Axes(xlCategory).MaximumScale = e
cht.Chart.Axes(xlCategory, xlPrimary).HasTitle = True
cht.Chart.Axes(xlCategory, xlPrimary).AxisTitle.Caption = "Exit Temp., oC"
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$Q$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$Q$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$Q$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("Q1")
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(2)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$Y$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$Y$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$Y$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("Y1")
srs.Values = productpoints
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(3)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AA$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AA$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AA$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AA1")
srs.Values = productpoints
srs.XValues = producttemp

Set cht = ActiveSheet.ChartObjects("Chart 11")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = n
cht.Chart.Axes(xlCategory).MaximumScale = e
cht.Chart.Axes(xlCategory, xlPrimary).HasTitle = True
cht.Chart.Axes(xlCategory, xlPrimary).AxisTitle.Caption = "Exit Temp., oC"
Set srs = cht.Chart.SeriesCollection(2)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$S$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$S$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$S$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("S1")
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$W$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$W$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$W$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("W1")
srs.Values = productpoints
srs.XValues = producttemp

Set cht = ActiveSheet.ChartObjects("Chart 17")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = n
cht.Chart.Axes(xlCategory).MaximumScale = e
cht.Chart.Axes(xlCategory, xlPrimary).HasTitle = True
cht.Chart.Axes(xlCategory, xlPrimary).AxisTitle.Caption = "Exit Temp., oC"
Set srs = cht.Chart.SeriesCollection(2)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AH$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AH$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AH$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("AH1")
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AF$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AF$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AF$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AF1")
srs.Values = productpoints
srs.XValues = producttemp

Set cht = ActiveSheet.ChartObjects("Chart 26")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = n
cht.Chart.Axes(xlCategory).MaximumScale = e
cht.Chart.Axes(xlCategory, xlPrimary).HasTitle = True
cht.Chart.Axes(xlCategory, xlPrimary).AxisTitle.Caption = "Exit Temp., oC"
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AK$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AK$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AK$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("AK1")
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(2)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AE$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AE$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AE$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AE1")
srs.Values = productpoints
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(3)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AJ$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AJ$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AJ$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AJ1")
srs.Values = productpoints
srs.XValues = producttemp

Set cht = ActiveSheet.ChartObjects("Chart 24")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = n
cht.Chart.Axes(xlCategory).MaximumScale = e
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AO$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AO$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AO$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("AO1")
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(2)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AU$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AU$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AU$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AU1")
srs.Values = productpoints
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(3)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AL$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AL$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AL$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AL1")
srs.Values = productpoints
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(4)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AM$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AM$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AM$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AM1")
srs.Values = productpoints
srs.XValues = producttemp

k = feed(LBound(feed))
For ind = LBound(feed) To UBound(feed)
    If Cells(k, 12).Value < Cells(feed(ind), 12).Value Then
        k = feed(ind)
    End If
    If ind = UBound(feed) Then
        If Cells(k, 12).Value <= 100 Then
            l = 100
        End If
        If Cells(k, 12).Value > 100 And Cells(k, 12).Value <= 200 Then
            l = 200
        End If
        If Cells(k, 12).Value > 200 And Cells(k, 12).Value <= 300 Then
            l = 300
        End If
        If Cells(k, 12).Value > 300 And Cells(k, 12).Value <= 400 Then
            l = 400
        End If
        If Cells(k, 12).Value > 400 And Cells(k, 12).Value <= 500 Then
            l = 500
        End If
        If Cells(k, 12).Value > 500 And Cells(k, 12).Value <= 600 Then
            l = 600
        End If
        If Cells(k, 12).Value > 600 And Cells(k, 12).Value <= 700 Then
            l = 700
        End If
        If Cells(k, 12).Value > 700 And Cells(k, 12).Value <= 800 Then
            l = 800
        End If
        If Cells(k, 12).Value > 800 And Cells(k, 12).Value <= 900 Then
            l = 900
        End If
        If Cells(k, 12).Value > 900 And Cells(k, 12).Value <= 1000 Then
            l = 1000
        End If
        If Cells(k, 12).Value > 1000 And Cells(k, 12).Value <= 1100 Then
            l = 1100
        End If
    End If
Next ind

v = feed(LBound(feed))
For ind = LBound(feed) To UBound(feed)
    If Cells(v, 12).Value > Cells(feed(ind), 12).Value Then
        v = feed(ind)
    End If
    If ind = UBound(feed) Then
        If Cells(v, 12).Value < 100 Then
            b = 0
        End If
        If Cells(v, 12).Value >= 100 And Cells(v, 12).Value < 200 Then
            b = 100
        End If
        If Cells(v, 12).Value >= 200 And Cells(v, 12).Value < 300 Then
            b = 200
        End If
        If Cells(v, 12).Value >= 300 And Cells(v, 12).Value < 400 Then
            b = 300
        End If
        If Cells(v, 12).Value >= 400 And Cells(v, 12).Value < 500 Then
            b = 400
        End If
        If Cells(v, 12).Value >= 500 And Cells(v, 12).Value < 600 Then
            b = 500
        End If
        If Cells(v, 12).Value >= 600 And Cells(v, 12).Value < 700 Then
            b = 600
        End If
        If Cells(v, 12).Value >= 700 And Cells(v, 12).Value < 800 Then
            b = 700
        End If
        If Cells(v, 12).Value >= 800 And Cells(v, 12).Value < 900 Then
            b = 800
        End If
        If Cells(v, 12).Value >= 900 And Cells(v, 12).Value < 1000 Then
            b = 900
        End If
        If Cells(v, 12).Value >= 1000 And Cells(v, 12).Value < 1100 Then
            b = 1000
        End If
    End If
Next ind

For ind = LBound(feed) To UBound(feed)
    If ind = LBound(feed) Then
        feedtemp = "='Combined Results'!$L$" & feed(ind) & ","
    End If
    If ind <> UBound(feed) And ind <> LBound(feed) Then
        feedtemp = feedtemp + "'Combined Results'!$L$" & feed(ind) & ","
    End If
    If ind = UBound(feed) Then
        feedtemp = feedtemp + "'Combined Results'!$L$" & feed(ind)
    End If
Next ind


Set cht = ActiveSheet.ChartObjects("Chart 10")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = b
cht.Chart.Axes(xlCategory).MaximumScale = l
cht.Chart.Axes(xlCategory, xlPrimary).HasTitle = True
cht.Chart.Axes(xlCategory, xlPrimary).AxisTitle.Caption = "Exit Temp., oC"
Set srs = cht.Chart.SeriesCollection(1)
feedpoints = Empty
For ind = LBound(feed) To UBound(feed)
    If ind = LBound(feed) Then
        feedpoints = "='Combined Results'!$O$" & feed(ind) & ","
    End If
    If ind <> UBound(feed) And ind <> LBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$O$" & feed(ind) & ","
    End If
    If ind = UBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$O$" & feed(ind)
    End If
Next ind
srs.Values = feedpoints
srs.Name = ActiveSheet.Range("O1")
srs.XValues = feedtemp
Set srs = cht.Chart.SeriesCollection(2)
feedpoints = Empty
For ind = LBound(feed) To UBound(feed)
    If ind = LBound(feed) Then
        feedpoints = "='Combined Results'!$W$" & feed(ind) & ","
    End If
    If ind <> UBound(feed) And ind <> LBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$W$" & feed(ind) & ","
    End If
    If ind = UBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$W$" & feed(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("W1")
srs.Values = feedpoints
srs.XValues = feedtemp
Set srs = cht.Chart.SeriesCollection(3)
feedpoints = Empty
For ind = LBound(feed) To UBound(feed)
    If ind = LBound(feed) Then
        feedpoints = "='Combined Results'!$Y$" & feed(ind) & ","
    End If
    If ind <> UBound(feed) And ind <> LBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$Y$" & feed(ind) & ","
    End If
    If ind = UBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$Y$" & feed(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("Y1")
srs.Values = feedpoints
srs.XValues = feedtemp

Set cht = ActiveSheet.ChartObjects("Chart 16")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = b
cht.Chart.Axes(xlCategory).MaximumScale = l
cht.Chart.Axes(xlCategory, xlPrimary).HasTitle = True
cht.Chart.Axes(xlCategory, xlPrimary).AxisTitle.Caption = "Exit Temp., oC"
Set srs = cht.Chart.SeriesCollection(1)
feedpoints = Empty
For ind = LBound(feed) To UBound(feed)
    If ind = LBound(feed) Then
        feedpoints = "='Combined Results'!$AD$" & feed(ind) & ","
    End If
    If ind <> UBound(feed) And ind <> LBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$AD$" & feed(ind) & ","
    End If
    If ind = UBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$AD$" & feed(ind)
    End If
Next ind
srs.Values = feedpoints
srs.Name = ActiveSheet.Range("AD1")
srs.XValues = feedtemp
Set srs = cht.Chart.SeriesCollection(2)
feedpoints = Empty
For ind = LBound(feed) To UBound(feed)
    If ind = LBound(feed) Then
        feedpoints = "='Combined Results'!$AF$" & feed(ind) & ","
    End If
    If ind <> UBound(feed) And ind <> LBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$AF$" & feed(ind) & ","
    End If
    If ind = UBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$AF$" & feed(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AF1")
srs.Values = feedpoints
srs.XValues = feedtemp
Set srs = cht.Chart.SeriesCollection(3)
feedpoints = Empty
For ind = LBound(feed) To UBound(feed)
    If ind = LBound(feed) Then
        feedpoints = "='Combined Results'!$AE$" & feed(ind) & ","
    End If
    If ind <> UBound(feed) And ind <> LBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$AE$" & feed(ind) & ","
    End If
    If ind = UBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$AE$" & feed(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AE1")
srs.Values = feedpoints
srs.XValues = feedtemp

End Sub

Private Sub CommandButton3_Click()

Dim lastrow As Long
lastrow = Cells(Rows.Count, 2).End(xlUp).Row
Range("A2:AZ" & lastrow).Sort key1:=Range("L2:L" & lastrow), _
   order1:=xlAscending, Header:=xlYes

Dim i As Integer
i = 1
Dim q As Integer
q = 1
Dim y As Integer
y = 2
Dim j As Integer
j = 3
Dim w As Integer
w = 1
Dim c As Integer
c = 2
Dim f As Integer
f = 2
Dim b As Integer
b = 0
Dim feed() As Variant
Dim product() As Variant
Dim count1 As Integer
Dim count2 As Integer
count1 = 0
count2 = 0

For i = 2 To 1000
    If Cells(i, 29).Value = "" Then
    Exit For
    End If
    If Cells(i, 29).Value = "Feed" Then
        count1 = count1 + 1
    End If
    If Cells(i, 29).Value = "Product" Then
        count2 = count2 + 1
    End If
Next i

ReDim feed(1 To count1)
ReDim product(1 To count2)

count1 = 1
count2 = 1
For i = 2 To 1000
    If Cells(i, 29).Value = "" Then
    Exit For
    End If
    If Cells(i, 29).Value = "Feed" Then
        feed(count1) = i
        count1 = count1 + 1
    End If
    If Cells(i, 29).Value = "Product" Then
        product(count2) = i
        count2 = count2 + 1
    End If
Next i

For ind = LBound(feed) To UBound(feed)
    If ind = LBound(feed) Then
        feedtime = "='Combined Results'!$D$" & feed(ind) & ","
    End If
    If ind <> UBound(feed) And ind <> LBound(feed) Then
        feedtime = feedtime + "'Combined Results'!$D$" & feed(ind) & ","
    End If
    If ind = UBound(feed) Then
        feedtime = feedtime + "'Combined Results'!$D$" & feed(ind)
    End If
Next ind

For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        producttime = "='Combined Results'!$D$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        producttime = producttime + "'Combined Results'!$D$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        producttime = producttime + "'Combined Results'!$D$" & product(ind)
    End If
Next ind
    
i = 1
Do While i = 1
    q = q + 1
    If Cells(q, 29).Value = "Product" Then
        i = i + 1
        q = q - 1
    End If
Loop
    
i = 1
y = q
Do While i = 1
    y = y + 1
    If Cells(y, 29).Value = "" Then
        i = i + 1
        y = y - 1
    End If
Loop

i = 1
Do While i = 1
    b = b + 1
    h = "G" & b
    If Sheets("Run Sheet").Range(h) = "chem11" Then
        i = i + 1
        b = b + 1
    End If
Loop

For ind = LBound(feed) To UBound(feed)
    If ind = LBound(feed) Then
        feedn2 = "H$" & feed(ind) & ","
        feedch4 = "F$" & feed(ind) & ","
        feedno = "G$" & feed(ind) & ","
        feedpch4 = "O$" & feed(ind) & ","
        feedpn2 = "W$" & feed(ind) & ","
        feedpno = "Y$" & feed(ind) & ","
    End If
    If ind <> UBound(feed) And ind <> LBound(feed) Then
        feedn2 = feedn2 + "H$" & feed(ind) & ","
        feedch4 = feedch4 + "F$" & feed(ind) & ","
        feedno = feedno + "G$" & feed(ind) & ","
        feedpch4 = feedpch4 + "O$" & feed(ind) & ","
        feedpn2 = feedpn2 + "w$" & feed(ind) & ","
        feedpno = feedpno + "Y$" & feed(ind) & ","
    End If
    If ind = UBound(feed) Then
        feedn2 = feedn2 + "H$" & feed(ind)
        feedch4 = feedch4 + "F$" & feed(ind)
        feedno = feedno + "G$" & feed(ind)
        feedpch4 = feedpch4 + "O$" & feed(ind)
        feedpn2 = feedpn2 + "W$" & feed(ind)
        feedpno = feedpno + "Y$" & feed(ind)
    End If
Next ind


h = "=(average(" & feedn2 & ")+0.5*average(" & feedno & "))/(average(" & feedch4 & ")+average(" & feedno & ")+average(" & feedn2 & "))*100/average(" & feedpn2 & ")"
Cells(8, 54).Formula = h

h = "=O2*BB$6"
Cells(2, 30).Formula = h
h = "=Y2*BB$7"
Cells(2, 31).Formula = h
h = "=W2*BB$8"
Cells(2, 32).Formula = h
h = "=U2*BB$9"
Cells(2, 33).Formula = h
h = "=S2*BB$10"
Cells(2, 34).Formula = h
h = "=AA2*BB$12"
Cells(2, 36).Formula = h
h = "=Q2*BB$13"
Cells(2, 37).Formula = h

h = "=(abs(AVERAGE(" & feedpch4 & ")-O2))/AVERAGE(" & feedpch4 & ")*100"
Cells(2, 38).Formula = h
h = "=(abs(AVERAGE(" & feedpno & ")-Y2))/AVERAGE(" & feedpno & ")*100"
Cells(2, 39).Formula = h

h = "=abs(W2-average(" & feedpn2 & "))*BB$8/(average(" & feedpch4 & ")* BB$6)*100"
Cells(2, 40).Formula = h
h = "=U2*BB$9/(average(" & feedpch4 & ")* BB$6)*100"
Cells(2, 41).Formula = h
h = "=S2*BB$10/(average(" & feedpch4 & ")* BB$6)*100"
Cells(2, 42).Formula = h
h = "=AA2*BB$12/(average(" & feedpch4 & ")* BB$6)*100"
Cells(2, 44).Formula = h
h = "=Q2*BB$13/(average(" & feedpch4 & ")* BB$6)*100"
Cells(2, 45).Formula = h

h = "=abs(W2-average(" & feedpn2 & "))*BB$8/(average(" & feedpno & ")* BB$7)*100"
Cells(2, 46).Formula = h
h = "=U2*BB$9/(average(" & feedpno & ")* BB$7)*100"
Cells(2, 47).Formula = h
h = "=S2*BB$10/(average(" & feedpno & ")* BB$7)*100"
Cells(2, 48).Formula = h
h = "=AA2*BB$12/(average(" & feedpno & ")* BB$7)*100"
Cells(2, 50).Formula = h
h = "=Q2*BB$13/(average(" & feedpno & ")* BB$7)*100"
Cells(2, 51).Formula = h

Dim rng As Range
Dim cht As ChartObject
Dim srs As Series

f = product(LBound(product))
For ind = LBound(product) To UBound(product)
    If Cells(f, 12).Value < Cells(product(ind), 12).Value Then
        f = product(ind)
    End If
    If ind = UBound(product) Then
        If Cells(f, 12).Value <= 100 Then
            e = 100
        End If
        If Cells(f, 12).Value > 100 And Cells(f, 12).Value <= 200 Then
            e = 200
        End If
        If Cells(f, 12).Value > 200 And Cells(f, 12).Value <= 300 Then
            e = 300
        End If
        If Cells(f, 12).Value > 300 And Cells(f, 12).Value <= 400 Then
            e = 400
        End If
        If Cells(f, 12).Value > 400 And Cells(f, 12).Value <= 500 Then
            e = 500
        End If
        If Cells(f, 12).Value > 500 And Cells(f, 12).Value <= 600 Then
            e = 600
        End If
        If Cells(f, 12).Value > 600 And Cells(f, 12).Value <= 700 Then
            e = 700
        End If
        If Cells(f, 12).Value > 700 And Cells(f, 12).Value <= 800 Then
            e = 800
        End If
        If Cells(f, 12).Value > 800 And Cells(f, 12).Value <= 900 Then
            e = 900
        End If
        If Cells(f, 12).Value > 900 And Cells(f, 12).Value <= 1000 Then
            e = 1000
        End If
        If Cells(f, 12).Value > 1000 And Cells(f, 12).Value <= 1100 Then
            e = 1100
        End If
    End If
Next ind

c = product(LBound(product))
For ind = LBound(product) To UBound(product)
    If Cells(c, 12).Value > Cells(product(ind), 12).Value Then
        c = product(ind)
    End If
    If ind = UBound(product) Then
        If Cells(c, 12).Value < 100 Then
            n = 0
        End If
        If Cells(c, 12).Value >= 100 And Cells(c, 12).Value < 200 Then
            n = 100
        End If
        If Cells(c, 12).Value >= 200 And Cells(c, 12).Value < 300 Then
            n = 200
        End If
        If Cells(c, 12).Value >= 300 And Cells(c, 12).Value < 400 Then
            n = 300
        End If
        If Cells(c, 12).Value >= 400 And Cells(c, 12).Value < 500 Then
            n = 400
        End If
        If Cells(c, 12).Value >= 500 And Cells(c, 12).Value < 600 Then
            n = 500
        End If
        If Cells(c, 12).Value >= 600 And Cells(c, 12).Value < 700 Then
            n = 600
        End If
        If Cells(c, 12).Value >= 700 And Cells(c, 12).Value < 800 Then
            n = 700
        End If
        If Cells(c, 12).Value >= 800 And Cells(c, 12).Value < 900 Then
            n = 800
        End If
        If Cells(c, 12).Value >= 900 And Cells(c, 12).Value < 1000 Then
            n = 900
        End If
        If Cells(c, 12).Value >= 1000 And Cells(c, 12).Value < 1100 Then
            n = 1000
        End If
    End If
Next ind

For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        producttemp = "='Combined Results'!$L$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        producttemp = producttemp + "'Combined Results'!$L$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        producttemp = producttemp + "'Combined Results'!$L$" & product(ind)
    End If
Next ind

Set cht = ActiveSheet.ChartObjects("Chart 14")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = n
cht.Chart.Axes(xlCategory).MaximumScale = e
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$O$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$O$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$O$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("O1")
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(2)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$U$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$U$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$U$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("U1")
srs.Values = productpoints
srs.XValues = producttemp

Set cht = ActiveSheet.ChartObjects("Chart 36")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = n
cht.Chart.Axes(xlCategory).MaximumScale = e
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AO$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AO$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AO$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("AO1")
srs.XValues = producttemp

Set cht = ActiveSheet.ChartObjects("Chart 22")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = n
cht.Chart.Axes(xlCategory).MaximumScale = e
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AU$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AU$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AU$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("AU1")
srs.XValues = producttemp

Set cht = ActiveSheet.ChartObjects("Chart 27")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = n
cht.Chart.Axes(xlCategory).MaximumScale = e
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AD$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AD$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AD$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("AD1")
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(2)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AG$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AG$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AG$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AG1")
srs.Values = productpoints
srs.XValues = producttemp

Set cht = ActiveSheet.ChartObjects("Chart 13")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = n
cht.Chart.Axes(xlCategory).MaximumScale = e
cht.Chart.Axes(xlCategory, xlPrimary).HasTitle = True
cht.Chart.Axes(xlCategory, xlPrimary).AxisTitle.Caption = "Exit Temp., oC"
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$Q$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$Q$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$Q$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("Q1")
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(2)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$Y$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$Y$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$Y$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("Y1")
srs.Values = productpoints
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(3)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AA$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AA$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AA$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AA1")
srs.Values = productpoints
srs.XValues = producttemp

Set cht = ActiveSheet.ChartObjects("Chart 11")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = n
cht.Chart.Axes(xlCategory).MaximumScale = e
cht.Chart.Axes(xlCategory, xlPrimary).HasTitle = True
cht.Chart.Axes(xlCategory, xlPrimary).AxisTitle.Caption = "Exit Temp., oC"
Set srs = cht.Chart.SeriesCollection(2)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$S$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$S$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$S$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("S1")
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$W$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$W$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$W$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("W1")
srs.Values = productpoints
srs.XValues = producttemp

Set cht = ActiveSheet.ChartObjects("Chart 17")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = n
cht.Chart.Axes(xlCategory).MaximumScale = e
cht.Chart.Axes(xlCategory, xlPrimary).HasTitle = True
cht.Chart.Axes(xlCategory, xlPrimary).AxisTitle.Caption = "Exit Temp., oC"
Set srs = cht.Chart.SeriesCollection(2)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AH$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AH$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AH$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("AH1")
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AF$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AF$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AF$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AF1")
srs.Values = productpoints
srs.XValues = producttemp

Set cht = ActiveSheet.ChartObjects("Chart 26")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = n
cht.Chart.Axes(xlCategory).MaximumScale = e
cht.Chart.Axes(xlCategory, xlPrimary).HasTitle = True
cht.Chart.Axes(xlCategory, xlPrimary).AxisTitle.Caption = "Exit Temp., oC"
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AK$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AK$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AK$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("AK1")
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(2)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AE$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AE$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AE$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AE1")
srs.Values = productpoints
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(3)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AJ$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AJ$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AJ$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AJ1")
srs.Values = productpoints
srs.XValues = producttemp

Set cht = ActiveSheet.ChartObjects("Chart 24")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = n
cht.Chart.Axes(xlCategory).MaximumScale = e
Set srs = cht.Chart.SeriesCollection(1)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AO$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AO$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AO$" & product(ind)
    End If
Next ind
srs.Values = productpoints
srs.Name = ActiveSheet.Range("AO1")
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(2)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AU$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AU$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AU$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AU1")
srs.Values = productpoints
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(3)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AL$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AL$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AL$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AL1")
srs.Values = productpoints
srs.XValues = producttemp
Set srs = cht.Chart.SeriesCollection(4)
productpoints = Empty
For ind = LBound(product) To UBound(product)
    If ind = LBound(product) Then
        productpoints = "='Combined Results'!$AM$" & product(ind) & ","
    End If
    If ind <> UBound(product) And ind <> LBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AM$" & product(ind) & ","
    End If
    If ind = UBound(product) Then
        productpoints = productpoints + "'Combined Results'!$AM$" & product(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AM1")
srs.Values = productpoints
srs.XValues = producttemp


k = feed(LBound(feed))
For ind = LBound(feed) To UBound(feed)
    If Cells(k, 12).Value < Cells(feed(ind), 12).Value Then
        k = feed(ind)
    End If
    If ind = UBound(feed) Then
        If Cells(k, 12).Value <= 100 Then
            l = 100
        End If
        If Cells(k, 12).Value > 100 And Cells(k, 12).Value <= 200 Then
            l = 200
        End If
        If Cells(k, 12).Value > 200 And Cells(k, 12).Value <= 300 Then
            l = 300
        End If
        If Cells(k, 12).Value > 300 And Cells(k, 12).Value <= 400 Then
            l = 400
        End If
        If Cells(k, 12).Value > 400 And Cells(k, 12).Value <= 500 Then
            l = 500
        End If
        If Cells(k, 12).Value > 500 And Cells(k, 12).Value <= 600 Then
            l = 600
        End If
        If Cells(k, 12).Value > 600 And Cells(k, 12).Value <= 700 Then
            l = 700
        End If
        If Cells(k, 12).Value > 700 And Cells(k, 12).Value <= 800 Then
            l = 800
        End If
        If Cells(k, 12).Value > 800 And Cells(k, 12).Value <= 900 Then
            l = 900
        End If
        If Cells(k, 12).Value > 900 And Cells(k, 12).Value <= 1000 Then
            l = 1000
        End If
        If Cells(k, 12).Value > 1000 And Cells(k, 12).Value <= 1100 Then
            l = 1100
        End If
    End If
Next ind

v = feed(LBound(feed))
For ind = LBound(feed) To UBound(feed)
    If Cells(v, 12).Value > Cells(feed(ind), 12).Value Then
        v = feed(ind)
    End If
    If ind = UBound(feed) Then
        If Cells(v, 12).Value < 100 Then
            b = 0
        End If
        If Cells(v, 12).Value >= 100 And Cells(v, 12).Value < 200 Then
            b = 100
        End If
        If Cells(v, 12).Value >= 200 And Cells(v, 12).Value < 300 Then
            b = 200
        End If
        If Cells(v, 12).Value >= 300 And Cells(v, 12).Value < 400 Then
            b = 300
        End If
        If Cells(v, 12).Value >= 400 And Cells(v, 12).Value < 500 Then
            b = 400
        End If
        If Cells(v, 12).Value >= 500 And Cells(v, 12).Value < 600 Then
            b = 500
        End If
        If Cells(v, 12).Value >= 600 And Cells(v, 12).Value < 700 Then
            b = 600
        End If
        If Cells(v, 12).Value >= 700 And Cells(v, 12).Value < 800 Then
            b = 700
        End If
        If Cells(v, 12).Value >= 800 And Cells(v, 12).Value < 900 Then
            b = 800
        End If
        If Cells(v, 12).Value >= 900 And Cells(v, 12).Value < 1000 Then
            b = 900
        End If
        If Cells(v, 12).Value >= 1000 And Cells(v, 12).Value < 1100 Then
            b = 1000
        End If
    End If
Next ind

For ind = LBound(feed) To UBound(feed)
    If ind = LBound(feed) Then
        feedtemp = "='Combined Results'!$L$" & feed(ind) & ","
    End If
    If ind <> UBound(feed) And ind <> LBound(feed) Then
        feedtemp = feedtemp + "'Combined Results'!$L$" & feed(ind) & ","
    End If
    If ind = UBound(feed) Then
        feedtemp = feedtemp + "'Combined Results'!$L$" & feed(ind)
    End If
Next ind


Set cht = ActiveSheet.ChartObjects("Chart 10")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = b
cht.Chart.Axes(xlCategory).MaximumScale = l
cht.Chart.Axes(xlCategory, xlPrimary).HasTitle = True
cht.Chart.Axes(xlCategory, xlPrimary).AxisTitle.Caption = "Exit Temp., oC"
Set srs = cht.Chart.SeriesCollection(1)
feedpoints = Empty
For ind = LBound(feed) To UBound(feed)
    If ind = LBound(feed) Then
        feedpoints = "='Combined Results'!$O$" & feed(ind) & ","
    End If
    If ind <> UBound(feed) And ind <> LBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$O$" & feed(ind) & ","
    End If
    If ind = UBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$O$" & feed(ind)
    End If
Next ind
srs.Values = feedpoints
srs.Name = ActiveSheet.Range("O1")
srs.XValues = feedtemp
Set srs = cht.Chart.SeriesCollection(2)
feedpoints = Empty
For ind = LBound(feed) To UBound(feed)
    If ind = LBound(feed) Then
        feedpoints = "='Combined Results'!$W$" & feed(ind) & ","
    End If
    If ind <> UBound(feed) And ind <> LBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$W$" & feed(ind) & ","
    End If
    If ind = UBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$W$" & feed(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("W1")
srs.Values = feedpoints
srs.XValues = feedtemp
Set srs = cht.Chart.SeriesCollection(3)
feedpoints = Empty
For ind = LBound(feed) To UBound(feed)
    If ind = LBound(feed) Then
        feedpoints = "='Combined Results'!$Y$" & feed(ind) & ","
    End If
    If ind <> UBound(feed) And ind <> LBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$Y$" & feed(ind) & ","
    End If
    If ind = UBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$Y$" & feed(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("Y1")
srs.Values = feedpoints
srs.XValues = feedtemp

Set cht = ActiveSheet.ChartObjects("Chart 16")
cht.Chart.ChartType = xlXYScatterLines
cht.Chart.Axes(xlValue).MaximumScaleIsAuto = True
cht.Chart.Axes(xlValue).MinimumScaleIsAuto = True
cht.Chart.Axes(xlCategory).MinimumScale = b
cht.Chart.Axes(xlCategory).MaximumScale = l
cht.Chart.Axes(xlCategory, xlPrimary).HasTitle = True
cht.Chart.Axes(xlCategory, xlPrimary).AxisTitle.Caption = "Exit Temp., oC"
Set srs = cht.Chart.SeriesCollection(1)
feedpoints = Empty
For ind = LBound(feed) To UBound(feed)
    If ind = LBound(feed) Then
        feedpoints = "='Combined Results'!$AD$" & feed(ind) & ","
    End If
    If ind <> UBound(feed) And ind <> LBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$AD$" & feed(ind) & ","
    End If
    If ind = UBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$AD$" & feed(ind)
    End If
Next ind
srs.Values = feedpoints
srs.Name = ActiveSheet.Range("AD1")
srs.XValues = feedtemp
Set srs = cht.Chart.SeriesCollection(2)
feedpoints = Empty
For ind = LBound(feed) To UBound(feed)
    If ind = LBound(feed) Then
        feedpoints = "='Combined Results'!$AF$" & feed(ind) & ","
    End If
    If ind <> UBound(feed) And ind <> LBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$AF$" & feed(ind) & ","
    End If
    If ind = UBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$AF$" & feed(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AF1")
srs.Values = feedpoints
srs.XValues = feedtemp
Set srs = cht.Chart.SeriesCollection(3)
feedpoints = Empty
For ind = LBound(feed) To UBound(feed)
    If ind = LBound(feed) Then
        feedpoints = "='Combined Results'!$AE$" & feed(ind) & ","
    End If
    If ind <> UBound(feed) And ind <> LBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$AE$" & feed(ind) & ","
    End If
    If ind = UBound(feed) Then
        feedpoints = feedpoints + "'Combined Results'!$AE$" & feed(ind)
    End If
Next ind
srs.Name = ActiveSheet.Range("AE1")
srs.Values = feedpoints
srs.XValues = feedtemp

End Sub
