Option Explicit

Sub analyzeData()
    Dim ws As Worksheet
    For Each ws In ActiveWorkbook.Worksheets
        SummarizeYear ws
    Next ws
End Sub

Private Sub SummarizeYear(ByVal ws As Worksheet)
    Dim lastRow As Long, firstRow As Long, row As Long, resultRow As Long
    Dim openPrice As Double, priceChange As Double, volume As Double
    Dim endOfTicker As Boolean, lastResult As Long

    With ws
        lastRow = .Cells(.Rows.Count, "A").End(xlUp).Row
        lastResult = .Cells(.Rows.Count, "I").End(xlUp).Row
        If lastResult >= 2 Then .Range("I2:L" & lastResult).Clear
        .Range("N2:P2").ClearContents
        .Range("H1").Value = "Data Analysis"
        .Range("I1:L1").Value = Array("Ticker Symbol", "Yearly Change", "Percent Change", "Total Stock Vol")
        .Range("N1:P1").Value = Array("Greatest Total Vol", "Greatest % Inc", "Greatest % Dec")
        .Range("H1:L1,N1:P1").Font.Bold = True
        If lastRow < 2 Then Exit Sub

        firstRow = 2
        resultRow = 2
        For row = 2 To lastRow
            volume = volume + .Cells(row, "G").Value
            endOfTicker = (row = lastRow)
            If Not endOfTicker Then endOfTicker = (.Cells(row, "A").Value <> .Cells(row + 1, "A").Value)
            If endOfTicker Then
                openPrice = .Cells(firstRow, "C").Value
                priceChange = .Cells(row, "F").Value - openPrice
                .Cells(resultRow, "I").Value = .Cells(row, "A").Value
                .Cells(resultRow, "J").Value = priceChange
                .Cells(resultRow, "J").Interior.ColorIndex = IIf(priceChange < 0, 3, 4)
                If openPrice <> 0 Then
                    .Cells(resultRow, "K").Value = priceChange / openPrice
                    .Cells(resultRow, "K").Interior.ColorIndex = IIf(priceChange / openPrice < 0, 3, 4)
                End If
                .Cells(resultRow, "L").Value = volume
                volume = 0
                firstRow = row + 1
                resultRow = resultRow + 1
            End If
        Next row

        lastResult = resultRow - 1
        .Range("N2").Value = Application.Max(.Range("L2:L" & lastResult))
        If Application.Count(.Range("K2:K" & lastResult)) > 0 Then
            .Range("O2").Value = Application.Max(.Range("K2:K" & lastResult))
            .Range("P2").Value = Application.Min(.Range("K2:K" & lastResult))
        End If
        .Range("J2:J" & lastResult).NumberFormat = "0.00"
        .Range("K2:K" & lastResult).NumberFormat = "0.00%"
        .Range("L2:L" & lastResult).NumberFormat = "#,##0"
        .Range("N2").NumberFormat = "#,##0"
        .Range("O2:P2").NumberFormat = "0.00%"
        .Columns("H:P").AutoFit
    End With
End Sub
