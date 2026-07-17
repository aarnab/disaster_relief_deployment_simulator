Sub GenerateAndFormatDashboard()
    
    Dim ws As Worksheet
    Set ws = ActiveSheet
    
    ' PART 1: Generating the mock data
    
    ' Creating Headers
    ws.Range("A1").Value = "Region"
    ws.Range("B1").Value = "Total_Bicycles_Required"
    ws.Range("C1").Value = "Total_Zones_Affected"
    
    ' Populating Rows with Simulation Data
    ws.Range("A2").Value = "North Zone (High Risk)"
    ws.Range("B2").Value = 650
    ws.Range("C2").Value = 12
    
    ws.Range("A3").Value = "South Zone (Low Risk)"
    ws.Range("B3").Value = 120
    ws.Range("C3").Value = 3
    
    ws.Range("A4").Value = "East Zone (Critical Risk)"
    ws.Range("B4").Value = 890
    ws.Range("C4").Value = 18
    
    ws.Range("A5").Value = "West Zone (Medium Risk)"
    ws.Range("B5").Value = 300
    ws.Range("C5").Value = 6

    ' PART 2: Formatting the dashboard
    
    With ws.Range("A1:C1")
        .Font.Bold = True
        .Interior.Color = RGB(0, 102, 204)
        .Font.Color = RGB(255, 255, 255)
        .ColumnWidth = 25
    End With
    
    ' Highlighting critical regions (where demand > 500 bicycles)
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    Dim i As Long
    For i = 2 To lastRow
        If ws.Cells(i, 2).Value > 500 Then
        
            ' Paintng the cell red to alert the logistics team
            ws.Range(ws.Cells(i, 1), ws.Cells(i, 3)).Interior.Color = RGB(255, 153, 153)
        End If
    Next i
    
    ' 3. Auto-generating a summary pop-up message
    Dim totalBikes As Double
    totalBikes = Application.WorksheetFunction.Sum(ws.Range("B2:B" & lastRow))
    
    MsgBox "Dashboard Updated! Total Water Bicycles required: " & totalBikes, vbInformation, "Logistics Summary"
    
End Sub
