Option Explicit

Private Sub ListBox1_Click()

ListBox1.Clear
For i = 1 To NumLinks
    If Flow(i) > 0 Then
        ListBox1.AddItem GetStationName(Node1(i)) & " ? " & GetStationName(Node2(i)) & " | Flow: " & Flow(i) & " | Cap: " & Capacity(i)
    End If
Next i

End Sub

Private Sub UserForm_Initialize()
    Dim i As Long
    ' Populate Origin and Destination ComboBoxes
    For i = 2 To Sheets("Stations").Range("A2:A35").Rows.Count + 1
        ComboBox1.AddItem Sheets("Stations").Cells(i, 2).Value
        ComboBox2.AddItem Sheets("Stations").Cells(i, 2).Value
    Next i
    TextBox1.Value = "Select stations and click Run Algorithm."
End Sub


Private Sub CommandButton1_Click() ' Run Algorithm
    If ComboBox1.Value = "" Or ComboBox2.Value = "" Then
        MsgBox "Please select both Origin and Destination.", vbExclamation
        Exit Sub
    End If
    If ComboBox1.Value = ComboBox2.Value Then
        MsgBox "Origin and Destination cannot be the same.", vbExclamation
        Exit Sub
    End If
    
    ' Pass selected stations to sheet
    Sheets("Optimal flows").Range("C2").Value = ComboBox1.Value
    Sheets("Optimal flows").Range("C3").Value = ComboBox2.Value
    
    ' Run the algorithm
    Call RunFordFulkerson
    
    ' Display Maximum Flow in TextBox
    Dim MaxFlow As Variant
    MaxFlow = Sheets("Optimal flows").Range("G1").Value
    TextBox1.Value = "Maximum Flow: " & MaxFlow
    
    ' Populate ListBox with flows
    ListBox1.Clear
    ListBox1.ColumnCount = 4
    Dim i As Long, NumLinks As Long
    NumLinks = Sheets("Rail Segments").Range("A2:A89").Rows.Count
    
    For i = 6 To 100 ' Rows where results are written
        If Sheets("Optimal flows").Cells(i, 1).Value <> "" Then
            Dim FromStation As String, ToStation As String, FlowVal As String, CapVal As String
            FromStation = Sheets("Optimal flows").Cells(i, 2).Value
            ToStation = Sheets("Optimal flows").Cells(i, 3).Value
            FlowVal = Sheets("Optimal flows").Cells(i, 4).Value
            CapVal = Sheets("Optimal flows").Cells(i, 5).Value
            
            ListBox1.AddItem FromStation
            ListBox1.List(ListBox1.ListCount - 1, 1) = ToStation
            ListBox1.List(ListBox1.ListCount - 1, 2) = FlowVal
            ListBox1.List(ListBox1.ListCount - 1, 3) = CapVal
        End If
    Next i
End Sub


Private Sub CommandButton2_Click() ' Reset
    Sheets("Optimal flows").Range("A6:E100").ClearContents
    Sheets("Optimal flows").Range("A5:E5").Value = Array("Link ID", "From Station", "To Station", "Flow", "Capacity")
    ComboBox1.Value = ""
    ComboBox2.Value = ""
    TextBox1.Value = "Ready for new calculation."
    MsgBox "Workbook has been reset successfully!", vbInformation
End Sub

Private Sub CommandButton3_Click() ' Add Data
    Dim Node1ID As Long, Node2ID As Long, CapacityValue As Long
    Node1ID = InputBox("Enter Node ID for starting station (1-34):")
    Node2ID = InputBox("Enter Node ID for ending station (1-34):")
    CapacityValue = InputBox("Enter capacity for this segment:")
    
    If Node1ID < 1 Or Node1ID > 34 Or Node2ID < 1 Or Node2ID > 34 Or CapacityValue <= 0 Then
        MsgBox "Invalid input. Node IDs must be between 1 and 34, and capacity positive.", vbExclamation
        Exit Sub
    End If
    
    Dim ws As Worksheet, LastRow As Long
    Set ws = Sheets("Rail Segments")
    LastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row + 1
    
    ws.Cells(LastRow, 1).Value = LastRow - 1
    ws.Cells(LastRow, 2).Value = Node1ID
    ws.Cells(LastRow, 3).Value = Node2ID
    ws.Cells(LastRow, 4).Value = CapacityValue
    
    MsgBox "New segment added: " & Node1ID & " ? " & Node2ID & " (Capacity: " & CapacityValue & ")", vbInformation
End Sub

Private Sub CommandButton4_Click() ' Close
    Unload Me
End Sub
