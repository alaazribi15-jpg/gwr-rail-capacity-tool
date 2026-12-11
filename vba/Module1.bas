Option Explicit

Sub RunFordFulkerson()
    Dim Origin As String, Destination As String
    Dim OriginID As Long, DestinationID As Long
    Dim NumLinks As Long, NumNodes As Long
    Dim Node1() As Long, Node2() As Long, Capacity() As Long
    Dim Flow() As Long, ResCap() As Long
    Dim Parent() As Long, ConnectingLink() As Long
    Dim i As Long, Current As Long, StopFlag As Boolean
    Dim NumConnected As Long
    Dim LinksOnPath() As Long, Count As Long
    Dim MinFlow As Long, NodeFlag As Long
    Dim MaxFlow As Long
    
    '  Read Origin and Destination from sheet
    Origin = Sheets("Optimal flows").Range("C2").Value
    Destination = Sheets("Optimal flows").Range("C3").Value
    
    '  Find IDs for Origin and Destination
    NumNodes = Sheets("Stations").Range("A2:A35").Rows.Count
    For i = 2 To NumNodes + 1
        If Sheets("Stations").Cells(i, 2).Value = Origin Then OriginID = Sheets("Stations").Cells(i, 1).Value
        If Sheets("Stations").Cells(i, 2).Value = Destination Then DestinationID = Sheets("Stations").Cells(i, 1).Value
    Next i
    
    '  Load Rail Segments
    NumLinks = Sheets("Rail Segments").Range("A2:A89").Rows.Count
    ReDim Node1(1 To NumLinks)
    ReDim Node2(1 To NumLinks)
    ReDim Capacity(1 To NumLinks)
    ReDim Flow(1 To NumLinks)
    ReDim ResCap(1 To NumLinks)
    
    For i = 2 To NumLinks + 1
        Node1(i - 1) = Sheets("Rail Segments").Cells(i, 2).Value
        Node2(i - 1) = Sheets("Rail Segments").Cells(i, 3).Value
        Capacity(i - 1) = Sheets("Rail Segments").Cells(i, 4).Value
        Flow(i - 1) = 0
        ResCap(i - 1) = Capacity(i - 1)
    Next i
    
    '  Initialize arrays for BFS

    ReDim Parent(1 To NumNodes)
    ReDim ConnectingLink(1 To NumNodes)
    
    MaxFlow = 0
    StopFlag = False
    
    ' STEP 5: Ford-Fulkerson Loop
    Do While StopFlag = False
        ' Reset node attributes
        For i = 1 To NumNodes
            Parent(i) = -1
            ConnectingLink(i) = -1
        Next i
        
        Dim Connected() As Boolean, Visited() As Boolean
        ReDim Connected(1 To NumNodes)
        ReDim Visited(1 To NumNodes)
        
        Connected(OriginID) = True
        Visited(OriginID) = False
        Current = OriginID
        NumConnected = 1
        
        Dim PathFound As Boolean
        PathFound = False
        
        ' BFS to find augmenting path
        Do While NumConnected > 0 And PathFound = False
            Visited(Current) = True
            For i = 1 To NumLinks
                If Node1(i) = Current And ResCap(i) > 0 And Connected(Node2(i)) = False Then
                    Connected(Node2(i)) = True
                    Parent(Node2(i)) = Current
                    ConnectingLink(Node2(i)) = i
                    NumConnected = NumConnected + 1
                End If
            Next i
            
            If Connected(DestinationID) = True Then
                PathFound = True
            Else
                ' Find next connected but not visited node
                Dim j As Long
                For j = 1 To NumNodes
                    If Connected(j) = True And Visited(j) = False Then
                        Current = j
                        Exit For
                    End If
                Next j
                NumConnected = NumConnected - 1
            End If
        Loop
        
        If PathFound = True Then
            ' Backtrack to find path and minimum residual capacity
            NodeFlag = DestinationID
            MinFlow = 999999
            Count = 0
            ReDim LinksOnPath(1 To NumLinks)
            
            Do While NodeFlag <> OriginID
                Count = Count + 1
                LinksOnPath(Count) = ConnectingLink(NodeFlag)
                If ResCap(LinksOnPath(Count)) < MinFlow Then
                    MinFlow = ResCap(LinksOnPath(Count))
                End If
                NodeFlag = Parent(NodeFlag)
            Loop
            
            ' Update flows and residual capacities
            For i = 1 To Count
                Flow(LinksOnPath(i)) = Flow(LinksOnPath(i)) + MinFlow
                ResCap(LinksOnPath(i)) = ResCap(LinksOnPath(i)) - MinFlow
            Next i
            
            MaxFlow = MaxFlow + MinFlow
        Else
            StopFlag = True
        End If
    Loop
    
    '  Output results
    Sheets("Optimal flows").Range("A6:E100").ClearContents
    Sheets("Optimal flows").Range("A5:E5").Value = Array("Link ID", "From Station", "To Station", "Flow", "Capacity")
    
    Dim OutputRow As Long
    OutputRow = 6
    For i = 1 To NumLinks
        If Flow(i) > 0 Then
            Sheets("Optimal flows").Cells(OutputRow, 1).Value = i
            Sheets("Optimal flows").Cells(OutputRow, 2).Value = GetStationName(Node1(i))
            Sheets("Optimal flows").Cells(OutputRow, 3).Value = GetStationName(Node2(i))
            Sheets("Optimal flows").Cells(OutputRow, 4).Value = Flow(i)
            Sheets("Optimal flows").Cells(OutputRow, 5).Value = Capacity(i)
            OutputRow = OutputRow + 1
        End If
    Next i
    
    ' Store MaxFlow for UserForm
    Sheets("Optimal flows").Range("G1").Value = MaxFlow
End Sub

Function GetStationName(NodeID As Long) As String
    Dim i As Long
    For i = 2 To Sheets("Stations").Range("A2:A35").Rows.Count + 1
        If Sheets("Stations").Cells(i, 1).Value = NodeID Then
            GetStationName = Sheets("Stations").Cells(i, 2).Value
            Exit Function
        End If
    Next i
End Function
