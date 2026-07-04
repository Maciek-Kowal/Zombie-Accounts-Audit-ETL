Sub ETL_InicjalizujTabeleMapowania()
    ' Cel: Przygotowanie środowiska testowego. Integracja danych HR
    '      z identyfikatorami sieciowymi IT oraz generowanie granic czasowych.
    Dim wsHR As Worksheet, wsHost As Worksheet, wsMap As Worksheet
    Dim ostWierszHR As Long, ostWierszHost As Long
    Dim i As Long, wierszMap As Long
    Dim losowyIndeksIP As Long
    
    Set wsHost = ThisWorkbook.Sheets("Host")
    Set wsHR = ThisWorkbook.Sheets("HR")
    Set wsMap = ThisWorkbook.Sheets("Mapowanie")
    
    wsMap.Cells.Clear
    wsMap.Cells(1, 1).Value = "EmployeeNumber"
    wsMap.Cells(1, 2).Value = "Adres_IP"
    wsMap.Cells(1, 3).Value = "DataZwolnienia"
    wsMap.Range("A1:C1").Font.Bold = True
    
    wierszMap = 2
    ostWierszHR = wsHR.Cells(wsHR.Rows.Count, 2).End(xlUp).Row
    ostWierszHost = wsHost.Cells(wsHost.Rows.Count, 1).End(xlUp).Row
    
    Randomize
    
    For i = 2 To ostWierszHR
        If UCase(Trim(wsHR.Cells(i, 2).Value)) = "YES" Then
            
            wsMap.Cells(wierszMap, 1).Value = wsHR.Cells(i, 10).Value
            
            losowyIndeksIP = Int((ostWierszHost - 2 + 1) * Rnd + 2)
            wsMap.Cells(wierszMap, 2).Value = wsHost.Cells(losowyIndeksIP, 1).Value
            
            wsMap.Cells(wierszMap, 3).Value = DateAdd("d", Int(11 * Rnd), DateSerial(2019, 1, 20))
            
            wierszMap = wierszMap + 1
        End If
    Next i
    
    wsMap.Columns("A:C").AutoFit
    MsgBox "Proces ETL zakończony. Wygenerowano tabelę mapowania dla " & (wierszMap - 2) & " rekordów.", vbInformation

End Sub

Sub Audit_WeryfikujDostepZombie()
    ' Cel: Odczyt strumieniowy masowych logów serwerowych (3GB), weryfikacja
    '      w pamięci RAM i generowanie sformatowanego raportu incydentów.
    Dim wsMap As Worksheet, wsRaport As Worksheet
    Dim slownikMapowania As Object, fso As Object, strumienLogow As Object
    Dim ostWierszMap As Long, wierszRaport As Long, i As Long
    Dim tempIP As String, tempDataZwolnienia As Date
    Dim sciezkaPliku As String, linijkaLogu As String
    Dim ipLogu As String, surowaData As String, dataLogowania As Date
    Dim licznikIncydentow As Long
    
    Set slownikMapowania = CreateObject("Scripting.Dictionary")
    Set wsMap = ThisWorkbook.Sheets("Mapowanie")
    ostWierszMap = wsMap.Cells(wsMap.Rows.Count, 2).End(xlUp).Row
    
    For i = 2 To ostWierszMap
        tempIP = Trim(wsMap.Cells(i, 2).Value)
        tempDataZwolnienia = wsMap.Cells(i, 3).Value
        If Not slownikMapowania.Exists(tempIP) Then
            slownikMapowania.Add tempIP, tempDataZwolnienia
        End If
    Next i
    
    On Error Resume Next
    Set wsRaport = ThisWorkbook.Sheets("Raport_Incydenty")
    If wsRaport Is Nothing Then
        Set wsRaport = ThisWorkbook.Sheets.Add(After:=wsMap)
        wsRaport.Name = "Raport_Incydenty"
    End If
    On Error GoTo 0
    
    wsRaport.Cells.Clear
    wsRaport.Cells(1, 1).Value = "Wykryty Adres IP"
    wsRaport.Cells(1, 2).Value = "Data Aktywności w Logach"
    wsRaport.Cells(1, 3).Value = "Formalna Data Zwolnienia"
    
    wierszRaport = 2
    licznikIncydentow = 0
    
    sciezkaPliku = "C:\Users\macie\Desktop\Github\Zombie_accounts\sample_access.log"
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(sciezkaPliku) Then
        MsgBox "BŁĄD KRYTYCZNY: Brak dostępu do pliku logów pod ścieżką: " & sciezkaPliku, vbCritical
        Exit Sub
    End If
    
    Set strumienLogow = fso.OpenTextFile(sciezkaPliku, 1)
    
    Do Until strumienLogow.AtEndOfStream
        linijkaLogu = strumienLogow.ReadLine
        
        ' Ekstrakcja IP
        ipLogu = Trim(Split(linijkaLogu, " ")(0))
        
        If slownikMapowania.Exists(ipLogu) Then
            surowaData = Split(Split(linijkaLogu, "[")(1), ":")(0)
            dataLogowania = Func_KonwertujDateApache(surowaData)
            
            ' Weryfikacja Logowania po rozwiązaniu umowy
            If dataLogowania > slownikMapowania(ipLogu) Then
                wsRaport.Cells(wierszRaport, 1).Value = ipLogu
                wsRaport.Cells(wierszRaport, 2).Value = dataLogowania
                wsRaport.Cells(wierszRaport, 3).Value = slownikMapowania(ipLogu)
                
                wierszRaport = wierszRaport + 1
                licznikIncydentow = licznikIncydentow + 1
            End If
        End If
    Loop
    strumienLogow.Close
    
    If licznikIncydentow > 0 Then
        With wsRaport
            With .Range("A1:C1")
                .Interior.Color = RGB(139, 0, 0)
                .Font.Color = RGB(255, 255, 255)
                .Font.Bold = True
                .HorizontalAlignment = xlCenter
                .Borders.LineStyle = xlContinuous
            End With
            
            Dim rgzDane As Range
            Set rgzDane = .Range("A2:C" & wierszRaport - 1)
            rgzDane.Interior.Color = RGB(255, 240, 240)
            rgzDane.Borders.LineStyle = xlContinuous
            rgzDane.Borders.Color = RGB(220, 220, 220)
            
            .Range("B2:C" & wierszRaport - 1).NumberFormat = "yyyy-mm-dd"
            .Columns("A:C").AutoFit
        End With
    End If
    
    MsgBox "Audyt bezpieczeństwa zakończony." & vbCrLf & _
           "Liczba zidentyfikowanych naruszeń (Zombie Accounts): " & licznikIncydentow, vbInformation

End Sub

Private Function Func_KonwertujDateApache(tekstDaty As String) As Date
    ' Cel: Konwersja angielskich nazw miesięcy  na format systemowy.
    Dim fragmenty() As String
    Dim numerMiesiaca As Integer
    
    fragmenty = Split(tekstDaty, "/")
    
    Select Case UCase(fragmenty(1))
        Case "JAN": numerMiesiaca = 1
        Case "FEB": numerMiesiaca = 2
        Case "MAR": numerMiesiaca = 3
        Case "APR": numerMiesiaca = 4
        Case "MAY": numerMiesiaca = 5
        Case "JUN": numerMiesiaca = 6
        Case "JUL": numerMiesiaca = 7
        Case "AUG": numerMiesiaca = 8
        Case "SEP": numerMiesiaca = 9
        Case "OCT": numerMiesiaca = 10
        Case "NOV": numerMiesiaca = 11
        Case "DEC": numerMiesiaca = 12
    End Select
    
    Func_KonwertujDateApache = DateSerial(CInt(fragmenty(2)), numerMiesiaca, CInt(fragmenty(0)))
End Function

