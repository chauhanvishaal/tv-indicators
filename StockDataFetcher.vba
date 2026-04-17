Option Explicit

' Stock Data Fetcher Macro
' Fetches Company Name, Current Price, EPS, and Revenue for stock tickers
' Column structure: A=Ticker, B=Company Name, C=Current Price, D=Last Updated, E=EPS, F=Revenue

Public Sub FetchStockData()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim ticker As String
    Dim i As Long
    
    ' Set the active worksheet
    Set ws = ActiveSheet
    
    ' Find the last row with data in column A (assuming tickers are in column A)
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    ' Set up headers if not already present
    If ws.Cells(1, 2).Value = "" Then
        ws.Cells(1, 1).Value = "Ticker"
        ws.Cells(1, 2).Value = "Company Name"
        ws.Cells(1, 3).Value = "Current Price"
        ws.Cells(1, 4).Value = "Last Updated"
        ws.Cells(1, 5).Value = "EPS"
        ws.Cells(1, 6).Value = "Revenue (TTM)"
    End If
    
    ' Loop through each ticker starting from row 2
    For i = 2 To lastRow
        ticker = Trim(ws.Cells(i, 1).Value)
        
        If ticker <> "" Then
            Application.StatusBar = "Fetching data for " & ticker & "..."
            
            ' Fetch stock data
            Call FetchStockInfo(ws, ticker, i)
            
            ' Add a small delay to avoid rate limiting
            Application.Wait Now + TimeValue("00:00:02")
        End If
    Next i
    
    Application.StatusBar = "Stock data fetch complete!"
    
    ' Auto-fit columns
    ws.Columns("A:F").AutoFit
End Sub

Private Sub FetchStockInfo(ws As Worksheet, ticker As String, row As Long)
    Dim http As Object
    Dim url As String
    Dim response As String
    Dim companyName As String
    Dim price As String
    Dim eps As String
    Dim revenue As String
    
    On Error GoTo ErrorHandler
    
    ' Create HTTP object
    Set http = CreateObject("MSXML2.XMLHTTP")
    
    ' Use Financial Modeling Prep API (free tier - more reliable)
    url = "https://financialmodelingprep.com/api/v3/profile/" & ticker
    
    ' Make the request
    http.Open "GET", url, False
    http.setRequestHeader "User-Agent", "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
    http.send
    
    If http.Status = 200 Then
        response = http.responseText
        
        ' Parse the JSON response
        companyName = ParseCompanyName(response)
        price = ParsePrice(response)
        eps = ParseEPS(response)
        
        ' Get revenue from income statement (separate API call)
        revenue = GetRevenue(ticker)
        
        ' Write data to worksheet
        ws.Cells(row, 2).Value = companyName
        ws.Cells(row, 3).Value = price
        ws.Cells(row, 4).Value = Now
        ws.Cells(row, 5).Value = eps
        ws.Cells(row, 6).Value = revenue
        
    Else
        ' Try alternative Yahoo Finance API if FMP fails
        Call FetchYahooData(ws, ticker, row)
    End If
    
    Exit Sub
    
ErrorHandler:
    ' Fallback to Yahoo Finance if FMP fails
    Call FetchYahooData(ws, ticker, row)
End Sub

Private Sub FetchYahooData(ws As Worksheet, ticker As String, row As Long)
    Dim http As Object
    Dim url As String
    Dim response As String
    Dim companyName As String
    Dim price As String
    
    On Error GoTo ErrorHandler
    
    Set http = CreateObject("MSXML2.XMLHTTP")
    
    ' Yahoo Finance quote API
    url = "https://query1.finance.yahoo.com/v8/finance/chart/" & ticker
    
    http.Open "GET", url, False
    http.setRequestHeader "User-Agent", "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
    http.setRequestHeader "Accept", "application/json"
    http.setRequestHeader "Referer", "https://finance.yahoo.com/"
    http.send
    
    If http.Status = 200 Then
        response = http.responseText
        
        companyName = ParseYahooCompanyName(response)
        price = ParseYahooPrice(response)
        
        ws.Cells(row, 2).Value = companyName
        ws.Cells(row, 3).Value = price
        ws.Cells(row, 4).Value = Now
        ws.Cells(row, 5).Value = "N/A"
        ws.Cells(row, 6).Value = "N/A"
    Else
        ws.Cells(row, 2).Value = "Error: " & http.Status
        ws.Cells(row, 3).Value = "N/A"
        ws.Cells(row, 4).Value = Now
        ws.Cells(row, 5).Value = "N/A"
        ws.Cells(row, 6).Value = "N/A"
    End If
    
    Exit Sub
    
ErrorHandler:
    ws.Cells(row, 2).Value = "Error"
    ws.Cells(row, 3).Value = "N/A"
    ws.Cells(row, 4).Value = Now
    ws.Cells(row, 5).Value = "N/A"
    ws.Cells(row, 6).Value = "N/A"
End Sub

' Financial Modeling Prep Parsers
Private Function ParseCompanyName(jsonResponse As String) As String
    Dim start As Long, finish As Long
    
    start = InStr(jsonResponse, """companyName"":""")
    If start > 0 Then
        start = start + 15
        finish = InStr(start, jsonResponse, """")
        ParseCompanyName = Mid(jsonResponse, start, finish - start)
    Else
        ParseCompanyName = "N/A"
    End If
End Function

Private Function ParsePrice(jsonResponse As String) As String
    Dim start As Long, finish As Long
    
    start = InStr(jsonResponse, """price"":")
    If start > 0 Then
        start = InStr(start, jsonResponse, ":") + 1
        finish = InStr(start, jsonResponse, ",")
        If finish = 0 Then finish = InStr(start, jsonResponse, "}")
        ParsePrice = Mid(jsonResponse, start, finish - start)
        ParsePrice = Replace(ParsePrice, """", "")
        ParsePrice = Trim(ParsePrice)
        
        If IsNumeric(ParsePrice) Then
            ParsePrice = Format(CDbl(ParsePrice), "0.00")
        End If
    Else
        ParsePrice = "N/A"
    End If
End Function

Private Function ParseEPS(jsonResponse As String) As String
    Dim start As Long, finish As Long
    
    start = InStr(jsonResponse, """eps"":")
    If start > 0 Then
        start = InStr(start, jsonResponse, ":") + 1
        finish = InStr(start, jsonResponse, ",")
        If finish = 0 Then finish = InStr(start, jsonResponse, "}")
        ParseEPS = Mid(jsonResponse, start, finish - start)
        ParseEPS = Replace(ParseEPS, """", "")
        ParseEPS = Trim(ParseEPS)
        
        If IsNumeric(ParseEPS) Then
            ParseEPS = Format(CDbl(ParseEPS), "0.00")
        End If
    Else
        ParseEPS = "N/A"
    End If
End Function

Private Function GetRevenue(ticker As String) As String
    Dim http As Object
    Dim url As String
    Dim response As String
    
    On Error GoTo ErrorHandler
    
    Set http = CreateObject("MSXML2.XMLHTTP")
    
    ' Get latest annual revenue from income statement
    url = "https://financialmodelingprep.com/api/v3/income-statement/" & ticker & "?limit=1"
    
    http.Open "GET", url, False
    http.setRequestHeader "User-Agent", "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
    http.send
    
    If http.Status = 200 Then
        response = http.responseText
        GetRevenue = ParseRevenue(response)
    Else
        GetRevenue = "N/A"
    End If
    
    Exit Function
    
ErrorHandler:
    GetRevenue = "N/A"
End Function

Private Function ParseRevenue(jsonResponse As String) As String
    Dim start As Long, finish As Long
    
    start = InStr(jsonResponse, """revenue"":")
    If start > 0 Then
        start = InStr(start, jsonResponse, ":") + 1
        finish = InStr(start, jsonResponse, ",")
        If finish = 0 Then finish = InStr(start, jsonResponse, "}")
        ParseRevenue = Mid(jsonResponse, start, finish - start)
        ParseRevenue = Replace(ParseRevenue, """", "")
        ParseRevenue = Trim(ParseRevenue)
        
        ' Convert to billions for readability
        If IsNumeric(ParseRevenue) Then
            If CDbl(ParseRevenue) > 1000000000 Then
                ParseRevenue = Format(CDbl(ParseRevenue) / 1000000000, "0.00") & "B"
            ElseIf CDbl(ParseRevenue) > 1000000 Then
                ParseRevenue = Format(CDbl(ParseRevenue) / 1000000, "0.00") & "M"
            Else
                ParseRevenue = Format(CDbl(ParseRevenue), "0")
            End If
        End If
    Else
        ParseRevenue = "N/A"
    End If
End Function

' Yahoo Finance Parsers (Fallback)
Private Function ParseYahooCompanyName(jsonResponse As String) As String
    Dim start As Long, finish As Long
    
    start = InStr(jsonResponse, """longName"":""")
    If start > 0 Then
        start = start + 12
        finish = InStr(start, jsonResponse, """")
        ParseYahooCompanyName = Mid(jsonResponse, start, finish - start)
    Else
        start = InStr(jsonResponse, """shortName"":""")
        If start > 0 Then
            start = start + 13
            finish = InStr(start, jsonResponse, """")
            ParseYahooCompanyName = Mid(jsonResponse, start, finish - start)
        Else
            ParseYahooCompanyName = "N/A"
        End If
    End If
End Function

Private Function ParseYahooPrice(jsonResponse As String) As String
    Dim start As Long, finish As Long
    
    start = InStr(jsonResponse, """regularMarketPrice"":")
    If start > 0 Then
        start = InStr(start, jsonResponse, ":") + 1
        finish = InStr(start, jsonResponse, ",")
        If finish = 0 Then finish = InStr(start, jsonResponse, "}")
        ParseYahooPrice = Mid(jsonResponse, start, finish - start)
        ParseYahooPrice = Replace(ParseYahooPrice, """", "")
        ParseYahooPrice = Trim(ParseYahooPrice)
        
        If IsNumeric(ParseYahooPrice) Then
            ParseYahooPrice = Format(CDbl(ParseYahooPrice), "0.00")
        End If
    Else
        ParseYahooPrice = "N/A"
    End If
End Function

' Utility function to clear data
Public Sub ClearStockData()
    Dim ws As Worksheet
    Dim lastRow As Long
    
    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    If lastRow > 1 Then
        ws.Range("B2:F" & lastRow).ClearContents
    End If
    
    MsgBox "Stock data cleared!"
End Sub

' Function to fetch data for a single ticker (useful for testing)
Public Sub FetchSingleTicker()
    Dim ticker As String
    Dim ws As Worksheet
    
    ticker = InputBox("Enter ticker symbol:", "Single Ticker Fetch")
    If ticker = "" Then Exit Sub
    
    Set ws = ActiveSheet
    
    ' Set headers
    ws.Cells(1, 1).Value = "Ticker"
    ws.Cells(1, 2).Value = "Company Name"
    ws.Cells(1, 3).Value = "Current Price"
    ws.Cells(1, 4).Value = "Last Updated"
    ws.Cells(1, 5).Value = "EPS"
    ws.Cells(1, 6).Value = "Revenue (TTM)"
    
    ' Add ticker and fetch data
    ws.Cells(2, 1).Value = UCase(ticker)
    Call FetchStockInfo(ws, UCase(ticker), 2)
    
    ws.Columns("A:F").AutoFit
    MsgBox "Data fetched for " & UCase(ticker)
End Sub
