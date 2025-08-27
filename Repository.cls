Option Explicit

Private connectionString As String

Private Sub Class_Initialize()
    Dim dbPath As String
    Dim conn As ADODB.connection
    Dim sql As String
    
    dbPath = ThisWorkbook.Path & "\db.db"
    
    ' Usando o driver ODBC do SQLite
    connectionString = "Driver={SQLite3 ODBC Driver};Database=" & dbPath & ";"
    
    ' Abre a conexão
    Set conn = New ADODB.connection
    conn.Open connectionString
    
    ' Cria a tabela Products se não existir
    sql = "CREATE TABLE IF NOT EXISTS Products (" & _
          "IdPk INTEGER PRIMARY KEY AUTOINCREMENT, " & _
          "Name TEXT NOT NULL, " & _
          "Description TEXT, " & _
          "Price REAL NOT NULL, " & _
          "Stock INTEGER NOT NULL" & _
          ");"
    
    conn.Execute sql
    
    ' Fecha a conexão
    conn.Close
    Set conn = Nothing
End Sub

Public Function GetConnection() As ADODB.connection
    Dim conn As ADODB.connection
    Set conn = New ADODB.connection
    conn.Open connectionString
    Set GetConnection = conn
End Function

Public Sub CloseConnection(ByRef conn As ADODB.connection)
    On Error Resume Next
    If Not conn Is Nothing Then
        If conn.State = adStateOpen Then
            conn.Close
        End If
        Set conn = Nothing
    End If
    On Error GoTo 0
End Sub


