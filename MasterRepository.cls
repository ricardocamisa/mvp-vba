' MasterRepository.cls
Option Explicit

Private parameters As Collection

Private Sub Class_Initialize()
    Set parameters = New Collection
End Sub

' AddParameter: adiciona um parâmetro para o próximo comando
Public Sub AddParameter(ByVal pName As String, ByVal pValue As Variant, _
                        Optional ByVal pType As Long = -1, _
                        Optional ByVal pSize As Long = 0)
    Dim chosenType As Long
    
    ' Deduz tipo automaticamente se não foi informado
    If pType = -1 Then
        chosenType = GetADOType(pValue)
    Else
        chosenType = pType
    End If
    
    parameters.Add Array(pName, chosenType, pSize, pValue)
End Sub

' Limpa parâmetros
Public Sub ClearParameters()
    Set parameters = New Collection
End Sub

' ExecuteNonQuery: executa INSERT/UPDATE/DELETE e retorna nº de linhas afetadas
Public Function ExecuteNonQuery(ByVal sql As String, _
                                Optional ByVal commandType As CommandTypeEnum = adCmdText) As Long
    Dim conn As ADODB.connection
    Dim cmd As ADODB.Command
    Dim recordsAffected As Long
    
    Set conn = OpenConnection()
    Set cmd = BuildCommand(conn, sql, commandType)
    
    cmd.Execute recordsAffected
    ExecuteNonQuery = recordsAffected
    
    CloseConnection conn
    ClearParameters
End Function

' ExecuteReader: executa SELECT e retorna Recordset desconectado
Public Function ExecuteReader(ByVal sql As String, _
                              Optional ByVal commandType As CommandTypeEnum = adCmdText) As ADODB.Recordset
    Dim conn As ADODB.connection
    Dim cmd As ADODB.Command
    Dim rs As ADODB.Recordset
    
    Set conn = OpenConnection()
    Set cmd = BuildCommand(conn, sql, commandType)
    
    Set rs = cmd.Execute
        
    Set ExecuteReader = rs
    ClearParameters
End Function

' Retorna o tipo ADO adequado
Private Function GetADOType(val As Variant) As Long
    Select Case VarType(val)
        Case vbInteger, vbLong: GetADOType = adInteger
        Case vbDouble, vbSingle: GetADOType = adDouble
        Case vbCurrency: GetADOType = adCurrency
        Case vbDate: GetADOType = adDate
        Case vbBoolean: GetADOType = adBoolean
        Case vbNull: GetADOType = adVarChar
        Case Else: GetADOType = adVarChar
    End Select
End Function

' Cria e popula um Command com parâmetros
Private Function BuildCommand(conn As ADODB.connection, _
                              sql As String, _
                              cmdType As CommandTypeEnum) As ADODB.Command
    Dim cmd As ADODB.Command
    Dim prmInfo As Variant
    Dim prm As ADODB.Parameter
    Dim pName As String, pType As Long, pSize As Long, pValue As Variant
    
    Set cmd = New ADODB.Command
    With cmd
        .ActiveConnection = conn
        .CommandText = sql
        .commandType = cmdType
        
        ' Adiciona parâmetros (se existirem)
        If parameters.Count > 0 Then
            For Each prmInfo In parameters
               
                pName = prmInfo(0)
                pType = prmInfo(1)
                pSize = prmInfo(2)
                pValue = prmInfo(3)
                
                ' Se for string e size não definido ? define automaticamente
                If (pType = adVarChar Or pType = adLongVarChar) And pSize = 0 Then
                    pSize = Len(CStr(pValue))
                    If pSize = 0 Then pSize = 1  ' evita erro com string vazia
                End If
                
                If pSize > 0 Then
                    Set prm = .CreateParameter(pName, pType, adParamInput, pSize, pValue)
                Else
                    Set prm = .CreateParameter(pName, pType, adParamInput, , pValue)
                End If
                .parameters.Append prm
            Next
        End If
    End With
    
    Set BuildCommand = cmd
End Function

' Helpers de conexão
Private Function OpenConnection() As ADODB.connection
    Dim repo As New Repository
    Set OpenConnection = repo.GetConnection()
End Function

Private Sub CloseConnection(ByRef conn As ADODB.connection)
    Dim repo As New Repository
    repo.CloseConnection conn
End Sub


