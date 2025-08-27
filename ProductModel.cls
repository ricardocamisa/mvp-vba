Option Explicit

' Use a interface para desacoplar
Private Repository As ProductRepository

' Estrutura interna
Private Type Props
    IdPk As Integer
    Name As String
    Description As String
    Price As Long
    Stock As Long
    State As EntityState
End Type

Private this As Props

Private Sub Class_Initialize()
    Set Repository = New ProductRepository    ' concreto por trás da interface
End Sub

' ======================
' Persistência
' ======================
Public Function SaveChanges() As String
    Dim msg As String
    
    If this.State = Deleted Then
    Else
        If Not IsValid Then
            Dim errs As Collection, e As Variant
            Set errs = GetValidationErrors()
            msg = "Falha ao salvar o produto:" & vbCrLf
            For Each e In errs
                msg = msg & " - " & e & vbCrLf
            Next
            SaveChanges = msg
            Exit Function
        End If
    End If
    
    On Error GoTo errHandler
    Select Case this.State
        Case EntityState.Added
            Repository.IGenericRepository_Add Me.ToEntity
            msg = "Produto adicionado com sucesso!"
        Case EntityState.Modified
            Repository.IGenericRepository_Edit Me.ToEntity
            msg = "Produto atualizado com sucesso!"
        Case EntityState.Deleted
            Repository.IGenericRepository_Remove Me.IdPk
            msg = "Produto removido com sucesso!"
        Case Else
            msg = "Nenhuma ação executada (estado inválido)."
    End Select

    SaveChanges = msg
    Exit Function
errHandler:
    SaveChanges = "Erro: " & Err.Description
End Function

Public Function GetAll() As ADODB.Recordset
    Set GetAll = Repository.IGenericRepository_GetAll
End Function

Public Function GetById(Id As Integer) As ADODB.Recordset
    Set GetById = Repository.GetById(Id)
End Function

Public Function Add(p As ProductEntity) As Integer
    Add = Repository.IGenericRepository_Add(p)
End Function

Public Function Edit(p As ProductEntity) As Integer
    Edit = Repository.IGenericRepository_Edit(p)
End Function

Public Function Remove(Id As Integer) As Integer
    Remove = Repository.IGenericRepository_Remove(Id)
End Function

' Propriedades
Public Property Get IdPk() As Integer: IdPk = this.IdPk: End Property
Public Property Let IdPk(ByVal value As Integer): this.IdPk = value: End Property

Public Property Get Name() As String: Name = this.Name: End Property
Public Property Let Name(ByVal value As String): this.Name = Trim(value): End Property

Public Property Get Description() As String: Description = this.Description: End Property
Public Property Let Description(ByVal value As String): this.Description = Trim(value): End Property

Public Property Get Price() As Long: Price = this.Price: End Property
Public Property Let Price(ByVal value As Long): this.Price = value: End Property

Public Property Get Stock() As Long: Stock = this.Stock: End Property
Public Property Let Stock(ByVal value As Long): this.Stock = value: End Property

Public Property Get State() As EntityState: State = this.State: End Property
Public Property Let State(ByVal value As EntityState): this.State = value: End Property

' Validação
Public Function IsValid() As Boolean
    Dim errors As Collection: Set errors = GetValidationErrors()
    IsValid = (errors.Count = 0)
End Function

Public Function GetValidationErrors() As Collection
    Dim errors As New Collection
    If Len(this.Name) = 0 Then errors.Add "O nome do produto é obrigatório."
    If this.Price < 0 Then errors.Add "O preço não pode ser negativo."
    If this.Stock < 0 Then errors.Add "O estoque não pode ser negativo."
    Set GetValidationErrors = errors
End Function

' Entity <-> Model
Public Function ToEntity() As ProductEntity
    Dim p As New ProductEntity
    p.IdPk = this.IdPk
    p.Name = this.Name
    p.Description = this.Description
    p.Price = this.Price
    p.Stock = this.Stock
    Set ToEntity = p
End Function

Public Sub FromEntity(p As ProductEntity)
    this.IdPk = p.IdPk
    this.Name = p.Name
    this.Description = p.Description
    this.Price = p.Price
    this.Stock = p.Stock
End Sub

