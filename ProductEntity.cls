Option Explicit

' Estrutura interna de atributos
Private Type Props
    IdPk As Integer
    Name As String
    Description As String
    Price As Long
    Stock As Long
End Type

Private this As Props

' ==== IdPk ====
Public Property Get IdPk() As Integer
    IdPk = this.IdPk
End Property

Public Property Let IdPk(ByVal value As Integer)
    this.IdPk = value
End Property

' ==== Name ====
Public Property Get Name() As String
    Name = this.Name
End Property

Public Property Let Name(ByVal value As String)
    this.Name = value
End Property

' ==== Description ====
Public Property Get Description() As String
    Description = this.Description
End Property

Public Property Let Description(ByVal value As String)
    this.Description = value
End Property

' ==== Price ====
Public Property Get Price() As Long
    Price = this.Price
End Property

Public Property Let Price(ByVal value As Long)
    this.Price = value
End Property

' ==== Stock ====
Public Property Get Stock() As Long
    Stock = this.Stock
End Property

Public Property Let Stock(ByVal value As Long)
    this.Stock = value
End Property


' Populaar objeto a partir de Recordset
Public Sub LoadFromRecordset(rs As ADODB.Recordset)
    If Not rs.EOF Then
        this.IdPk = Nz(rs.Fields("IdPk").value, 0)
        this.Name = Nz(rs.Fields("Name").value, "")
        this.Description = Nz(rs.Fields("Description").value, "")
        this.Price = Nz(rs.Fields("Price").value, 0)
        this.Stock = Nz(rs.Fields("Stock").value, 0)
    End If
End Sub

' Representação em string (debug)
Public Function ToString() As String
    ToString = "Product: " & this.IdPk & " | " & this.Name & _
               " | " & this.Description & " | " & this.Price & " | " & this.Stock
End Function

' Função auxiliar Nz (Null ? Default)
Private Function Nz(val As Variant, Optional defaultVal As Variant) As Variant
    If IsNull(val) Or IsEmpty(val) Then
        Nz = defaultVal
    Else
        Nz = val
    End If
End Function


